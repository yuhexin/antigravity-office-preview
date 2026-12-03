/**
 * Native Document Layout Engine & Page Rasterizer (Zero-Residue Lightweight Edition)
 *
 * Renders .docx, .pptx, .xlsx, and .pdf files using true local engines:
 *   1. Windows On-Demand Warm Worker (Windows.Data.Pdf WinRT + lazy Word.Application)
 *      - Zero boot startup, 90s idle auto-exit, 5s parent PID watchdog
 *      - Single-line Base64 UTF-8 JSON protocol (immune to codepage issues)
 *      - Copy-before-open temp staging (zero file locks on source documents)
 *      - Smart two-phase progressive export (Pages 1-4 first -> full PDF background)
 *      - Memory-stream PNG rendering (zero scattered page PNG files on disk)
 *   2. Cross-platform LibreOffice headless (with persistent lo-profile) & pdftoppm
 *
 * Session temporary PDFs & annotation snapshots live under `os.tmpdir()/agy-office-preview-<pid>/`
 * (max 2 recent docs retained per session) and are removed cleanly when the server exits.
 */

import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import crypto from "node:crypto";
import { spawn } from "node:child_process";
import { pathToFileURL } from "node:url";

const SENTINEL = "__AGY_JSON__:";
const WORKER_RESP_PREFIX = "__AGY_RESP__:";
const MAX_SESSION_ENTRIES = 2;
const MAX_SESSION_BYTES = 80 * 1024 * 1024;
const WORKER_IDLE_MS = 90000;
const MAX_ANNOTATION_BYTES = 2 * 1024 * 1024;
const PNG_MAGIC = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

const SESSION_TMP_ROOT = path.join(os.tmpdir(), `agy-office-preview-${process.pid}`);

let cachedCaps = null;
let comLock = Promise.resolve();
const pendingPreparations = new Map();
const pendingFullExports = new Map();
const sessionDocs = new Map();
const prewarmQueue = [];
let prewarmRunning = false;

function withComLock(fn) {
  const next = comLock.then(fn, fn);
  comLock = next.catch(() => {});
  return next;
}

export function getSessionTempRoot() {
  return SESSION_TMP_ROOT;
}

export function cleanupLegacyCache(dataDir) {
  if (!dataDir) return;
  for (const name of ["native-cache", "lo-profile"]) {
    const legacyDir = path.join(dataDir, name);
    try {
      if (fs.existsSync(legacyDir)) {
        fs.rmSync(legacyDir, { recursive: true, force: true });
      }
    } catch {
      // Best-effort cleanup of v1.0.0 persistent disk artifacts
    }
  }
}

export function cleanupSessionStorage() {
  sessionDocs.clear();
  try {
    if (fs.existsSync(SESSION_TMP_ROOT)) {
      fs.rmSync(SESSION_TMP_ROOT, { recursive: true, force: true });
    }
  } catch {
    // Best-effort cleanup on exit
  }
}

function ensureSessionRoot() {
  fs.mkdirSync(SESSION_TMP_ROOT, { recursive: true });
  return SESSION_TMP_ROOT;
}

function execCommand(cmd, args, timeoutMs = 25000) {
  return new Promise((resolve, reject) => {
    const proc = spawn(cmd, args, {
      stdio: ["ignore", "pipe", "pipe"],
      windowsHide: true
    });

    let stdout = "";
    let stderr = "";
    let timedOut = false;

    const timer = setTimeout(() => {
      timedOut = true;
      if (process.platform === "win32" && proc.pid) {
        try {
          spawn("taskkill", ["/PID", String(proc.pid), "/T", "/F"], {
            stdio: "ignore",
            windowsHide: true
          });
        } catch {
          proc.kill("SIGKILL");
        }
      } else {
        proc.kill("SIGKILL");
      }
      reject(new Error(`Command timed out after ${timeoutMs}ms: ${cmd}`));
    }, timeoutMs);

    proc.stdout.setEncoding("utf8");
    proc.stdout.on("data", (d) => {
      stdout += d;
    });
    proc.stderr.setEncoding("utf8");
    proc.stderr.on("data", (d) => {
      stderr += d;
    });

    proc.on("error", (err) => {
      clearTimeout(timer);
      if (!timedOut) reject(err);
    });

    proc.on("close", (code) => {
      clearTimeout(timer);
      if (timedOut) return;
      resolve({ code, stdout, stderr });
    });
  });
}

async function runPowerShellJson(psBody, payloadObj, timeoutMs = 25000) {
  const payloadB64 = Buffer.from(JSON.stringify(payloadObj || {}), "utf8").toString("base64");
  const fullScript = [
    '$ErrorActionPreference = "Stop"',
    "[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)",
    `$Payload = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String("${payloadB64}")) | ConvertFrom-Json`,
    psBody
  ].join("\r\n");

  const encoded = Buffer.from(fullScript, "utf16le").toString("base64");
  const res = await execCommand(
    "powershell.exe",
    ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
    timeoutMs
  );

  const lines = res.stdout.split(/\r?\n/);
  for (let i = lines.length - 1; i >= 0; i--) {
    const idx = lines[i].indexOf(SENTINEL);
    if (idx >= 0) {
      const jsonStr = lines[i].slice(idx + SENTINEL.length).trim();
      return JSON.parse(jsonStr);
    }
  }
  const errText = (res.stderr || res.stdout || "").trim();
  throw new Error(errText || `PowerShell exited with code ${res.code} without JSON output.`);
}

function buildWorkerScript() {
  return `
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]

$script:Word = $null
$script:BeforeWordPids = @()
$script:SpawnedWordPids = @()
$script:CleanedUp = $false
$script:PdfCache = @{}

function Send-Resp([int]$id, $obj) {
  $json = ConvertTo-Json -InputObject $obj -Compress -Depth 6
  [Console]::Out.WriteLine("${WORKER_RESP_PREFIX}" + $id + ":" + $json)
  [Console]::Out.Flush()
}

$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
  $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation\`1'
})[0]
function Await-WinRT($op, [Type]$resType) {
  $m = $asTaskGeneric.MakeGenericMethod($resType)
  $t = $m.Invoke($null, @($op))
  $t.Wait()
  return $t.Result
}
$asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
  $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
})[0]
function Await-WinRTAction($act) {
  $t = $asTaskAction.Invoke($null, @($act))
  $t.Wait()
}

function Get-ComPids([string]$imgName) {
  $procName = $imgName -replace '\.exe$',''
  @(Get-Process -Name $procName -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
}

function Ensure-Word() {
  if ($script:Word) {
    try {
      $null = $script:Word.Version
      return $script:Word
    } catch {
      try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:Word) } catch {}
      $script:Word = $null
    }
  }
  $script:BeforeWordPids = Get-ComPids 'WINWORD.EXE'
  $w = New-Object -ComObject Word.Application
  $w.Visible = $false
  $w.DisplayAlerts = 0
  $w.AutomationSecurity = 3
  $afterPids = Get-ComPids 'WINWORD.EXE'
  $script:SpawnedWordPids = @($afterPids | Where-Object { $script:BeforeWordPids -notcontains [int]$_ })
  $script:Word = $w
  return $script:Word
}

function Dispose-Pdf([string]$pdfPath) {
  if ([string]::IsNullOrEmpty($pdfPath)) { return }
  $key = $pdfPath.ToLowerInvariant()
  if ($script:PdfCache.ContainsKey($key)) {
    try { $script:PdfCache[$key].Dispose() } catch {}
    $script:PdfCache.Remove($key)
  }
}

function Get-PdfDoc([string]$pdfPath) {
  $key = $pdfPath.ToLowerInvariant()
  if ($script:PdfCache.ContainsKey($key)) {
    return $script:PdfCache[$key]
  }
  foreach ($oldKey in @($script:PdfCache.Keys)) {
    if ($script:PdfCache.Count -ge 2) {
      try { $script:PdfCache[$oldKey].Dispose() } catch {}
      $script:PdfCache.Remove($oldKey)
    }
  }
  $sf = Await-WinRT ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdfPath)) ([Windows.Storage.StorageFile])
  $doc = Await-WinRT ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($sf)) ([Windows.Data.Pdf.PdfDocument])
  $script:PdfCache[$key] = $doc
  return $doc
}

function Collect-PagesMeta($pdfDoc, [int]$fromIdx, [int]$count) {
  $metas = @()
  $end = [Math]::Min([int]$pdfDoc.PageCount, $fromIdx + $count)
  for ($i = $fromIdx; $i -lt $end; $i++) {
    $pg = $pdfDoc.GetPage([uint32]$i)
    try {
      $metas += @{
        page   = ($i + 1)
        width  = [int][Math]::Round($pg.Size.Width)
        height = [int][Math]::Round($pg.Size.Height)
      }
    } finally {
      $pg.Dispose()
    }
  }
  return ,$metas
}

function Render-PdfPagesInMemory($pdfDoc, [int[]]$pages, [double]$scale) {
  $total = [int]$pdfDoc.PageCount
  $rendered = @()
  foreach ($pNum in $pages) {
    $idx = [int]$pNum - 1
    if ($idx -lt 0 -or $idx -ge $total) { continue }
    $pg = $pdfDoc.GetPage([uint32]$idx)
    $stream = $null
    $inStream = $null
    $ms = $null
    try {
      $opts = New-Object Windows.Data.Pdf.PdfPageRenderOptions
      $opts.DestinationWidth = [uint32][Math]::Max(320, [Math]::Round($pg.Size.Width * $scale))
      $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
      Await-WinRTAction ($pg.RenderToStreamAsync($stream, $opts))
      $inStream = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($stream)
      $ms = New-Object System.IO.MemoryStream
      $inStream.CopyTo($ms)
      $rendered += @{
        page   = [int]$pNum
        base64 = [Convert]::ToBase64String($ms.ToArray())
      }
    } finally {
      if ($ms) { $ms.Dispose() }
      if ($inStream) { $inStream.Dispose() }
      if ($stream) { $stream.Dispose() }
      $pg.Dispose()
    }
  }
  return ,$rendered
}

function Cleanup-Worker() {
  if ($script:CleanedUp) { return }
  $script:CleanedUp = $true
  foreach ($k in @($script:PdfCache.Keys)) {
    try { $script:PdfCache[$k].Dispose() } catch {}
  }
  $script:PdfCache.Clear()
  if ($script:Word) {
    try { $script:Word.NormalTemplate.Saved = $true } catch {}
    try { $script:Word.Quit(0) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:Word) } catch {}
    $script:Word = $null
  }
  foreach ($wpid in $script:SpawnedWordPids) {
    try { Stop-Process -Id ([int]$wpid) -Force -ErrorAction SilentlyContinue } catch {}
  }
  if ($script:SpawnedWordPids.Count -eq 0 -and $script:BeforeWordPids -ne $null) {
    $after = Get-CimInstance Win32_Process -Filter "Name='WINWORD.EXE'" -ErrorAction SilentlyContinue
    foreach ($p in $after) {
      if (($script:BeforeWordPids -notcontains [int]$p.ProcessId) -and ($p.CommandLine -match '-Embedding')) {
        try { Stop-Process -Id ([int]$p.ProcessId) -Force -ErrorAction SilentlyContinue } catch {}
      }
    }
  }
}

try {
  $sr = New-Object System.IO.StreamReader([Console]::OpenStandardInput(), [System.Text.UTF8Encoding]::new($false))
  while ($null -ne ($line = $sr.ReadLine())) {
    $trimmed = $line.Trim()
    if (-not $trimmed) { continue }

    $req = $null
    try {
      $jsonStr = [System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($trimmed))
      $req = $jsonStr | ConvertFrom-Json
      $reqId = [int]$req.id
      $action = [string]$req.action

      if ($action -eq "shutdown") {
        Cleanup-Worker
        Send-Resp $reqId @{ ok = $true }
        break
      }
      elseif ($action -eq "dispose_pdf") {
        Dispose-Pdf ([string]$req.pdfPath)
        Send-Resp $reqId @{ ok = $true }
      }
      elseif ($action -eq "open_local") {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = [string]$req.path
        $psi.UseShellExecute = $true
        $psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Normal
        [void][System.Diagnostics.Process]::Start($psi)
        Send-Resp $reqId @{ ok = $true }
      }
      elseif ($action -eq "render_pages") {
        $pdfDoc = Get-PdfDoc ([string]$req.pdfPath)
        $pagesArr = @($req.pages | ForEach-Object { [int]$_ })
        $rendered = Render-PdfPagesInMemory $pdfDoc $pagesArr ([double]$req.scale)
        Send-Resp $reqId @{ ok = $true; pageCount = [int]$pdfDoc.PageCount; rendered = $rendered }
      }
      elseif ($action -eq "inspect_and_render") {
        $pdfDoc = Get-PdfDoc ([string]$req.pdfPath)
        $total = [int]$pdfDoc.PageCount
        $pagesMeta = Collect-PagesMeta $pdfDoc 0 $total
        $pagesArr = @($req.pages | ForEach-Object { [int]$_ })
        $rendered = Render-PdfPagesInMemory $pdfDoc $pagesArr ([double]$req.scale)
        Send-Resp $reqId @{ ok = $true; pageCount = $total; pages = $pagesMeta; rendered = $rendered }
      }
      elseif ($action -eq "word_export_phase1") {
        $w = Ensure-Word
        $doc = $null
        try {
          $doc = $w.Documents.Open([string]$req.src, $false, $true, $false)
          $total = [int]$doc.ComputeStatistics(2)
          if ($total -lt 1) { $total = 1 }
          $singleMax = [int]$req.singlePassMaxPages
          $scale = [double]$req.scale
          if ($total -le $singleMax) {
            $fullPdf = [string]$req.fullPdf
            $doc.ExportAsFixedFormat($fullPdf, 17, $false, 1)
            $doc.Close(0)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
            $doc = $null
            $pdfDoc = Get-PdfDoc $fullPdf
            $realTotal = [int]$pdfDoc.PageCount
            $pagesMeta = Collect-PagesMeta $pdfDoc 0 $realTotal
            $initNums = @(1..([Math]::Min(4, $realTotal)))
            $rendered = Render-PdfPagesInMemory $pdfDoc $initNums $scale
            Send-Resp $reqId @{
              ok         = $true
              singlePass = $true
              pageCount  = $realTotal
              pages      = $pagesMeta
              rendered   = $rendered
            }
          } else {
            $toPage = [Math]::Min(4, $total)
            $headPdf = [string]$req.headPdf
            $doc.ExportAsFixedFormat($headPdf, 17, $false, 1, 3, 1, $toPage)
            $doc.Close(0)
            [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
            $doc = $null
            $pdfDoc = Get-PdfDoc $headPdf
            $headCount = [int]$pdfDoc.PageCount
            $headMeta = Collect-PagesMeta $pdfDoc 0 $headCount
            $initNums = @(1..([Math]::Min(4, $headCount)))
            $rendered = Render-PdfPagesInMemory $pdfDoc $initNums $scale
            Send-Resp $reqId @{
              ok         = $true
              singlePass = $false
              pageCount  = [Math]::Max($total, $headCount)
              readyPages = $headCount
              headPages  = $headMeta
              rendered   = $rendered
            }
          }
        } finally {
          if ($doc) {
            try { $doc.Close(0) } catch {}
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
          }
        }
      }
      elseif ($action -eq "word_export_full") {
        if ($req.releasePdfPath) {
          Dispose-Pdf ([string]$req.releasePdfPath)
        }
        $w = Ensure-Word
        $doc = $null
        try {
          $doc = $w.Documents.Open([string]$req.src, $false, $true, $false)
          $fullPdf = [string]$req.fullPdf
          $doc.ExportAsFixedFormat($fullPdf, 17, $false, 1)
          $doc.Close(0)
          [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc)
          $doc = $null
          $pdfDoc = Get-PdfDoc $fullPdf
          $realTotal = [int]$pdfDoc.PageCount
          $pagesMeta = Collect-PagesMeta $pdfDoc 0 $realTotal
          Send-Resp $reqId @{ ok = $true; pageCount = $realTotal; pages = $pagesMeta }
        } finally {
          if ($doc) {
            try { $doc.Close(0) } catch {}
            try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
          }
        }
      }
      else {
        throw "Unknown worker action: $action"
      }
    } catch {
      $errId = if ($req -and $req.id) { [int]$req.id } else { 0 }
      Send-Resp $errId @{ ok = $false; error = $_.Exception.Message }
    }
  }
} finally {
  Cleanup-Worker
}
`.trim();
}

class PersistentWinWorker {
  constructor() {
    this.proc = null;
    this.nextId = 1;
    this.pending = new Map();
    this.queue = Promise.resolve();
    this.buf = "";
    this.idleTimer = null;
  }

  _clearIdleTimer() {
    if (this.idleTimer) {
      clearTimeout(this.idleTimer);
      this.idleTimer = null;
    }
  }

  _resetIdleTimer() {
    this._clearIdleTimer();
    this.idleTimer = setTimeout(() => {
      this.shutdown().catch(() => {});
    }, WORKER_IDLE_MS);
    if (typeof this.idleTimer.unref === "function") {
      this.idleTimer.unref();
    }
  }

  _start() {
    if (this.proc && !this.proc.killed && this.proc.exitCode === null) return;
    const script = buildWorkerScript();
    const encoded = Buffer.from(script, "utf16le").toString("base64");
    this.buf = "";
    this.proc = spawn(
      "powershell.exe",
      ["-NoProfile", "-NonInteractive", "-InputFormat", "None", "-ExecutionPolicy", "Bypass", "-EncodedCommand", encoded],
      {
        stdio: ["pipe", "pipe", "pipe"],
        windowsHide: true
      }
    );

    // Drain stderr so large PowerShell/CLIXML streams can never backpressure
    this.proc.stderr.resume();

    this.proc.stdout.setEncoding("utf8");
    this.proc.stdout.on("data", (chunk) => {
      this.buf += chunk;
      let nl;
      while ((nl = this.buf.indexOf("\n")) >= 0) {
        const line = this.buf.slice(0, nl).trim();
        this.buf = this.buf.slice(nl + 1);
        if (!line) continue;
        const idx = line.indexOf(WORKER_RESP_PREFIX);
        if (idx < 0) continue;
        const rest = line.slice(idx + WORKER_RESP_PREFIX.length);
        const colon = rest.indexOf(":");
        if (colon < 0) continue;
        const id = Number(rest.slice(0, colon));
        const waiter = this.pending.get(id);
        if (!waiter) continue;
        this.pending.delete(id);
        clearTimeout(waiter.timer);
        try {
          const parsed = JSON.parse(rest.slice(colon + 1));
          if (parsed.ok === false) {
            waiter.reject(new Error(parsed.error || "Worker execution failed"));
          } else {
            waiter.resolve(parsed);
          }
        } catch (err) {
          waiter.reject(err);
        }
      }
    });

    const handleClose = (errMsg) => {
      this._clearIdleTimer();
      const p = this.proc;
      this.proc = null;
      for (const [id, waiter] of this.pending.entries()) {
        clearTimeout(waiter.timer);
        waiter.reject(new Error(errMsg));
        this.pending.delete(id);
      }
      if (p && !p.killed && p.exitCode === null) {
        try {
          p.kill("SIGKILL");
        } catch {
          // Ignore
        }
      }
    };

    this.proc.on("error", (err) => handleClose(err.message || "Worker error"));
    this.proc.on("exit", (code) => handleClose(`Worker exited (${code})`));
  }

  isAlive() {
    return Boolean(this.proc && !this.proc.killed && this.proc.exitCode === null);
  }

  request(action, payload = {}, timeoutMs = 28000) {
    const run = async () => {
      this._clearIdleTimer();
      this._start();
      const id = this.nextId++;
      const msgB64 = Buffer.from(
        JSON.stringify({ id, action, ...payload }),
        "utf8"
      ).toString("base64");

      try {
        return await new Promise((resolve, reject) => {
          const timer = setTimeout(() => {
            this.pending.delete(id);
            if (this.proc?.pid) {
              try {
                spawn("taskkill", ["/PID", String(this.proc.pid), "/T", "/F"], {
                  stdio: "ignore",
                  windowsHide: true
                });
              } catch {
                // Ignore
              }
            }
            this.proc = null;
            reject(new Error(`Worker action "${action}" timed out after ${timeoutMs}ms`));
          }, timeoutMs);

          this.pending.set(id, { resolve, reject, timer });
          try {
            this.proc.stdin.write(msgB64 + "\n");
          } catch (err) {
            clearTimeout(timer);
            this.pending.delete(id);
            reject(err);
          }
        });
      } finally {
        if (action !== "shutdown" && this.isAlive()) {
          this._resetIdleTimer();
        }
      }
    };

    const queued = this.queue.then(run, run);
    this.queue = queued.catch(() => {});
    return queued;
  }

  async shutdown() {
    this._clearIdleTimer();
    if (!this.isAlive()) return;
    const procRef = this.proc;
    const pid = procRef.pid;
    const exitPromise = new Promise((resolve) => {
      if (procRef.exitCode !== null) return resolve();
      procRef.once("exit", resolve);
    });
    try {
      await this.request("shutdown", {}, 4000);
      await Promise.race([
        exitPromise,
        new Promise((r) => setTimeout(r, 800))
      ]);
    } catch {
      // Force kill fallback below
    } finally {
      this._clearIdleTimer();
    }
    if (process.platform === "win32" && pid && procRef.exitCode === null) {
      try {
        await execCommand("taskkill", ["/PID", String(pid), "/T", "/F"], 2000);
      } catch {
        // Already exited
      }
    }
    this.proc = null;
  }
}

const winWorker = new PersistentWinWorker();

export async function shutdownNativeWorker() {
  prewarmQueue.length = 0;
  await winWorker.shutdown();
}

async function commandExists(binName) {
  const probe = process.platform === "win32" ? "where.exe" : "which";
  try {
    const res = await execCommand(probe, [binName], 4000);
    if (res.code === 0) {
      const first = res.stdout.split(/\r?\n/).find((l) => l.trim().length > 0);
      return first ? first.trim() : null;
    }
  } catch {
    // Not found
  }
  return null;
}

async function regKeyExists(keyPath) {
  if (process.platform !== "win32") return false;
  try {
    const res = await execCommand("reg.exe", ["query", keyPath], 3000);
    return res.code === 0;
  } catch {
    return false;
  }
}

export async function detectNativeCapabilities(force = false) {
  if (cachedCaps && !force) return cachedCaps;

  const caps = {
    wordCom: false,
    pptCom: false,
    excelCom: false,
    libreOfficePath: null,
    pdfRasterizer: "none"
  };

  if (process.platform === "win32") {
    const [wordOk, pptOk, xlOk] = await Promise.all([
      regKeyExists("HKCR\\Word.Application"),
      regKeyExists("HKCR\\PowerPoint.Application"),
      regKeyExists("HKCR\\Excel.Application")
    ]);
    caps.wordCom = wordOk;
    caps.pptCom = pptOk;
    caps.excelCom = xlOk;
    caps.pdfRasterizer = "windows-winrt";
  } else {
    const pdftoppm = await commandExists("pdftoppm");
    if (pdftoppm) caps.pdfRasterizer = "pdftoppm";
  }

  const envPath = process.env.SOFFICE_PATH;
  const candidates = [];
  if (envPath) candidates.push(envPath);
  if (process.platform === "win32") {
    candidates.push(
      "C:\\Program Files\\LibreOffice\\program\\soffice.exe",
      "C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe"
    );
  } else if (process.platform === "darwin") {
    candidates.push("/Applications/LibreOffice.app/Contents/MacOS/soffice");
  }

  for (const c of candidates) {
    if (c && fs.existsSync(c)) {
      caps.libreOfficePath = c;
      break;
    }
  }
  if (!caps.libreOfficePath) {
    caps.libreOfficePath =
      (await commandExists("soffice")) || (await commandExists("libreoffice"));
  }

  cachedCaps = caps;
  return caps;
}

async function exportShortLivedCom(srcPath, format, outPdfPath) {
  return withComLock(async () => {
    const helperBlock = `
function Get-ComPids([string]$imgName) {
  @(Get-CimInstance Win32_Process -Filter "Name='$imgName'" -ErrorAction SilentlyContinue | Select-Object -ExpandProperty ProcessId)
}
function Cleanup-NewComPids([string]$imgName, [int[]]$beforePids) {
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
  Start-Sleep -Milliseconds 300
  $after = Get-CimInstance Win32_Process -Filter "Name='$imgName'" -ErrorAction SilentlyContinue
  foreach ($p in $after) {
    if (($beforePids -notcontains [int]$p.ProcessId) -and ($p.CommandLine -match '-Embedding')) {
      try { taskkill /PID $p.ProcessId /F 2>$null | Out-Null } catch {}
    }
  }
}`;

    if (format === "pptx") {
      const ps = `
${helperBlock}
$beforePids = Get-ComPids 'POWERPNT.EXE'
$ppt = $null
$pres = $null
try {
  $ppt = New-Object -ComObject PowerPoint.Application
  $pres = $ppt.Presentations.Open([string]$Payload.src, -1, 0, 0)
  $pres.SaveAs([string]$Payload.outPdf, 32)
  Write-Output ("${SENTINEL}" + (@{ ok = $true } | ConvertTo-Json -Compress))
} finally {
  if ($pres) { try { $pres.Close() } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }
  if ($ppt) { try { $ppt.Quit() } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) }
  Cleanup-NewComPids 'POWERPNT.EXE' $beforePids
}`;
      await runPowerShellJson(ps, { src: srcPath, outPdf: outPdfPath }, 25000);
      return;
    }

    if (format === "xlsx") {
      const ps = `
${helperBlock}
$beforePids = Get-ComPids 'EXCEL.EXE'
$xl = $null
$wb = $null
try {
  $xl = New-Object -ComObject Excel.Application
  $xl.Visible = $false
  $xl.DisplayAlerts = $false
  $wb = $xl.Workbooks.Open([string]$Payload.src)
  $wb.ExportAsFixedFormat(0, [string]$Payload.outPdf)
  Write-Output ("${SENTINEL}" + (@{ ok = $true } | ConvertTo-Json -Compress))
} finally {
  if ($wb) { try { $wb.Close($false) } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
  if ($xl) { try { $xl.Quit() } catch {}; [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }
  Cleanup-NewComPids 'EXCEL.EXE' $beforePids
}`;
      await runPowerShellJson(ps, { src: srcPath, outPdf: outPdfPath }, 25000);
      return;
    }

    throw new Error(`Unsupported short-lived COM format: ${format}`);
  });
}

async function exportWithLibreOffice(sofficePath, srcPath, cacheDir, outPdfPath) {
  const profileDir = path.join(ensureSessionRoot(), "lo-profile");
  fs.mkdirSync(profileDir, { recursive: true });
  const profileUri = pathToFileURL(profileDir).href;

  const args = [
    `-env:UserInstallation=${profileUri}`,
    "--headless",
    "--norestore",
    "--nolockcheck",
    "--convert-to",
    "pdf",
    "--outdir",
    cacheDir,
    srcPath
  ];
  const res = await execCommand(sofficePath, args, 30000);
  if (res.code !== 0) {
    throw new Error(res.stderr || res.stdout || `LibreOffice exited with code ${res.code}`);
  }

  const expectedStem = path.basename(srcPath, path.extname(srcPath)) + ".pdf";
  const candidate = path.join(cacheDir, expectedStem);
  let generated = fs.existsSync(candidate) ? candidate : null;
  if (!generated) {
    const pdfs = fs
      .readdirSync(cacheDir)
      .filter((f) => f.toLowerCase().endsWith(".pdf") && f !== path.basename(outPdfPath));
    if (pdfs.length > 0) generated = path.join(cacheDir, pdfs[0]);
  }
  if (!generated || !fs.existsSync(generated)) {
    throw new Error("LibreOffice finished without producing a PDF file.");
  }
  if (path.resolve(generated) !== path.resolve(outPdfPath)) {
    fs.renameSync(generated, outPdfPath);
  }
}

async function inspectAndRenderPosix(pdfPath, cacheDir, pagesToRender, scale) {
  let pageCount = 1;
  const pdfinfoBin = await commandExists("pdfinfo");
  if (pdfinfoBin) {
    const info = await execCommand(pdfinfoBin, [pdfPath], 5000);
    const m = info.stdout.match(/^Pages:\s+(\d+)/m);
    if (m) pageCount = Number(m[1]);
  } else {
    const latin = fs.readFileSync(pdfPath).toString("latin1");
    const matches = latin.match(/\/Type\s*\/Page\b(?!s)/g);
    if (matches) pageCount = matches.length;
  }

  const pages = Array.from({ length: pageCount }, (_, i) => ({
    page: i + 1,
    width: 794,
    height: 1123
  }));

  const rendered = await renderBatchPosix(pdfPath, cacheDir, pagesToRender, scale);
  return { pageCount, pages, rendered: rendered.rendered };
}

async function renderBatchPosix(pdfPath, cacheDir, pagesToRender, scale) {
  const dpi = Math.round(96 * scale);
  const rendered = [];
  for (const pNum of pagesToRender) {
    const prefix = path.join(cacheDir, `tmp-${pNum}-${Date.now()}`);
    await execCommand(
      "pdftoppm",
      ["-png", "-r", String(dpi), "-f", String(pNum), "-l", String(pNum), "-singlefile", pdfPath, prefix],
      15000
    );
    const tmpOut = `${prefix}.png`;
    if (fs.existsSync(tmpOut)) {
      try {
        rendered.push({
          page: pNum,
          base64: fs.readFileSync(tmpOut).toString("base64")
        });
      } finally {
        try {
          fs.unlinkSync(tmpOut);
        } catch {
          // Ignore temp unlink failure
        }
      }
    }
  }
  return { rendered };
}

function getDirSize(dirPath) {
  let total = 0;
  try {
    for (const entry of fs.readdirSync(dirPath, { withFileTypes: true })) {
      const full = path.join(dirPath, entry.name);
      if (entry.isDirectory()) total += getDirSize(full);
      else if (entry.isFile()) total += fs.statSync(full).size;
    }
  } catch {
    // Ignore transient errors
  }
  return total;
}

export function pruneNativeCache(
  cacheRoot,
  maxEntries = MAX_SESSION_ENTRIES,
  maxTotalBytes = MAX_SESSION_BYTES,
  protectedIds = new Set()
) {
  if (!fs.existsSync(cacheRoot)) return;
  const dirs = [];
  for (const entry of fs.readdirSync(cacheRoot, { withFileTypes: true })) {
    if (!entry.isDirectory()) continue;
    const full = path.join(cacheRoot, entry.name);
    let lastAccessed = fs.statSync(full).mtimeMs;
    const metaPath = path.join(full, "meta.json");
    try {
      if (fs.existsSync(metaPath)) {
        const meta = JSON.parse(fs.readFileSync(metaPath, "utf8"));
        if (typeof meta.lastAccessedMs === "number") lastAccessed = meta.lastAccessedMs;
      }
    } catch {
      // Fallback to directory mtime
    }
    dirs.push({ id: entry.name, path: full, lastAccessed, bytes: getDirSize(full) });
  }

  dirs.sort((a, b) => a.lastAccessed - b.lastAccessed);
  let totalBytes = dirs.reduce((s, d) => s + d.bytes, 0);
  let count = dirs.length;

  for (const d of dirs) {
    if (count <= maxEntries && totalBytes <= maxTotalBytes) break;
    if (protectedIds.has(d.id) || pendingPreparations.has(d.id) || pendingFullExports.has(d.id)) {
      continue;
    }
    try {
      fs.rmSync(d.path, { recursive: true, force: true });
      sessionDocs.delete(d.id);
      totalBytes -= d.bytes;
      count--;
    } catch {
      // Ignore locked folder
    }
  }
}

function copyTempSource(absPath, rawBytes, cacheDir, fileName, format, prefix = "tmp-src") {
  const ext = path.extname(absPath || fileName || "") || `.${format || "docx"}`;
  const tmpSrc = path.join(cacheDir, `${prefix}${ext}`);
  if (absPath && fs.existsSync(absPath)) {
    fs.copyFileSync(absPath, tmpSrc);
  } else if (rawBytes && rawBytes.byteLength > 0) {
    fs.writeFileSync(tmpSrc, rawBytes);
  } else {
    throw new Error("No document source available to stage.");
  }
  return tmpSrc;
}

function buildMetaResponse(meta, cached, initialPages) {
  return {
    supported: true,
    cached,
    stage: meta.stage,
    readyPages: meta.readyPages,
    engine: meta.engine,
    cacheId: meta.cacheId,
    pdfUri: meta.stage === "ready" ? meta.pdfUri : "",
    pageCount: meta.pageCount,
    pages: meta.pages,
    initialPages
  };
}

export async function prepareNativeDocument({
  absPath = "",
  rawBytes = null,
  fileName = "",
  format = "",
  dataDir,
  forceRefresh = false
}) {
  const caps = await detectNativeCapabilities();
  const sessionRoot = ensureSessionRoot();

  let cacheKeyInput = "";
  let fileSize = 0;
  if (absPath && fs.existsSync(absPath)) {
    const st = fs.statSync(absPath);
    fileSize = st.size;
    cacheKeyInput = `${absPath}|${st.size}|${Math.round(st.mtimeMs)}`;
  } else if (rawBytes && rawBytes.byteLength > 0) {
    fileSize = rawBytes.byteLength;
    const hash = crypto.createHash("sha1").update(rawBytes).digest("hex");
    cacheKeyInput = `bytes|${format}|${hash}`;
  } else {
    throw new Error("Either an existing file path or document bytes must be provided.");
  }

  const cacheId = crypto.createHash("sha1").update(cacheKeyInput).digest("hex");
  if (!forceRefresh && pendingPreparations.has(cacheId)) {
    return pendingPreparations.get(cacheId);
  }

  const job = prepareNativeDocumentInner({
    cacheId,
    absPath,
    rawBytes,
    fileName,
    format,
    fileSize,
    dataDir,
    forceRefresh,
    caps,
    sessionRoot
  });
  pendingPreparations.set(cacheId, job);
  try {
    return await job;
  } finally {
    if (pendingPreparations.get(cacheId) === job) {
      pendingPreparations.delete(cacheId);
    }
  }
}

async function prepareNativeDocumentInner({
  cacheId,
  absPath,
  rawBytes,
  fileName,
  format,
  fileSize,
  dataDir,
  forceRefresh,
  caps,
  sessionRoot
}) {
  const cacheDir = path.join(sessionRoot, cacheId);
  const metaPath = path.join(cacheDir, "meta.json");
  const defaultScale = 1.75;

  // Session hit (zero disk page PNGs — renders straight from session PDF in memory)
  if (!forceRefresh) {
    const existing = sessionDocs.get(cacheId);
    const diskMeta =
      existing ||
      (fs.existsSync(metaPath) ? JSON.parse(fs.readFileSync(metaPath, "utf8")) : null);
    const activePdf =
      diskMeta?.stage === "ready" ? diskMeta.pdfPath : diskMeta?.headPdfPath;
    if (diskMeta && activePdf && fs.existsSync(activePdf) && diskMeta.pageCount > 0) {
      diskMeta.lastAccessedMs = Date.now();
      sessionDocs.set(cacheId, diskMeta);
      try {
        fs.writeFileSync(metaPath, JSON.stringify(diskMeta, null, 2), "utf8");
      } catch {
        // Ignore
      }
      const initCount = Math.min(4, diskMeta.readyPages || diskMeta.pageCount);
      const initPages = Array.from({ length: initCount }, (_, i) => i + 1);
      const r = await renderNativePages({
        cacheId,
        pages: initPages,
        scale: defaultScale,
        dataDir
      });
      const initialPages = {};
      for (const item of r.rendered) {
        initialPages[String(item.page)] = item.base64;
      }
      return buildMetaResponse(diskMeta, true, initialPages);
    }
  }

  if (forceRefresh && fs.existsSync(cacheDir)) {
    sessionDocs.delete(cacheId);
    if (caps.pdfRasterizer === "windows-winrt" && winWorker.isAlive()) {
      await winWorker.request("dispose_pdf", { pdfPath: path.join(cacheDir, "preview-head.pdf") }).catch(() => {});
      await winWorker.request("dispose_pdf", { pdfPath: path.join(cacheDir, "document.pdf") }).catch(() => {});
    }
    fs.rmSync(cacheDir, { recursive: true, force: true });
  }
  fs.mkdirSync(cacheDir, { recursive: true });

  const fullPdfPath = path.join(cacheDir, "document.pdf");
  const headPdfPath = path.join(cacheDir, "preview-head.pdf");

  // Fast Windows Word COM + WinRT path via on-demand warm worker (two-phase progressive export)
  if (format === "docx" && caps.wordCom && caps.pdfRasterizer === "windows-winrt") {
    let tmpSrc = "";
    try {
      tmpSrc = copyTempSource(absPath, rawBytes, cacheDir, fileName, format, "tmp-src");
      const singlePassMaxPages = fileSize > 0 && fileSize < 800 * 1024 ? 8 : 4;
      const wRes = await winWorker.request("word_export_phase1", {
        src: tmpSrc,
        headPdf: headPdfPath,
        fullPdf: fullPdfPath,
        singlePassMaxPages,
        scale: defaultScale
      });

      try {
        if (tmpSrc && fs.existsSync(tmpSrc)) fs.unlinkSync(tmpSrc);
      } catch {
        // Ignore
      }
      tmpSrc = "";

      const initialPages = {};
      for (const item of wRes.rendered || []) {
        initialPages[String(item.page)] = item.base64;
      }

      if (wRes.singlePass && fs.existsSync(fullPdfPath)) {
        const meta = {
          cacheId,
          stage: "ready",
          readyPages: wRes.pageCount,
          engine: "ms-office",
          headPdfPath: "",
          pdfPath: fullPdfPath,
          pdfUri: pathToFileURL(fullPdfPath).href,
          pageCount: wRes.pageCount,
          pages: wRes.pages,
          lastAccessedMs: Date.now()
        };
        sessionDocs.set(cacheId, meta);
        fs.writeFileSync(metaPath, JSON.stringify(meta, null, 2), "utf8");
        pruneNativeCache(sessionRoot, MAX_SESSION_ENTRIES, MAX_SESSION_BYTES, new Set([cacheId]));
        return buildMetaResponse(meta, false, initialPages);
      }

      if (!wRes.singlePass && fs.existsSync(headPdfPath)) {
        const headPages = Array.isArray(wRes.headPages) ? wRes.headPages : [];
        const fallbackDim = headPages[0] || { width: 794, height: 1123 };
        const total = Math.max(headPages.length, Number(wRes.pageCount) || headPages.length);
        const pages = Array.from({ length: total }, (_, idx) => {
          const pNum = idx + 1;
          const hp = headPages.find((h) => h.page === pNum);
          return hp || { page: pNum, width: fallbackDim.width, height: fallbackDim.height };
        });

        const meta = {
          cacheId,
          stage: "partial",
          readyPages: Number(wRes.readyPages) || headPages.length,
          engine: "ms-office",
          headPdfPath,
          pdfPath: fullPdfPath,
          pdfUri: "",
          pageCount: total,
          pages,
          lastAccessedMs: Date.now()
        };
        sessionDocs.set(cacheId, meta);
        fs.writeFileSync(metaPath, JSON.stringify(meta, null, 2), "utf8");

        // Launch Phase 2 background full PDF export
        const phase2Promise = (async () => {
          let tmpSrc2 = "";
          try {
            tmpSrc2 = copyTempSource(absPath, rawBytes, cacheDir, fileName, format, "tmp-src2");
            const fullRes = await winWorker.request("word_export_full", {
              src: tmpSrc2,
              fullPdf: fullPdfPath,
              releasePdfPath: headPdfPath
            });
            if (!fs.existsSync(cacheDir)) return;
            meta.stage = "ready";
            meta.readyPages = fullRes.pageCount;
            meta.pageCount = fullRes.pageCount;
            meta.pages = fullRes.pages;
            meta.pdfUri = pathToFileURL(fullPdfPath).href;
            meta.headPdfPath = "";
            meta.lastAccessedMs = Date.now();
            sessionDocs.set(cacheId, meta);
            fs.writeFileSync(metaPath, JSON.stringify(meta, null, 2), "utf8");
            try {
              if (fs.existsSync(headPdfPath)) fs.unlinkSync(headPdfPath);
            } catch {
              // Ignore
            }
            pruneNativeCache(sessionRoot, MAX_SESSION_ENTRIES, MAX_SESSION_BYTES, new Set([cacheId]));
          } finally {
            try {
              if (tmpSrc2 && fs.existsSync(tmpSrc2)) fs.unlinkSync(tmpSrc2);
            } catch {
              // Ignore
            }
            if (pendingFullExports.get(cacheId) === phase2Promise) {
              pendingFullExports.delete(cacheId);
            }
          }
        })();
        phase2Promise.catch(() => {});
        pendingFullExports.set(cacheId, phase2Promise);

        return buildMetaResponse(meta, false, initialPages);
      }
    } catch {
      // Fall through cleanly to LibreOffice fallback below
      try {
        if (tmpSrc && fs.existsSync(tmpSrc)) fs.unlinkSync(tmpSrc);
      } catch {
        // Ignore
      }
    }
  }

  // Standard path for .pptx, .xlsx, .pdf, or LibreOffice fallback (still copy-before-open, zero file lock)
  let pdfPath = fullPdfPath;
  let engine = "none";
  let tmpSrc = "";

  try {
    if (format === "pdf") {
      pdfPath = copyTempSource(absPath, rawBytes, cacheDir, fileName, "pdf", "document-copy");
      engine = "native-pdf";
    } else {
      tmpSrc = copyTempSource(absPath, rawBytes, cacheDir, fileName, format, "tmp-src");

      const canTryShortCom =
        (format === "pptx" && caps.pptCom) || (format === "xlsx" && caps.excelCom);
      if (canTryShortCom) {
        try {
          await exportShortLivedCom(tmpSrc, format, pdfPath);
          if (fs.existsSync(pdfPath)) engine = "ms-office";
        } catch {
          // Fall back to LibreOffice
        }
      }

      if (engine === "none" && caps.libreOfficePath) {
        try {
          await exportWithLibreOffice(caps.libreOfficePath, tmpSrc, cacheDir, pdfPath);
          if (fs.existsSync(pdfPath)) engine = "libreoffice";
        } catch {
          // Fall back to Web mode
        }
      }
    }
  } finally {
    try {
      if (tmpSrc && fs.existsSync(tmpSrc)) fs.unlinkSync(tmpSrc);
    } catch {
      // Ignore
    }
  }

  if (engine === "none" || !fs.existsSync(pdfPath)) {
    try {
      fs.rmSync(cacheDir, { recursive: true, force: true });
    } catch {
      // Ignore cleanup error
    }
    return {
      supported: false,
      engine: "none",
      reason: "No Microsoft Office or LibreOffice installation found for native layout export."
    };
  }

  if (caps.pdfRasterizer === "none") {
    return {
      supported: false,
      engine,
      pdfUri: pathToFileURL(pdfPath).href,
      reason: "PDF page rasterizer (Windows.Data.Pdf or pdftoppm) is unavailable."
    };
  }

  const inspected =
    caps.pdfRasterizer === "windows-winrt"
      ? await winWorker.request("inspect_and_render", {
          pdfPath,
          pages: [1, 2],
          scale: defaultScale
        })
      : await inspectAndRenderPosix(pdfPath, cacheDir, [1, 2], defaultScale);

  const initialPages = {};
  for (const item of inspected.rendered || []) {
    initialPages[String(item.page)] = item.base64;
  }

  const meta = {
    cacheId,
    stage: "ready",
    readyPages: inspected.pageCount,
    engine,
    headPdfPath: "",
    pdfPath,
    pdfUri: pathToFileURL(pdfPath).href,
    pageCount: inspected.pageCount,
    pages: inspected.pages,
    lastAccessedMs: Date.now()
  };
  sessionDocs.set(cacheId, meta);
  fs.writeFileSync(metaPath, JSON.stringify(meta, null, 2), "utf8");
  pruneNativeCache(sessionRoot, MAX_SESSION_ENTRIES, MAX_SESSION_BYTES, new Set([cacheId]));

  return buildMetaResponse(meta, false, initialPages);
}

export async function renderNativePages({
  cacheId,
  pages = [],
  scale = 1.75,
  dataDir
}) {
  if (!/^[0-9a-f]{40}$/.test(String(cacheId || ""))) {
    throw new Error("Invalid native cacheId.");
  }
  const cacheDir = path.join(SESSION_TMP_ROOT, cacheId);
  const metaPath = path.join(cacheDir, "meta.json");
  let meta =
    sessionDocs.get(cacheId) ||
    (fs.existsSync(metaPath) ? JSON.parse(fs.readFileSync(metaPath, "utf8")) : null);
  if (!meta) {
    throw new Error(`Native session cache expired or missing for ${cacheId}`);
  }

  const cleanRequested = Array.from(
    new Set(pages.map((n) => Math.trunc(Number(n))).filter((n) => n >= 1))
  ).slice(0, 4);

  // If user jumps past readyPages while Phase 2 is running, await Phase 2 seamlessly
  const needsFullPdf = cleanRequested.some((n) => n > (meta.readyPages || meta.pageCount));
  if (needsFullPdf && pendingFullExports.has(cacheId)) {
    await pendingFullExports.get(cacheId);
    meta =
      sessionDocs.get(cacheId) ||
      (fs.existsSync(metaPath) ? JSON.parse(fs.readFileSync(metaPath, "utf8")) : meta);
  }

  const maxAvail = meta.stage === "ready" ? meta.pageCount : meta.readyPages || meta.pageCount;
  const cleanPages = cleanRequested.filter((n) => n >= 1 && n <= maxAvail);

  const activePdf = meta.stage === "ready" ? meta.pdfPath : meta.headPdfPath;
  if (cleanPages.length > 0 && (!activePdf || !fs.existsSync(activePdf))) {
    throw new Error("Session PDF file is missing.");
  }

  const clampedScale = Math.max(1.0, Math.min(2.5, Number(scale) || 1.75));
  let rendered = [];
  if (cleanPages.length > 0) {
    const caps = await detectNativeCapabilities();
    const res =
      caps.pdfRasterizer === "windows-winrt"
        ? await winWorker.request("render_pages", {
            pdfPath: activePdf,
            pages: cleanPages,
            scale: clampedScale
          })
        : await renderBatchPosix(activePdf, cacheDir, cleanPages, clampedScale);
    rendered = (res.rendered || []).map((item) => ({
      page: item.page,
      mimeType: "image/png",
      base64: item.base64
    }));
  }

  meta.lastAccessedMs = Date.now();
  sessionDocs.set(cacheId, meta);
  try {
    fs.writeFileSync(metaPath, JSON.stringify(meta, null, 2), "utf8");
  } catch {
    // Best-effort touch
  }

  return {
    cacheId,
    stage: meta.stage || "ready",
    readyPages: meta.readyPages || meta.pageCount,
    pageCount: meta.pageCount,
    pages: meta.pages,
    pdfUri: meta.stage === "ready" ? meta.pdfUri : "",
    rendered
  };
}

function drainPrewarmQueue() {
  if (prewarmRunning || prewarmQueue.length === 0) return;
  prewarmRunning = true;
  // Small files first (<= 10 MB ahead of > 10 MB)
  prewarmQueue.sort((a, b) => Number(a.isLarge) - Number(b.isLarge));
  const next = prewarmQueue.shift();
  setImmediate(async () => {
    try {
      await prepareNativeDocument(next.opts);
    } catch {
      // Background prewarm never surfaces errors to user
    } finally {
      prewarmRunning = false;
      drainPrewarmQueue();
    }
  });
}

export function prewarmNativeDocument({ absPath, format, dataDir }) {
  if (!absPath || !fs.existsSync(absPath)) {
    return { queued: false, reason: "File does not exist." };
  }
  const st = fs.statSync(absPath);
  const cacheKeyInput = `${absPath}|${st.size}|${Math.round(st.mtimeMs)}`;
  const cacheId = crypto.createHash("sha1").update(cacheKeyInput).digest("hex");

  const existing = sessionDocs.get(cacheId);
  if (existing && existing.stage === "ready" && fs.existsSync(existing.pdfPath)) {
    return { queued: false, alreadyReady: true, cacheId };
  }
  if (pendingPreparations.has(cacheId) || prewarmQueue.some((q) => q.cacheId === cacheId)) {
    return { queued: true, deduplicated: true, cacheId };
  }

  prewarmQueue.push({
    cacheId,
    isLarge: st.size > 10 * 1024 * 1024,
    opts: { absPath, format, dataDir }
  });
  drainPrewarmQueue();
  return { queued: true, cacheId };
}

export async function openInNativeApp(absPath) {
  if (!absPath || !fs.existsSync(absPath)) {
    throw new Error(`File not found: ${absPath}`);
  }
  if (process.platform === "win32") {
    if (winWorker.isAlive()) {
      await winWorker.request("open_local", { path: absPath }, 8000);
      return;
    }
    await runPowerShellJson(
      `$psi = New-Object System.Diagnostics.ProcessStartInfo\n$psi.FileName = [string]$Payload.path\n$psi.UseShellExecute = $true\n$psi.WindowStyle = [System.Diagnostics.ProcessWindowStyle]::Normal\n[void][System.Diagnostics.Process]::Start($psi)\nWrite-Output ("${SENTINEL}" + (@{ ok = $true } | ConvertTo-Json -Compress))`,
      { path: absPath },
      8000
    );
    return;
  }
  if (process.platform === "darwin") {
    const child = spawn("open", [absPath], { detached: true, stdio: "ignore" });
    child.unref();
    return;
  }
  const child = spawn("xdg-open", [absPath], { detached: true, stdio: "ignore" });
  child.unref();
}

export function saveAnnotationSnapshot({ cacheId, id, base64 }) {
  const cleanCacheId = String(cacheId || "");
  const cleanId = String(id || "");
  if (!/^[0-9a-f]{40}$/.test(cleanCacheId)) {
    throw new Error("Invalid cacheId for annotation snapshot.");
  }
  if (!/^[a-zA-Z0-9_-]{1,40}$/.test(cleanId)) {
    throw new Error("Invalid annotation id.");
  }
  const rawB64 = String(base64 || "").replace(/^data:image\/png;base64,/, "");
  const buf = Buffer.from(rawB64, "base64");
  if (buf.byteLength < PNG_MAGIC.byteLength || buf.byteLength > MAX_ANNOTATION_BYTES) {
    throw new Error("Annotation snapshot exceeds size limit or is empty.");
  }
  if (!buf.subarray(0, PNG_MAGIC.byteLength).equals(PNG_MAGIC)) {
    throw new Error("Annotation snapshot must be a valid PNG image.");
  }

  const annDir = path.join(ensureSessionRoot(), cleanCacheId, "annotations");
  fs.mkdirSync(annDir, { recursive: true });
  const filePath = path.join(annDir, `${cleanId}.png`);
  const resolved = path.resolve(filePath);
  if (!resolved.startsWith(path.resolve(annDir) + path.sep)) {
    throw new Error("Path traversal rejected.");
  }
  fs.writeFileSync(resolved, buf);
  return {
    uri: `annotation://${cleanCacheId}/${cleanId}.png`,
    path: resolved,
    bytes: buf.byteLength
  };
}

export function readAnnotationResource(uri) {
  const m = String(uri || "").match(
    /^annotation:\/\/([0-9a-f]{40})\/([a-zA-Z0-9_-]{1,40})\.png$/
  );
  if (!m) {
    throw new Error(`Invalid annotation resource URI: ${uri}`);
  }
  const [, cacheId, annId] = m;
  const baseDir = path.resolve(path.join(SESSION_TMP_ROOT, cacheId, "annotations"));
  const filePath = path.resolve(path.join(baseDir, `${annId}.png`));
  if (!filePath.startsWith(baseDir + path.sep) || !fs.existsSync(filePath)) {
    throw new Error(`Annotation snapshot not found: ${uri}`);
  }
  return {
    uri,
    mimeType: "image/png",
    blob: fs.readFileSync(filePath).toString("base64")
  };
}
