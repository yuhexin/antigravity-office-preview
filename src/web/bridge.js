/**
 * Standards-compliant MCP Apps Bridge (SEP-1865 / protocolVersion "2026-01-26")
 * + Google Antigravity `toggle-aux-pane` & `resources/write` extensions.
 */

export class McpAppBridge {
  constructor(appInfo = { name: "office-preview", version: "1.1.0" }) {
    this.appInfo = appInfo;
    this.protocolVersion = "2026-01-26";
    this.nextId = 1;
    this.pending = new Map();
    this.hostCapabilities = {};
    this.hostContext = {};
    this.connected = false;
    this.standalone = window.parent === window;

    this.ontoolinput = null;
    this.ontoolresult = null;
    this.ontoolcancelled = null;
    this.onhostcontextchanged = null;
    this._connectPromise = null;
    this._lastReportedHeight = 0;

    this._onMessage = this._onMessage.bind(this);
  }

  ready() {
    return this._connectPromise || Promise.resolve();
  }

  connect() {
    if (!this._connectPromise) {
      this._connectPromise = this._performConnect();
    }
    return this._connectPromise;
  }

  isInlineSurface() {
    return Boolean(this.hostContext?.containerDimensions?.maxHeight);
  }

  canWriteHostResource() {
    return Boolean(this.hostContext?.["com.google.antigravity/resources"]?.write);
  }

  async _performConnect() {
    window.addEventListener("message", this._onMessage);

    if (this.standalone) {
      this.connected = true;
      this._setupAutoResize();
      return { standalone: true };
    }

    try {
      const initResult = await this.request(
        "ui/initialize",
        {
          appInfo: this.appInfo,
          appCapabilities: {},
          protocolVersion: this.protocolVersion
        },
        4000
      );

      this.connected = true;
      this.hostCapabilities = initResult?.hostCapabilities || {};
      this.hostContext = initResult?.hostContext || {};
      this.applyHostContext(this.hostContext);

      this.notify("ui/notifications/initialized", {});
      this._setupAutoResize();
      this.reportSize();
      return initResult;
    } catch {
      this.standalone = true;
      this.connected = true;
      return { standalone: true };
    }
  }

  applyHostContext(ctx) {
    if (!ctx) return;
    document.documentElement.dataset.surface = ctx.containerDimensions?.maxHeight
      ? "inline"
      : "pane";
    if (ctx.theme === "dark" || ctx.theme === "light") {
      document.documentElement.setAttribute("data-theme", ctx.theme);
    }
    const vars = ctx.styles?.variables;
    if (vars && typeof vars === "object") {
      for (const [key, val] of Object.entries(vars)) {
        if (typeof val === "string" && key.startsWith("--")) {
          document.documentElement.style.setProperty(key, val);
        }
      }
    }
  }

  notify(method, params = {}) {
    if (this.standalone) return;
    window.parent.postMessage({ jsonrpc: "2.0", method, params }, "*");
  }

  request(method, params = {}, timeoutMs = 15000) {
    if (this.standalone) {
      return Promise.reject(new Error("Standalone preview mode (no MCP host)."));
    }
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        if (this.pending.has(id)) {
          this.pending.delete(id);
          reject(new Error(`RPC timeout calling ${method}`));
        }
      }, timeoutMs);

      this.pending.set(id, { resolve, reject, timer });
      window.parent.postMessage({ jsonrpc: "2.0", id, method, params }, "*");
    });
  }

  async callServerTool(name, args = {}) {
    await this.ready();
    return this.request("tools/call", { name, arguments: args }, 25000);
  }

  async readHostResource(uri) {
    await this.ready();
    return this.request("resources/read", { uri }, 25000);
  }

  async writeHostResource(uri, payload) {
    await this.ready();
    return this.request("com.google.antigravity/resources/write", {
      uri,
      ...payload
    });
  }

  async updateModelContext(text, structuredContent = undefined, extraBlocks = []) {
    if (!this.hostCapabilities?.updateModelContext && !this.standalone) {
      throw new Error("Current view surface does not support model context attachment.");
    }
    const content = [];
    if (text) content.push({ type: "text", text });
    if (Array.isArray(extraBlocks)) {
      for (const blk of extraBlocks) {
        if (blk && typeof blk === "object") content.push(blk);
      }
    }
    return this.request("ui/update-model-context", {
      content,
      ...(structuredContent ? { structuredContent } : {})
    });
  }

  async sendMessage(text) {
    if (!this.hostCapabilities?.message && !this.standalone) {
      throw new Error("Current view surface does not support sending chat messages.");
    }
    return this.request("ui/message", {
      role: "user",
      content: [{ type: "text", text }]
    });
  }

  async openLink(url) {
    if (!/^https?:\/\/|^mailto:/i.test(String(url || ""))) return;
    if (this.standalone || !this.hostCapabilities?.openLinks) {
      window.open(url, "_blank", "noopener,noreferrer");
      return;
    }
    return this.request("ui/open-link", { url });
  }

  async openNativeFileView(fileUri) {
    return this.request("com.google.antigravity/toggle-aux-pane", {
      tabType: "fileView",
      uri: fileUri
    });
  }

  reportSize() {
    if (this.standalone || !this.isInlineSurface()) return;
    const shell = document.querySelector(".app-shell");
    const raw = shell
      ? Math.ceil(shell.getBoundingClientRect().height)
      : document.documentElement.scrollHeight;
    const maxH = this.hostContext?.containerDimensions?.maxHeight || 760;
    const h = Math.min(800, maxH, Math.max(240, raw));
    if (Math.abs(h - this._lastReportedHeight) > 4) {
      this._lastReportedHeight = h;
      this.notify("ui/notifications/size-changed", { height: h });
    }
  }

  _setupAutoResize() {
    if (typeof ResizeObserver === "undefined") return;
    const ro = new ResizeObserver(() => this.reportSize());
    if (document.body) ro.observe(document.body);
  }

  _onMessage(event) {
    if (event.source !== window.parent) return;
    const data = event.data;
    if (!data || data.jsonrpc !== "2.0") return;

    if (data.id !== undefined && (data.result !== undefined || data.error !== undefined)) {
      const entry = this.pending.get(data.id);
      if (entry) {
        clearTimeout(entry.timer);
        this.pending.delete(data.id);
        if (data.error) {
          entry.reject(new Error(data.error.message || "RPC Error"));
        } else {
          entry.resolve(data.result);
        }
      }
      return;
    }

    if (data.id !== undefined && data.method) {
      if (data.method === "ping" || data.method === "ui/resource-teardown") {
        window.parent.postMessage({ jsonrpc: "2.0", id: data.id, result: {} }, "*");
      } else {
        window.parent.postMessage(
          {
            jsonrpc: "2.0",
            id: data.id,
            error: { code: -32601, message: `Unsupported method: ${data.method}` }
          },
          "*"
        );
      }
      return;
    }

    const { method, params } = data;
    if (method === "ui/notifications/tool-input") {
      this.ontoolinput?.(params || {});
    } else if (method === "ui/notifications/tool-result") {
      this.ontoolresult?.(params || {});
    } else if (method === "ui/notifications/tool-cancelled") {
      this.ontoolcancelled?.(params || {});
    } else if (method === "ui/notifications/host-context-changed") {
      this.hostContext = { ...this.hostContext, ...(params || {}) };
      this.applyHostContext(this.hostContext);
      this.onhostcontextchanged?.(this.hostContext);
    }
  }
}
