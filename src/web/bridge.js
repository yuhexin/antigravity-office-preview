/**
 * Standards-compliant MCP Apps Bridge (SEP-1865 / protocolVersion "2026-01-26")
 * + Google Antigravity `com.google.antigravity/toggle-aux-pane` extension.
 */

export class McpAppBridge {
  constructor(appInfo = { name: "office-preview", version: "1.0.0" }) {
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

  async _performConnect() {
    window.addEventListener("message", this._onMessage);

    if (this.standalone) {
      this.connected = true;
      this._setupAutoResize();
      return { standalone: true };
    }

    try {
      const initResult = await this.request("ui/initialize", {
        appInfo: this.appInfo,
        appCapabilities: {},
        protocolVersion: this.protocolVersion
      }, 4000);

      this.connected = true;
      this.hostCapabilities = initResult?.hostCapabilities || {};
      this.hostContext = initResult?.hostContext || {};
      this.applyHostTheme(this.hostContext);

      this.notify("ui/notifications/initialized", {});
      this._setupAutoResize();
      return initResult;
    } catch {
      // Graceful standalone mode when previewed outside an MCP host
      this.standalone = true;
      this.connected = true;
      return { standalone: true };
    }
  }

  applyHostTheme(ctx) {
    if (!ctx) return;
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
    window.parent.postMessage(
      {
        jsonrpc: "2.0",
        method,
        params
      },
      "*"
    );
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
      window.parent.postMessage(
        {
          jsonrpc: "2.0",
          id,
          method,
          params
        },
        "*"
      );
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

  async updateModelContext(text, structuredContent = undefined) {
    if (!this.hostCapabilities?.updateModelContext && !this.standalone) {
      throw new Error("Current view surface does not support model context attachment.");
    }
    const content = text ? [{ type: "text", text }] : [];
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

  async openNativeFileView(fileUri) {
    return this.request("com.google.antigravity/toggle-aux-pane", {
      tabType: "fileView",
      uri: fileUri
    });
  }

  _setupAutoResize() {
    if (typeof ResizeObserver === "undefined") return;
    let lastHeight = 0;
    const ro = new ResizeObserver(() => {
      if (this.hostContext?.displayMode && this.hostContext.displayMode !== "inline") {
        return;
      }
      const h = Math.min(800, Math.max(260, document.documentElement.scrollHeight));
      if (Math.abs(h - lastHeight) > 4) {
        lastHeight = h;
        this.notify("ui/notifications/size-changed", { height: h });
      }
    });
    ro.observe(document.body);
  }

  _onMessage(event) {
    if (event.source !== window.parent) return;
    const data = event.data;
    if (!data || data.jsonrpc !== "2.0") return;

    // Response to an outgoing request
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

    // Incoming host request requiring response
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

    // Incoming notifications
    const { method, params } = data;
    if (method === "ui/notifications/tool-input") {
      this.ontoolinput?.(params || {});
    } else if (method === "ui/notifications/tool-result") {
      this.ontoolresult?.(params || {});
    } else if (method === "ui/notifications/tool-cancelled") {
      this.ontoolcancelled?.(params || {});
    } else if (method === "ui/notifications/host-context-changed") {
      this.hostContext = { ...this.hostContext, ...(params || {}) };
      this.applyHostTheme(this.hostContext);
      this.onhostcontextchanged?.(this.hostContext);
    }
  }
}
