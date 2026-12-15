import { EventEmitter } from "node:events";
import path from "node:path";
import readline from "node:readline";
import { fileURLToPath } from "node:url";
import { createSessionModel, transitionSession } from "./core.mjs";
import {
  isAgyAgentAvailable,
  PLUGIN_VERSION,
  resolveAgyCommand,
  resolveExecutable,
  spawnCrossPlatform,
} from "./state.mjs";

const MCP_SERVER_PATH = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  "..",
  "plugin",
  "scripts",
  "mcp-server.mjs"
);

const extractText = (c) =>
  !c ? "" : typeof c === "string" ? c : Array.isArray(c) ? c.map(extractText).join("") : c.type === "text" ? c.text || "" : "";

export function parseArgString(str) {
  if (!str) return [];
  const out = [];
  let cur = "";
  let quote = null;
  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    if (quote) {
      if (ch === quote) quote = null;
      else cur += ch;
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (/\s/.test(ch)) {
      if (cur) { out.push(cur); cur = ""; }
    } else {
      cur += ch;
    }
  }
  if (cur) out.push(cur);
  return out;
}

export function resolveBackendSpec(options = {}) {
  const mode = String(options.backend || process.env.POWERPOINT_LIVE_BACKEND || "auto").toLowerCase();
  const customCmd = options.acpCommand || process.env.POWERPOINT_LIVE_ACP_CMD || "";
  const customArgs =
    Array.isArray(options.acpArgs) && options.acpArgs.length > 0
      ? options.acpArgs
      : parseArgString(process.env.POWERPOINT_LIVE_ACP_ARGS || "");

  if (mode === "mcp-only" || mode === "none") {
    return { mode: "mcp-only", label: "Universal MCP Bridge" };
  }
  if (mode === "acp" || (mode === "auto" && customCmd)) {
    if (!customCmd) throw new Error("ACP mode requires `--acp-cmd` or `POWERPOINT_LIVE_ACP_CMD`.");
    const resolved = resolveExecutable(customCmd);
    return { mode: "acp", command: resolved.command, shell: resolved.shell, args: [...customArgs], label: customCmd };
  }
  const agy = resolveAgyCommand();
  if (mode === "agy" || agy.found) {
    return { mode: "agy", command: agy.command, shell: agy.shell, args: ["acp"], label: "Antigravity ACP" };
  }
  return { mode: "mcp-only", label: "Universal MCP Bridge" };
}

/**
 * Standards-compliant ACP v1 client (Google `agy acp` or any external ACP v1 agent).
 * Uses each agent's own official CLI sign-in — never reads, caches, or proxies OAuth tokens.
 */
export class AgyAcpClient extends EventEmitter {
  constructor(options = {}) {
    super();
    this.cwd = options.cwd || process.cwd();
    this.preferredAgent = options.agent === undefined ? "slide-coauthor" : options.agent;
    this.sandbox = Boolean(options.sandbox);
    this.extraArgs = Array.isArray(options.extraArgs) ? options.extraArgs : [];
    this.extraEnv = options.env && typeof options.env === "object" ? { ...options.env } : {};
    this.attachSessionMcp = options.attachSessionMcp ?? null;
    this.backendOptions = { backend: options.backend, acpCommand: options.acpCommand, acpArgs: options.acpArgs };
    this.backendSpec = resolveBackendSpec(this.backendOptions);

    this.proc = null;
    this.rl = null;
    this.nextId = 1;
    this.pending = new Map();
    this.permRpcIds = new Map();
    this.pendingPermPayloads = new Map();
    this.session = createSessionModel();
    this.agentInfo = null;
    this.promptCapabilities = { image: true };
    this.authMethods = [];
    this.activeAgent = null;
    this.lastError = null;
    this._startPromise = null;
    this._newSessionPromise = null;
    this._lastConfigSig = "";
    this._lifeGen = 0;
  }

  get initialized() { return this.session.initialized; }
  get sessionId() { return this.session.sessionId; }
  get isMcpOnly() { return this.backendSpec.mode === "mcp-only"; }

  getStatus() {
    return {
      backendMode: this.backendSpec.mode,
      backendLabel: this.backendSpec.label,
      running: this.isMcpOnly ? false : Boolean(this.proc && !this.proc.killed),
      initialized: this.session.initialized,
      agentInfo: this.agentInfo,
      promptCapabilities: this.promptCapabilities,
      activeAgent: this.activeAgent,
      sessionId: this.session.sessionId,
      configOptions: this.session.configOptions,
      usage: this.session.usage,
      title: this.session.title,
      activeTurn: this.session.activeTurn,
      authMethods: this.authMethods,
      lastError: this.lastError,
    };
  }

  async start({ force = false } = {}) {
    if (!force && this._startPromise) return this._startPromise;
    if (!force && !this.isMcpOnly && this.proc && !this.proc.killed && this.session.initialized) {
      return this.getStatus();
    }
    const run = this._doStart();
    this._startPromise = run;
    try {
      return await run;
    } finally {
      if (this._startPromise === run) this._startPromise = null;
    }
  }

  getPendingPermissions() {
    return [...this.pendingPermPayloads.values()];
  }

  async _doStart() {
    const gen = ++this._lifeGen;
    this.backendSpec = resolveBackendSpec(this.backendOptions);
    if (this.isMcpOnly) {
      this.lastError = null;
      this.emit("session_ready", this.getStatus());
      return this.getStatus();
    }
    await this._stopInternal();
    if (gen !== this._lifeGen) throw new Error("ACP startup superseded.");
    this.lastError = null;

    const args = [...this.backendSpec.args];
    if (this.backendSpec.mode === "agy") {
      this.activeAgent = this.preferredAgent && isAgyAgentAvailable(this.preferredAgent) ? this.preferredAgent : null;
      if (this.activeAgent) args.push("--agent", this.activeAgent);
      if (this.sandbox) args.push("--sandbox");
    } else {
      this.activeAgent = this.backendSpec.label;
    }
    args.push(...this.extraArgs);

    const child = spawnCrossPlatform(this.backendSpec.command, args, {
      cwd: this.cwd,
      stdio: ["pipe", "pipe", "pipe"],
      shell: this.backendSpec.shell,
      env: { ...process.env, ...this.extraEnv },
    });
    if (gen !== this._lifeGen) {
      try { child.stdin.end(); } catch {}
      try { child.kill("SIGTERM"); } catch {}
      throw new Error("ACP startup superseded.");
    }
    this.proc = child;

    child.on("error", (err) => {
      if (this.proc !== child) return; // Ignore stale child errors
      this.lastError = `Failed to start "${this.backendSpec.command}": ${err.message}`;
      this.emit("error_event", { code: "SPAWN_FAILED", message: this.lastError });
      this._rejectAllPending(new Error(this.lastError));
    });
    child.on("exit", (code, signal) => {
      if (this.proc !== child) return; // Ignore delayed exit of a superseded child process
      const wasReady = this.session.initialized;
      this._apply({ type: "reset" });
      this.permRpcIds.clear();
      this.pendingPermPayloads.clear();
      this.proc = null;
      this.rl = null;
      this._rejectAllPending(new Error(`ACP server exited (code=${code}, signal=${signal})`));
      this.emit("exit", { code, signal, wasReady });
    });
    child.stderr.on("data", (d) => {
      if (this.proc !== child) return;
      const text = d.toString("utf8").trim();
      if (text) this.emit("stderr", text);
    });

    const rl = readline.createInterface({ input: child.stdout, crlfDelay: Infinity });
    this.rl = rl;
    rl.on("line", (line) => {
      if (this.proc !== child || !line.trim()) return;
      try { this._handleMessage(JSON.parse(line)); } catch {}
    });

    try {
      const init = await this.request("initialize", {
        protocolVersion: 1,
        clientCapabilities: { fs: { readTextFile: false, writeTextFile: false }, terminal: false },
        clientInfo: { name: "PowerPoint Live", version: PLUGIN_VERSION },
      });
      if (gen !== this._lifeGen || this.proc !== child) throw new Error("ACP startup superseded.");
      this.agentInfo = init.agentInfo || { name: this.backendSpec.label, version: "unknown" };
      this.promptCapabilities = init.agentCapabilities?.promptCapabilities || { image: true };
      this.authMethods = init.authMethods || [];
      this._apply({ type: "init" });
      const status = await this.newSession();
      if (gen !== this._lifeGen || this.proc !== child) throw new Error("ACP startup superseded.");
      return status;
    } catch (err) {
      if (this.proc === child) await this._stopInternal();
      else {
        try { rl.close(); } catch {}
        try { child.stdin.end(); } catch {}
        try { child.kill("SIGTERM"); } catch {}
      }
      throw err;
    }
  }

  async newSession(cwd = this.cwd) {
    if (this.isMcpOnly) return this.getStatus();
    if (!this.session.initialized) throw new Error("ACP client is not initialized.");
    const run = (async () => {
      if (this.session.activeTurn) {
        const supersededEpoch = this.session.turnEpoch;
        this.cancelTurn();
        this._apply({ type: "end_turn", epoch: supersededEpoch });
      }
      // Immediately invalidate previous sessionId so delayed S1 updates are dropped and no prompt lands on dying S1
      this.session = {
        ...this.session,
        sessionId: null,
        activeTurn: false,
        activeTurnEpoch: null,
        turnEpoch: this.session.turnEpoch + 1,
      };
      this.cwd = cwd;
      // Attach session-scoped stdio MCP server with deterministic worker env (PPT_LIVE_CLIENT_ID / WORKER_ID / LOCK_SLIDE_ID)
      // for external ACP agents and for per-deck / per-slide isolated sidebar workers.
      const shouldAttachMcp =
        this.backendSpec.mode === "acp" ||
        this.attachSessionMcp === true ||
        Boolean(this.extraEnv.PPT_LIVE_CLIENT_ID);
      const mcpEnvMap = { ...this.extraEnv };
      if (process.env.POWERPOINT_LIVE_STATE_FILE && !mcpEnvMap.POWERPOINT_LIVE_STATE_FILE) {
        mcpEnvMap.POWERPOINT_LIVE_STATE_FILE = process.env.POWERPOINT_LIVE_STATE_FILE;
      }
      if (process.env.POWERPOINT_LIVE_DATA_DIR && !mcpEnvMap.POWERPOINT_LIVE_DATA_DIR) {
        mcpEnvMap.POWERPOINT_LIVE_DATA_DIR = process.env.POWERPOINT_LIVE_DATA_DIR;
      }
      const mcpEnvPairs = Object.entries(mcpEnvMap)
        .filter(([, v]) => v !== undefined && v !== null && String(v) !== "")
        .map(([name, value]) => ({ name, value: String(value) }));
      const mcpServers = shouldAttachMcp
        ? [{ name: "powerpoint-live", command: process.execPath, args: [MCP_SERVER_PATH], env: mcpEnvPairs }]
        : [];
      const res = await this.request("session/new", { cwd, mcpServers });
      const out = this._apply({ type: "new_session", sessionId: res.sessionId, configOptions: res.configOptions || [] });
      this._cancelPermissions(out.cancelledPermissions);
      this.emit("session_ready", this.getStatus());
      return this.getStatus();
    })();
    this._newSessionPromise = run;
    try {
      return await run;
    } finally {
      if (this._newSessionPromise === run) this._newSessionPromise = null;
    }
  }

  _emitConfigIfChanged() {
    const sig = JSON.stringify(this.session.configOptions);
    if (sig !== this._lastConfigSig) {
      this._lastConfigSig = sig;
      this.emit("config_updated", { sessionId: this.session.sessionId, configOptions: this.session.configOptions });
    }
  }

  async setConfigOption(configId, value) {
    if (!this.session.sessionId) throw new Error("No active ACP session.");
    const res = await this.request("session/set_config_option", { sessionId: this.session.sessionId, configId, value });
    if (Array.isArray(res?.configOptions)) {
      this._apply({ type: "session_update", sessionId: this.session.sessionId, kind: "config_option_update", configOptions: res.configOptions });
      this._emitConfigIfChanged();
    }
    return this.session.configOptions;
  }

  async prompt(contentBlocks) {
    if (this.isMcpOnly) {
      throw new Error("Running in Universal MCP Bridge mode. Connect Claude Code, Codex, Cursor, Gemini CLI, or Antigravity to the `powerpoint-live` MCP server.");
    }
    if (this._newSessionPromise) {
      await this._newSessionPromise.catch(() => {});
    }
    if (!this.session.initialized || !this.session.sessionId) await this.start();
    const startRes = this._apply({ type: "start_turn" });
    if (!startRes.accept) throw new Error("Another turn is already in progress.");
    const { epoch } = startRes;
    const sid = this.session.sessionId;
    let prompt = Array.isArray(contentBlocks) ? contentBlocks : [{ type: "text", text: String(contentBlocks) }];
    if (this.promptCapabilities?.image === false) {
      prompt = prompt.filter((b) => b?.type !== "image");
    }

    this.emit("turn_start", { sessionId: sid });
    try {
      const result = await this.request("session/prompt", { sessionId: sid, prompt }, 0);
      if (this._apply({ type: "end_turn", epoch }).accept) this.emit("turn_end", { sessionId: sid, result });
      return result;
    } catch (err) {
      if (this._apply({ type: "end_turn", epoch }).accept) {
        this.lastError = err.message;
        err._turnErrorEmitted = true;
        this.emit("turn_error", { sessionId: sid, code: err.code || "PROMPT_ERROR", message: err.message });
      } else {
        err._staleTurn = true;
      }
      throw err;
    }
  }

  cancelTurn() {
    if (!this.session.sessionId || !this.proc) return;
    this._cancelPermissions([...this.session.pendingPermissions]);
    this._write({ jsonrpc: "2.0", method: "session/cancel", params: { sessionId: this.session.sessionId } });
  }

  respondPermission(requestId, optionId) {
    const id = String(requestId);
    const rpcId = this.permRpcIds.get(id);
    if (rpcId === undefined) return false;
    this.permRpcIds.delete(id);
    this.pendingPermPayloads.delete(id);
    this._apply({ type: "resolve_permission", requestId: id });
    const outcome = optionId && optionId !== "cancelled" ? { outcome: "selected", optionId } : { outcome: "cancelled" };
    this._write({ jsonrpc: "2.0", id: rpcId, result: { outcome } });
    this.emit("permission_resolved", { requestId: id, outcome });
    return true;
  }

  request(method, params, timeoutMs = 30000) {
    if (!this.proc?.stdin.writable) return Promise.reject(new Error("ACP process is not running."));
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const timer = timeoutMs > 0 ? setTimeout(() => { this.pending.delete(id); reject(new Error(`ACP "${method}" timed out`)); }, timeoutMs) : null;
      this.pending.set(id, { resolve, reject, timer });
      this._write({ jsonrpc: "2.0", id, method, params });
    });
  }

  async stop() {
    this._lifeGen++;
    await this._stopInternal();
  }

  async _stopInternal() {
    const out = this._apply({ type: "reset" });
    this._cancelPermissions(out.cancelledPermissions);
    this.permRpcIds.clear();
    this.pendingPermPayloads.clear();
    this._rejectAllPending(new Error("ACP client stopped."));
    this.rl?.close();
    this.rl = null;
    if (this.proc) {
      const child = this.proc;
      this.proc = null;
      try { child.stdin.end(); } catch {}
      try { child.kill("SIGTERM"); } catch {}
    }
  }

  _apply(event) {
    const res = transitionSession(this.session, event);
    this.session = res.state;
    return res;
  }

  _write(payload) {
    if (this.proc?.stdin.writable) this.proc.stdin.write(JSON.stringify(payload) + "\n");
  }

  _cancelPermissions(ids = []) {
    for (const id of ids) {
      const key = String(id);
      this.pendingPermPayloads.delete(key);
      const rpcId = this.permRpcIds.get(key);
      if (rpcId !== undefined) {
        this.permRpcIds.delete(key);
        this._apply({ type: "resolve_permission", requestId: key });
        const outcome = { outcome: "cancelled" };
        this._write({ jsonrpc: "2.0", id: rpcId, result: { outcome } });
        this.emit("permission_resolved", { requestId: key, outcome });
      }
    }
  }

  _handleMessage(msg) {
    if (msg.id !== undefined && !msg.method) {
      const p = this.pending.get(msg.id);
      if (!p) return;
      this.pending.delete(msg.id);
      if (p.timer) clearTimeout(p.timer);
      if (msg.error) {
        const err = new Error(msg.error.message || `ACP error (${msg.error.code})`);
        err.code = msg.error.code;
        p.reject(err);
      } else p.resolve(msg.result);
      return;
    }

    if (msg.id !== undefined && msg.method) {
      if (msg.method === "session/request_permission") {
        const requestId = String(msg.id);
        const sid = msg.params?.sessionId;
        if (!this._apply({ type: "add_permission", requestId, sessionId: sid }).accept) {
          this._write({ jsonrpc: "2.0", id: msg.id, result: { outcome: { outcome: "cancelled" } } });
          return;
        }
        this.permRpcIds.set(requestId, msg.id);
        const permPayload = { requestId, sessionId: sid, toolCall: msg.params?.toolCall || {}, options: msg.params?.options || [] };
        this.pendingPermPayloads.set(requestId, permPayload);
        this.emit("permission_request", permPayload);
        return;
      }
      this._write({ jsonrpc: "2.0", id: msg.id, error: { code: -32601, message: `Unsupported: ${msg.method}` } });
      return;
    }

    if (msg.method !== "session/update") return;
    const sid = msg.params?.sessionId;
    const u = msg.params?.update || {};
    const kind = u.sessionUpdate;
    if (!this._apply({ type: "session_update", sessionId: sid, kind, configOptions: u.configOptions, title: u.title, used: u.used, size: u.size }).accept) return;
    if (kind === "agent_message_chunk") { const text = extractText(u.content); if (text) this.emit("message_delta", { sessionId: sid, text }); }
    else if (kind === "agent_thought_chunk") { const text = extractText(u.content); if (text) this.emit("thought_delta", { sessionId: sid, text }); }
    else if (kind === "tool_call" || kind === "tool_call_update") this.emit("tool_update", { sessionId: sid, kind, update: u });
    else if (kind === "config_option_update") this._emitConfigIfChanged();
    else if (kind === "session_info_update") this.emit("session_info", { sessionId: sid, title: this.session.title });
    else if (kind === "usage_update") this.emit("usage_update", { sessionId: sid, ...this.session.usage });
  }

  _rejectAllPending(err) {
    for (const [id, p] of this.pending.entries()) {
      if (p.timer) clearTimeout(p.timer);
      p.reject(err);
      this.pending.delete(id);
    }
  }
}

export { AgyAcpClient as AcpClient };
