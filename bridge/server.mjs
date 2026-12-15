import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import https from "node:https";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { WebSocketServer } from "ws";
import { AgyAcpClient } from "./acp-client.mjs";
import { enforceSlideLock, isAllowedOrigin, resolveSafeStaticPath, safeTokenEqual, validateAttachedImages } from "./core.mjs";
import { buildSlidesBase64, inspectSlideBase64 } from "./pptx-builder.mjs";
import { buildSkillModsPromptBlock, getPublicSkillModsCatalog, loadSkillModsCatalog } from "./skills-mods.mjs";
import {
  DEFAULT_HTTPS_PORT,
  getStateDir,
  PLUGIN_VERSION,
  removeBridgeStateIfOwned,
  resolveCertFiles,
  writeBridgeState,
} from "./state.mjs";

const PUBLIC_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "addin", "public");
const VALID_PANE_ID = /^[a-zA-Z0-9_-]{4,64}$/;

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
};

const ACP_FORWARD = [
  ["session_ready", (status) => ({ type: "acp:status", status })],
  ["message_delta", (p) => ({ type: "chat:delta", ...p })],
  ["thought_delta", (p) => ({ type: "chat:thought", ...p })],
  ["tool_update", (p) => ({ type: "chat:tool", ...p })],
  ["config_updated", (p) => ({ type: "acp:config", ...p })],
  ["session_info", (p) => ({ type: "acp:info", ...p })],
  ["usage_update", (p) => ({ type: "acp:usage", ...p })],
  ["permission_request", (p) => ({ type: "permission:request", ...p })],
  ["permission_resolved", (p) => ({ type: "permission:resolved", ...p })],
  ["turn_start", (p) => ({ type: "chat:turn_start", ...p })],
  ["turn_end", (p) => ({ type: "chat:turn_end", ...p })],
  ["turn_error", (p) => ({ type: "chat:error", ...p })],
  ["error_event", (p) => ({ type: "acp:error", ...p })],
];

const CSP =
  "frame-ancestors 'self' https://*.officeapps.live.com https://*.office.com https://*.sharepoint.com https://*.live.com;";

function summarizeRpcResult(action, res) {
  if (!res || typeof res !== "object") return "";
  if (action === "insert_rich_slides") return `inserted ${res.insertedSlideCount ?? res.insertedSlideIds?.length ?? 1} slide(s) (total ${res.totalSlideCount ?? "?"})`;
  if (action === "get_deck_overview") return `${res.slideCount ?? 0} slide(s)`;
  if (action === "get_slide_detail") return `Slide ${res.slideIndex ?? "?"} · ${res.shapeCount ?? 0} shape(s)`;
  if (action === "get_slide_image") return `Slide ${res.slideIndex ?? "?"} PNG screenshot`;
  if (action === "inspect_slide_ooxml") return `Slide ${res.slideIndex ?? "?"} · ${res.slideSize?.aspectRatio || ""} · ${res.charts?.length || 0} chart(s)${res.notes ? " · has notes" : ""}`;
  if (action === "get_selection") return `${res.selectedShapes?.length || 0} shape(s) selected`;
  if (action === "read_table") return `${res.tableCount ?? 0} table(s)`;
  if (action === "update_table_cells") return `updated ${res.updatedCount ?? 0} cell(s)`;
  if (action === "add_table") return `added ${res.rowCount}x${res.columnCount} table`;
  if (action === "group_shapes") return res.operation === "group" ? `grouped ${res.groupedCount} shapes` : `ungrouped (${res.releasedShapes?.length ?? 0} released)`;
  if (action === "update_shape_text" || action === "format_text_range") return `Slide ${res.slideIndex ?? "?"} · ${res.shapeName || res.shapeId || "shape"}`;
  if (action === "update_shape_style" || action === "update_shape_geometry" || action === "set_shape_zorder") return `Slide ${res.slideIndex ?? "?"} · ${res.shapeName || res.shapeId || "shape"}${res.position ? ` (${res.position})` : ""}`;
  if (action === "add_textbox" || action === "add_shape" || action === "add_line" || action === "add_image") return `Slide ${res.slideIndex ?? "?"} · ${res.name || res.shapeId || "added"}`;
  if (action === "delete_shape") return `deleted ${res.shapeName || res.shapeId || "shape"}`;
  if (action === "manage_slide") return `${res.operation}${res.slideCount !== undefined ? ` (total ${res.slideCount})` : ""}`;
  return "";
}

function safeParseUrl(rawUrl, base) {
  try { return new URL(rawUrl || "/", base); } catch { return null; }
}

function readJsonBody(req, maxBytes = 50 * 1024 * 1024) {
  return new Promise((resolve, reject) => {
    let size = 0;
    const chunks = [];
    req.on("data", (c) => {
      if ((size += c.length) > maxBytes) {
        req.destroy();
        reject(new Error("Payload too large."));
      } else chunks.push(c);
    });
    req.on("end", () => {
      const raw = Buffer.concat(chunks).toString("utf8").trim();
      if (!raw) return resolve({});
      try { resolve(JSON.parse(raw)); } catch (err) { reject(new Error(`Invalid JSON: ${err.message}`)); }
    });
    req.on("error", reject);
  });
}

export class PowerPointLiveBridge {
  constructor(options = {}) {
    this.httpsPort = options.httpsPort ?? DEFAULT_HTTPS_PORT;
    this.controlPort = options.controlPort ?? 0;
    this.cwd = options.cwd || process.cwd();
    this.autoStartAcp = options.autoStartAcp ?? true;
    this.certOverride = options.tls || null;
    this.maxParallelWorkers = Math.max(1, Number(options.maxParallelWorkers || process.env.POWERPOINT_LIVE_MAX_WORKERS || 4));
    this.sessionGraceMs = options.sessionGraceMs ?? 15000;

    this.acpBaseOptions = {
      cwd: this.cwd,
      backend: options.backend,
      acpCommand: options.acpCommand,
      acpArgs: options.acpArgs,
      agent: options.agent,
    };
    this.acpFactory = options.acpFactory || ((opts) => new AgyAcpClient(opts));
    this._injectedAcp = options.acpClient || null;
    this._injectedAcpClaimed = false;

    this.controlToken = crypto.randomBytes(32).toString("hex");
    this.uiSessionToken = crypto.randomBytes(24).toString("hex");

    this.httpsServers = [];
    this.wss = null;
    this.controlServer = null;
    this.boundControlPort = null;
    this.staticCache = new Map();

    this.clients = new Map();
    this.deckSessions = new Map(); // paneId -> DeckSession (1 isolated ACP main + parallel slide workers per open PPT!)
    this.activeClientId = null;
    this.pendingRpc = new Map();
    this.nextRpcId = 1;
    this.nextActId = 1;
    this.nextWorkerSeq = 1;
    this.nextUploadSeq = 1;
    this.uploadsRoot = path.join(getStateDir(), "uploads");

    this.skillModsCatalog = loadSkillModsCatalog(options.skillsDir);
    this.publicSkillMods = getPublicSkillModsCatalog(options.skillsDir);

    // Default/template ACP instance (preserved for CLI backendSpec inspection & backward-compatible tests)
    this.acp = this._injectedAcp || this.acpFactory({ ...this.acpBaseOptions });
  }

  async start() {
    const tls = this.certOverride || this._loadCerts();
    this._primeStaticCache();
    this._pruneStaleUploads();

    this.wss = new WebSocketServer({ noServer: true, maxPayload: 32 * 1024 * 1024 });
    this.wss.on("connection", (ws, req) => this._onWs(ws, req));

    const v4 = await this._listenHttps("127.0.0.1", this.httpsPort, tls);
    this.httpsServers.push(v4);
    this.httpsPort = v4.address().port;
    if (this.httpsPort > 0) {
      try {
        this.httpsServers.push(await this._listenHttps("::1", this.httpsPort, tls));
      } catch (err) {
        if (err.code === "EADDRINUSE") {
          process.stderr.write(`[powerpoint-live] Warning: [::1]:${this.httpsPort} is already in use; bound 127.0.0.1 only.\n`);
        }
      }
    }

    this.controlServer = http.createServer((req, res) => {
      this._handleControl(req, res).catch((err) => {
        if (!res.headersSent && !res.writableEnded) {
          res.writeHead(500, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ ok: false, error: err.message }));
        }
      });
    });
    await new Promise((res, rej) => this.controlServer.once("error", rej).listen(this.controlPort, "127.0.0.1", res));
    this.boundControlPort = this.controlServer.address().port;

    const state = {
      version: PLUGIN_VERSION,
      pid: process.pid,
      httpsUrl: `https://localhost:${this.httpsPort}`,
      controlUrl: `http://127.0.0.1:${this.boundControlPort}`,
      token: this.controlToken,
      startedAt: new Date().toISOString(),
    };
    writeBridgeState(state);

    // Zero-cost init in mcp-only mode; real ACP subprocesses spawn per connected PowerPoint presentation
    if (this.autoStartAcp && this.acp.isMcpOnly) {
      this.acp.start().catch(() => {});
    }
    return state;
  }

  async stop() {
    for (const [id, entry] of this.pendingRpc.entries()) {
      clearTimeout(entry.timer);
      entry.reject(new Error("Bridge shutting down."));
      this.pendingRpc.delete(id);
    }
    for (const c of this.clients.values()) {
      try { c.ws.close(1001, "Bridge shutting down"); } catch {}
    }
    this.clients.clear();

    const stopPromises = [];
    for (const session of this.deckSessions.values()) {
      if (session.cleanupTimer) {
        clearTimeout(session.cleanupTimer);
        session.cleanupTimer = null;
      }
      session.pendingSlideQueue = [];
      for (const w of session.workers.values()) {
        if (w.acp && w.acp !== this.acp) stopPromises.push(w.acp.stop().catch(() => {}));
      }
      this._cleanupSessionUploads(session);
    }
    this.deckSessions.clear();
    stopPromises.push(this.acp.stop().catch(() => {}));
    await Promise.all(stopPromises);

    if (this.wss) {
      await new Promise((r) => this.wss.close(r));
      this.wss = null;
    }
    for (const srv of [...this.httpsServers, this.controlServer].filter(Boolean)) {
      await new Promise((r) => {
        srv.close(r);
        srv.closeAllConnections?.();
      });
    }
    this.httpsServers = [];
    this.controlServer = null;
    removeBridgeStateIfOwned(process.pid, this.controlToken);
  }

  _loadCerts() {
    const found = resolveCertFiles();
    if (!found) throw new Error("No localhost HTTPS certificate found. Run `npm run setup` first.");
    const cert = fs.readFileSync(found.cert);
    const key = fs.readFileSync(found.key);
    return found.ca && fs.existsSync(found.ca) ? { cert, key, ca: fs.readFileSync(found.ca) } : { cert, key };
  }

  _primeStaticCache() {
    this.staticCache.clear();
    const walk = (dir) => {
      if (!fs.existsSync(dir)) return;
      for (const ent of fs.readdirSync(dir, { withFileTypes: true })) {
        if (ent.name === ".DS_Store" || ent.name.startsWith("._")) continue;
        const full = path.join(dir, ent.name);
        if (ent.isDirectory()) walk(full);
        else {
          const ext = path.extname(full).toLowerCase();
          let body = fs.readFileSync(full);
          if (ent.name === "taskpane.html") {
            body = Buffer.from(body.toString("utf8").replace("__PPT_LIVE_SESSION_TOKEN__", this.uiSessionToken), "utf8");
          }
          this.staticCache.set(full, {
            body,
            headers: {
              "Content-Type": MIME[ext] || "application/octet-stream",
              "Content-Length": body.length,
              "X-Content-Type-Options": "nosniff",
              "Cache-Control": ext === ".html" ? "no-store" : "no-cache",
              "Content-Security-Policy": CSP,
            },
          });
        }
      }
    };
    walk(PUBLIC_DIR);
  }

  _listenHttps(host, port, tls) {
    const srv = https.createServer(tls, (req, res) => {
      if (req.method !== "GET" && req.method !== "HEAD") {
        res.writeHead(405, { "Content-Type": "text/plain; charset=utf-8", Allow: "GET, HEAD" });
        return res.end("Method Not Allowed");
      }
      const url = safeParseUrl(req.url, `https://localhost:${this.httpsPort}`);
      if (!url) {
        res.writeHead(400, { "Content-Type": "text/plain; charset=utf-8" });
        return res.end("Bad Request");
      }
      const abs = resolveSafeStaticPath(PUBLIC_DIR, url.pathname);
      const asset = abs ? this.staticCache.get(abs) : null;
      if (!asset) {
        res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
        return res.end("Not Found");
      }
      res.writeHead(200, asset.headers);
      res.end(req.method === "HEAD" ? undefined : asset.body);
    });

    srv.on("upgrade", (req, socket, head) => {
      const url = safeParseUrl(req.url, `https://localhost:${this.httpsPort}`);
      if (!url) {
        socket.write("HTTP/1.1 400 Bad Request\r\n\r\n");
        return socket.destroy();
      }
      const ok =
        url.pathname === "/ws" &&
        isAllowedOrigin(req.headers.origin, this.httpsPort) &&
        safeTokenEqual(url.searchParams.get("token") || "", this.uiSessionToken);
      if (!ok) {
        socket.write(url.pathname === "/ws" ? "HTTP/1.1 403 Forbidden\r\n\r\n" : "HTTP/1.1 404 Not Found\r\n\r\n");
        return socket.destroy();
      }
      this.wss.handleUpgrade(req, socket, head, (ws) => this.wss.emit("connection", ws, req));
    });

    return new Promise((res, rej) => srv.once("error", rej).listen(port, host, () => res(srv)));
  }

  _sendToSession(session, payload) {
    const ws = session?.client?.ws;
    if (ws && ws.readyState === 1) ws.send(JSON.stringify(payload));
  }

  _bindWorkerEvents(session, worker) {
    const acp = worker.acp;
    if (!acp || worker._bound) return;
    worker._bound = true;
    const threadId = worker.threadId;

    for (const [ev, map] of ACP_FORWARD) {
      acp.on(ev, (payload) => {
        if (worker.status === "closed") return;
        if (ev === "turn_start") {
          worker.status = "running";
          this._emitWorkersState(session);
        } else if (ev === "turn_end") {
          worker.status = "idle";
          this._emitWorkersState(session);
          if (worker.kind === "slide") this._pumpSlideWorkers(session);
        } else if (ev === "turn_error") {
          worker.status = "error";
          worker.error = payload?.message || "Worker error";
          this._emitWorkersState(session);
          if (worker.kind === "slide") this._pumpSlideWorkers(session);
        } else if (ev === "session_ready") {
          if (worker.status !== "starting" && !acp.getStatus?.().activeTurn) {
            worker.status = "idle";
            this._emitWorkersState(session);
            if (worker.kind === "slide") this._pumpSlideWorkers(session);
          }
        }
        this._sendToSession(session, { ...map(payload), threadId });
      });
    }
    acp.on("exit", (p) => {
      if (worker.status === "closed") return;
      worker.status = "error";
      this._sendToSession(session, { type: "acp:exit", ...p, status: acp.getStatus(), threadId });
      this._emitWorkersState(session);
      if (worker.kind === "slide") this._pumpSlideWorkers(session);
    });
  }

  _createAcpForWorker(sessionKey, threadId, lockSlideId = null) {
    if (threadId === "main" && this._injectedAcp && !this._injectedAcpClaimed) {
      this._injectedAcpClaimed = true;
      return this._injectedAcp;
    }
    const env = {
      PPT_LIVE_CLIENT_ID: sessionKey,
      PPT_LIVE_WORKER_ID: threadId,
      ...(lockSlideId ? { PPT_LIVE_LOCK_SLIDE_ID: lockSlideId } : {}),
    };
    const inst = this.acpFactory({ ...this.acpBaseOptions, env, attachSessionMcp: true });
    if (process.env.DEBUG_ACP) {
      inst.on("stderr", (l) => process.stderr.write(`[acp:${sessionKey}:${threadId}] ${l}\n`));
    }
    return inst;
  }

  _getOrCreateDeckSession(client, explicitPaneId) {
    const existing = explicitPaneId ? this.deckSessions.get(explicitPaneId) : null;
    if (existing) {
      if (existing.cleanupTimer) {
        clearTimeout(existing.cleanupTimer);
        existing.cleanupTimer = null;
      }
      const prevClient = existing.client;
      if (prevClient && prevClient.id !== client.id) {
        this.clients.delete(prevClient.id);
        if (this.activeClientId === prevClient.id) this.activeClientId = client.id;
        try { prevClient.ws.close(1000, "Superseded by reload"); } catch {}
      }
      existing.client = client;
      existing.clientId = client.id;
      return { session: existing, reattached: true };
    }

    const key = explicitPaneId || client.id;
    const session = {
      key,
      explicitPaneId: Boolean(explicitPaneId),
      client,
      clientId: client.id,
      rpcChain: Promise.resolve(),
      cleanupTimer: null,
      workers: new Map(),
      pendingSlideQueue: [],
      enabledMods: null,
      preferredConfig: {},
      deckTitle: "",
    };

    const mainAcp = this._createAcpForWorker(key, "main", null);
    const mainWorker = {
      threadId: "main",
      kind: "main",
      slideId: null,
      slideIndex: null,
      slideTitle: "",
      comment: "",
      status: "idle",
      error: null,
      acp: mainAcp,
      _bound: false,
      createdAt: new Date().toISOString(),
    };
    session.workers.set("main", mainWorker);
    this._bindWorkerEvents(session, mainWorker);
    this.deckSessions.set(key, session);
    return { session, reattached: false };
  }

  _serializeWorkers(session) {
    return [...session.workers.values()].map((w) => ({
      threadId: w.threadId,
      kind: w.kind,
      slideId: w.slideId,
      slideIndex: w.slideIndex,
      slideTitle: w.slideTitle,
      comment: w.comment,
      status: w.status,
      error: w.error,
      activeTurn: Boolean(w.acp?.getStatus?.().activeTurn),
      createdAt: w.createdAt,
    }));
  }

  _emitWorkersState(session) {
    this._sendToSession(session, { type: "workers:state", threads: this._serializeWorkers(session) });
  }

  _pruneStaleUploads(maxAgeMs = 24 * 60 * 60 * 1000) {
    try {
      if (!fs.existsSync(this.uploadsRoot)) return;
      const cutoff = Date.now() - maxAgeMs;
      for (const ent of fs.readdirSync(this.uploadsRoot, { withFileTypes: true })) {
        const full = path.join(this.uploadsRoot, ent.name);
        try {
          if (fs.statSync(full).mtimeMs < cutoff) fs.rmSync(full, { recursive: true, force: true });
        } catch {}
      }
    } catch {}
  }

  _saveSessionImages(session, validatedImages = []) {
    if (!validatedImages.length) return [];
    const safeKey = String(session.key || "session").replace(/[^a-zA-Z0-9_-]/g, "_").slice(0, 64);
    const dir = path.join(this.uploadsRoot, safeKey);
    fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
    session.uploadDir = dir;
    if (!Array.isArray(session.uploadedFiles)) session.uploadedFiles = [];
    const saved = validatedImages.map((img) => {
      const id = `img_${Date.now()}_${this.nextUploadSeq++}`;
      const savedPath = path.join(dir, `${id}.${img.ext}`);
      fs.writeFileSync(savedPath, img.buffer, { mode: 0o600 });
      session.uploadedFiles.push({ path: savedPath, bytes: img.byteLength });
      return { ...img, savedPath };
    });
    // Per-session FIFO upload quota (max 24 files / 40 MiB) to prevent unbounded disk accumulation
    const MAX_SESSION_FILES = 24;
    const MAX_SESSION_BYTES = 40 * 1024 * 1024;
    let totalBytes = session.uploadedFiles.reduce((acc, f) => acc + (f.bytes || 0), 0);
    while (
      session.uploadedFiles.length > saved.length &&
      (session.uploadedFiles.length > MAX_SESSION_FILES || totalBytes > MAX_SESSION_BYTES)
    ) {
      const oldest = session.uploadedFiles.shift();
      totalBytes -= oldest.bytes || 0;
      try { fs.unlinkSync(oldest.path); } catch {}
    }
    return saved;
  }

  _cleanupSessionUploads(session) {
    if (!session?.uploadDir) return;
    try {
      const resolvedRoot = path.resolve(this.uploadsRoot);
      const resolvedDir = path.resolve(session.uploadDir);
      if (resolvedDir.startsWith(resolvedRoot + path.sep)) {
        fs.rmSync(resolvedDir, { recursive: true, force: true });
      }
    } catch {}
    session.uploadDir = null;
  }

  _composePrompt({ text, deckContext = null, enabledMods = null, slideWorker = null, savedImages = [] }) {
    const sections = [];
    const modsBlock = buildSkillModsPromptBlock(text, this.skillModsCatalog, enabledMods);
    if (modsBlock) sections.push(modsBlock);

    if (slideWorker && slideWorker.kind === "slide") {
      sections.push(
        [
          "[Parallel Slide Worker Scope]",
          `You are an isolated parallel PowerPoint worker (\`${slideWorker.threadId}\`) pinned strictly to Slide ${slideWorker.slideIndex || "?"} (immutable \`slideId\`: \`${slideWorker.slideId}\`${slideWorker.slideTitle ? `, title: "${slideWorker.slideTitle}"` : ""}).`,
          `Rules:`,
          `1. Always inspect your target slide first via \`ppt_get_slide_detail({ slideId: "${slideWorker.slideId}" })\` (and \`ppt_get_slide_image({ slideId: "${slideWorker.slideId}" })\` when visual polish matters). You may read other slides for context.`,
          `2. ONLY mutate shapes/tables/styles on \`slideId: "${slideWorker.slideId}"\` (or replace that exact slide with \`ppt_insert_rich_slides({ replaceSlideId: "${slideWorker.slideId}", ... })\`). Bridge mechanically blocks mutations to any other slide.`,
          `3. After finishing edits, visually verify via \`ppt_get_slide_image({ slideId: "${slideWorker.slideId}" })\` and summarize what you changed concisely.`,
        ].join("\n")
      );
    }

    if (savedImages.length) {
      const imgLines = [
        "[User Attached Images]",
        "The user attached the following image(s) (provided visually above when supported, and also saved locally on disk so you can directly insert them onto slides via `ppt_add_image({ path })` or `ppt_insert_rich_slides({ elements: [{ kind: \"image\", path }] })`, or inspect via `read_file` if needed):",
      ];
      savedImages.forEach((img, idx) => {
        const dims = img.width && img.height ? ` (${img.width}x${img.height})` : "";
        imgLines.push(`${idx + 1}. \`${img.name}\` [${img.mimeType}${dims}] -> local path: \`${img.savedPath}\``);
      });
      sections.push(imgLines.join("\n"));
    }

    if (deckContext) {
      sections.push(`[Live PowerPoint Context]\n\`\`\`json\n${JSON.stringify(deckContext, null, 2)}\n\`\`\``);
    }

    sections.push(`[User Request]\n${text}`);
    return sections.join("\n\n");
  }

  async _applyPreferredConfig(session, acp) {
    const entries = Object.entries(session.preferredConfig || {});
    if (!entries.length || !acp?.initialized || acp.isMcpOnly) return;
    for (const [configId, value] of entries) {
      try {
        await acp.setConfigOption(configId, value);
      } catch {}
    }
  }

  _pumpSlideWorkers(session) {
    const activeCount = [...session.workers.values()].filter(
      (w) => w.kind === "slide" && (w.status === "starting" || w.status === "running")
    ).length;
    let slots = Math.max(0, this.maxParallelWorkers - activeCount);
    while (slots > 0 && session.pendingSlideQueue.length > 0) {
      const nextId = session.pendingSlideQueue.shift();
      const worker = session.workers.get(nextId);
      if (!worker || worker.status !== "queued") continue;
      worker.status = "starting";
      slots--;
      this._emitWorkersState(session);
      this._launchSlideWorker(session, worker).catch((err) => {
        if (err?._staleTurn) return;
        if (worker.status !== "closed") {
          worker.status = "error";
          worker.error = err.message;
          if (!err?._turnErrorEmitted) {
            this._sendToSession(session, { type: "chat:error", threadId: worker.threadId, message: err.message });
          }
          this._emitWorkersState(session);
        }
        this._pumpSlideWorkers(session);
      });
    }
  }

  async _launchSlideWorker(session, worker) {
    if (worker.status === "closed") return;
    if (!worker.acp) {
      worker.acp = this._createAcpForWorker(session.key, worker.threadId, worker.slideId || null);
      this._bindWorkerEvents(session, worker);
    }
    if (worker.acp.isMcpOnly) {
      throw new Error("Parallel slide workers require an ACP backend (Antigravity `agy acp` or `--backend acp`).");
    }
    await worker.acp.start();
    if (worker.status === "closed") {
      await worker.acp.stop().catch(() => {});
      return;
    }
    await this._applyPreferredConfig(session, worker.acp);
    if (worker.status === "closed") {
      await worker.acp.stop().catch(() => {});
      return;
    }
    const prompt = this._composePrompt({
      text: worker.comment,
      enabledMods: worker.enabledMods ?? session.enabledMods,
      slideWorker: worker,
    });
    await worker.acp.prompt([{ type: "text", text: prompt }]);
  }

  async _destroyDeckSession(session) {
    if (!session) return;
    if (session.cleanupTimer) {
      clearTimeout(session.cleanupTimer);
      session.cleanupTimer = null;
    }
    session.pendingSlideQueue = [];
    this.deckSessions.delete(session.key);
    const stops = [];
    for (const w of session.workers.values()) {
      w.status = "closed";
      if (w.acp && w.acp !== this.acp) stops.push(w.acp.stop().catch(() => {}));
    }
    this._cleanupSessionUploads(session);
    await Promise.all(stops);
  }

  async _handleControl(req, res) {
    const auth = req.headers.authorization || "";
    const token = auth.startsWith("Bearer ") ? auth.slice(7) : "";
    if (!safeTokenEqual(token, this.controlToken)) {
      res.writeHead(401, { "Content-Type": "application/json" });
      return res.end(JSON.stringify({ ok: false, error: "Unauthorized" }));
    }
    const url = safeParseUrl(req.url, `http://127.0.0.1:${this.boundControlPort}`);
    const reply = (code, obj) => {
      if (res.headersSent || res.writableEnded) return;
      res.writeHead(code, { "Content-Type": "application/json" });
      res.end(JSON.stringify(obj));
    };
    if (!url) return reply(400, { ok: false, error: "Bad Request" });

    if (req.method === "GET" && url.pathname === "/health") {
      return reply(200, { ok: true, status: this.getPublicStatus() });
    }
    if (req.method === "POST" && url.pathname === "/rpc") {
      const body = await readJsonBody(req);
      const { action, params: rawParams = {}, timeoutMs = 45000, meta = {} } = body;
      if (!action || typeof action !== "string") return reply(400, { ok: false, error: "Missing `action`." });

      const headerClientId = typeof req.headers["x-ppt-client-id"] === "string" ? req.headers["x-ppt-client-id"].trim() : "";
      const metaClientId = typeof meta?.clientId === "string" ? meta.clientId.trim() : "";
      const paramClientId = typeof rawParams?.clientId === "string" ? rawParams.clientId.trim() : "";
      if (headerClientId && ((metaClientId && metaClientId !== headerClientId) || (paramClientId && paramClientId !== headerClientId))) {
        return reply(403, { ok: false, error: `Client ID mismatch: session is pinned to "${headerClientId}".` });
      }
      const targetClientId = headerClientId || metaClientId || paramClientId || null;
      const workerId =
        (typeof req.headers["x-ppt-worker-id"] === "string" && req.headers["x-ppt-worker-id"].trim()) ||
        (typeof meta?.workerId === "string" && meta.workerId.trim()) ||
        null;
      const headerLockSlideId =
        (typeof req.headers["x-ppt-lock-slide-id"] === "string" && req.headers["x-ppt-lock-slide-id"].trim()) ||
        (typeof meta?.lockSlideId === "string" && meta.lockSlideId.trim()) ||
        null;

      if (action === "get_status") {
        const scopedClient = targetClientId ? this._resolveClient(targetClientId) : null;
        return reply(200, { ok: true, result: this.getPublicStatus(scopedClient, { strict: Boolean(targetClientId) }) });
      }

      const cleanParams = rawParams && typeof rawParams === "object" ? { ...rawParams } : {};
      delete cleanParams.clientId;

      const workerSession = targetClientId ? this.deckSessions.get(targetClientId) : null;
      const workerEntry = workerSession && workerId ? workerSession.workers.get(workerId) : null;
      if (workerId && workerId !== "main" && workerSession && !workerEntry) {
        return reply(403, { ok: false, error: `Parallel slide worker "${workerId}" is closed.` });
      }
      const lockSlideId =
        workerEntry?.kind === "slide" && workerEntry.slideId ? workerEntry.slideId : headerLockSlideId;

      // If this locked worker already replaced its original slideId with a new slideId, transparently remap stale refs to its own replacement slide
      if (workerEntry?.replacedSlideIds?.size && lockSlideId) {
        if (cleanParams.slideId && workerEntry.replacedSlideIds.has(String(cleanParams.slideId))) {
          cleanParams.slideId = lockSlideId;
        }
        if (cleanParams.replaceSlideId && workerEntry.replacedSlideIds.has(String(cleanParams.replaceSlideId))) {
          cleanParams.replaceSlideId = lockSlideId;
        }
        if (cleanParams.afterSlideId && workerEntry.replacedSlideIds.has(String(cleanParams.afterSlideId))) {
          cleanParams.afterSlideId = lockSlideId;
        }
      }

      const actId = `mcp_${this.nextActId++}`;
      const emitActivity = (extra) => {
        if (workerId && workerId !== "main" && workerSession && !workerSession.workers.has(workerId)) return;
        const evt = { type: "mcp:activity", id: actId, action, ...(workerId ? { threadId: workerId } : {}), at: new Date().toISOString(), ...extra };
        const target = targetClientId ? this._resolveClient(targetClientId) : null;
        if (target && target.ws.readyState === 1) {
          target.ws.send(JSON.stringify(evt));
        } else if (!targetClientId) {
          const active = this._getActiveClient();
          if (active && active.ws.readyState === 1) active.ws.send(JSON.stringify(evt));
          else this._broadcast(evt);
        }
      };

      const lockCheck = enforceSlideLock(action, cleanParams, lockSlideId);
      if (!lockCheck.allowed) {
        emitActivity({ status: "failed", error: lockCheck.error });
        return reply(403, { ok: false, error: lockCheck.error });
      }
      const params = lockCheck.params;

      const deadline = Date.now() + Number(timeoutMs || 45000);
      emitActivity({ status: "running" });
      try {
        let result;
        const targetClient = this._resolveClient(targetClientId);
        if (action === "insert_rich_slides") {
          const hostPlatform = params.hostPlatform || targetClient?.hostInfo?.platform || process.platform;
          const compiled = await buildSlidesBase64({ ...params, hostPlatform });
          if (workerEntry && workerEntry.status === "closed") {
            return reply(403, { ok: false, error: `Parallel slide worker "${workerId}" was closed.` });
          }
          const remaining = Math.max(5000, deadline - Date.now());
          const office = await this.invokeOfficeRpc(
            "insert_slides_base64",
            {
              base64: compiled.base64,
              formatting: params.formatting || "UseDestinationTheme",
              afterSlideId: params.afterSlideId || null,
              insertAtStart: Boolean(params.insertAtStart),
              replaceSlideId: params.replaceSlideId || null,
              slideCount: compiled.slideCount,
            },
            remaining,
            { clientId: targetClientId }
          );
          if (params.replaceSlideId && workerEntry?.kind === "slide" && office.insertedSlideIds?.[0]) {
            if (!workerEntry.replacedSlideIds) workerEntry.replacedSlideIds = new Set();
            workerEntry.replacedSlideIds.add(String(params.replaceSlideId));
            workerEntry.slideId = office.insertedSlideIds[0];
            this._emitWorkersState(workerSession);
          }
          result = { ...office, insertedSlideCount: compiled.slideCount, pptxBytes: compiled.byteLength, formatting: params.formatting || "UseDestinationTheme" };
        } else if (action === "inspect_slide_ooxml") {
          const exported = await this.invokeOfficeRpc("export_slide_base64", params, timeoutMs, { clientId: targetClientId });
          const parsed = await inspectSlideBase64(exported.base64);
          result = { slideId: exported.slideId, slideIndex: exported.slideIndex, totalSlides: exported.totalSlides, ...parsed };
        } else if (action === "add_image") {
          let base64 = params.base64;
          if (!base64 && params.path) {
            const absImg = path.resolve(String(params.path));
            if (!fs.existsSync(absImg) || !fs.statSync(absImg).isFile()) {
              throw new Error(`Image file not found: ${absImg}`);
            }
            base64 = fs.readFileSync(absImg).toString("base64");
          }
          if (!base64) throw new Error("add_image requires either `path` or `base64`.");
          result = await this.invokeOfficeRpc("add_image", { ...params, base64 }, timeoutMs, { clientId: targetClientId });
        } else {
          result = await this.invokeOfficeRpc(action, params, timeoutMs, { clientId: targetClientId });
        }
        const summary = summarizeRpcResult(action, result);
        emitActivity({ status: "completed", summary });
        return reply(200, { ok: true, result });
      } catch (err) {
        emitActivity({ status: "failed", error: err.message });
        return reply(500, { ok: false, error: err.message });
      }
    }
    reply(404, { ok: false, error: "Not Found" });
  }

  /**
   * Resolves a target PowerPoint client:
   * - When `targetClientId` is provided (paneId or raw ws id): strictly returns THAT presentation (never falls back to another open PPT!).
   * - When omitted: returns the active PowerPoint-hosted client.
   */
  _resolveClient(targetClientId = null) {
    if (targetClientId) {
      const bySession = this.deckSessions.get(targetClientId)?.client;
      if (bySession && bySession.ws.readyState === 1) return bySession;
      const byId = this.clients.get(targetClientId);
      if (byId && byId.ws.readyState === 1) return byId;
      return null;
    }
    return this._getActiveClient();
  }

  /**
   * Returns an active PowerPoint-hosted client. Explicitly ignores BrowserPreview
   * tabs (`hostedInPowerPoint === false`) so a browser preview never hijacks a live PowerPoint session.
   */
  _getActiveClient() {
    if (this.activeClientId) {
      const cur = this.clients.get(this.activeClientId);
      if (cur && cur.hostInfo?.hostedInPowerPoint === true && cur.ws.readyState === 1) return cur;
    }
    for (const c of this.clients.values()) {
      if (c.hostInfo?.hostedInPowerPoint === true && c.ws.readyState === 1) {
        this.activeClientId = c.id;
        return c;
      }
    }
    // Fallback for lightweight WS test clients that have not sent office:hello yet
    for (const c of this.clients.values()) {
      if (c.hostInfo === null && c.ws.readyState === 1) {
        this.activeClientId = c.id;
        return c;
      }
    }
    return null;
  }

  getPublicStatus(forClient = null, { strict = false } = {}) {
    const active = strict ? forClient : (forClient || this._getActiveClient());
    const session = active ? this.deckSessions.get(active.paneId) : null;
    const mainAcp = session?.workers.get("main")?.acp || this.acp;
    const connectedDecks = [...this.clients.values()]
      .filter((c) => c.ws.readyState === 1 && c.hostInfo?.hostedInPowerPoint !== false)
      .map((c) => ({
        clientId: c.paneId,
        socketId: c.id,
        title: c.deckTitle || null,
        platform: c.hostInfo?.platform || null,
        active: active?.id === c.id,
        connectedAt: c.connectedAt,
      }));
    return {
      bridgeVersion: PLUGIN_VERSION,
      httpsUrl: `https://localhost:${this.httpsPort}`,
      connectedClients: this.clients.size,
      connectedDecks,
      powerPointConnected: Boolean(active && active.hostInfo?.hostedInPowerPoint !== false),
      activeClient: active ? { id: active.id, paneId: active.paneId, hostInfo: active.hostInfo, connectedAt: active.connectedAt } : null,
      acp: mainAcp.getStatus(),
      maxParallelWorkers: this.maxParallelWorkers,
    };
  }

  invokeOfficeRpc(action, params = {}, timeoutMs = 45000, { clientId = null } = {}) {
    const client = this._resolveClient(clientId);
    if (!client || client.ws.readyState !== 1) {
      return Promise.reject(
        new Error(
          clientId
            ? `Target PowerPoint presentation (${clientId}) is disconnected.`
            : "No Microsoft PowerPoint sidebar is connected. Open Home -> PowerPoint Live -> Open Sidebar."
        )
      );
    }

    const session = this.deckSessions.get(client.paneId);
    const run = () => {
      const liveClient = session?.client || client;
      if (!liveClient || liveClient.ws.readyState !== 1) {
        return Promise.reject(new Error(`PowerPoint disconnected before "${action}".`));
      }
      const rpcId = `rpc_${this.nextRpcId++}`;
      return new Promise((resolve, reject) => {
        const timer = setTimeout(() => {
          this.pendingRpc.delete(rpcId);
          reject(new Error(`PowerPoint action "${action}" timed out after ${timeoutMs}ms.`));
        }, timeoutMs);
        this.pendingRpc.set(rpcId, { resolve, reject, timer, action, clientId: liveClient.id });
        try {
          liveClient.ws.send(JSON.stringify({ type: "office:request", rpcId, action, params }));
        } catch (err) {
          clearTimeout(timer);
          this.pendingRpc.delete(rpcId);
          reject(err);
        }
      });
    };

    const holder = session || client;
    const next = (holder.rpcChain || Promise.resolve()).then(run, run);
    holder.rpcChain = next.catch(() => {});
    return next;
  }

  _onWs(ws, req) {
    const id = `ppt_${crypto.randomBytes(6).toString("hex")}`;
    const url = safeParseUrl(req?.url || "/ws", `https://localhost:${this.httpsPort}`);
    const rawPane = url?.searchParams.get("paneId") || "";
    const explicitPaneId = VALID_PANE_ID.test(rawPane) ? rawPane : null;

    const client = {
      id,
      paneId: explicitPaneId || id,
      ws,
      hostInfo: null,
      deckTitle: "",
      rpcChain: Promise.resolve(),
      connectedAt: new Date().toISOString(),
    };
    this.clients.set(id, client);

    const { session, reattached } = this._getOrCreateDeckSession(client, explicitPaneId);
    const mainWorker = session.workers.get("main");
    const pendingPermissions = [];
    for (const w of session.workers.values()) {
      const list = w.acp?.getPendingPermissions?.() || [];
      for (const p of list) pendingPermissions.push({ ...p, threadId: w.threadId });
    }

    ws.send(
      JSON.stringify({
        type: "bridge:welcome",
        clientId: id,
        paneId: session.key,
        reattached,
        status: this.getPublicStatus(client),
        skillMods: this.publicSkillMods,
        threads: this._serializeWorkers(session),
        pendingPermissions,
      })
    );

    if (this.autoStartAcp && mainWorker?.acp && !mainWorker.acp.initialized) {
      mainWorker.acp.start().catch((err) => {
        this._sendToSession(session, { type: "acp:error", threadId: "main", code: err.code || "ACP_INIT_FAILED", message: err.message });
      });
    } else if (reattached && mainWorker?.acp) {
      this._sendToSession(session, { type: "acp:status", threadId: "main", status: mainWorker.acp.getStatus() });
    }

    ws.on("message", (raw) => {
      let msg;
      try { msg = JSON.parse(raw.toString("utf8")); } catch { return; }
      this._onWsMsg(client, session, msg).catch((err) => {
        if (!err?._turnErrorEmitted && !err?._staleTurn && ws.readyState === 1) {
          ws.send(JSON.stringify({ type: "chat:error", threadId: msg?.threadId || "main", message: err.message, code: err.code || "BRIDGE_ERROR" }));
        }
      });
    });

    ws.on("close", () => {
      this.clients.delete(id);
      for (const [rpcId, entry] of this.pendingRpc.entries()) {
        if (entry.clientId === id) {
          clearTimeout(entry.timer);
          this.pendingRpc.delete(rpcId);
          entry.reject(new Error(`PowerPoint disconnected during "${entry.action}".`));
        }
      }
      if (this.activeClientId === id) {
        this.activeClientId = null;
        this._getActiveClient();
      }
      if (session.client?.id === id) {
        session.client = null;
        if (session.explicitPaneId && this.sessionGraceMs > 0) {
          session.cleanupTimer = setTimeout(() => {
            if (!session.client) this._destroyDeckSession(session).catch(() => {});
          }, this.sessionGraceMs);
        } else {
          this._destroyDeckSession(session).catch(() => {});
        }
      }
      this._broadcastStatus();
    });
  }

  _getSessionWorker(session, threadId = "main") {
    const tid = String(threadId || "main");
    const w = session.workers.get(tid);
    if (!w) throw new Error(`Unknown worker thread "${tid}".`);
    return w;
  }

  async _onWsMsg(client, session, msg) {
    const markInteractiveActive = () => {
      if (client.hostInfo?.hostedInPowerPoint === true) this.activeClientId = client.id;
    };
    switch (msg.type) {
      case "office:hello": {
        const isInitialHello = client.hostInfo === null;
        client.hostInfo = msg.hostInfo || {};
        if (typeof msg.deckTitle === "string") {
          client.deckTitle = msg.deckTitle;
          session.deckTitle = msg.deckTitle;
        }
        if (client.hostInfo.hostedInPowerPoint === true) {
          if (isInitialHello || !this.activeClientId) this.activeClientId = client.id;
        } else if (this.activeClientId === client.id) {
          this.activeClientId = null;
          this._getActiveClient();
        }
        return this._broadcastStatus();
      }

      case "office:response": {
        const p = this.pendingRpc.get(msg.rpcId);
        if (!p) return;
        this.pendingRpc.delete(msg.rpcId);
        clearTimeout(p.timer);
        return msg.ok ? p.resolve(msg.result) : p.reject(new Error(msg.error || `Action "${p.action}" failed.`));
      }

      case "mods:set":
        if (Array.isArray(msg.enabledMods)) {
          session.enabledMods = msg.enabledMods.map((x) => String(x || "").trim()).filter(Boolean);
        }
        return;

      case "chat:send": {
        markInteractiveActive();
        const rawText = String(msg.text || "").trim();
        const validatedImages = validateAttachedImages(msg.images);
        if (!rawText && !validatedImages.length) return;
        const text = rawText || "Please inspect the attached image(s) and help me apply them to the active PowerPoint presentation.";
        if (Array.isArray(msg.enabledMods)) {
          session.enabledMods = msg.enabledMods.map((x) => String(x || "").trim()).filter(Boolean);
        }
        const worker = this._getSessionWorker(session, msg.threadId || "main");
        if (worker.kind === "slide" && (worker.status === "queued" || worker.status === "starting")) {
          throw new Error(`Slide worker "${worker.threadId}" is ${worker.status}; wait for it to finish its initial task before sending a follow-up.`);
        }
        if (!worker.acp) {
          worker.acp = this._createAcpForWorker(session.key, worker.threadId, worker.slideId || null);
          this._bindWorkerEvents(session, worker);
        }
        if (worker.acp.isMcpOnly) {
          throw new Error("Running in Universal MCP Bridge mode. Connect Claude Code, Codex, Cursor, Gemini CLI, or Antigravity to the `powerpoint-live` MCP server.");
        }
        if (worker.acp.getStatus?.().activeTurn) {
          throw new Error("Another turn is already in progress.");
        }
        if (!worker.acp.initialized || !worker.acp.sessionId) {
          await worker.acp.start();
        }
        const savedImages = this._saveSessionImages(session, validatedImages);
        const prompt = this._composePrompt({
          text,
          deckContext: msg.deckContext || null,
          enabledMods: Array.isArray(msg.enabledMods) ? msg.enabledMods : session.enabledMods,
          slideWorker: worker.kind === "slide" ? worker : null,
          savedImages,
        });
        const supportsInlineImages = worker.acp.promptCapabilities?.image !== false;
        const contentBlocks = [];
        if (supportsInlineImages) {
          for (const img of savedImages) {
            contentBlocks.push({ type: "image", mimeType: img.mimeType, data: img.data });
          }
        }
        contentBlocks.push({ type: "text", text: prompt });
        return worker.acp.prompt(contentBlocks);
      }

      case "chat:cancel": {
        const worker = session.workers.get(msg.threadId || "main");
        return worker?.acp?.cancelTurn();
      }

      case "session:new": {
        markInteractiveActive();
        const worker = this._getSessionWorker(session, msg.threadId || "main");
        if (!worker.acp) return;
        try {
          return await (worker.acp.initialized ? worker.acp.newSession(this.cwd) : worker.acp.start());
        } catch (err) {
          if (worker.status !== "closed") {
            worker.status = "error";
            worker.error = err.message;
            this._emitWorkersState(session);
            if (worker.kind === "slide") this._pumpSlideWorkers(session);
          }
          throw err;
        }
      }

      case "session:reconnect": {
        const worker = this._getSessionWorker(session, msg.threadId || "main");
        if (!worker.acp) return;
        return worker.acp.start({ force: true });
      }

      case "session:set_config": {
        if (!msg.configId || msg.value === undefined) return;
        session.preferredConfig[msg.configId] = msg.value;
        const worker = this._getSessionWorker(session, msg.threadId || "main");
        if (!worker.acp || !worker.acp.initialized) return;
        return worker.acp.setConfigOption(msg.configId, msg.value);
      }

      case "permission:respond": {
        if (msg.threadId) {
          const worker = session.workers.get(String(msg.threadId));
          return Boolean(worker?.acp?.respondPermission(msg.requestId, msg.optionId));
        }
        for (const w of session.workers.values()) {
          if (w.acp?.respondPermission(msg.requestId, msg.optionId)) return true;
        }
        return false;
      }

      case "worker:spawn": {
        markInteractiveActive();
        const rawTasks = Array.isArray(msg.tasks) ? msg.tasks : msg.task ? [msg.task] : [];
        if (!rawTasks.length) throw new Error("worker:spawn requires at least one slide task.");
        if (Array.isArray(msg.enabledMods)) {
          session.enabledMods = msg.enabledMods.map((x) => String(x || "").trim()).filter(Boolean);
        }

        // Pass 1: Atomic validation (no partial worker leaks, no duplicate concurrent slideId workers)
        const existingSlideIds = new Set(
          [...session.workers.values()]
            .filter((w) => w.kind === "slide" && w.status !== "closed" && w.slideId)
            .map((w) => w.slideId)
        );
        const batchSlideIds = new Set();
        const validated = [];
        for (const t of rawTasks) {
          const comment = String(t?.comment || "").trim();
          const slideId = String(t?.slideId || "").trim();
          if (!comment) continue;
          if (!slideId) throw new Error("Each parallel slide worker requires an immutable `slideId`.");
          if (batchSlideIds.has(slideId)) {
            throw new Error(`Duplicate parallel task for slideId "${slideId}" in the same batch.`);
          }
          if (existingSlideIds.has(slideId)) {
            throw new Error(`Slide "${slideId}" already has an open parallel worker; close it or follow up inside its tab.`);
          }
          batchSlideIds.add(slideId);
          validated.push({
            slideId,
            slideIndex: Number(t.slideIndex || 0) || null,
            slideTitle: String(t.slideTitle || "").slice(0, 80),
            comment,
          });
        }
        if (!validated.length) throw new Error("No valid slide comments to spawn.");

        // Pass 2: Commit validated tasks atomically
        const created = [];
        for (const t of validated) {
          const threadId = `slide_${this.nextWorkerSeq++}`;
          const worker = {
            threadId,
            kind: "slide",
            slideId: t.slideId,
            replacedSlideIds: new Set(),
            slideIndex: t.slideIndex,
            slideTitle: t.slideTitle,
            comment: t.comment,
            enabledMods: Array.isArray(msg.enabledMods) ? [...msg.enabledMods] : session.enabledMods ? [...session.enabledMods] : null,
            status: "queued",
            error: null,
            acp: null,
            _bound: false,
            createdAt: new Date().toISOString(),
          };
          session.workers.set(threadId, worker);
          session.pendingSlideQueue.push(threadId);
          created.push(threadId);
        }
        this._emitWorkersState(session);
        this._pumpSlideWorkers(session);
        return { spawned: created };
      }

      case "worker:close": {
        const tid = String(msg.threadId || "");
        if (!tid || tid === "main") return;
        const worker = session.workers.get(tid);
        if (!worker) return;
        worker.status = "closed";
        session.pendingSlideQueue = session.pendingSlideQueue.filter((x) => x !== tid);
        session.workers.delete(tid);
        if (worker.acp) await worker.acp.stop().catch(() => {});
        this._emitWorkersState(session);
        this._pumpSlideWorkers(session);
        return;
      }
    }
  }

  _broadcastStatus() {
    for (const c of this.clients.values()) {
      if (c.ws.readyState === 1) {
        c.ws.send(JSON.stringify({ type: "bridge:status", status: this.getPublicStatus(c) }));
      }
    }
  }

  _broadcast(payload) {
    const data = JSON.stringify(payload);
    for (const c of this.clients.values()) {
      if (c.ws.readyState === 1) c.ws.send(data);
    }
  }
}
