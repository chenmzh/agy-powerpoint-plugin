import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import https from "node:https";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { WebSocketServer } from "ws";
import { AgyAcpClient } from "./acp-client.mjs";
import { isAllowedOrigin, resolveSafeStaticPath, safeTokenEqual } from "./core.mjs";
import { buildSlidesBase64, inspectSlideBase64 } from "./pptx-builder.mjs";
import {
  DEFAULT_HTTPS_PORT,
  PLUGIN_VERSION,
  removeBridgeStateIfOwned,
  resolveCertFiles,
  writeBridgeState,
} from "./state.mjs";

const PUBLIC_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "addin", "public");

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

    this.controlToken = crypto.randomBytes(32).toString("hex");
    this.uiSessionToken = crypto.randomBytes(24).toString("hex");

    this.httpsServers = [];
    this.wss = null;
    this.controlServer = null;
    this.boundControlPort = null;
    this.staticCache = new Map();

    this.clients = new Map();
    this.activeClientId = null;
    this.pendingRpc = new Map();
    this.nextRpcId = 1;
    this.nextActId = 1;

    this.acp = options.acpClient || new AgyAcpClient({
      cwd: this.cwd,
      backend: options.backend,
      acpCommand: options.acpCommand,
      acpArgs: options.acpArgs,
      agent: options.agent,
    });
    for (const [ev, map] of ACP_FORWARD) {
      this.acp.on(ev, (payload) => this._broadcast(map(payload)));
    }
    this.acp.on("exit", (p) => this._broadcast({ type: "acp:exit", ...p, status: this.acp.getStatus() }));
  }

  async start() {
    const tls = this.certOverride || this._loadCerts();
    this._primeStaticCache();

    this.wss = new WebSocketServer({ noServer: true });
    this.wss.on("connection", (ws) => this._onWs(ws));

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

    if (this.autoStartAcp) {
      this.acp.start().catch((err) => {
        this._broadcast({ type: "acp:error", code: err.code || "ACP_INIT_FAILED", message: err.message });
      });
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
    await this.acp.stop();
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
      const { action, params = {}, timeoutMs = 45000 } = await readJsonBody(req);
      if (!action || typeof action !== "string") return reply(400, { ok: false, error: "Missing `action`." });
      if (action === "get_status") return reply(200, { ok: true, result: this.getPublicStatus() });
      const actId = `mcp_${this.nextActId++}`;
      const deadline = Date.now() + Number(timeoutMs || 45000);
      this._broadcast({ type: "mcp:activity", id: actId, action, status: "running", at: new Date().toISOString() });
      try {
        let result;
        if (action === "insert_rich_slides") {
          const hostPlatform = params.hostPlatform || this._getActiveClient()?.hostInfo?.platform || process.platform;
          const compiled = await buildSlidesBase64({ ...params, hostPlatform });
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
            remaining
          );
          result = { ...office, insertedSlideCount: compiled.slideCount, pptxBytes: compiled.byteLength, formatting: params.formatting || "UseDestinationTheme" };
        } else if (action === "inspect_slide_ooxml") {
          const exported = await this.invokeOfficeRpc("export_slide_base64", params, timeoutMs);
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
          result = await this.invokeOfficeRpc("add_image", { ...params, base64 }, timeoutMs);
        } else {
          result = await this.invokeOfficeRpc(action, params, timeoutMs);
        }
        const summary = summarizeRpcResult(action, result);
        this._broadcast({ type: "mcp:activity", id: actId, action, status: "completed", summary, at: new Date().toISOString() });
        return reply(200, { ok: true, result });
      } catch (err) {
        this._broadcast({ type: "mcp:activity", id: actId, action, status: "failed", error: err.message, at: new Date().toISOString() });
        return reply(500, { ok: false, error: err.message });
      }
    }
    reply(404, { ok: false, error: "Not Found" });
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

  getPublicStatus() {
    const active = this._getActiveClient();
    return {
      bridgeVersion: PLUGIN_VERSION,
      httpsUrl: `https://localhost:${this.httpsPort}`,
      connectedClients: this.clients.size,
      powerPointConnected: Boolean(active),
      activeClient: active ? { id: active.id, hostInfo: active.hostInfo, connectedAt: active.connectedAt } : null,
      acp: this.acp.getStatus(),
    };
  }

  invokeOfficeRpc(action, params = {}, timeoutMs = 45000) {
    const client = this._getActiveClient();
    if (!client || client.ws.readyState !== 1) {
      return Promise.reject(new Error("No Microsoft PowerPoint sidebar is connected. Open Home -> PowerPoint Live -> Open Sidebar."));
    }
    const rpcId = `rpc_${this.nextRpcId++}`;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pendingRpc.delete(rpcId);
        reject(new Error(`PowerPoint action "${action}" timed out after ${timeoutMs}ms.`));
      }, timeoutMs);
      this.pendingRpc.set(rpcId, { resolve, reject, timer, action, clientId: client.id });
      client.ws.send(JSON.stringify({ type: "office:request", rpcId, action, params }));
    });
  }

  _onWs(ws) {
    const id = `ppt_${crypto.randomBytes(6).toString("hex")}`;
    const client = { id, ws, hostInfo: null, connectedAt: new Date().toISOString() };
    this.clients.set(id, client);
    ws.send(JSON.stringify({ type: "bridge:welcome", clientId: id, status: this.getPublicStatus() }));

    ws.on("message", (raw) => {
      let msg;
      try { msg = JSON.parse(raw.toString("utf8")); } catch { return; }
      this._onWsMsg(client, msg).catch((err) => {
        if (ws.readyState === 1) ws.send(JSON.stringify({ type: "chat:error", message: err.message, code: err.code || "BRIDGE_ERROR" }));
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
      this._broadcast({ type: "bridge:status", status: this.getPublicStatus() });
    });
  }

  async _onWsMsg(client, msg) {
    if (client.hostInfo?.hostedInPowerPoint === true) {
      this.activeClientId = client.id;
    }
    switch (msg.type) {
      case "office:hello":
        client.hostInfo = msg.hostInfo || {};
        if (client.hostInfo.hostedInPowerPoint === true) {
          this.activeClientId = client.id;
        } else if (this.activeClientId === client.id) {
          this.activeClientId = null;
          this._getActiveClient();
        }
        return this._broadcast({ type: "bridge:status", status: this.getPublicStatus() });
      case "office:response": {
        const p = this.pendingRpc.get(msg.rpcId);
        if (!p) return;
        this.pendingRpc.delete(msg.rpcId);
        clearTimeout(p.timer);
        return msg.ok ? p.resolve(msg.result) : p.reject(new Error(msg.error || `Action "${p.action}" failed.`));
      }
      case "chat:send": {
        const text = String(msg.text || "").trim();
        if (!text) return;
        const prompt = msg.deckContext
          ? `[Live PowerPoint Context]\n\`\`\`json\n${JSON.stringify(msg.deckContext, null, 2)}\n\`\`\`\n\n[User Request]\n${text}`
          : text;
        return this.acp.prompt([{ type: "text", text: prompt }]);
      }
      case "chat:cancel": return this.acp.cancelTurn();
      case "session:new": return this.acp.initialized ? this.acp.newSession(this.cwd) : this.acp.start();
      case "session:reconnect": return this.acp.start({ force: true });
      case "session:set_config":
        if (msg.configId && msg.value !== undefined) return this.acp.setConfigOption(msg.configId, msg.value);
        return;
      case "permission:respond": return this.acp.respondPermission(msg.requestId, msg.optionId);
    }
  }

  _broadcast(payload) {
    const data = JSON.stringify(payload);
    for (const c of this.clients.values()) {
      if (c.ws.readyState === 1) c.ws.send(data);
    }
  }
}
