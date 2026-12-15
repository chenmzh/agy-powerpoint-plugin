#!/usr/bin/env node
/**
 * PowerPoint Live — Zero-dependency Cross-Platform MCP Server (stdio JSON-RPC 2.0)
 * Uses Keep-Alive loopback HTTP + (mtimeMs, size)-cached bridge state with
 * transparent single-retry reconnect if the Bridge restarts.
 */
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import readline from "node:readline";

const SERVER_INFO = { name: "powerpoint-live-office", version: "1.0.0" };
const AGENT = new http.Agent({ keepAlive: true, maxSockets: 4 });

const S = (description, extra = {}) => ({ type: "string", description, ...extra });
const N = (description, extra = {}) => ({ type: "number", description, ...extra });
const I = (description, extra = {}) => ({ type: "integer", description, ...extra });
const B = (description) => ({ type: "boolean", description });
const tool = (name, action, description, properties = {}, required = [], hints = {}) => ({
  name,
  action,
  def: {
    name,
    description,
    annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false, ...hints },
    inputSchema: {
      type: "object",
      properties: {
        ...properties,
        clientId: S("Optional target presentation clientId when multiple PowerPoint decks are open (see ppt_get_status.connectedDecks)."),
      },
      ...(required.length ? { required } : {}),
      additionalProperties: false,
    },
  },
});

const RO = { readOnlyHint: true, idempotentHint: true };
const REGISTRY = [
  tool("ppt_get_status", "get_status", "Check Bridge and PowerPoint connection status, OS, host version, and supported PowerPointApi sets.", {}, [], RO),
  tool("ppt_get_deck_overview", "get_deck_overview", "Inspect the open presentation: slide count, IDs, titles, text previews, and selected slide ID(s).", { maxPreviewChars: I("Max preview chars per slide (default 240).", { minimum: 40, maximum: 2000 }) }, [], RO),
  tool("ppt_get_slide_detail", "get_slide_detail", "Read every shape on a target slide (defaults to selected slide): shapeId, name, type, geometry (pt), text, font, native table matrix (`table`), and grouped child shapes (`children`).", { slideId: S("Exact slide ID; omit for active slide."), slideIndex: I("Optional 1-based slide index.", { minimum: 1 }) }, [], RO),
  tool("ppt_get_selection", "get_selection", "Inspect what the user currently selected in PowerPoint: selectedSlideIds, selectedShapes (with shapeId, name, type, geometry in pt), and selectedText.", {}, [], RO),
  tool(
    "ppt_get_slide_image",
    "get_slide_image",
    "Render a live PNG screenshot of a target slide (defaults to active slide) and return it as a multimodal image for visual self-check (overflow, alignment, contrast). Requires PowerPointApi 1.8+.",
    { slideId: S("Target slide ID; omit for active slide."), slideIndex: I("1-based slide index.", { minimum: 1 }), height: I("Output height in px (default 720).", { minimum: 120, maximum: 2160 }), width: I("Optional output width in px (overrides height).", { minimum: 160, maximum: 3840 }) },
    [],
    RO
  ),
  tool(
    "ppt_inspect_slide_ooxml",
    "inspect_slide_ooxml",
    "Deep-inspect a slide's native OOXML via PowerPointApi 1.8 exportAsBase64: returns exact slideSize (pt/in/aspectRatio), corporate theme colors & major/minor fonts, speaker notes text, and native chart data series.",
    { slideId: S("Target slide ID; omit for active slide."), slideIndex: I("1-based slide index.", { minimum: 1 }) },
    [],
    RO
  ),
  tool(
    "ppt_read_table",
    "read_table",
    "Read native PowerPoint table(s) on a slide (defaults to active slide) returning rowCount, columnCount, and a 2D `rows` matrix (merged shadow cells are `null`).",
    { slideId: S("Target slide ID; omit for active slide."), slideIndex: I("Optional 1-based slide index.", { minimum: 1 }), shapeId: S("Optional specific table shapeId; omit to read all tables on the slide.") },
    [],
    RO
  ),
  tool(
    "ppt_update_table_cells",
    "update_table_cells",
    "Batch-update cell text in an existing native PowerPoint table (top-level or inside a group) by shapeId using 0-based (row, col) coordinates.",
    {
      slideId: S("Target slide ID (omit for active slide)."),
      slideIndex: I("1-based slide index.", { minimum: 1 }),
      shapeId: S("Exact table shapeId from ppt_get_slide_detail or ppt_read_table."),
      updates: {
        type: "array",
        minItems: 1,
        description: "List of cell updates (0-based row and col).",
        items: {
          type: "object",
          required: ["row", "col", "text"],
          properties: { row: I("0-based row index.", { minimum: 0 }), col: I("0-based column index.", { minimum: 0 }), text: S("New cell text.") },
          additionalProperties: false,
        },
      },
    },
    ["shapeId", "updates"],
    { idempotentHint: true }
  ),
  tool(
    "ppt_add_table",
    "add_table",
    "Add a new native editable PowerPoint table onto an existing slide with 2D string cell values and optional geometry (in points).",
    {
      slideId: S("Target slide ID (omit for active slide)."),
      slideIndex: I("1-based slide index.", { minimum: 1 }),
      rows: { type: "array", minItems: 1, description: "2D array of cell strings (row 0 = header row).", items: { type: "array", items: { type: "string" } } },
      rowCount: I("Optional explicit row count (defaults to rows.length).", { minimum: 1 }),
      columnCount: I("Optional explicit column count (defaults to rows[0].length).", { minimum: 1 }),
      left: N("Optional X position in points."),
      top: N("Optional Y position in points."),
      width: N("Optional width in points."),
      height: N("Optional height in points."),
    },
    ["rows"]
  ),
  tool("ppt_get_masters", "get_masters", "List available Slide Masters and Layout IDs in the active presentation.", {}, [], RO),
  tool(
    "ppt_update_shape_text",
    "update_shape_text",
    "Surgically replace full text and optional uniform font styling on an existing shape (top-level or inside a group) by shapeId. For partial bold/color runs without clobbering existing formatting, use ppt_format_text_range.",
    { slideId: S("Target slide ID (omit for active slide)."), slideIndex: I("1-based slide index.", { minimum: 1 }), shapeId: S("Exact shape ID."), text: S("New text content."), fontSize: N("Font size in pt."), bold: B("Bold."), italic: B("Italic."), underline: B("Underline."), color: S("Hex color e.g. #1F2937."), fontName: S("Font family.") },
    ["shapeId", "text"],
    { idempotentHint: true }
  ),
  tool(
    "ppt_format_text_range",
    "format_text_range",
    "Format a specific substring run (start, length) or full text frame on an existing shape (top-level or grouped) without destroying surrounding run styles: supports bold/italic/underline/color/fontSize/fontName, substring replaceText, horizontal/vertical alignment, and bullet toggle.",
    {
      slideId: S("Target slide ID (omit for active slide)."),
      slideIndex: I("1-based slide index.", { minimum: 1 }),
      shapeId: S("Exact shape ID."),
      start: I("Optional 0-based character start index for partial run formatting.", { minimum: 0 }),
      length: I("Optional character length for partial run formatting.", { minimum: 1 }),
      replaceText: S("Optional replacement text for the selected range."),
      fontSize: N("Font size in pt."),
      bold: B("Bold."),
      italic: B("Italic."),
      underline: B("Underline."),
      color: S("Hex color e.g. #D68438."),
      fontName: S("Font family."),
      horizontalAlignment: S("Paragraph horizontal alignment.", { enum: ["left", "center", "right", "justify"] }),
      verticalAlignment: S("Text frame vertical alignment.", { enum: ["top", "middle", "bottom"] }),
      bulletVisible: B("Toggle bullet list visibility on the paragraph."),
    },
    ["shapeId"],
    { idempotentHint: true }
  ),
  tool(
    "ppt_update_shape_geometry",
    "update_shape_geometry",
    "Move or resize an existing shape (top-level or grouped) in PowerPoint points (1 in = 72 pt; 16:9 is 960x540 pt).",
    { slideId: S("Target slide ID."), slideIndex: I("1-based slide index.", { minimum: 1 }), shapeId: S("Exact shape ID."), left: N("X in pt."), top: N("Y in pt."), width: N("Width in pt."), height: N("Height in pt.") },
    ["shapeId"],
    { idempotentHint: true }
  ),
  tool(
    "ppt_update_shape_style",
    "update_shape_style",
    "Modify fill color/transparency/no-fill, border color/weight/dashStyle/transparency/visibility, or rotation (PowerPointApi 1.10+) in place on an existing shape (top-level or grouped).",
    {
      slideId: S("Target slide ID (omit for active slide)."),
      slideIndex: I("1-based slide index.", { minimum: 1 }),
      shapeId: S("Exact shape ID."),
      fillColor: S("Hex fill color e.g. #151517."),
      fillClear: B("Set true to remove fill (transparent)."),
      fillTransparency: N("Fill transparency (0..1 or 0..100%)."),
      lineVisible: B("Show or hide border line."),
      lineColor: S("Hex border color."),
      lineWeight: N("Border thickness in pt."),
      lineTransparency: N("Border transparency (0..1 or 0..100%)."),
      lineDashStyle: S("Dash style.", { enum: ["solid", "dash", "dot", "dashDot", "longDash", "longDashDot"] }),
      rotation: N("Clockwise rotation in degrees (PowerPointApi 1.10+)."),
    },
    ["shapeId"],
    { idempotentHint: true }
  ),
  tool(
    "ppt_set_shape_zorder",
    "set_shape_zorder",
    "Change a shape's z-order layering on a slide (bringToFront, sendToBack, bringForward, sendBackward). Requires PowerPointApi 1.8+.",
    {
      slideId: S("Target slide ID (omit for active slide)."),
      slideIndex: I("1-based slide index.", { minimum: 1 }),
      shapeId: S("Exact shape ID."),
      position: S("Target z-order action.", { enum: ["bringToFront", "sendToBack", "bringForward", "sendBackward"] }),
    },
    ["shapeId", "position"],
    { idempotentHint: true }
  ),
  tool(
    "ppt_add_textbox",
    "add_textbox",
    "Add a native editable text box onto a slide at explicit coordinates (pt).",
    { slideId: S("Target slide ID."), slideIndex: I("1-based slide index.", { minimum: 1 }), text: S("Text content."), left: N("X in pt."), top: N("Y in pt."), width: N("Width in pt."), height: N("Height in pt."), fontSize: N("Font size in pt."), bold: B("Bold."), italic: B("Italic."), color: S("Hex font color."), fontName: S("Font family."), fillColor: S("Optional hex fill.") },
    ["text", "left", "top", "width", "height"]
  ),
  tool(
    "ppt_add_shape",
    "add_shape",
    "Add a native geometric shape (Rectangle, RoundRectangle, Ellipse, RightArrow, etc.) onto a slide in points.",
    { slideId: S("Target slide ID."), slideIndex: I("1-based slide index.", { minimum: 1 }), shapeType: S("Geometric shape type."), left: N("X in pt."), top: N("Y in pt."), width: N("Width in pt."), height: N("Height in pt."), text: S("Optional inner text."), fillColor: S("Hex fill."), lineColor: S("Hex border."), textColor: S("Hex text color."), fontSize: N("Font size in pt."), bold: B("Bold.") },
    ["shapeType", "left", "top", "width", "height"]
  ),
  tool(
    "ppt_add_line",
    "add_line",
    "Add a native connector line (straight, elbow, or curve) onto an existing slide in points.",
    {
      slideId: S("Target slide ID."),
      slideIndex: I("1-based slide index.", { minimum: 1 }),
      connectorType: S("Connector type (default straight).", { enum: ["straight", "elbow", "curve"] }),
      left: N("Start X in pt."),
      top: N("Start Y in pt."),
      width: N("Horizontal span in pt."),
      height: N("Vertical span in pt."),
      lineColor: S("Hex line color."),
      lineWeight: N("Line thickness in pt."),
      lineDashStyle: S("Dash style.", { enum: ["solid", "dash", "dot", "dashDot", "longDash"] }),
    },
    ["left", "top", "width", "height"]
  ),
  tool(
    "ppt_add_image",
    "add_image",
    "Insert a local image file (`path`) or Base64 image (`base64`) directly onto an existing slide in points via Office Common API (compatible across Windows/macOS/Web).",
    {
      slideId: S("Target slide ID (omit for active slide)."),
      slideIndex: I("1-based slide index.", { minimum: 1 }),
      path: S("Local absolute path to PNG/JPG image file (read by local Bridge)."),
      base64: S("Raw Base64 (or data URI) image string when not using `path`."),
      left: N("Optional X position in pt."),
      top: N("Optional Y position in pt."),
      width: N("Optional width in pt."),
      height: N("Optional height in pt."),
    },
    []
  ),
  tool(
    "ppt_delete_shape",
    "delete_shape",
    "Delete a specific shape (top-level or grouped) by shapeId from a slide.",
    { slideId: S("Target slide ID."), slideIndex: I("1-based slide index.", { minimum: 1 }), shapeId: S("Exact shape ID.") },
    ["shapeId"],
    { destructiveHint: true, idempotentHint: true }
  ),
  tool(
    "ppt_group_shapes",
    "group_shapes",
    "Group two or more shapes into a native PowerPoint Group (operation='group', shapeIds[]) or ungroup an existing Group shape (top-level or nested, operation='ungroup', shapeId). Requires PowerPointApi 1.8+ (Microsoft 365).",
    {
      operation: S("Group operation.", { enum: ["group", "ungroup"] }),
      slideId: S("Target slide ID (defaults to active slide)."),
      slideIndex: I("1-based slide index.", { minimum: 1 }),
      shapeIds: { type: "array", items: S("Shape ID"), minItems: 2, description: "At least 2 shape IDs to group (for operation='group')." },
      name: S("Optional group name (for operation='group')."),
      shapeId: S("Exact Group shape ID (for operation='ungroup')."),
    },
    ["operation"]
  ),
  tool(
    "ppt_manage_slide",
    "manage_slide",
    "Add a slide (using master/layout), duplicate an existing slide losslessly (PowerPointApi 1.8), apply a master layout (apply_layout), select, move/reorder, or delete a slide.",
    {
      operation: S("Slide action.", { enum: ["add", "delete", "move", "select", "duplicate", "apply_layout"] }),
      slideId: S("Target slide ID (omit with slideIndex or to use active slide)."),
      slideIndex: I("1-based target slide index.", { minimum: 1 }),
      slideMasterId: S("Master ID for add."),
      layoutId: S("Layout ID for add or apply_layout."),
      targetIndex: I("1-based destination index for move.", { minimum: 1 }),
    },
    ["operation"],
    { destructiveHint: true }
  ),
  tool(
    "ppt_insert_rich_slides",
    "insert_rich_slides",
    "Compile native editable .pptx slides (presets: title, content, two-column, kpi-grid, comparison, chart-with-takeaways, table, custom blank canvas; native <p:grpSp> groups via kind:'group', linear/radial OOXML gradients, multi-run rich text, rounded/cropped images, shadows, rotation, native tables, charts & speaker notes) and insert via insertSlidesFromBase64. NOTE: `elements` coordinates (x,y,w,h) use INCHES (13.333x7.5 for 16:9), unlike live edit tools which use POINTS.",
    {
      title: S("Optional presentation metadata title."),
      aspectRatio: S("Aspect ratio (default 16:9).", { enum: ["16:9", "4:3"] }),
      formatting: S("Formatting mode (default UseDestinationTheme).", { enum: ["UseDestinationTheme", "KeepSourceFormatting"] }),
      afterSlideId: S("Insert after this slideId (omit for active slide)."),
      insertAtStart: B("Insert before slide 1 (ignores afterSlideId/selection)."),
      replaceSlideId: S("Optional slideId to replace in place (inserts after it then deletes the original slide)."),
      theme: { type: "object", properties: { fontFace: S("Font"), accentColor: S("Hex"), titleColor: S("Hex"), bodyColor: S("Hex") } },
      slides: {
        type: "array",
        minItems: 1,
        items: {
          type: "object",
          properties: {
            layoutPreset: S("Layout preset.", { enum: ["title", "content", "two-column", "kpi-grid", "comparison", "chart-with-takeaways", "table", "custom"] }),
            kicker: S("Kicker."), title: S("Title."), subtitle: S("Subtitle."), footer: S("Footer."), notes: S("Speaker notes."), background: S("Optional hex background."), backgroundGradient: { type: "object", description: "Optional OOXML gradient background { type: 'linear'|'radial', angle, fillToRect?: {l,t,r,b}, stops: [{ pos (0..100), color, transparency (0..100) }] }." }, takeawaysTitle: S("Side panel heading."),
            bullets: { type: "array", items: { oneOf: [{ type: "string" }, { type: "object", properties: { heading: S("Heading"), text: S("Text"), bold: B("Bold") } }] } },
            columns: { type: "array", items: { type: "object", properties: { title: S("Title"), text: S("Text"), bullets: { type: "array", items: { type: "string" } } } } },
            cards: { type: "array", items: { type: "object", properties: { label: S("Label"), value: S("Value"), delta: S("Delta"), note: S("Note") } } },
            table: { type: "object", properties: { headers: { type: "array", items: { type: "string" } }, rows: { type: "array", items: { type: "array", items: { type: "string" } } }, boldFirstColumn: B("Bold col 1") } },
            chart: { type: "object", properties: { type: S("Chart type", { enum: ["bar", "line", "pie", "doughnut", "area"] }), title: S("Title"), labels: { type: "array", items: { type: "string" } }, showValue: B("Show values"), series: { type: "array", items: { type: "object", properties: { name: S("Name"), values: { type: "array", items: { type: "number" } } } } } } },
            elements: { type: "array", description: "Freeform elements in INCHES (13.333x7.5): kind='shape'|'text'|'image'|'table'|'chart'|'group'. Scales: transparency & gradient pos 0..100; crop 0..1; borderRadius & cornerRadiusRatio 0..0.5; shadow.opacity 0..1.", items: { type: "object" } },
          },
        },
      },
    },
    ["slides"]
  ),
];

const TOOL_DEFS = REGISTRY.map((r) => r.def);
const ACTION_BY_TOOL = Object.fromEntries(REGISTRY.map((r) => [r.name, r.action]));

let cachedState = null;

function getBridgeStatePath() {
  return process.env.POWERPOINT_LIVE_STATE_FILE || path.join(process.env.POWERPOINT_LIVE_DATA_DIR || path.join(os.homedir(), ".powerpoint-live"), "bridge.json");
}

function loadBridgeState(forceReload = false) {
  const filePath = getBridgeStatePath();
  let stat;
  try { stat = fs.statSync(filePath); } catch {
    cachedState = null;
    throw new Error(`PowerPoint Live Bridge is not running (${filePath} not found). Start it with \`npm start\`.`);
  }
  if (!forceReload && cachedState && cachedState.path === filePath && cachedState.mtimeMs === stat.mtimeMs && cachedState.size === stat.size) {
    return cachedState.data;
  }
  const parsed = JSON.parse(fs.readFileSync(filePath, "utf8"));
  if (!parsed.controlUrl || !parsed.token) throw new Error("Incomplete bridge.json state.");
  const url = new URL("/rpc", parsed.controlUrl);
  const data = { hostname: url.hostname, port: url.port, pathname: url.pathname, controlUrl: parsed.controlUrl, token: parsed.token };
  cachedState = { path: filePath, mtimeMs: stat.mtimeMs, size: stat.size, data };
  return data;
}

function sendRpcOnce(state, body, extraHeaders = {}) {
  return new Promise((resolve, reject) => {
    const req = http.request(
      {
        agent: AGENT,
        hostname: state.hostname,
        port: state.port,
        path: state.pathname,
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Content-Length": Buffer.byteLength(body),
          Authorization: `Bearer ${state.token}`,
          ...extraHeaders,
        },
        timeout: 90000,
      },
      (res) => {
        const chunks = [];
        res.on("data", (c) => chunks.push(c));
        res.on("end", () => {
          const text = Buffer.concat(chunks).toString("utf8");
          let parsed;
          try { parsed = JSON.parse(text); } catch {
            return reject(Object.assign(new Error(`Bridge returned invalid JSON (HTTP ${res.statusCode})`), { statusCode: res.statusCode }));
          }
          if (!parsed.ok) return reject(Object.assign(new Error(parsed.error || `RPC failed (${res.statusCode})`), { statusCode: res.statusCode }));
          resolve(parsed.result);
        });
      }
    );
    req.on("timeout", () => req.destroy(new Error("Timed out waiting for Bridge response.")));
    req.on("error", reject);
    req.write(body);
    req.end();
  });
}

async function postControlRpc(action, rawParams = {}) {
  const params = rawParams && typeof rawParams === "object" ? { ...rawParams } : {};
  const explicitClientId = typeof params.clientId === "string" && params.clientId.trim() ? params.clientId.trim() : null;
  if ("clientId" in params) delete params.clientId;
  const pinnedClientId = (process.env.PPT_LIVE_CLIENT_ID || "").trim() || null;
  if (pinnedClientId && explicitClientId && explicitClientId !== pinnedClientId) {
    throw new Error(`This PowerPoint session is pinned to clientId "${pinnedClientId}"; refusing cross-deck access to "${explicitClientId}".`);
  }
  const clientId = pinnedClientId || explicitClientId || null;
  const workerId = (process.env.PPT_LIVE_WORKER_ID || "").trim() || null;
  const lockSlideId = (process.env.PPT_LIVE_LOCK_SLIDE_ID || "").trim() || null;
  const meta = {
    ...(clientId ? { clientId } : {}),
    ...(workerId ? { workerId } : {}),
    ...(lockSlideId ? { lockSlideId } : {}),
  };
  const extraHeaders = {
    ...(clientId ? { "X-PPT-Client-Id": clientId } : {}),
    ...(workerId ? { "X-PPT-Worker-Id": workerId } : {}),
    ...(lockSlideId ? { "X-PPT-Lock-Slide-Id": lockSlideId } : {}),
  };
  const body = JSON.stringify(Object.keys(meta).length ? { action, params, meta } : { action, params });
  let state = loadBridgeState(false);
  try {
    return await sendRpcOnce(state, body, extraHeaders);
  } catch (err) {
    // Bridge may have restarted on a new port/token; reload bridge.json and retry once.
    if (err.statusCode === 401 || err.code === "ECONNREFUSED" || err.code === "ECONNRESET") {
      cachedState = null;
      state = loadBridgeState(true);
      return sendRpcOnce(state, body, extraHeaders);
    }
    // Preserve clean Bridge/Office error messages when Bridge was actually reached (HTTP 4xx/5xx)
    if (err.statusCode) throw err;
    throw new Error(`Could not reach PowerPoint Live Bridge at ${state.controlUrl}: ${err.message}`);
  }
}

const send = (msg) => process.stdout.write(JSON.stringify(msg) + "\n");

async function handle(msg) {
  if (msg.id === undefined || msg.id === null) return;
  try {
    if (msg.method === "initialize") {
      return send({ jsonrpc: "2.0", id: msg.id, result: { protocolVersion: msg.params?.protocolVersion || "2025-03-26", capabilities: { tools: { listChanged: false } }, serverInfo: SERVER_INFO } });
    }
    if (msg.method === "ping") return send({ jsonrpc: "2.0", id: msg.id, result: {} });
    if (msg.method === "tools/list") return send({ jsonrpc: "2.0", id: msg.id, result: { tools: TOOL_DEFS } });
    if (msg.method === "tools/call") {
      const action = ACTION_BY_TOOL[msg.params?.name];
      if (!action) {
        return send({ jsonrpc: "2.0", id: msg.id, result: { isError: true, content: [{ type: "text", text: `Unknown tool: ${msg.params?.name}` }] } });
      }
      try {
        const result = await postControlRpc(action, msg.params?.arguments || {});
        if (result && typeof result === "object" && result._mcpImage?.data) {
          const { _mcpImage, ...meta } = result;
          return send({
            jsonrpc: "2.0",
            id: msg.id,
            result: {
              isError: false,
              content: [
                { type: "image", data: _mcpImage.data, mimeType: _mcpImage.mimeType || "image/png" },
                { type: "text", text: JSON.stringify(meta, null, 2) },
              ],
            },
          });
        }
        return send({ jsonrpc: "2.0", id: msg.id, result: { isError: false, content: [{ type: "text", text: JSON.stringify(result, null, 2) }] } });
      } catch (err) {
        return send({ jsonrpc: "2.0", id: msg.id, result: { isError: true, content: [{ type: "text", text: err.message }] } });
      }
    }
    send({ jsonrpc: "2.0", id: msg.id, error: { code: -32601, message: `Method not found: ${msg.method}` } });
  } catch (err) {
    send({ jsonrpc: "2.0", id: msg.id, error: { code: -32603, message: err.message || "Internal MCP error" } });
  }
}

let inFlight = 0;
let stdinClosed = false;
const maybeExit = () => {
  if (stdinClosed && inFlight === 0) {
    AGENT.destroy();
    process.exit(0);
  }
};

const rl = readline.createInterface({ input: process.stdin, crlfDelay: Infinity });
rl.on("line", (line) => {
  if (!line.trim()) return;
  let parsed;
  try {
    parsed = JSON.parse(line);
  } catch {
    return send({ jsonrpc: "2.0", id: null, error: { code: -32700, message: "Parse error" } });
  }
  inFlight += 1;
  Promise.resolve(handle(parsed))
    .catch((err) => process.stderr.write(`[powerpoint-live mcp] ${err?.message || err}\n`))
    .finally(() => {
      inFlight -= 1;
      maybeExit();
    });
});
rl.on("close", () => {
  stdinClosed = true;
  maybeExit();
});
