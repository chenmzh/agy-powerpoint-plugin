import { escapeHtml, renderMarkdown } from "./markdown.js";
import { executeOfficeAction, getHostInfo, getQuickActiveContext } from "./office-bridge.js";
import { createPromptQueue, isPowerPointMcpToolCall, pickAllowOptionId, shouldAutoApprovePermission, TURBO_MODE_VALUE } from "./queue.js";

const I18N = {
  en: {
    model: "Model", thinking: "Think", mode: "Mode", refresh: "Refresh", reconnect: "Reconnect",
    welcomeTitle: "Co-author directly in PowerPoint",
    welcomeDesc: "Connected to local Antigravity via official ACP. Audit layout, refine copy in place, or insert native slides using your deck's master theme.",
    chipAuditTitle: "Audit active slide", chipAuditSub: "Layout, clarity & hierarchy check",
    chipPolishTitle: "Polish slide in place", chipPolishSub: "Rewrite text while preserving styling",
    chipInsertTitle: "Insert themed slides", chipInsertSub: "Native KPI cards, tables & charts",
    attachContext: "Attach slide context", trustPptTools: "Auto-approve PPT tools", turboToggle: "⚡ Turbo", turboModeOption: "⚡ Turbo (Allow all)", enableTurboBtn: "⚡ Turbo (Allow all)", send: "Send", queueSend: "Queue", stop: "Stop",
    allowAllPptBtn: "Always allow PPT tools",
    placeholder: "Ask Antigravity to inspect, edit, or add slides...",
    placeholderBusy: "Working — type next prompt to queue (↑ to edit last)...",
    thoughtLabel: "Thinking", permissionHeader: "Antigravity requests permission",
    browserPreview: "Browser preview mode (open inside PowerPoint for live slide edits)",
    mcpOnlyTitle: "Universal MCP Bridge Ready",
    mcpOnlyDesc: "PowerPoint is live-connected. Send prompts from Claude Code, Codex, Cursor, Windsurf, Gemini CLI, or Antigravity via the `powerpoint-live` MCP server — live tool activity appears below.",
    actContext: "Reading active slide context...",
    actSending: "Sending request...",
    actThinking: "Thinking...",
    actWriting: "Writing response...",
    actTool: "Running",
    actWaitingPerm: "Waiting for your approval...",
    actInterrupting: "Interrupting current turn to send next...",
    actWorking: "Working...",
    jumpBottom: "↓ Jump to latest",
    thoughtExpand: "Thinking (click to expand)",
    stRunning: "Running", stDone: "Done", stFailed: "Failed",
    detailTarget: "Target", detailInput: "Input", detailOutput: "Result",
    queueTitle: "Queued", queueClear: "Clear", queueNow: "Send now", queueEdit: "Edit", queueDelete: "Delete", queueSteering: "Sending next…",
  },
  zh: {
    model: "模型", thinking: "思考", mode: "模式", refresh: "刷新", reconnect: "重连",
    welcomeTitle: "在 PowerPoint 中实时协作",
    welcomeDesc: "通过 Google 官方 ACP 协议直连本机 Antigravity。可读取母版与当前页、原地修改文本版式，或插入继承企业母版主题的原生可编辑幻灯片。",
    chipAuditTitle: "审阅当前幻灯片", chipAuditSub: "检查信息层级、排版密度与清晰度",
    chipPolishTitle: "原地润色当前页", chipPolishSub: "精简为高管汇报要点并保留原样式",
    chipInsertTitle: "插入母版风格新页", chipInsertSub: "原生 KPI 卡片、表格与可编辑图表",
    attachContext: "附带当前页", trustPptTools: "自动允许 PPT 工具", turboToggle: "⚡ Turbo", turboModeOption: "⚡ Turbo（全部放行）", enableTurboBtn: "⚡ Turbo（全部放行）", send: "发送", queueSend: "排队", stop: "停止",
    allowAllPptBtn: "本会话全部允许 PPT 工具",
    placeholder: "输入需求，让 Antigravity 审阅、修改或新增幻灯片...",
    placeholderBusy: "任务运行中，继续输入将默认排队（空框按 ↑ 可取回修改）...",
    thoughtLabel: "思考过程", permissionHeader: "Antigravity 请求执行授权",
    browserPreview: "浏览器预览模式（在 PowerPoint 侧边栏打开即可实时编辑幻灯片）",
    mcpOnlyTitle: "通用 MCP 实时桥接已就绪",
    mcpOnlyDesc: "PowerPoint 已接入。现在可在 Claude Code、Codex、Cursor、Windsurf、Gemini CLI 或 Antigravity 中直接通过 `powerpoint-live` MCP 工具实时读写当前 PPT，执行轨迹将在此同步显示。",
    actContext: "正在读取当前幻灯片上下文...",
    actSending: "已发送，等待响应...",
    actThinking: "正在深度思考...",
    actWriting: "正在生成回复...",
    actTool: "正在执行",
    actWaitingPerm: "等待你的授权确认...",
    actInterrupting: "正在中断当前任务并立即发送...",
    actWorking: "正在处理中...",
    jumpBottom: "↓ 回到底部",
    thoughtExpand: "思考过程（点击展开）",
    stRunning: "进行中", stDone: "完成", stFailed: "失败",
    detailTarget: "完整路径 / 目标", detailInput: "输入参数", detailOutput: "执行结果",
    queueTitle: "待发送队列", queueClear: "清空", queueNow: "立即发送", queueEdit: "取回修改", queueDelete: "删除", queueSteering: "即将立即发送…",
  },
};

const $ = (id) => document.getElementById(id);
const els = Object.fromEntries(
  ["statusDot", "statusText", "langToggle", "newSessionBtn", "acpToolbar", "composerFooter", "modelSelect", "thinkingSelect", "modeSelect",
   "deckBadge", "refreshContextBtn", "alertBanner", "alertMessage", "reconnectBtn", "chatStream", "scrollBottomBtn",
   "emptyState", "activityBar", "activityText", "activityTimer", "permissionDock", "queueDock", "attachContextCheck", "trustPptToolsCheck", "turboModeCheck", "usageMeter", "promptInput", "sendBtn", "stopBtn"].map((id) => [id, $(id)])
);

const TRUST_STORAGE_KEY = "ppt_live_trust_ppt_mcp";
const TURBO_STORAGE_KEY = "ppt_live_turbo_mode";
const loadBoolPref = (k) => { try { return localStorage.getItem(k) === "1"; } catch { return false; } };
const saveBoolPref = (k, val) => { try { localStorage.setItem(k, val ? "1" : "0"); } catch {} };

const promptQueue = createPromptQueue();

const state = {
  lang: (navigator.language || "").toLowerCase().startsWith("zh") ? "zh" : "en",
  ws: null, connected: false, activeTurn: false, preparingContext: false, sendEpoch: 0, userStopped: false,
  trustPptTools: loadBoolPref(TRUST_STORAGE_KEY),
  turboMode: loadBoolPref(TURBO_STORAGE_KEY),
  lastNonTurboMode: "default",
  lastConfigOpts: null,
  turboSyncedSessionId: null,
  acpSessionId: null,
  hostInfo: null, mcpOnly: false,
  sessionToken: document.querySelector('meta[name="ppt-live-session"]')?.getAttribute("content") || "",
  reconnectTimer: null,
  bubble: null, text: "", thought: "", tools: new Map(), perms: new Map(), mcpFeed: new Map(),
  activeOps: new Map(), activityStart: 0, activityTick: null, activityLabel: "", baseStatusKind: "connecting", baseStatusText: "Connecting...",
};

const t = (k) => I18N[state.lang]?.[k] || I18N.en[k] || k;
const isNearBottom = () => els.chatStream.scrollHeight - els.chatStream.scrollTop - els.chatStream.clientHeight < 72;
const updateScrollBtn = () => {
  const far = els.chatStream.scrollHeight - els.chatStream.scrollTop - els.chatStream.clientHeight > 120;
  els.scrollBottomBtn.classList.toggle("hidden", !far);
};
const scrollBottom = (force = false) => {
  if (force || isNearBottom()) {
    els.chatStream.scrollTop = els.chatStream.scrollHeight;
  }
  updateScrollBtn();
};

const TOOL_LABELS = {
  get_status: ["检查连接状态", "Check status"],
  get_deck_overview: ["读取全文目录", "Read deck overview"],
  get_selection: ["读取当前选区", "Read selection"],
  get_slide_detail: ["读取单页元素", "Read slide detail"],
  get_slide_image: ["截图自检页面", "Screenshot slide"],
  inspect_slide_ooxml: ["解析母版色板与备注", "Inspect theme & notes"],
  read_table: ["读取原生表格", "Read native table"],
  update_table_cells: ["修改表格单元格", "Update table cells"],
  add_table: ["新建原生表格", "Add native table"],
  get_masters: ["读取母版与版式", "Read slide masters"],
  update_shape_text: ["修改形状文案", "Update shape text"],
  format_text_range: ["精修局部文本样式", "Format text range"],
  update_shape_geometry: ["调整位置与尺寸", "Move / resize shape"],
  update_shape_style: ["修改填充与边框", "Update shape style"],
  set_shape_zorder: ["调整图层顺序", "Change z-order"],
  add_textbox: ["新增文本框", "Add textbox"],
  add_shape: ["新增几何形状", "Add shape"],
  add_line: ["新增连线", "Add connector line"],
  add_image: ["原地插入图片", "Insert image"],
  group_shapes: ["形状成组 / 解组", "Group / ungroup shapes"],
  delete_shape: ["删除形状", "Delete shape"],
  manage_slide: ["管理幻灯片页面", "Manage slide"],
  insert_rich_slides: ["编译并插入新页", "Insert rich slides"],
  read_file: ["读取文件", "Read file"],
  write_file: ["写入文件", "Write file"],
  edit_file: ["编辑文件", "Edit file"],
  run_command: ["执行命令", "Run command"],
  search_web: ["联网检索", "Search web"],
};

function shortenPath(p) {
  const s = String(p || "").trim();
  const parts = s.replace(/\\/g, "/").split("/").filter(Boolean);
  if (parts.length <= 2) return s;
  return parts.at(-1);
}

function shortenPathsInText(str) {
  return String(str || "")
    .replace(/(?:\/[^\s'",:;()]+){2,}/g, (m) => shortenPath(m))
    .replace(/[A-Za-z]:\\(?:[^\s'",:;()]+\\)+([^\s'",:;()]+)/g, "$1");
}

function friendlyToolTitle(rawName, u = {}) {
  const mcpTool = u.rawInput?.ToolName || u.rawInput?.toolName || u.args?.ToolName || u.args?.toolName || "";
  const cleanKey = String(mcpTool || rawName || "").replace(/^powerpoint-live_office__|^ppt_/, "").toLowerCase();
  const pair = TOOL_LABELS[cleanKey];
  if (pair) return state.lang === "zh" ? pair[0] : pair[1];
  const raw = String(u.title || rawName || u.kind || "Tool").trim();
  // Match embedded ppt_* name inside verbose MCP titles
  const pptMatch = raw.match(/ppt_([a-z_]+)/i);
  if (pptMatch && TOOL_LABELS[pptMatch[1].toLowerCase()]) {
    const p2 = TOOL_LABELS[pptMatch[1].toLowerCase()];
    return state.lang === "zh" ? p2[0] : p2[1];
  }
  return shortenPathsInText(raw);
}

function extractUpdateOutput(u = {}) {
  const texts = [];
  let imageDataUri = null;
  const walk = (node) => {
    if (!node) return;
    if (typeof node === "string") { texts.push(node); return; }
    if (Array.isArray(node)) { node.forEach(walk); return; }
    if (typeof node === "object") {
      if (node.type === "image" && node.data) {
        imageDataUri = `data:${node.mimeType || "image/png"};base64,${node.data}`;
        return;
      }
      if (typeof node.text === "string") texts.push(node.text);
      else if (node.content) walk(node.content);
    }
  };
  walk(u.content);
  if (!texts.length && u.rawOutput !== undefined) {
    texts.push(typeof u.rawOutput === "string" ? u.rawOutput : JSON.stringify(u.rawOutput, null, 2));
  }
  return { text: texts.join("\n").trim(), imageDataUri };
}

function summarizeToolAction(u = {}, outText = "") {
  const inp = u.rawInput && typeof u.rawInput === "object" ? u.rawInput : null;
  const locPath = Array.isArray(u.locations) && u.locations[0]?.path ? shortenPath(u.locations[0].path) : "";
  // Try parsing JSON tool output (e.g. from our powerpoint-live MCP tools!)
  if (outText && outText.trim().startsWith("{")) {
    try {
      const o = JSON.parse(outText);
      if (o.insertedSlideCount !== undefined) return state.lang === "zh" ? `已插入 ${o.insertedSlideCount} 页（共 ${o.totalSlideCount ?? "?"} 页）` : `Inserted ${o.insertedSlideCount} slide(s) (total ${o.totalSlideCount ?? "?"})`;
      if (o.updatedCount !== undefined) return state.lang === "zh" ? `已更新 ${o.updatedCount} 个单元格` : `Updated ${o.updatedCount} cell(s)`;
      if (o.groupedCount !== undefined) return state.lang === "zh" ? `已编组 ${o.groupedCount} 个形状` : `Grouped ${o.groupedCount} shapes`;
      if (o.releasedShapes) return state.lang === "zh" ? `已解组，释放 ${o.releasedShapes.length} 个形状` : `Ungrouped (${o.releasedShapes.length} shapes)`;
      if (o.shapeCount !== undefined && o.slideIndex !== undefined) return state.lang === "zh" ? `第 ${o.slideIndex} 页 · ${o.shapeCount} 个元素` : `Slide ${o.slideIndex} · ${o.shapeCount} shapes`;
      if (o.slideCount !== undefined && Array.isArray(o.slides)) return state.lang === "zh" ? `共 ${o.slideCount} 页幻灯片` : `${o.slideCount} slides`;
      if (o.tableCount !== undefined) return state.lang === "zh" ? `读取 ${o.tableCount} 张表格` : `${o.tableCount} table(s)`;
      if (o.slideSize && o.theme) return state.lang === "zh" ? `${o.slideSize.aspectRatio} · ${o.charts?.length || 0} 图表${o.notes ? " · 含备注" : ""}` : `${o.slideSize.aspectRatio} · ${o.charts?.length || 0} chart(s)`;
      if (o.mimeType === "image/png" && o.slideIndex) return state.lang === "zh" ? `已截取第 ${o.slideIndex} 页画面` : `Captured Slide ${o.slideIndex} PNG`;
      if (o.duplicatedSlideId) return state.lang === "zh" ? `已复制新页（共 ${o.slideCount} 页）` : `Duplicated slide (total ${o.slideCount})`;
      if (o.updated && (o.shapeName || o.shapeId)) return state.lang === "zh" ? `已更新第 ${o.slideIndex ?? "?"} 页「${o.shapeName || o.shapeId}」` : `Updated Slide ${o.slideIndex ?? "?"} (${o.shapeName || o.shapeId})`;
      if (o.created && (o.name || o.shapeId)) return state.lang === "zh" ? `已新增「${o.name || o.shapeId}」` : `Created ${o.name || o.shapeId}`;
      if (o.deleted) return state.lang === "zh" ? `已删除「${o.shapeName || o.shapeId}」` : `Deleted ${o.shapeName || o.shapeId}`;
    } catch {}
  }
  if (inp) {
    if (inp.Path || inp.path) return shortenPath(inp.Path || inp.path);
    if (inp.CommandLine) return shortenPathsInText(String(inp.CommandLine)).slice(0, 70);
    if (inp.query) return String(inp.query).slice(0, 70);
    if (inp.slideIndex && inp.shapeId) return `Slide ${inp.slideIndex} · ${inp.shapeId}`;
    if (inp.slideIndex) return `Slide ${inp.slideIndex}`;
    if (inp.operation) return String(inp.operation);
  }
  if (locPath) return locPath;
  if (outText) {
    const firstLine = shortenPathsInText(outText.split(/\r?\n/).find((l) => l.trim()) || "");
    if (firstLine) return firstLine.slice(0, 80);
  }
  const shortRaw = shortenPathsInText(u.title || "");
  return shortRaw && shortRaw !== friendlyToolTitle(u.toolName || u.title, u) ? shortRaw.slice(0, 80) : "";
}

function localizedToolState(st, elapsedMs) {
  const s = String(st || "running").toLowerCase();
  const dur = elapsedMs >= 300 ? ` ${(elapsedMs / 1000).toFixed(1)}s` : "";
  if (s === "completed") return `${t("stDone")}${dur}`;
  if (s === "failed" || s === "error") return t("stFailed");
  return t("stRunning");
}

function createToolCard() {
  const el = document.createElement("details");
  el.className = "tool-card";
  el.innerHTML = `<summary><div class="tool-head"><span class="tool-name"></span><span class="tool-sub hidden"></span></div><span class="tool-state"></span></summary><div class="tool-detail hidden"></div>`;
  return el;
}

function renderToolDetail(card, { fullTarget, rawInput, outText, imageDataUri }) {
  const box = card.querySelector(".tool-detail");
  const blocks = [];
  if (fullTarget) blocks.push(`<div class="tool-detail-label">${escapeHtml(t("detailTarget"))}</div><pre>${escapeHtml(fullTarget)}</pre>`);
  if (rawInput && (typeof rawInput === "string" ? rawInput.trim() : Object.keys(rawInput).length)) {
    const s = typeof rawInput === "string" ? rawInput : JSON.stringify(rawInput, null, 2);
    blocks.push(`<div class="tool-detail-label">${escapeHtml(t("detailInput"))}</div><pre>${escapeHtml(s.slice(0, 1200))}</pre>`);
  }
  if (imageDataUri) {
    blocks.push(`<img src="${imageDataUri}" alt="Slide preview" />`);
  }
  if (outText) {
    blocks.push(`<div class="tool-detail-label">${escapeHtml(t("detailOutput"))}</div><pre>${escapeHtml(outText.slice(0, 1500))}</pre>`);
  }
  box.innerHTML = blocks.join("");
  box.classList.toggle("hidden", blocks.length === 0);
}
const setStatus = (kind, label) => {
  state.baseStatusKind = kind;
  state.baseStatusText = label;
  const working = state.activeTurn || state.activeOps.size > 0;
  els.statusDot.className = `status-dot ${working && kind === "connected" ? "working" : kind}`;
  els.statusText.textContent = label;
};
const formatElapsed = (ms) => {
  const s = Math.max(0, Math.floor(ms / 1000));
  return s < 60 ? `${s}s` : `${Math.floor(s / 60)}m ${String(s % 60).padStart(2, "0")}s`;
};
function syncActivityUi(label = null) {
  if (label) state.activityLabel = label;
  const hasPerm = state.perms.size > 0;
  const isBusy = state.activeTurn || state.activeOps.size > 0 || hasPerm;
  if (!isBusy) {
    els.activityBar.classList.add("hidden");
    els.activityBar.classList.remove("waiting");
    if (state.activityTick) { clearInterval(state.activityTick); state.activityTick = null; }
    state.activityStart = 0;
    state.activityLabel = "";
    if (state.bubble?.working) state.bubble.working.classList.add("hidden");
    els.statusDot.className = `status-dot ${state.baseStatusKind}`;
    return;
  }
  if (!state.activityStart) state.activityStart = Date.now();
  const activeOpName = state.activeOps.size > 0 ? [...state.activeOps.values()].at(-1) : null;
  const text = hasPerm
    ? t("actWaitingPerm")
    : state.activityLabel || (activeOpName ? `${t("actTool")} ${activeOpName}...` : t("actWorking"));
  els.activityText.textContent = text;
  els.activityText.title = text;
  els.activityTimer.textContent = formatElapsed(Date.now() - state.activityStart);
  els.activityBar.classList.remove("hidden");
  els.activityBar.classList.toggle("waiting", hasPerm);
  if (state.bubble?.working) {
    state.bubble.working.classList.toggle("hidden", !state.activeTurn);
    state.bubble.workingText.textContent = text;
    state.bubble.workingText.title = text;
  }
  if (state.baseStatusKind === "connected") els.statusDot.className = "status-dot working";
  if (!state.activityTick) {
    state.activityTick = setInterval(() => {
      if (state.activityStart) els.activityTimer.textContent = formatElapsed(Date.now() - state.activityStart);
    }, 1000);
  }
}
const showAlert = (msg) => { els.alertMessage.textContent = msg || ""; els.alertBanner.classList.toggle("hidden", !msg); };
const sendWs = (payload) => { if (state.ws?.readyState === WebSocket.OPEN) state.ws.send(JSON.stringify(payload)); };

function syncEmptyStateCopy() {
  const h2 = els.emptyState.querySelector("h2");
  const p = els.emptyState.querySelector("p");
  const grid = els.emptyState.querySelector(".quick-grid");
  if (h2) h2.textContent = t(state.mcpOnly ? "mcpOnlyTitle" : "welcomeTitle");
  if (p) p.textContent = t(state.mcpOnly ? "mcpOnlyDesc" : "welcomeDesc");
  if (grid) grid.classList.toggle("hidden", state.mcpOnly);
}

function syncComposerMode() {
  const busy = state.activeTurn;
  els.sendBtn.textContent = t(busy ? "queueSend" : "send");
  els.sendBtn.classList.toggle("queue-mode", busy);
  els.sendBtn.disabled = false;
  els.stopBtn.classList.toggle("hidden", !busy);
  els.promptInput.placeholder = t(busy ? "placeholderBusy" : "placeholder");
}

function renderQueue() {
  const { items, steerPending } = promptQueue.snapshot();
  const total = items.length + (steerPending ? 1 : 0);
  els.queueDock.classList.toggle("hidden", total === 0 || state.mcpOnly);
  els.queueDock.innerHTML = "";
  if (total === 0) return;

  const header = document.createElement("div");
  header.className = "queue-header";
  const label = document.createElement("span");
  label.textContent = `${t("queueTitle")} (${total})`;
  header.appendChild(label);
  if (total > 1) {
    const clr = Object.assign(document.createElement("button"), { className: "link-btn", type: "button", textContent: t("queueClear") });
    clr.onclick = () => { promptQueue.clear(); renderQueue(); };
    header.appendChild(clr);
  }
  els.queueDock.appendChild(header);

  const renderCard = (item, idxLabel, isSteering) => {
    const card = document.createElement("div");
    card.className = `queue-item${isSteering ? " steering" : ""}`;
    const row = document.createElement("div");
    row.className = "queue-row";
    const badge = Object.assign(document.createElement("span"), { className: "queue-idx", textContent: idxLabel });
    const txt = Object.assign(document.createElement("div"), { className: "queue-text", textContent: item.text, title: item.text });
    row.append(badge, txt);

    const actions = document.createElement("div");
    actions.className = "queue-actions";
    if (!isSteering) {
      const nowBtn = Object.assign(document.createElement("button"), { className: "q-btn now", type: "button", textContent: t("queueNow") });
      nowBtn.onclick = () => triggerImmediateQueued(item.id);
      actions.appendChild(nowBtn);
    } else {
      const tag = Object.assign(document.createElement("span"), { className: "queue-idx", textContent: t("queueSteering") });
      actions.appendChild(tag);
    }
    const editBtn = Object.assign(document.createElement("button"), { className: "q-btn", type: "button", textContent: t("queueEdit") });
    editBtn.onclick = () => recallQueued(item.id);
    const delBtn = Object.assign(document.createElement("button"), { className: "q-btn danger", type: "button", textContent: t("queueDelete") });
    delBtn.onclick = () => { promptQueue.remove(item.id); renderQueue(); };
    actions.append(editBtn, delBtn);

    card.append(row, actions);
    els.queueDock.appendChild(card);
  };

  if (steerPending) renderCard(steerPending, "⚡", true);
  items.forEach((item, i) => renderCard(item, `#${i + 1}`, false));
}

function recallQueued(id = null) {
  const res = id ? promptQueue.recall(id, els.promptInput.value) : promptQueue.recallLast(els.promptInput.value);
  if (!res) return;
  els.promptInput.value = res.nextDraft;
  els.promptInput.focus();
  els.promptInput.setSelectionRange(els.promptInput.value.length, els.promptInput.value.length);
  renderQueue();
}

function triggerImmediateQueued(id) {
  if (!state.connected) return showAlert("Bridge disconnected. Start `npm start`.");
  const item = promptQueue.requestImmediate(id);
  if (!item) return;
  state.userStopped = false;
  renderQueue();
  if (!state.activeTurn) {
    const next = promptQueue.consumeNext({ allowAutoDrain: false });
    renderQueue();
    if (next) dispatchPrompt(next.item.text);
    return;
  }
  if (state.preparingContext) {
    // Still fetching slide context before chat:send was emitted; preempt cleanly right now!
    state.sendEpoch += 1;
    state.preparingContext = false;
    resetTurnUi();
    const next = promptQueue.consumeNext({ allowAutoDrain: false });
    renderQueue();
    if (next) dispatchPrompt(next.item.text);
    return;
  }
  syncActivityUi(t("actInterrupting"));
  sendWs({ type: "chat:cancel" });
}

function applyLang() {
  document.querySelectorAll("[data-i18n]").forEach((n) => { n.textContent = t(n.getAttribute("data-i18n")); });
  syncEmptyStateCopy();
  syncComposerMode();
  renderQueue();
  if (state.lastConfigOpts) renderConfigs(state.lastConfigOpts);
  syncTrustUi();
  if (state.perms.size > 0) renderPermissions();
  if (state.mcpOnly && state.connected) setStatus("connected", t("mcpOnlyTitle"));
  if (state.hostInfo && !state.hostInfo.hostedInPowerPoint) els.deckBadge.textContent = t("browserPreview");
}

function appendMsg(cls, text) {
  els.emptyState.classList.add("hidden");
  const div = document.createElement("div");
  div.className = `msg ${cls}`;
  div.textContent = text;
  els.chatStream.appendChild(div);
  scrollBottom(true);
}

function ensureBubble() {
  if (state.bubble) return state.bubble;
  els.emptyState.classList.add("hidden");
  const wrap = document.createElement("div");
  wrap.className = "msg msg-assistant";
  wrap.innerHTML = `<details class="thought-box hidden"><summary class="thought-summary">${escapeHtml(t("thoughtExpand"))}</summary><div class="thought-content"></div></details><div class="tool-list hidden"></div><div class="msg-body"></div><div class="bubble-working hidden"><span class="working-dots"><i></i><i></i><i></i></span><span class="working-text"></span></div>`;
  els.chatStream.appendChild(wrap);
  state.bubble = {
    thoughtBox: wrap.querySelector(".thought-box"),
    thoughtSummary: wrap.querySelector(".thought-summary"),
    thoughtContent: wrap.querySelector(".thought-content"),
    toolList: wrap.querySelector(".tool-list"),
    body: wrap.querySelector(".msg-body"),
    working: wrap.querySelector(".bubble-working"),
    workingText: wrap.querySelector(".working-text"),
  };
  state.text = ""; state.thought = ""; state.tools = new Map();
  scrollBottom(true);
  return state.bubble;
}

function resetTurnUi() {
  if (state.bubble?.working) state.bubble.working.classList.add("hidden");
  state.activeTurn = false;
  state.preparingContext = false;
  state.bubble = null;
  syncComposerMode();
  syncActivityUi();
}

function finishTurn({ allowAutoDrain = true } = {}) {
  const wasUserStopped = state.userStopped;
  state.userStopped = false;
  resetTurnUi();
  refreshDeck();
  if (!state.connected) return;
  const next = promptQueue.consumeNext({ allowAutoDrain: allowAutoDrain && !wasUserStopped });
  renderQueue();
  if (next) dispatchPrompt(next.item.text);
}

function renderConfigs(opts) {
  if (!Array.isArray(opts)) return;
  state.lastConfigOpts = opts;
  for (const [id, sel] of [["model", els.modelSelect], ["thought_level", els.thinkingSelect], ["mode", els.modeSelect]]) {
    const opt = opts.find((o) => o.id === id);
    if (!opt?.options) continue;
    sel.innerHTML = "";
    for (const item of opt.options) sel.add(new Option(item.name || item.value, item.value, false, item.value === opt.currentValue));
    if (id === "mode") {
      if (!state.turboMode && opt.currentValue && opt.currentValue !== TURBO_MODE_VALUE) state.lastNonTurboMode = opt.currentValue;
      sel.add(new Option(t("turboModeOption"), TURBO_MODE_VALUE, false, state.turboMode));
      if (state.turboMode) {
        sel.value = TURBO_MODE_VALUE;
        // Also switch ACP backend to its native `auto` mode once per session to minimize prompt round-trips
        const hasAuto = opt.options.some((o) => o.value === "auto");
        if (hasAuto && opt.currentValue !== "auto" && state.connected && state.turboSyncedSessionId !== (state.acpSessionId || "active")) {
          state.turboSyncedSessionId = state.acpSessionId || "active";
          sendWs({ type: "session:set_config", configId: "mode", value: "auto" });
        }
      }
      sel.classList.toggle("turbo-active", state.turboMode);
    }
    sel.disabled = false;
  }
}

function syncTrustUi() {
  if (els.trustPptToolsCheck) {
    els.trustPptToolsCheck.checked = state.trustPptTools;
    els.trustPptToolsCheck.closest(".trust-toggle")?.classList.toggle("active", state.trustPptTools);
  }
  if (els.turboModeCheck) {
    els.turboModeCheck.checked = state.turboMode;
    els.turboModeCheck.closest(".turbo-toggle")?.classList.toggle("active", state.turboMode);
  }
  if (els.modeSelect) {
    els.modeSelect.classList.toggle("turbo-active", state.turboMode);
    const hasTurboOpt = [...els.modeSelect.options].some((o) => o.value === TURBO_MODE_VALUE);
    if (state.turboMode && hasTurboOpt) {
      els.modeSelect.value = TURBO_MODE_VALUE;
    } else if (!state.turboMode && els.modeSelect.value === TURBO_MODE_VALUE) {
      els.modeSelect.value = state.lastNonTurboMode || "default";
    }
  }
}

function drainAutoApprovedPermissions() {
  for (const [reqId, req] of [...state.perms.entries()]) {
    if (shouldAutoApprovePermission(req.toolCall, { trustPptTools: state.trustPptTools, turboMode: state.turboMode })) {
      const optionId = pickAllowOptionId(req.options, { preferAlways: true });
      sendWs({ type: "permission:respond", requestId: reqId, optionId });
      state.perms.delete(reqId);
    }
  }
  renderPermissions();
}

function setTrustPptTools(enabled) {
  state.trustPptTools = Boolean(enabled);
  saveBoolPref(TRUST_STORAGE_KEY, state.trustPptTools);
  syncTrustUi();
  if (state.trustPptTools) drainAutoApprovedPermissions();
}

function setTurboMode(enabled, { syncBackend = true } = {}) {
  const next = Boolean(enabled);
  state.turboMode = next;
  saveBoolPref(TURBO_STORAGE_KEY, next);
  syncTrustUi();
  if (next) {
    const modeOpt = state.lastConfigOpts?.find((o) => o.id === "mode");
    const hasAuto = modeOpt?.options?.some((o) => o.value === "auto");
    if (syncBackend && state.connected && hasAuto && modeOpt.currentValue !== "auto") {
      state.turboSyncedSessionId = state.acpSessionId || "active";
      sendWs({ type: "session:set_config", configId: "mode", value: "auto" });
    }
    drainAutoApprovedPermissions();
  } else if (syncBackend && state.connected) {
    state.turboSyncedSessionId = null;
    const restore = state.lastNonTurboMode && state.lastNonTurboMode !== TURBO_MODE_VALUE ? state.lastNonTurboMode : "default";
    sendWs({ type: "session:set_config", configId: "mode", value: restore });
  }
}

function renderPermissions() {
  const req = state.perms.values().next().value;
  els.permissionDock.classList.toggle("hidden", !req);
  els.permissionDock.innerHTML = "";
  if (!req) { syncActivityUi(); return; }
  const isPptMcp = isPowerPointMcpToolCall(req.toolCall);
  const friendly = friendlyToolTitle(
    req.toolCall?.rawInput?.ToolName || req.toolCall?.toolName || req.toolCall?.name || req.toolCall?.title,
    req.toolCall || {}
  );
  const pendingTag = state.perms.size > 1 ? ` (1/${state.perms.size})` : "";
  const title = Object.assign(document.createElement("div"), { className: "perm-title", textContent: `${t("permissionHeader")}${pendingTag}: ${friendly}` });
  const rawInp = req.toolCall?.rawInput || req.toolCall?.args;
  const preview = rawInp?.ToolName && rawInp?.Arguments !== undefined
    ? { tool: rawInp.ToolName, arguments: rawInp.Arguments }
    : (rawInp || req.toolCall?.content || req.toolCall || {});
  const detail = Object.assign(document.createElement("div"), { className: "perm-detail", textContent: typeof preview === "string" ? preview : JSON.stringify(preview, null, 2) });
  const actions = Object.assign(document.createElement("div"), { className: "perm-actions" });
  const opts = req.options?.length ? req.options : [{ optionId: "allow_once", name: "Allow once", kind: "allow_once" }, { optionId: "reject_once", name: "Deny", kind: "reject_once" }];
  for (const opt of opts) {
    const btn = Object.assign(document.createElement("button"), {
      className: `perm-btn ${opt.kind === "allow_once" ? "primary" : String(opt.kind || "").startsWith("reject") ? "danger" : ""}`.trim(),
      textContent: opt.name || opt.optionId,
    });
    btn.onclick = () => { sendWs({ type: "permission:respond", requestId: req.requestId, optionId: opt.optionId }); state.perms.delete(req.requestId); renderPermissions(); };
    actions.appendChild(btn);
  }
  if (isPptMcp && !state.trustPptTools && !state.turboMode) {
    const trustBtn = Object.assign(document.createElement("button"), {
      className: "perm-btn primary",
      textContent: t("allowAllPptBtn"),
    });
    trustBtn.onclick = () => setTrustPptTools(true);
    actions.appendChild(trustBtn);
  }
  if (!state.turboMode) {
    const turboBtn = Object.assign(document.createElement("button"), {
      className: "perm-btn turbo",
      textContent: t("enableTurboBtn"),
    });
    turboBtn.onclick = () => setTurboMode(true);
    actions.appendChild(turboBtn);
  }
  els.permissionDock.append(title, detail, actions);
  syncActivityUi();
}

const updateUsage = (used, size) => {
  els.usageMeter.textContent = size ? `${Math.round(used / 1000)}k / ${Math.round(size / 1000)}k (${Math.min(100, Math.round((used / size) * 100))}%)` : "";
};

const READ_ONLY_ACTIONS = new Set([
  "get_status", "get_deck_badge", "get_deck_overview", "get_slide_detail",
  "get_selection", "get_slide_image", "export_slide_base64", "inspect_slide_ooxml",
  "read_table", "get_masters",
]);

let refreshTimer = null;
let refreshInFlight = false;
function scheduleRefreshDeck(delayMs = 150) {
  if (refreshTimer) clearTimeout(refreshTimer);
  refreshTimer = setTimeout(() => {
    refreshTimer = null;
    refreshDeck();
  }, delayMs);
}

async function refreshDeck() {
  state.hostInfo = getHostInfo();
  if (!state.hostInfo.hostedInPowerPoint) { els.deckBadge.textContent = t("browserPreview"); return; }
  if (refreshInFlight) return;
  refreshInFlight = true;
  try {
    const b = await executeOfficeAction("get_deck_badge", {});
    const selTag = b.selectedShapeCount > 0 ? ` · ${b.selectedShapeCount} sel` : "";
    els.deckBadge.textContent = b.slideCount > 0
      ? `Slide ${b.slideIndex}/${b.slideCount} · ${b.title}${selTag}`
      : `Deck: 0 slides`;
  } catch (err) {
    els.deckBadge.textContent = `PowerPoint ready (${err.message})`;
  } finally {
    refreshInFlight = false;
  }
}

function announceHost() {
  state.hostInfo = getHostInfo();
  sendWs({ type: "office:hello", hostInfo: state.hostInfo });
  scheduleRefreshDeck(50);
}

const WS_HANDLERS = {
  "acp:status": applyAcpStatus,
  "bridge:welcome": applyAcpStatus,
  "bridge:status": applyAcpStatus,
  "acp:config": (m) => renderConfigs(m.configOptions),
  "acp:usage": (m) => updateUsage(m.used, m.size),
  "acp:error": (m) => {
    setStatus("error", "ACP connection error");
    showAlert(m.code === -32000 || /auth/i.test(m.message || "") ? `${m.message} — Run \`agy\` or \`agy acp --login\`, then click Reconnect.` : m.message);
  },
  "acp:exit": () => { setStatus("error", "ACP process stopped"); showAlert("ACP process exited. Click Reconnect."); finishTurn(); },
  "chat:turn_start": () => {
    state.activeTurn = true;
    state.preparingContext = false;
    syncComposerMode();
    ensureBubble();
    syncActivityUi(t("actThinking"));
  },
  "chat:delta": (m) => {
    const b = ensureBubble();
    state.text += m.text || "";
    b.body.innerHTML = renderMarkdown(state.text);
    syncActivityUi(t("actWriting"));
    scrollBottom();
  },
  "chat:thought": (m) => {
    const b = ensureBubble();
    state.thought += m.text || "";
    b.thoughtBox.classList.remove("hidden");
    b.thoughtContent.textContent = state.thought;
    if (b.thoughtSummary) {
      const len = state.thought.length;
      b.thoughtSummary.textContent = state.lang === "zh" ? `思考过程 · 点击展开 (${len} 字)` : `Thinking · Click to expand (${len} chars)`;
    }
    syncActivityUi(t("actThinking"));
    scrollBottom();
  },
  "chat:tool": (m) => {
    const b = ensureBubble();
    const u = m.update || {};
    const id = u.toolCallId || u.id || `t_${state.tools.size}`;
    let entry = state.tools.get(id);
    if (!entry) {
      const card = createToolCard();
      b.toolList.classList.remove("hidden");
      b.toolList.appendChild(card);
      entry = { card, startedAt: Date.now(), meta: {} };
      state.tools.set(id, entry);
    }
    // Merge incremental ACP tool_call_update fields so earlier title/rawInput are preserved!
    entry.meta = {
      ...entry.meta,
      ...u,
      rawInput: u.rawInput ?? entry.meta.rawInput,
      rawOutput: u.rawOutput ?? entry.meta.rawOutput,
      content: u.content ?? entry.meta.content,
      locations: u.locations ?? entry.meta.locations,
    };
    const merged = entry.meta;
    const st = String(merged.status || "running").toLowerCase();
    const label = friendlyToolTitle(merged.toolName || merged.title, merged);
    const { text: outText, imageDataUri } = extractUpdateOutput(merged);
    const summary = summarizeToolAction(merged, outText);

    const nameEl = entry.card.querySelector(".tool-name");
    nameEl.textContent = label;
    nameEl.title = merged.title || label;
    const subEl = entry.card.querySelector(".tool-sub");
    subEl.textContent = summary;
    subEl.title = summary;
    subEl.classList.toggle("hidden", !summary);

    const se = entry.card.querySelector(".tool-state");
    const elapsed = st === "completed" || st === "failed" ? Date.now() - entry.startedAt : 0;
    se.textContent = localizedToolState(st, elapsed);
    se.className = `tool-state ${st}`;

    renderToolDetail(entry.card, {
      fullTarget: merged.title || (merged.locations?.[0]?.path || ""),
      rawInput: merged.rawInput,
      outText,
      imageDataUri,
    });

    if (st === "running" || st === "in_progress") syncActivityUi(`${t("actTool")} ${label}${summary ? ` (${summary})` : ""}...`);
    else if (state.activeTurn) syncActivityUi(t("actThinking"));
    scrollBottom();
  },
  "chat:turn_end": () => finishTurn({ allowAutoDrain: true }),
  "chat:error": (m) => {
    const isIntentionalCancel = (promptQueue.hasSteerPending() || state.userStopped) && /cancel/i.test(m.message || "");
    if (!isIntentionalCancel) appendMsg("msg-system", m.message || "Unexpected error.");
    finishTurn({ allowAutoDrain: false });
  },
  "permission:request": (m) => {
    if (shouldAutoApprovePermission(m.toolCall, { trustPptTools: state.trustPptTools, turboMode: state.turboMode })) {
      const optionId = pickAllowOptionId(m.options, { preferAlways: true });
      sendWs({ type: "permission:respond", requestId: m.requestId, optionId });
      return;
    }
    state.perms.set(m.requestId, m);
    renderPermissions();
  },
  "permission:resolved": (m) => { state.perms.delete(m.requestId); renderPermissions(); syncActivityUi(); },
  "mcp:activity": (m) => {
    const st = String(m.status || "running").toLowerCase();
    const label = friendlyToolTitle(m.action);
    if (st === "running") state.activeOps.set(m.id, label);
    else state.activeOps.delete(m.id);
    if (!state.activeTurn) {
      if (st === "running") syncActivityUi(`${t("actTool")} ${label}...`);
      else syncActivityUi();
    }
    if (!state.mcpOnly && state.activeTurn) return;
    els.emptyState.classList.add("hidden");
    let entry = state.mcpFeed.get(m.id);
    if (!entry) {
      const card = createToolCard();
      els.chatStream.appendChild(card);
      entry = { card, startedAt: Date.now() };
      state.mcpFeed.set(m.id, entry);
    }
    const nameEl = entry.card.querySelector(".tool-name");
    nameEl.textContent = `MCP · ${label}`;
    nameEl.title = m.action;
    const subEl = entry.card.querySelector(".tool-sub");
    const subText = m.summary || m.error || "";
    subEl.textContent = subText;
    subEl.title = subText;
    subEl.classList.toggle("hidden", !subText);
    const se = entry.card.querySelector(".tool-state");
    const elapsed = st === "completed" || st === "failed" ? Date.now() - entry.startedAt : 0;
    se.textContent = localizedToolState(st, elapsed);
    se.className = `tool-state ${st}`;
    renderToolDetail(entry.card, { fullTarget: `mcp:${m.action}`, outText: m.error || m.summary || "" });
    scrollBottom();
  },
  "office:request": async (m) => {
    const opKey = `rpc:${m.rpcId}`;
    const label = friendlyToolTitle(m.action);
    state.activeOps.set(opKey, label);
    syncActivityUi(`${t("actTool")} ${label}...`);
    try {
      const result = await executeOfficeAction(m.action, m.params || {});
      sendWs({ type: "office:response", rpcId: m.rpcId, ok: true, result });
      if (!READ_ONLY_ACTIONS.has(m.action)) scheduleRefreshDeck(200);
    } catch (err) {
      sendWs({ type: "office:response", rpcId: m.rpcId, ok: false, error: err?.message || String(err) });
    } finally {
      state.activeOps.delete(opKey);
      if (state.activeTurn) syncActivityUi(t("actThinking"));
      else syncActivityUi();
    }
  },
};

function applyAcpStatus(msg) {
  const acp = msg.status?.acp || msg.status;
  if (!acp) return;
  const isMcpOnly = acp.backendMode === "mcp-only";
  state.mcpOnly = isMcpOnly;
  els.acpToolbar.classList.toggle("hidden", isMcpOnly);
  els.composerFooter.classList.toggle("hidden", isMcpOnly);
  renderQueue();
  syncEmptyStateCopy();
  if (isMcpOnly) {
    setStatus("connected", t("mcpOnlyTitle"));
    showAlert("");
    return;
  }
  if (acp.initialized) {
    if (acp.sessionId && acp.sessionId !== state.acpSessionId) {
      state.acpSessionId = acp.sessionId;
      state.turboSyncedSessionId = null;
    }
    const label = acp.backendLabel || "ACP";
    setStatus("connected", `${label} ${acp.agentInfo?.version ? `v${acp.agentInfo.version}` : ""}${acp.activeAgent ? ` · ${acp.activeAgent}` : ""}`.trim());
    renderConfigs(acp.configOptions);
    if (acp.usage) updateUsage(acp.usage.used, acp.usage.size);
    showAlert("");
  } else if (acp.lastError) {
    setStatus("error", "ACP backend needs attention");
    showAlert(acp.lastError);
  }
}

/** Refreshes `uiSessionToken` from Bridge after a Bridge restart so WS never loops on 403. */
async function refreshSessionToken() {
  try {
    const res = await fetch("./taskpane.html", { cache: "no-store" });
    if (!res.ok) return false;
    const html = await res.text();
    const match = html.match(/<meta\s+name="ppt-live-session"\s+content="([^"]+)"/i);
    if (match?.[1] && match[1] !== "__PPT_LIVE_SESSION_TOKEN__") {
      state.sessionToken = match[1];
      return true;
    }
  } catch {}
  return false;
}

function connect() {
  if (state.reconnectTimer) { clearTimeout(state.reconnectTimer); state.reconnectTimer = null; }
  const ws = new WebSocket(`${location.protocol === "https:" ? "wss:" : "ws:"}//${location.host}/ws?token=${encodeURIComponent(state.sessionToken)}`);
  state.ws = ws;
  let openedOnce = false;
  setStatus("connecting", "Connecting to Bridge...");

  ws.onopen = () => {
    openedOnce = true;
    state.connected = true;
    showAlert("");
    setStatus("connected", "Bridge connected · Initializing...");
    announceHost();
  };
  ws.onmessage = (ev) => {
    try { const m = JSON.parse(ev.data); WS_HANDLERS[m.type]?.(m); } catch {}
  };
  ws.onclose = () => {
    state.connected = false;
    state.activeOps.clear();
    resetTurnUi();
    setStatus("error", "Disconnected — retrying...");
    state.reconnectTimer = setTimeout(async () => {
      await refreshSessionToken();
      connect();
    }, 1500);
  };
}

async function dispatchPrompt(text) {
  if (!text) return;
  if (!state.connected) return showAlert("Bridge disconnected. Start `npm start`.");
  const epoch = ++state.sendEpoch;
  state.userStopped = false;
  state.activeTurn = true;
  state.preparingContext = true;
  syncComposerMode();
  appendMsg("msg-user", text);
  ensureBubble();
  syncActivityUi(els.attachContextCheck.checked && state.hostInfo?.hostedInPowerPoint ? t("actContext") : t("actSending"));
  try {
    const deckContext = els.attachContextCheck.checked && state.hostInfo?.hostedInPowerPoint ? await getQuickActiveContext() : null;
    if (epoch !== state.sendEpoch) return;
    state.preparingContext = false;
    if (!state.connected) {
      resetTurnUi();
      return showAlert("Bridge disconnected while preparing slide context.");
    }
    syncActivityUi(t("actSending"));
    sendWs({ type: "chat:send", text, deckContext });
  } catch (err) {
    if (epoch !== state.sendEpoch) return;
    resetTurnUi();
    appendMsg("msg-system", err?.message || "Failed to send prompt.");
  }
}

async function sendPrompt(override = null) {
  const text = (override ?? els.promptInput.value).trim();
  if (!text) return;
  if (!state.connected) return showAlert("Bridge disconnected. Start `npm start`.");
  if (override === null) els.promptInput.value = "";
  if (state.activeTurn) {
    promptQueue.enqueue(text);
    renderQueue();
    return;
  }
  return dispatchPrompt(text);
}

applyLang();
syncTrustUi();
els.trustPptToolsCheck.onchange = () => setTrustPptTools(els.trustPptToolsCheck.checked);
els.turboModeCheck.onchange = () => setTurboMode(els.turboModeCheck.checked);
els.sendBtn.onclick = () => sendPrompt();
els.stopBtn.onclick = () => {
  state.userStopped = true;
  if (state.preparingContext) {
    state.sendEpoch += 1;
    resetTurnUi();
    return;
  }
  sendWs({ type: "chat:cancel" });
};
els.refreshContextBtn.onclick = refreshDeck;
els.reconnectBtn.onclick = () => sendWs({ type: "session:reconnect" });
els.langToggle.onclick = () => { state.lang = state.lang === "en" ? "zh" : "en"; applyLang(); };
els.newSessionBtn.onclick = () => {
  els.chatStream.querySelectorAll(".msg, .tool-card").forEach((n) => n.remove());
  state.mcpFeed.clear();
  promptQueue.clear();
  renderQueue();
  els.emptyState.classList.remove("hidden");
  updateScrollBtn();
  if (!state.mcpOnly) sendWs({ type: "session:new" });
};
els.chatStream.addEventListener("scroll", updateScrollBtn, { passive: true });
els.scrollBottomBtn.onclick = () => scrollBottom(true);
els.promptInput.onkeydown = (e) => {
  if (e.isComposing) return;
  if (e.key === "Enter" && !e.shiftKey) {
    e.preventDefault();
    sendPrompt();
  } else if (e.key === "ArrowUp" && !els.promptInput.value && promptQueue.snapshot().items.length > 0) {
    e.preventDefault();
    recallQueued();
  }
};
for (const [id, sel] of [["model", els.modelSelect], ["thought_level", els.thinkingSelect], ["mode", els.modeSelect]]) {
  sel.onchange = () => {
    if (id === "mode") {
      if (sel.value === TURBO_MODE_VALUE) {
        setTurboMode(true);
        return;
      }
      state.lastNonTurboMode = sel.value;
      if (state.turboMode) setTurboMode(false, { syncBackend: false });
    }
    sendWs({ type: "session:set_config", configId: id, value: sel.value });
  };
}
document.querySelectorAll(".quick-chip").forEach((chip) => {
  chip.onclick = () => sendPrompt(chip.getAttribute(state.lang === "zh" ? "data-prompt-zh" : "data-prompt-en"));
});

let connectedOnce = false;
let selectionListenerBound = false;
const startWs = () => { if (!connectedOnce) { connectedOnce = true; connect(); } };
if (window.Office?.onReady) {
  window.Office.onReady(() => {
    startWs();
    // Always re-announce real PowerPoint host info even if the 1200ms preview timer fired first
    announceHost();
    if (!selectionListenerBound && window.Office?.context?.document?.addHandlerAsync && window.Office?.EventType?.DocumentSelectionChanged) {
      selectionListenerBound = true;
      try {
        window.Office.context.document.addHandlerAsync(
          window.Office.EventType.DocumentSelectionChanged,
          () => scheduleRefreshDeck(150)
        );
      } catch {}
    }
  });
  setTimeout(startWs, 1200);
} else {
  startWs();
}
