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
    attachContext: "Attach slide context", trustPptTools: "Auto-approve PPT tools", turboToggle: "⚡ Turbo", turboModeOption: "⚡ Turbo (Allow all)", enableTurboBtn: "⚡ Turbo (Allow all)", addImage: "Image", imgTooMany: "Up to 6 images per message.", imgReadErr: "Could not read image", send: "Send", queueSend: "Queue", stop: "Stop",
    allowAllPptBtn: "Always allow PPT tools",
    placeholder: "Ask Antigravity to inspect, edit, or add slides (paste or drop images)...",
    placeholderBusy: "Working — type next prompt to queue (↑ to edit last)...",
    placeholderSlide: "Follow up on Slide {n} (isolated to this slide)...",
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
    actQueuedWorker: "Queued — waiting for parallel worker slot...",
    actStartingWorker: "Starting dedicated Antigravity worker...",
    actWorking: "Working...",
    jumpBottom: "↓ Jump to latest",
    thoughtExpand: "Thinking (click to expand)",
    stRunning: "Running", stDone: "Done", stFailed: "Failed",
    detailTarget: "Target", detailInput: "Input", detailOutput: "Result",
    queueTitle: "Queued", queueClear: "Clear", queueNow: "Send now", queueEdit: "Edit", queueDelete: "Delete", queueSteering: "Sending next…",
    modsTitle: "🧩 Skill Mods (Auto-triggered)", modsAllOn: "All On", modsAllOff: "All Off",
    modsHint: "Zero manual install. Toggle mods on/off like game mods — enabled skills trigger automatically in chat.",
    modsTriggers: "Triggers",
    parallelBtn: "🧵 Parallel", parallelTitle: "🧵 Parallel Slide Workers",
    parallelHint: "Leave comments on different slides — each slide spawns its own isolated Antigravity worker in parallel.",
    parallelLaunch: "⚡ Launch Parallel",
    parallelEmpty: "Open a PowerPoint deck with slides to comment on multiple pages in parallel.",
    parallelInputPh: "Comment for Slide {n} (e.g. redesign with design-skill)...",
    parallelDraftNone: "Type comments on 1+ slides",
    parallelDraftCount: "{n} slide(s) ready",
    mainThread: "💬 Main",
    slideScopeBanner: "Isolated parallel worker pinned to Slide {n} ({title}) — edits are mechanically locked to this slide.",
  },
  zh: {
    model: "模型", thinking: "思考", mode: "模式", refresh: "刷新", reconnect: "重连",
    welcomeTitle: "在 PowerPoint 中实时协作",
    welcomeDesc: "通过 Google 官方 ACP 协议直连本机 Antigravity。可读取母版与当前页、原地修改文本版式，或插入继承企业母版主题的原生可编辑幻灯片。",
    chipAuditTitle: "审阅当前幻灯片", chipAuditSub: "检查信息层级、排版密度与清晰度",
    chipPolishTitle: "原地润色当前页", chipPolishSub: "精简为高管汇报要点并保留原样式",
    chipInsertTitle: "插入母版风格新页", chipInsertSub: "原生 KPI 卡片、表格与可编辑图表",
    attachContext: "附带当前页", trustPptTools: "自动允许 PPT 工具", turboToggle: "⚡ Turbo", turboModeOption: "⚡ Turbo（全部放行）", enableTurboBtn: "⚡ Turbo（全部放行）", addImage: "图片", imgTooMany: "单条消息最多附带 6 张图片。", imgReadErr: "图片读取失败", send: "发送", queueSend: "排队", stop: "停止",
    allowAllPptBtn: "本会话全部允许 PPT 工具",
    placeholder: "输入需求，或直接粘贴 / 拖拽图片给 Antigravity...",
    placeholderBusy: "任务运行中，继续输入将默认排队（空框按 ↑ 可取回修改）...",
    placeholderSlide: "继续追问第 {n} 页（仅修改本页，运行中继续输入将排队）...",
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
    actQueuedWorker: "排队中，等待并行工作槽位...",
    actStartingWorker: "正在为本页拉起独立 Antigravity 实例...",
    actWorking: "正在处理中...",
    jumpBottom: "↓ 回到底部",
    thoughtExpand: "思考过程（点击展开）",
    stRunning: "进行中", stDone: "完成", stFailed: "失败",
    detailTarget: "完整路径 / 目标", detailInput: "输入参数", detailOutput: "执行结果",
    queueTitle: "待发送队列", queueClear: "清空", queueNow: "立即发送", queueEdit: "取回修改", queueDelete: "删除", queueSteering: "即将立即发送…",
    modsTitle: "🧩 Skill Mods（对话自动触发 · 免手动挂载）", modsAllOn: "全开", modsAllOff: "全关",
    modsHint: "像 Mod 一样一键开关。启用后对话提及即可自动触发，关闭则完全屏蔽。",
    modsTriggers: "触发词",
    parallelBtn: "🧵 并行", parallelTitle: "🧵 多页并行修改（每页独立 AGY）",
    parallelHint: "对不同页面分别写修改意见，点击后每页单独拉起独立 Antigravity 并行修改。",
    parallelLaunch: "⚡ 并行启动",
    parallelEmpty: "请在 PowerPoint 中打开包含页面的演示文稿，即可对多页并行批注。",
    parallelInputPh: "输入对第 {n} 页的修改意见（如：使用设计skill重排本页）...",
    parallelDraftNone: "在任意页面填写修改意见",
    parallelDraftCount: "已填写 {n} 页批注",
    mainThread: "💬 主对话",
    slideScopeBanner: "独立并行线程 · 已锁定第 {n} 页「{title}」— 所有写操作受桥接硬锁保护，不会误改其他页。",
  },
};

const $ = (id) => document.getElementById(id);
const els = Object.fromEntries(
  ["statusDot", "statusText", "langToggle", "newSessionBtn", "acpToolbar", "composerFooter", "modelSelect", "thinkingSelect", "modeSelect",
   "deckBadge", "refreshContextBtn", "modsBtn", "modsCount", "modsDrawer", "modsList", "modsAllOnBtn", "modsAllOffBtn", "modsCloseBtn",
   "parallelBtn", "parallelCount", "parallelDrawer", "parallelList", "parallelReloadBtn", "parallelCloseBtn", "parallelDraftInfo", "parallelLaunchBtn",
   "threadBar", "alertBanner", "alertMessage", "reconnectBtn", "chatStream", "scrollBottomBtn",
   "emptyState", "activityBar", "activityText", "activityTimer", "permissionDock", "queueDock", "attachContextCheck", "trustPptToolsCheck", "turboModeCheck", "usageMeter", "composerBox", "attachmentPreview", "imageFileInput", "attachImageBtn", "promptInput", "sendBtn", "stopBtn"].map((id) => [id, $(id)])
);

const TRUST_STORAGE_KEY = "ppt_live_trust_ppt_mcp";
const TURBO_STORAGE_KEY = "ppt_live_turbo_mode";
const MODS_STORAGE_KEY = "ppt_live_enabled_mods";
const PANE_SESSION_KEY = "ppt_live_pane_id";

const loadBoolPref = (k) => { try { return localStorage.getItem(k) === "1"; } catch { return false; } };
const saveBoolPref = (k, val) => { try { localStorage.setItem(k, val ? "1" : "0"); } catch {} };
const loadModsPref = () => {
  try {
    const raw = localStorage.getItem(MODS_STORAGE_KEY);
    if (raw === null) return null;
    const arr = JSON.parse(raw);
    return Array.isArray(arr) ? arr.map(String) : null;
  } catch { return null; }
};
const saveModsPref = (arr) => { try { localStorage.setItem(MODS_STORAGE_KEY, JSON.stringify(arr)); } catch {} };

function getOrCreatePaneId() {
  try {
    let id = sessionStorage.getItem(PANE_SESSION_KEY);
    if (id && /^[a-zA-Z0-9_-]{4,64}$/.test(id)) return id;
    const rand = (crypto.randomUUID?.() || `${Date.now()}_${Math.random().toString(36).slice(2)}`).replace(/[^a-zA-Z0-9_-]/g, "").slice(0, 16);
    id = `pane_${rand}`;
    sessionStorage.setItem(PANE_SESSION_KEY, id);
    return id;
  } catch {
    return `pane_${Math.random().toString(36).slice(2, 12)}`;
  }
}

const state = {
  lang: (navigator.language || "").toLowerCase().startsWith("zh") ? "zh" : "en",
  paneId: getOrCreatePaneId(),
  ws: null, connected: false,
  trustPptTools: loadBoolPref(TRUST_STORAGE_KEY),
  turboMode: loadBoolPref(TURBO_STORAGE_KEY),
  lastNonTurboMode: "default",
  lastConfigOpts: null,
  turboSyncedSessionId: null,
  acpSessionId: null,
  hostInfo: null, mcpOnly: false,
  sessionToken: document.querySelector('meta[name="ppt-live-session"]')?.getAttribute("content") || "",
  reconnectTimer: null,
  skillMods: [],
  enabledMods: loadModsPref(), // null = default all enabled until catalog arrives
  slideOutline: [],
  slideDrafts: new Map(), // slideId -> comment text
  pendingImages: [],      // [{ id, name, mimeType, data, dataUri, width, height, byteLength }]
  draftEpoch: 0,
  inFlightImages: 0,
  threads: new Map(),     // threadId -> ThreadObj
  activeThreadId: "main",
  perms: new Map(),       // requestId -> { ...msg, threadId }
  activeOps: new Map(),
  activityTick: null,
  baseStatusKind: "connecting",
  baseStatusText: "Connecting...",
};

const t = (k, vars = null) => {
  let s = I18N[state.lang]?.[k] || I18N.en[k] || k;
  if (vars) for (const [vk, vv] of Object.entries(vars)) s = s.replaceAll(`{${vk}}`, String(vv ?? ""));
  return s;
};
const isNearBottom = () => els.chatStream.scrollHeight - els.chatStream.scrollTop - els.chatStream.clientHeight < 72;
const updateScrollBtn = () => {
  const far = els.chatStream.scrollHeight - els.chatStream.scrollTop - els.chatStream.clientHeight > 120;
  els.scrollBottomBtn.classList.toggle("hidden", !far);
};
const scrollBottom = (force = false) => {
  if (force || isNearBottom()) els.chatStream.scrollTop = els.chatStream.scrollHeight;
  updateScrollBtn();
};

function getEnabledModsList() {
  if (Array.isArray(state.enabledMods)) return state.enabledMods;
  if (!state.skillMods.length) return null;
  return state.skillMods.filter((m) => m.defaultEnabled !== false).map((m) => m.id);
}

const permKey = (threadId, requestId) => `${String(threadId || "main")}:${String(requestId)}`;

function getExistingThread(threadId = "main") {
  const id = String(threadId || "main");
  if (id === "main") return ensureThread("main");
  return state.threads.get(id) || null;
}

/* -------------------- Per-Thread State & DOM Panes -------------------- */

function ensureThread(threadId = "main", meta = {}) {
  const id = String(threadId || "main");
  let th = state.threads.get(id);
  if (th) {
    if (meta.slideId) th.slideId = meta.slideId;
    if (meta.slideIndex) th.slideIndex = meta.slideIndex;
    if (meta.slideTitle !== undefined) th.slideTitle = meta.slideTitle;
    if (meta.status) th.status = meta.status;
    return th;
  }
  const paneEl = document.createElement("div");
  paneEl.className = `thread-pane${id === state.activeThreadId ? "" : " hidden"}`;
  paneEl.dataset.threadId = id;
  els.chatStream.appendChild(paneEl);

  th = {
    id,
    kind: meta.kind || (id === "main" ? "main" : "slide"),
    slideId: meta.slideId || null,
    slideIndex: meta.slideIndex || null,
    slideTitle: meta.slideTitle || "",
    comment: meta.comment || "",
    status: meta.status || "idle",
    activeTurn: false,
    preparingContext: false,
    sendEpoch: 0,
    userStopped: false,
    paneEl,
    bubble: null,
    text: "",
    thought: "",
    tools: new Map(),
    mcpFeed: new Map(),
    queue: createPromptQueue(),
    activityLabel: "",
    activityStart: 0,
  };
  state.threads.set(id, th);

  if (th.kind === "slide") {
    const scope = document.createElement("div");
    scope.className = "thread-scope-banner";
    scope.textContent = t("slideScopeBanner", { n: th.slideIndex || "?", title: th.slideTitle || th.slideId || "Slide" });
    paneEl.appendChild(scope);
    if (th.comment) appendMsgTo(th, "msg-user", th.comment);
  }
  return th;
}

const activeThread = () => ensureThread(state.activeThreadId);

function switchThread(threadId) {
  const id = state.threads.has(threadId) ? threadId : "main";
  state.activeThreadId = id;
  for (const th of state.threads.values()) {
    th.paneEl.classList.toggle("hidden", th.id !== id);
  }
  const cur = activeThread();
  const showEmpty = id === "main" && cur.paneEl.children.length === 0;
  els.emptyState.classList.toggle("hidden", !showEmpty);
  renderThreadBar();
  syncComposerMode();
  renderQueue();
  renderPermissions();
  syncActivityUi();
  scrollBottom(true);
}

function renderThreadBar() {
  const slideThreads = [...state.threads.values()].filter((th) => th.kind === "slide");
  const runningSlides = slideThreads.filter((th) => th.status === "queued" || th.status === "starting" || th.status === "running" || th.activeTurn).length;
  els.parallelCount.textContent = String(runningSlides);
  els.parallelCount.classList.toggle("hidden", runningSlides === 0);

  els.threadBar.classList.toggle("hidden", slideThreads.length === 0);
  els.threadBar.innerHTML = "";
  if (slideThreads.length === 0) return;

  const permThreads = new Set([...state.perms.values()].map((p) => p.threadId || "main"));

  for (const th of state.threads.values()) {
    const tab = document.createElement("div");
    tab.className = `thread-tab${th.id === state.activeThreadId ? " active" : ""}`;
    tab.setAttribute("role", "tab");
    tab.onclick = () => switchThread(th.id);

    const dotState = th.activeTurn ? "running" : th.status || "idle";
    const dot = Object.assign(document.createElement("span"), { className: `thread-dot ${dotState}` });
    const permMark = permThreads.has(th.id) ? "🔐 " : "";
    const labelText = th.kind === "main"
      ? `${permMark}${t("mainThread")}`
      : `${permMark}P${th.slideIndex || "?"}${th.slideTitle ? ` · ${th.slideTitle}` : ""}`;
    const label = Object.assign(document.createElement("span"), { className: "thread-tab-label", textContent: labelText, title: th.comment || labelText });
    tab.append(dot, label);

    if (th.kind === "slide") {
      const closeBtn = Object.assign(document.createElement("button"), { className: "thread-close", type: "button", textContent: "×", title: "Close worker" });
      closeBtn.onclick = (e) => {
        e.stopPropagation();
        sendWs({ type: "worker:close", threadId: th.id });
        removeLocalThread(th.id);
      };
      tab.appendChild(closeBtn);
    }
    els.threadBar.appendChild(tab);
  }
}

function removeLocalThread(threadId) {
  if (threadId === "main") return;
  const th = state.threads.get(threadId);
  if (!th) return;
  th.paneEl.remove();
  state.threads.delete(threadId);
  for (const [reqId, p] of [...state.perms.entries()]) {
    if ((p.threadId || "main") === threadId) state.perms.delete(reqId);
  }
  if (state.activeThreadId === threadId) switchThread("main");
  else { renderThreadBar(); renderPermissions(); syncActivityUi(); }
}

function syncThreadsFromServer(threads = []) {
  const seenIds = new Set(["main"]);
  for (const meta of threads) {
    seenIds.add(meta.threadId);
    const th = ensureThread(meta.threadId, meta);
    th.status = meta.status || th.status;
    if (meta.kind === "slide") {
      th.activeTurn = meta.status === "queued" || meta.status === "starting" || meta.status === "running" || Boolean(meta.activeTurn);
      if (meta.status === "queued" && !th.activityLabel) th.activityLabel = t("actQueuedWorker");
      if (meta.status === "starting") {
        th.activityLabel = t("actStartingWorker");
        if (!th.activityStart) th.activityStart = Date.now();
      }
      if (meta.status === "idle" || meta.status === "error") {
        th.activeTurn = false;
        if (th.bubble?.working) th.bubble.working.classList.add("hidden");
      }
    } else if (meta.threadId === "main") {
      th.activeTurn = meta.status === "running" || Boolean(meta.activeTurn);
      if (!th.activeTurn && th.bubble?.working) th.bubble.working.classList.add("hidden");
    }
  }
  for (const [id, th] of [...state.threads.entries()]) {
    if (th.kind === "slide" && !seenIds.has(id)) removeLocalThread(id);
  }
  renderThreadBar();
  syncComposerMode();
  syncActivityUi();
}

/* -------------------- Skill Mods UI -------------------- */

function renderModsUi() {
  const enabled = new Set(getEnabledModsList() || []);
  const total = state.skillMods.length;
  const activeCount = state.skillMods.filter((m) => enabled.has(m.id)).length;
  els.modsCount.textContent = total ? `${activeCount}/${total}` : "0";
  els.modsBtn.classList.toggle("active", !els.modsDrawer.classList.contains("hidden"));
  els.modsList.innerHTML = "";

  for (const mod of state.skillMods) {
    const isOn = enabled.has(mod.id);
    const card = document.createElement("div");
    card.className = `mod-card${isOn ? " enabled" : ""}`;

    const info = document.createElement("div");
    info.className = "mod-info";
    const head = document.createElement("div");
    head.className = "mod-head";
    head.append(
      Object.assign(document.createElement("span"), { className: "mod-title", textContent: state.lang === "zh" ? mod.titleZh : mod.titleEn }),
      Object.assign(document.createElement("span"), { className: "mod-cat", textContent: mod.category || "mod" })
    );
    const desc = Object.assign(document.createElement("div"), { className: "mod-desc", textContent: state.lang === "zh" ? mod.summaryZh : mod.summaryEn });
    const trig = Object.assign(document.createElement("div"), { className: "mod-trig", textContent: `${t("modsTriggers")}: ${(mod.triggers || []).slice(0, 4).join(" / ")}` });
    info.append(head, desc, trig);

    const sw = document.createElement("label");
    sw.className = "mod-switch";
    const cb = Object.assign(document.createElement("input"), { type: "checkbox", checked: isOn });
    cb.onchange = () => toggleSkillMod(mod.id, cb.checked);
    const slider = Object.assign(document.createElement("span"), { className: "mod-slider" });
    sw.append(cb, slider);

    card.append(info, sw);
    els.modsList.appendChild(card);
  }
}

function setEnabledMods(ids) {
  const valid = new Set(state.skillMods.map((m) => m.id));
  state.enabledMods = [...new Set(ids.filter((id) => valid.has(id)))];
  saveModsPref(state.enabledMods);
  renderModsUi();
  if (state.connected) sendWs({ type: "mods:set", enabledMods: state.enabledMods });
}

function toggleSkillMod(id, enabled) {
  const cur = new Set(getEnabledModsList() || []);
  if (enabled) cur.add(id);
  else cur.delete(id);
  setEnabledMods([...cur]);
}

/* -------------------- Parallel Slide Comments UI -------------------- */

async function loadParallelSlides() {
  if (!state.hostInfo?.hostedInPowerPoint) {
    state.slideOutline = [];
    renderParallelDrawer();
    return;
  }
  try {
    const ov = await executeOfficeAction("get_deck_overview", { maxPreviewChars: 60 });
    state.slideOutline = Array.isArray(ov?.slides) ? ov.slides : [];
  } catch {
    state.slideOutline = [];
  }
  renderParallelDrawer();
}

function updateParallelFooter() {
  let count = 0;
  for (const s of state.slideOutline) {
    if ((state.slideDrafts.get(s.slideId) || "").trim()) count++;
  }
  els.parallelDraftInfo.textContent = count > 0 ? t("parallelDraftCount", { n: count }) : t("parallelDraftNone");
  els.parallelLaunchBtn.disabled = count === 0 || !state.connected || state.mcpOnly;
  els.parallelLaunchBtn.textContent = count > 0 ? `${t("parallelLaunch")} (${count})` : t("parallelLaunch");
}

function renderParallelDrawer() {
  els.parallelBtn.classList.toggle("active", !els.parallelDrawer.classList.contains("hidden"));
  els.parallelList.innerHTML = "";
  if (!state.slideOutline.length) {
    els.parallelList.appendChild(Object.assign(document.createElement("div"), { className: "drawer-sub", textContent: t("parallelEmpty") }));
    updateParallelFooter();
    return;
  }
  for (const s of state.slideOutline) {
    const row = document.createElement("div");
    row.className = `slide-row${s.selected ? " selected" : ""}`;
    const head = document.createElement("div");
    head.className = "slide-row-head";
    const lbl = document.createElement("div");
    lbl.className = "slide-row-label";
    lbl.append(
      Object.assign(document.createElement("span"), { className: "slide-num", textContent: `P${s.slideIndex}` }),
      Object.assign(document.createElement("span"), { className: "slide-title", textContent: s.title || `(Slide ${s.slideIndex})`, title: s.title || "" })
    );
    head.appendChild(lbl);

    const inputRow = document.createElement("div");
    inputRow.className = "slide-input-row";
    const inp = Object.assign(document.createElement("input"), {
      className: "slide-comment-input",
      type: "text",
      value: state.slideDrafts.get(s.slideId) || "",
      placeholder: t("parallelInputPh", { n: s.slideIndex }),
    });
    const goBtn = Object.assign(document.createElement("button"), {
      className: "slide-go-btn",
      type: "button",
      textContent: "▶",
      title: t("parallelLaunch"),
      disabled: !inp.value.trim() || !state.connected || state.mcpOnly,
    });
    inp.oninput = () => {
      state.slideDrafts.set(s.slideId, inp.value);
      goBtn.disabled = !inp.value.trim() || !state.connected || state.mcpOnly;
      updateParallelFooter();
    };
    inp.onkeydown = (e) => {
      if (e.isComposing) return;
      if (e.key === "Enter" && inp.value.trim()) {
        e.preventDefault();
        launchParallelTasks([s]);
      }
    };
    goBtn.onclick = () => launchParallelTasks([s]);
    inputRow.append(inp, goBtn);
    row.append(head, inputRow);
    els.parallelList.appendChild(row);
  }
  updateParallelFooter();
}

function launchParallelTasks(targetSlides = null) {
  if (!state.connected) return showAlert("Bridge disconnected. Start `npm start`.");
  const list = targetSlides || state.slideOutline;
  const tasks = [];
  for (const s of list) {
    const comment = (state.slideDrafts.get(s.slideId) || "").trim();
    if (!comment) continue;
    tasks.push({ slideId: s.slideId, slideIndex: s.slideIndex, slideTitle: s.title || `Slide ${s.slideIndex}`, comment });
  }
  if (!tasks.length) return;
  for (const item of tasks) state.slideDrafts.delete(item.slideId);
  const mods = getEnabledModsList();
  sendWs({ type: "worker:spawn", tasks, ...(Array.isArray(mods) ? { enabledMods: mods } : {}) });
  els.parallelDrawer.classList.add("hidden");
  renderParallelDrawer();
}

/* -------------------- Tool Labels & Formatting -------------------- */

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
  return parts.length <= 2 ? s : parts.at(-1);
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
  const pptMatch = raw.match(/ppt_([a-z_]+)/i);
  if (pptMatch && TOOL_LABELS[pptMatch[1].toLowerCase()]) {
    const p2 = TOOL_LABELS[pptMatch[1].toLowerCase()];
    return state.lang === "zh" ? p2[0] : p2[1];
  }
  return shortenPathsInText(raw);
}

const SAFE_IMAGE_MIME_RE = /^image\/(?:png|jpe?g|webp|gif)$/i;
const SAFE_BASE64_RE = /^[A-Za-z0-9+/=\s]+$/;

function extractUpdateOutput(u = {}) {
  const texts = [];
  let imageDataUri = null;
  const walk = (node) => {
    if (!node) return;
    if (typeof node === "string") { texts.push(node); return; }
    if (Array.isArray(node)) { node.forEach(walk); return; }
    if (typeof node === "object") {
      if (node.type === "image" && typeof node.data === "string" && node.data.length > 0) {
        const mime = String(node.mimeType || "image/png").trim();
        const data = node.data.trim();
        if (SAFE_IMAGE_MIME_RE.test(mime) && SAFE_BASE64_RE.test(data)) {
          imageDataUri = `data:${mime.toLowerCase()};base64,${data.replace(/\s+/g, "")}`;
        }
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
  box.textContent = "";
  const appendBlock = (labelText, bodyText) => {
    box.appendChild(Object.assign(document.createElement("div"), { className: "tool-detail-label", textContent: labelText }));
    box.appendChild(Object.assign(document.createElement("pre"), { textContent: bodyText }));
  };
  if (fullTarget) appendBlock(t("detailTarget"), String(fullTarget));
  if (rawInput && (typeof rawInput === "string" ? rawInput.trim() : Object.keys(rawInput).length)) {
    const s = typeof rawInput === "string" ? rawInput : JSON.stringify(rawInput, null, 2);
    appendBlock(t("detailInput"), s.slice(0, 1200));
  }
  if (imageDataUri && /^data:image\/(?:png|jpe?g|webp|gif);base64,[A-Za-z0-9+/=]+$/i.test(imageDataUri)) {
    const img = document.createElement("img");
    img.src = imageDataUri;
    img.alt = "Slide preview";
    box.appendChild(img);
  }
  if (outText) appendBlock(t("detailOutput"), String(outText).slice(0, 1500));
  box.classList.toggle("hidden", box.childElementCount === 0);
}

const sendWs = (payload) => { if (state.ws?.readyState === 1) state.ws.send(JSON.stringify(payload)); };

function anyThreadBusy() {
  for (const th of state.threads.values()) {
    if (th.activeTurn || th.status === "starting" || th.status === "running") return true;
  }
  return state.activeOps.size > 0;
}

function formatElapsed(ms) {
  const sec = Math.max(0, Math.floor(ms / 1000));
  return sec < 60 ? `${sec}s` : `${Math.floor(sec / 60)}m ${sec % 60}s`;
}

function setStatus(kind, text) {
  state.baseStatusKind = kind;
  state.baseStatusText = text;
  if (!anyThreadBusy()) {
    els.statusDot.className = `status-dot ${kind}`;
    els.statusText.textContent = text;
  }
}

function syncActivityUi(label = null, threadId = state.activeThreadId) {
  const th = getExistingThread(threadId);
  if (th && label !== null) th.activityLabel = label;

  const cur = activeThread();
  const isWaitingPerm = [...state.perms.values()].some((p) => (p.threadId || "main") === cur.id) || (state.perms.size > 0 && cur.activeTurn);
  const curBusy = cur.activeTurn || cur.status === "starting" || cur.status === "queued" || (cur.id === "main" && state.activeOps.size > 0);
  const anyBusy = anyThreadBusy();

  if (curBusy) {
    if (!cur.activityStart) cur.activityStart = Date.now();
    const displayLabel = isWaitingPerm
      ? t("actWaitingPerm")
      : cur.activityLabel || (cur.status === "queued" ? t("actQueuedWorker") : cur.status === "starting" ? t("actStartingWorker") : state.activeOps.size > 0 ? `${t("actTool")} ${[...state.activeOps.values()].at(-1)}...` : t("actWorking"));
    els.activityBar.classList.remove("hidden");
    els.activityBar.classList.toggle("waiting", isWaitingPerm || cur.status === "queued");
    els.activityText.textContent = displayLabel;
    els.activityTimer.textContent = formatElapsed(Date.now() - cur.activityStart);
    if (cur.bubble?.working) {
      cur.bubble.working.classList.remove("hidden");
      cur.bubble.workingText.textContent = displayLabel;
    }
    if (!state.activityTick) {
      state.activityTick = setInterval(() => {
        const a = activeThread();
        if (a.activityStart) els.activityTimer.textContent = formatElapsed(Date.now() - a.activityStart);
      }, 1000);
    }
  } else {
    cur.activityStart = 0;
    cur.activityLabel = "";
    els.activityBar.classList.add("hidden");
    els.activityBar.classList.remove("waiting");
    if (cur.bubble?.working) cur.bubble.working.classList.add("hidden");
    if (state.activityTick && !anyBusy) { clearInterval(state.activityTick); state.activityTick = null; }
  }

  if (anyBusy) {
    els.statusDot.className = "status-dot working";
    const busyThreads = [...state.threads.values()].filter((x) => x.activeTurn || x.status === "starting" || x.status === "running");
    const firstBusy = busyThreads[0];
    els.statusText.textContent = busyThreads.length > 1
      ? (state.lang === "zh" ? `并行运行中（${busyThreads.length} 个 AGY 线程）` : `Running (${busyThreads.length} parallel AGY threads)`)
      : (firstBusy?.activityLabel || (state.activeOps.size > 0 ? `${t("actTool")} ${[...state.activeOps.values()].at(-1)}...` : t("actWorking")));
  } else {
    els.statusDot.className = `status-dot ${state.baseStatusKind}`;
    els.statusText.textContent = state.baseStatusText;
  }
}

function showAlert(msg) {
  els.alertMessage.textContent = msg || "";
  els.alertBanner.classList.toggle("hidden", !msg);
}

function syncEmptyStateCopy() {
  const h2 = els.emptyState.querySelector("h2");
  const p = els.emptyState.querySelector("p");
  const grid = els.emptyState.querySelector(".quick-grid");
  if (state.mcpOnly) {
    h2.textContent = t("mcpOnlyTitle");
    p.textContent = t("mcpOnlyDesc");
    grid.classList.add("hidden");
  } else {
    h2.textContent = t("welcomeTitle");
    p.textContent = t("welcomeDesc");
    grid.classList.remove("hidden");
  }
}

function syncComposerMode() {
  const cur = activeThread();
  const busy = cur.activeTurn;
  els.stopBtn.classList.toggle("hidden", !busy);
  els.sendBtn.textContent = busy ? t("queueSend") : t("send");
  els.sendBtn.classList.toggle("queue-mode", busy);
  els.promptInput.placeholder = busy
    ? t("placeholderBusy")
    : cur.kind === "slide"
      ? t("placeholderSlide", { n: cur.slideIndex || "?" })
      : t("placeholder");
}

function renderQueue() {
  const cur = activeThread();
  const { items, steerPending } = cur.queue.snapshot();
  const total = items.length + (steerPending ? 1 : 0);
  els.queueDock.classList.toggle("hidden", total === 0 || state.mcpOnly);
  els.queueDock.innerHTML = "";
  if (total === 0 || state.mcpOnly) return;

  const header = document.createElement("div");
  header.className = "queue-header";
  header.appendChild(Object.assign(document.createElement("span"), { textContent: `${t("queueTitle")} (${total})` }));
  const clearBtn = Object.assign(document.createElement("button"), { className: "link-btn", type: "button", textContent: t("queueClear") });
  clearBtn.onclick = () => { cur.queue.clear(); renderQueue(); };
  header.appendChild(clearBtn);
  els.queueDock.appendChild(header);

  const renderCard = (item, idxLabel, isSteering) => {
    const card = document.createElement("div");
    card.className = `queue-item${isSteering ? " steering" : ""}`;
    const row = document.createElement("div");
    row.className = "queue-row";
    const imgBadge = item.images?.length ? `🖼️×${item.images.length} ` : "";
    const labelText = `${imgBadge}${item.text || ""}`.trim();
    row.append(
      Object.assign(document.createElement("span"), { className: "queue-idx", textContent: idxLabel }),
      Object.assign(document.createElement("div"), { className: "queue-text", textContent: labelText, title: labelText })
    );
    const actions = document.createElement("div");
    actions.className = "queue-actions";
    if (!isSteering) {
      const nowBtn = Object.assign(document.createElement("button"), { className: "q-btn now", type: "button", textContent: t("queueNow") });
      nowBtn.onclick = () => triggerImmediateQueued(cur, item.id);
      actions.appendChild(nowBtn);
    } else {
      actions.appendChild(Object.assign(document.createElement("span"), { className: "queue-idx", textContent: t("queueSteering") }));
    }
    const editBtn = Object.assign(document.createElement("button"), { className: "q-btn", type: "button", textContent: t("queueEdit") });
    editBtn.onclick = () => recallQueued(cur, item.id);
    const delBtn = Object.assign(document.createElement("button"), { className: "q-btn danger", type: "button", textContent: t("queueDelete") });
    delBtn.onclick = () => { cur.queue.remove(item.id); renderQueue(); };
    actions.append(editBtn, delBtn);
    card.append(row, actions);
    els.queueDock.appendChild(card);
  };

  if (steerPending) renderCard(steerPending, "⚡", true);
  items.forEach((item, i) => renderCard(item, `#${i + 1}`, false));
}

function recallQueued(th = activeThread(), id = null) {
  const snap = th.queue.snapshot();
  const target = id ? (snap.steerPending?.id === id ? snap.steerPending : snap.items.find((x) => x.id === id)) : snap.items.at(-1);
  if (!target) return;
  if ((target.images?.length || 0) + state.pendingImages.length > MAX_ATTACHED_IMAGES) {
    showAlert(t("imgTooMany"));
    return;
  }
  const res = id
    ? th.queue.recall(id, els.promptInput.value, state.pendingImages)
    : th.queue.recallLast(els.promptInput.value, state.pendingImages);
  if (!res) return;
  els.promptInput.value = res.nextDraft;
  state.pendingImages = res.nextImages || [];
  renderAttachmentPreview();
  els.promptInput.focus();
  els.promptInput.setSelectionRange(els.promptInput.value.length, els.promptInput.value.length);
  renderQueue();
}

function triggerImmediateQueued(th, id) {
  if (!state.connected) return showAlert("Bridge disconnected. Start `npm start`.");
  const item = th.queue.requestImmediate(id);
  if (!item) return;
  th.userStopped = false;
  renderQueue();
  if (!th.activeTurn) {
    const next = th.queue.consumeNext({ allowAutoDrain: false });
    renderQueue();
    if (next) dispatchPrompt(th, next.item.text, next.item.images || []);
    return;
  }
  if (th.preparingContext) {
    th.sendEpoch += 1;
    th.preparingContext = false;
    resetTurnUi(th);
    const next = th.queue.consumeNext({ allowAutoDrain: false });
    renderQueue();
    if (next) dispatchPrompt(th, next.item.text, next.item.images || []);
    return;
  }
  syncActivityUi(t("actInterrupting"), th.id);
  sendWs({ type: "chat:cancel", threadId: th.id });
}

function applyLang() {
  document.querySelectorAll("[data-i18n]").forEach((n) => { n.textContent = t(n.getAttribute("data-i18n")); });
  syncEmptyStateCopy();
  syncComposerMode();
  renderQueue();
  renderModsUi();
  if (!els.parallelDrawer.classList.contains("hidden")) renderParallelDrawer();
  renderThreadBar();
  if (state.lastConfigOpts) renderConfigs(state.lastConfigOpts);
  syncTrustUi();
  if (state.perms.size > 0) renderPermissions();
  if (state.mcpOnly && state.connected) setStatus("connected", t("mcpOnlyTitle"));
  if (state.hostInfo && !state.hostInfo.hostedInPowerPoint) els.deckBadge.textContent = t("browserPreview");
}

function appendMsgTo(th, cls, text, images = []) {
  if (th.id === "main" && state.activeThreadId === "main") els.emptyState.classList.add("hidden");
  const div = document.createElement("div");
  div.className = `msg ${cls}`;
  if (Array.isArray(images) && images.length > 0) {
    const strip = document.createElement("div");
    strip.className = "msg-user-images";
    for (const img of images) {
      if (img?.dataUri && /^data:image\/(?:png|jpe?g|webp|gif);base64,[A-Za-z0-9+/=]+$/i.test(img.dataUri)) {
        const el = document.createElement("img");
        el.src = img.dataUri;
        el.alt = img.name || "Attached image";
        el.title = img.name || "";
        strip.appendChild(el);
      }
    }
    if (strip.childElementCount > 0) div.appendChild(strip);
  }
  if (text) {
    div.appendChild(document.createTextNode(text));
  }
  th.paneEl.appendChild(div);
  if (th.id === state.activeThreadId) scrollBottom(true);
}

function ensureBubble(th) {
  if (th.bubble) return th.bubble;
  if (th.id === "main" && state.activeThreadId === "main") els.emptyState.classList.add("hidden");
  const wrap = document.createElement("div");
  wrap.className = "msg msg-assistant";
  wrap.innerHTML = `<details class="thought-box hidden"><summary class="thought-summary">${escapeHtml(t("thoughtExpand"))}</summary><div class="thought-content"></div></details><div class="tool-list hidden"></div><div class="msg-body"></div><div class="bubble-working hidden"><span class="working-dots"><i></i><i></i><i></i></span><span class="working-text"></span></div>`;
  th.paneEl.appendChild(wrap);
  th.bubble = {
    thoughtBox: wrap.querySelector(".thought-box"),
    thoughtSummary: wrap.querySelector(".thought-summary"),
    thoughtContent: wrap.querySelector(".thought-content"),
    toolList: wrap.querySelector(".tool-list"),
    body: wrap.querySelector(".msg-body"),
    working: wrap.querySelector(".bubble-working"),
    workingText: wrap.querySelector(".working-text"),
  };
  th.text = ""; th.thought = ""; th.tools = new Map();
  if (th.id === state.activeThreadId) scrollBottom(true);
  return th.bubble;
}

function resetTurnUi(th) {
  if (th.bubble?.working) th.bubble.working.classList.add("hidden");
  th.activeTurn = false;
  th.preparingContext = false;
  th.activityStart = 0;
  th.activityLabel = "";
  th.bubble = null;
  let clearedPerm = false;
  for (const [k, p] of [...state.perms.entries()]) {
    if ((p.threadId || "main") === th.id) {
      state.perms.delete(k);
      clearedPerm = true;
    }
  }
  if (clearedPerm) renderPermissions();
  if (th.id === state.activeThreadId) syncComposerMode();
  renderThreadBar();
  syncActivityUi(null, th.id);
}

function finishTurn(th, { allowAutoDrain = true } = {}) {
  const wasUserStopped = th.userStopped;
  th.userStopped = false;
  resetTurnUi(th);
  refreshDeck();
  if (!state.connected) return;
  const next = th.queue.consumeNext({ allowAutoDrain: allowAutoDrain && !wasUserStopped });
  if (th.id === state.activeThreadId) renderQueue();
  if (next) dispatchPrompt(th, next.item.text, next.item.images || []);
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
        const hasAuto = opt.options.some((o) => o.value === "auto");
        if (hasAuto && opt.currentValue !== "auto" && state.connected && state.turboSyncedSessionId !== (state.acpSessionId || "active")) {
          state.turboSyncedSessionId = state.acpSessionId || "active";
          sendWs({ type: "session:set_config", threadId: "main", configId: "mode", value: "auto" });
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
    if (state.turboMode && hasTurboOpt) els.modeSelect.value = TURBO_MODE_VALUE;
    else if (!state.turboMode && els.modeSelect.value === TURBO_MODE_VALUE) els.modeSelect.value = state.lastNonTurboMode || "default";
  }
}

function drainAutoApprovedPermissions() {
  for (const [key, req] of [...state.perms.entries()]) {
    if (shouldAutoApprovePermission(req.toolCall, { trustPptTools: state.trustPptTools, turboMode: state.turboMode })) {
      const optionId = pickAllowOptionId(req.options, { preferAlways: true });
      sendWs({ type: "permission:respond", threadId: req.threadId || "main", requestId: req.requestId, optionId });
      state.perms.delete(key);
    }
  }
  renderPermissions();
  renderThreadBar();
}

function handleIncomingPermission(m) {
  const tid = m.threadId || "main";
  if (tid !== "main" && !state.threads.has(tid)) return;
  if (shouldAutoApprovePermission(m.toolCall, { trustPptTools: state.trustPptTools, turboMode: state.turboMode })) {
    const optionId = pickAllowOptionId(m.options, { preferAlways: true });
    sendWs({ type: "permission:respond", threadId: tid, requestId: m.requestId, optionId });
    return;
  }
  state.perms.set(permKey(tid, m.requestId), { ...m, threadId: tid });
  renderPermissions();
  renderThreadBar();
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
      sendWs({ type: "session:set_config", threadId: "main", configId: "mode", value: "auto" });
    }
    drainAutoApprovedPermissions();
  } else if (syncBackend && state.connected) {
    state.turboSyncedSessionId = null;
    const restore = state.lastNonTurboMode && state.lastNonTurboMode !== TURBO_MODE_VALUE ? state.lastNonTurboMode : "default";
    sendWs({ type: "session:set_config", threadId: "main", configId: "mode", value: restore });
  }
}

function renderPermissions() {
  // Prioritize active thread's pending permissions, then surface any background worker permission so it never stalls silently
  const all = [...state.perms.values()];
  const req = all.find((p) => (p.threadId || "main") === state.activeThreadId) || all[0];
  els.permissionDock.classList.toggle("hidden", !req);
  els.permissionDock.innerHTML = "";
  if (!req) { syncActivityUi(); return; }

  const isPptMcp = isPowerPointMcpToolCall(req.toolCall);
  const friendly = friendlyToolTitle(
    req.toolCall?.rawInput?.ToolName || req.toolCall?.toolName || req.toolCall?.name || req.toolCall?.title,
    req.toolCall || {}
  );
  const reqThread = state.threads.get(req.threadId || "main");
  const threadTag = reqThread?.kind === "slide" ? ` [P${reqThread.slideIndex || "?"}]` : "";
  const pendingTag = state.perms.size > 1 ? ` (1/${state.perms.size})` : "";
  const title = Object.assign(document.createElement("div"), { className: "perm-title", textContent: `${t("permissionHeader")}${threadTag}${pendingTag}: ${friendly}` });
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
    btn.onclick = () => {
      const tid = req.threadId || "main";
      sendWs({ type: "permission:respond", threadId: tid, requestId: req.requestId, optionId: opt.optionId });
      state.perms.delete(permKey(tid, req.requestId));
      renderPermissions();
      renderThreadBar();
    };
    actions.appendChild(btn);
  }
  if (isPptMcp && !state.trustPptTools && !state.turboMode) {
    const trustBtn = Object.assign(document.createElement("button"), { className: "perm-btn primary", textContent: t("allowAllPptBtn") });
    trustBtn.onclick = () => setTrustPptTools(true);
    actions.appendChild(trustBtn);
  }
  if (!state.turboMode) {
    const turboBtn = Object.assign(document.createElement("button"), { className: "perm-btn turbo", textContent: t("enableTurboBtn") });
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
  refreshTimer = setTimeout(() => { refreshTimer = null; refreshDeck(); }, delayMs);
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
    if (b.title && b.title !== state.lastDeckTitle && state.connected) {
      state.lastDeckTitle = b.title;
      sendWs({ type: "office:hello", hostInfo: state.hostInfo, deckTitle: b.title });
    }
  } catch (err) {
    els.deckBadge.textContent = `PowerPoint ready (${err.message})`;
  } finally {
    refreshInFlight = false;
  }
}

function announceHost() {
  state.hostInfo = getHostInfo();
  sendWs({ type: "office:hello", hostInfo: state.hostInfo });
  if (state.enabledMods !== null) sendWs({ type: "mods:set", enabledMods: state.enabledMods });
  scheduleRefreshDeck(50);
}

const WS_HANDLERS = {
  "bridge:welcome": (m) => {
    if (Array.isArray(m.skillMods)) {
      state.skillMods = m.skillMods;
      renderModsUi();
    }
    if (Array.isArray(m.threads)) syncThreadsFromServer(m.threads);
    if (Array.isArray(m.pendingPermissions)) {
      for (const p of m.pendingPermissions) handleIncomingPermission(p);
    }
    applyAcpStatus(m);
  },
  "acp:status": (m) => {
    const tid = m.threadId || "main";
    const th = getExistingThread(tid);
    if (th && m.status && m.status.activeTurn === false && th.activeTurn && th.status !== "queued" && th.status !== "starting") {
      resetTurnUi(th);
    }
    if (tid === "main") applyAcpStatus(m);
  },
  "bridge:status": applyAcpStatus,
  "workers:state": (m) => { if (Array.isArray(m.threads)) syncThreadsFromServer(m.threads); },
  "acp:config": (m) => { if (!m.threadId || m.threadId === "main") renderConfigs(m.configOptions); },
  "acp:usage": (m) => { if (!m.threadId || m.threadId === state.activeThreadId) updateUsage(m.used, m.size); },
  "acp:error": (m) => {
    const th = getExistingThread(m.threadId || "main");
    if (!th) return;
    if (th.id === "main") {
      setStatus("error", "ACP connection error");
      showAlert(m.code === -32000 || /auth/i.test(m.message || "") ? `${m.message} — Run \`agy\` or \`agy acp --login\`, then click Reconnect.` : m.message);
    } else {
      appendMsgTo(th, "msg-system", m.message || "Worker ACP error");
    }
  },
  "acp:exit": (m) => {
    const th = getExistingThread(m.threadId || "main");
    if (!th) return;
    if (th.id === "main") {
      setStatus("error", "ACP process stopped");
      showAlert("ACP process exited. Click Reconnect.");
    } else {
      appendMsgTo(th, "msg-system", "Worker ACP process exited.");
    }
    finishTurn(th, { allowAutoDrain: false });
  },
  "chat:turn_start": (m) => {
    const th = getExistingThread(m.threadId || "main");
    if (!th) return;
    th.activeTurn = true;
    th.preparingContext = false;
    th.status = "running";
    if (th.id === state.activeThreadId) syncComposerMode();
    ensureBubble(th);
    renderThreadBar();
    syncActivityUi(t("actThinking"), th.id);
  },
  "chat:delta": (m) => {
    const th = getExistingThread(m.threadId || "main");
    if (!th) return;
    const b = ensureBubble(th);
    th.text += m.text || "";
    b.body.innerHTML = renderMarkdown(th.text);
    syncActivityUi(t("actWriting"), th.id);
    if (th.id === state.activeThreadId) scrollBottom();
  },
  "chat:thought": (m) => {
    const th = getExistingThread(m.threadId || "main");
    if (!th) return;
    const b = ensureBubble(th);
    th.thought += m.text || "";
    b.thoughtBox.classList.remove("hidden");
    b.thoughtContent.textContent = th.thought;
    if (b.thoughtSummary) {
      const len = th.thought.length;
      b.thoughtSummary.textContent = state.lang === "zh" ? `思考过程 · 点击展开 (${len} 字)` : `Thinking · Click to expand (${len} chars)`;
    }
    syncActivityUi(t("actThinking"), th.id);
    if (th.id === state.activeThreadId) scrollBottom();
  },
  "chat:tool": (m) => {
    const th = getExistingThread(m.threadId || "main");
    if (!th) return;
    const b = ensureBubble(th);
    const u = m.update || {};
    const id = u.toolCallId || u.id || `t_${th.tools.size}`;
    let entry = th.tools.get(id);
    if (!entry) {
      const card = createToolCard();
      b.toolList.classList.remove("hidden");
      b.toolList.appendChild(card);
      entry = { card, startedAt: Date.now(), meta: {} };
      th.tools.set(id, entry);
    }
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

    if (st === "running" || st === "in_progress") syncActivityUi(`${t("actTool")} ${label}${summary ? ` (${summary})` : ""}...`, th.id);
    else if (th.activeTurn) syncActivityUi(t("actThinking"), th.id);
    if (th.id === state.activeThreadId) scrollBottom();
  },
  "chat:turn_end": (m) => {
    const th = getExistingThread(m.threadId || "main");
    if (th) finishTurn(th, { allowAutoDrain: true });
  },
  "chat:error": (m) => {
    const th = getExistingThread(m.threadId || "main");
    if (!th) return;
    const isIntentionalCancel = (th.queue.hasSteerPending() || th.userStopped) && /cancel/i.test(m.message || "");
    if (!isIntentionalCancel) appendMsgTo(th, "msg-system", m.message || "Unexpected error.");
    finishTurn(th, { allowAutoDrain: false });
  },
  "permission:request": (m) => handleIncomingPermission(m),
  "permission:resolved": (m) => {
    state.perms.delete(permKey(m.threadId || "main", m.requestId));
    renderPermissions();
    renderThreadBar();
    syncActivityUi();
  },
  "mcp:activity": (m) => {
    const tid = m.threadId || "main";
    const th = getExistingThread(tid);
    if (!th) return;
    const st = String(m.status || "running").toLowerCase();
    const label = friendlyToolTitle(m.action);
    if (st === "running") state.activeOps.set(m.id, label);
    else state.activeOps.delete(m.id);
    if (!th.activeTurn) {
      if (st === "running") syncActivityUi(`${t("actTool")} ${label}...`, tid);
      else syncActivityUi(null, tid);
    }
    if (!state.mcpOnly && th.activeTurn) return;
    if (th.id === "main" && state.activeThreadId === "main") els.emptyState.classList.add("hidden");
    let entry = th.mcpFeed.get(m.id);
    if (!entry) {
      const card = createToolCard();
      th.paneEl.appendChild(card);
      entry = { card, startedAt: Date.now() };
      th.mcpFeed.set(m.id, entry);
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
    if (th.id === state.activeThreadId) scrollBottom();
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
      syncActivityUi();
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
  els.parallelBtn.classList.toggle("hidden", isMcpOnly);
  els.modsBtn.classList.toggle("hidden", isMcpOnly);
  if (isMcpOnly) {
    els.modsDrawer.classList.add("hidden");
    els.parallelDrawer.classList.add("hidden");
  }
  renderQueue();
  syncEmptyStateCopy();
  const deckCount = Array.isArray(msg.status?.connectedDecks) ? msg.status.connectedDecks.length : 0;
  const multiDeckTag = deckCount > 1 ? ` · ${deckCount} PPTs` : "";
  if (isMcpOnly) {
    setStatus("connected", `${t("mcpOnlyTitle")}${multiDeckTag}`);
    showAlert("");
    return;
  }
  if (acp.initialized) {
    if (acp.sessionId && acp.sessionId !== state.acpSessionId) {
      state.acpSessionId = acp.sessionId;
      state.turboSyncedSessionId = null;
    }
    const label = acp.backendLabel || "ACP";
    setStatus("connected", `${label} ${acp.agentInfo?.version ? `v${acp.agentInfo.version}` : ""}${acp.activeAgent ? ` · ${acp.activeAgent}` : ""}${multiDeckTag}`.trim());
    renderConfigs(acp.configOptions);
    if (acp.usage) updateUsage(acp.usage.used, acp.usage.size);
    showAlert("");
  } else if (acp.lastError) {
    setStatus("error", "ACP backend needs attention");
    showAlert(acp.lastError);
  }
}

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
  const ws = new WebSocket(`${location.protocol === "https:" ? "wss:" : "ws:"}//${location.host}/ws?token=${encodeURIComponent(state.sessionToken)}&paneId=${encodeURIComponent(state.paneId)}`);
  state.ws = ws;
  setStatus("connecting", "Connecting to Bridge...");

  ws.onopen = () => {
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
    state.perms.clear();
    renderPermissions();
    for (const th of state.threads.values()) resetTurnUi(th);
    setStatus("error", "Disconnected — retrying...");
    state.reconnectTimer = setTimeout(async () => {
      await refreshSessionToken();
      connect();
    }, 1500);
  };
}

/* -------------------- Image Attachments (Paste / Picker / Drag-Drop) -------------------- */

const MAX_ATTACHED_IMAGES = 6;
const MAX_RAW_FILE_BYTES = 50 * 1024 * 1024;
const MAX_DECODED_IMAGE_BYTES = 8 * 1024 * 1024;
const MAX_TOTAL_IMAGE_BYTES = 20 * 1024 * 1024;
const LOSSLESS_PASSTHROUGH_BYTES = 3 * 1024 * 1024;
const MAX_CANVAS_EDGE = 2048;
let imgSeq = 1;

const b64ByteLength = (b64) => {
  const pad = b64.endsWith("==") ? 2 : b64.endsWith("=") ? 1 : 0;
  return Math.max(0, Math.floor((b64.length * 3) / 4) - pad);
};

function readFileAsDataUrl(file) {
  return new Promise((resolve, reject) => {
    const fr = new FileReader();
    fr.onload = () => resolve(String(fr.result || ""));
    fr.onerror = () => reject(new Error(t("imgReadErr")));
    fr.readAsDataURL(file);
  });
}

function loadImageElement(src) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error(t("imgReadErr")));
    img.src = src;
  });
}

async function processImageFile(file) {
  if (file.size > MAX_RAW_FILE_BYTES) {
    throw new Error("Image file exceeds 50 MB.");
  }
  const rawUrl = await readFileAsDataUrl(file);
  const imgEl = await loadImageElement(rawUrl);
  const width = imgEl.naturalWidth || imgEl.width || 0;
  const height = imgEl.naturalHeight || imgEl.height || 0;
  if (width <= 0 || height <= 0) throw new Error(t("imgReadErr"));

  const declaredMime = String(file.type || "").toLowerCase();
  const isDirectRaster = SAFE_IMAGE_MIME_RE.test(declaredMime);
  const rawMatch = rawUrl.match(/^data:(image\/(?:png|jpe?g|webp|gif));base64,([A-Za-z0-9+/=\s]+)$/i);

  let finalMime = rawMatch ? rawMatch[1].toLowerCase() : "image/png";
  let finalData = rawMatch ? rawMatch[2].replace(/\s+/g, "") : "";
  let outW = width;
  let outH = height;

  const encodeCanvas = (mime, quality = 0.88) => {
    const scale = Math.min(1, MAX_CANVAS_EDGE / Math.max(1, width, height));
    outW = Math.max(1, Math.round(width * scale));
    outH = Math.max(1, Math.round(height * scale));
    const canvas = document.createElement("canvas");
    canvas.width = outW;
    canvas.height = outH;
    const ctx = canvas.getContext("2d");
    if (mime === "image/jpeg") {
      // Composite transparent pixels onto crisp white matte instead of black
      ctx.fillStyle = "#ffffff";
      ctx.fillRect(0, 0, outW, outH);
    }
    ctx.drawImage(imgEl, 0, 0, outW, outH);
    const encoded = canvas.toDataURL(mime, quality);
    const encMatch = encoded.match(/^data:(image\/(?:png|jpeg));base64,([A-Za-z0-9+/=]+)$/i);
    if (!encMatch) throw new Error(t("imgReadErr"));
    return { mime: encMatch[1].toLowerCase(), data: encMatch[2] };
  };

  if (!isDirectRaster || !rawMatch || file.size > LOSSLESS_PASSTHROUGH_BYTES) {
    const preferJpeg = declaredMime === "image/jpeg" || file.size > LOSSLESS_PASSTHROUGH_BYTES;
    let enc = encodeCanvas(preferJpeg ? "image/jpeg" : "image/png", 0.88);
    if (enc.mime === "image/png" && b64ByteLength(enc.data) > 4 * 1024 * 1024) {
      enc = encodeCanvas("image/jpeg", 0.86);
    }
    finalMime = enc.mime;
    finalData = enc.data;
  }

  const byteLength = b64ByteLength(finalData);
  if (byteLength > MAX_DECODED_IMAGE_BYTES) {
    throw new Error("Image exceeds 8 MB limit after compression.");
  }

  const ext = finalMime === "image/jpeg" ? "jpg" : finalMime.split("/")[1] || "png";
  const name = file.name && file.name !== "image.png" ? file.name : `screenshot_${imgSeq}.${ext}`;
  return {
    id: `att_${imgSeq++}`,
    name,
    mimeType: finalMime,
    data: finalData,
    dataUri: `data:${finalMime};base64,${finalData}`,
    width: outW,
    height: outH,
    byteLength,
  };
}

function renderAttachmentPreview() {
  const list = state.pendingImages;
  els.attachmentPreview.classList.toggle("hidden", list.length === 0);
  els.attachmentPreview.textContent = "";
  for (const item of list) {
    const chip = document.createElement("div");
    chip.className = "att-chip";
    const img = document.createElement("img");
    img.src = item.dataUri;
    img.alt = item.name;
    img.title = `${item.name}${item.width ? ` (${item.width}×${item.height})` : ""}`;
    const rm = Object.assign(document.createElement("button"), { className: "att-remove", type: "button", textContent: "×", title: "Remove" });
    rm.onclick = () => {
      state.pendingImages = state.pendingImages.filter((x) => x.id !== item.id);
      renderAttachmentPreview();
    };
    chip.append(img, rm);
    els.attachmentPreview.appendChild(chip);
  }
}

const isLikelyImageFile = (f) =>
  Boolean(f && (String(f.type || "").startsWith("image/") || /\.(png|jpe?g|webp|gif|bmp|heic|tiff?)$/i.test(f.name || "")));

async function addImageFiles(fileList) {
  const files = [...(fileList || [])].filter(isLikelyImageFile);
  if (!files.length) return;
  const epoch = state.draftEpoch;
  for (const file of files) {
    if (state.pendingImages.length + state.inFlightImages >= MAX_ATTACHED_IMAGES) {
      showAlert(t("imgTooMany"));
      break;
    }
    state.inFlightImages++;
    try {
      const processed = await processImageFile(file);
      if (epoch !== state.draftEpoch) return;
      if (state.pendingImages.length >= MAX_ATTACHED_IMAGES) {
        showAlert(t("imgTooMany"));
        break;
      }
      const curTotal = state.pendingImages.reduce((s, x) => s + (x.byteLength || b64ByteLength(x.data || "")), 0);
      if (curTotal + processed.byteLength > MAX_TOTAL_IMAGE_BYTES) {
        showAlert("Total attached image size exceeds 20 MB.");
        break;
      }
      state.pendingImages.push(processed);
      renderAttachmentPreview();
    } catch (err) {
      showAlert(`${t("imgReadErr")}: ${err?.message || file.name}`);
    } finally {
      state.inFlightImages = Math.max(0, state.inFlightImages - 1);
    }
  }
}

async function dispatchPrompt(th, text, images = []) {
  const cleanText = String(text || "").trim();
  const cleanImages = Array.isArray(images) ? images : [];
  if (!cleanText && !cleanImages.length) return;
  if (!state.connected) return showAlert("Bridge disconnected. Start `npm start`.");
  const epoch = ++th.sendEpoch;
  th.userStopped = false;
  th.activeTurn = true;
  th.preparingContext = th.kind === "main";
  if (th.id === state.activeThreadId) syncComposerMode();
  appendMsgTo(th, "msg-user", cleanText, cleanImages);
  ensureBubble(th);
  syncActivityUi(th.kind === "main" && els.attachContextCheck.checked && state.hostInfo?.hostedInPowerPoint ? t("actContext") : t("actSending"), th.id);
  try {
    const deckContext = th.kind === "main" && els.attachContextCheck.checked && state.hostInfo?.hostedInPowerPoint ? await getQuickActiveContext() : null;
    if (epoch !== th.sendEpoch) return;
    th.preparingContext = false;
    if (!state.connected) {
      resetTurnUi(th);
      return showAlert("Bridge disconnected while preparing slide context.");
    }
    syncActivityUi(t("actSending"), th.id);
    const mods = getEnabledModsList();
    const wireImages = cleanImages.map(({ name, mimeType, data, width, height }) => ({ name, mimeType, data, width, height }));
    sendWs({
      type: "chat:send",
      threadId: th.id,
      text: cleanText,
      deckContext,
      ...(wireImages.length ? { images: wireImages } : {}),
      ...(Array.isArray(mods) ? { enabledMods: mods } : {}),
    });
  } catch (err) {
    if (epoch !== th.sendEpoch) return;
    resetTurnUi(th);
    appendMsgTo(th, "msg-system", err?.message || "Failed to send prompt.");
  }
}

async function sendPrompt(override = null) {
  const text = (override ?? els.promptInput.value).trim();
  const images = override === null ? [...state.pendingImages] : [];
  if (!text && !images.length) return;
  if (!state.connected) return showAlert("Bridge disconnected. Start `npm start`.");
  if (override === null) {
    state.draftEpoch += 1;
    els.promptInput.value = "";
    state.pendingImages = [];
    renderAttachmentPreview();
  }
  const cur = activeThread();
  if (cur.activeTurn) {
    cur.queue.enqueue(text, images);
    renderQueue();
    return;
  }
  return dispatchPrompt(cur, text, images);
}

ensureThread("main");
applyLang();
syncTrustUi();
els.trustPptToolsCheck.onchange = () => setTrustPptTools(els.trustPptToolsCheck.checked);
els.turboModeCheck.onchange = () => setTurboMode(els.turboModeCheck.checked);

els.modsBtn.onclick = () => {
  const willOpen = els.modsDrawer.classList.contains("hidden");
  els.modsDrawer.classList.toggle("hidden", !willOpen);
  if (willOpen) els.parallelDrawer.classList.add("hidden");
  renderModsUi();
  renderParallelDrawer();
};
els.modsCloseBtn.onclick = () => { els.modsDrawer.classList.add("hidden"); renderModsUi(); };
els.modsAllOnBtn.onclick = () => setEnabledMods(state.skillMods.map((m) => m.id));
els.modsAllOffBtn.onclick = () => setEnabledMods([]);

els.parallelBtn.onclick = async () => {
  const willOpen = els.parallelDrawer.classList.contains("hidden");
  els.parallelDrawer.classList.toggle("hidden", !willOpen);
  if (willOpen) {
    els.modsDrawer.classList.add("hidden");
    renderModsUi();
    await loadParallelSlides();
  } else {
    renderParallelDrawer();
  }
};
els.parallelCloseBtn.onclick = () => { els.parallelDrawer.classList.add("hidden"); renderParallelDrawer(); };
els.parallelReloadBtn.onclick = () => loadParallelSlides();
els.parallelLaunchBtn.onclick = () => launchParallelTasks();

els.attachImageBtn.onclick = () => els.imageFileInput.click();
els.imageFileInput.onchange = async () => {
  if (els.imageFileInput.files?.length) await addImageFiles(els.imageFileInput.files);
  els.imageFileInput.value = "";
};
els.promptInput.addEventListener("paste", async (e) => {
  const dt = e.clipboardData;
  if (!dt) return;
  const imgFiles = [];
  for (const item of [...(dt.items || [])]) {
    if (item.kind === "file") {
      const f = item.getAsFile();
      if (isLikelyImageFile(f)) imgFiles.push(f);
    }
  }
  if (!imgFiles.length && dt.files?.length) {
    for (const f of [...dt.files]) {
      if (isLikelyImageFile(f)) imgFiles.push(f);
    }
  }
  if (imgFiles.length) {
    e.preventDefault();
    await addImageFiles(imgFiles);
  }
});
// Prevent accidental file-drop WebView navigation anywhere on the sidebar & accept dropped images (preserve text drag-and-drop)
window.addEventListener("dragover", (e) => {
  if ([...(e.dataTransfer?.types || [])].includes("Files")) {
    e.preventDefault();
    if (!state.mcpOnly) els.composerBox.classList.add("drag-over");
  }
});
window.addEventListener("dragleave", (e) => {
  if (e.relatedTarget === null) els.composerBox.classList.remove("drag-over");
});
window.addEventListener("drop", async (e) => {
  const hasFiles = [...(e.dataTransfer?.types || [])].includes("Files") || (e.dataTransfer?.files?.length || 0) > 0;
  els.composerBox.classList.remove("drag-over");
  if (!hasFiles) return;
  e.preventDefault();
  if (!state.mcpOnly && e.dataTransfer?.files?.length) {
    await addImageFiles(e.dataTransfer.files);
  }
});

els.sendBtn.onclick = () => sendPrompt();
els.stopBtn.onclick = () => {
  const cur = activeThread();
  cur.userStopped = true;
  if (cur.preparingContext) {
    cur.sendEpoch += 1;
    resetTurnUi(cur);
    return;
  }
  sendWs({ type: "chat:cancel", threadId: cur.id });
};
els.refreshContextBtn.onclick = refreshDeck;
els.reconnectBtn.onclick = () => sendWs({ type: "session:reconnect", threadId: state.activeThreadId });
els.langToggle.onclick = () => { state.lang = state.lang === "en" ? "zh" : "en"; applyLang(); };
els.newSessionBtn.onclick = () => {
  const cur = activeThread();
  cur.sendEpoch += 1;
  cur.paneEl.innerHTML = "";
  if (cur.kind === "slide") {
    const scope = document.createElement("div");
    scope.className = "thread-scope-banner";
    scope.textContent = t("slideScopeBanner", { n: cur.slideIndex || "?", title: cur.slideTitle || cur.slideId || "Slide" });
    cur.paneEl.appendChild(scope);
  }
  cur.mcpFeed.clear();
  cur.tools.clear();
  cur.queue.clear();
  for (const [k, p] of [...state.perms.entries()]) {
    if ((p.threadId || "main") === cur.id) state.perms.delete(k);
  }
  resetTurnUi(cur);
  renderQueue();
  renderPermissions();
  els.emptyState.classList.toggle("hidden", cur.id !== "main");
  updateScrollBtn();
  if (!state.mcpOnly) sendWs({ type: "session:new", threadId: cur.id });
};
els.chatStream.addEventListener("scroll", updateScrollBtn, { passive: true });
els.scrollBottomBtn.onclick = () => scrollBottom(true);
els.promptInput.onkeydown = (e) => {
  if (e.isComposing) return;
  if (e.key === "Enter" && !e.shiftKey) {
    e.preventDefault();
    sendPrompt();
  } else if (e.key === "ArrowUp" && !els.promptInput.value && activeThread().queue.snapshot().items.length > 0) {
    e.preventDefault();
    recallQueued(activeThread());
  }
};
for (const [id, sel] of [["model", els.modelSelect], ["thought_level", els.thinkingSelect], ["mode", els.modeSelect]]) {
  sel.onchange = () => {
    if (id === "mode") {
      if (sel.value === TURBO_MODE_VALUE) { setTurboMode(true); return; }
      state.lastNonTurboMode = sel.value;
      if (state.turboMode) setTurboMode(false, { syncBackend: false });
    }
    sendWs({ type: "session:set_config", threadId: state.activeThreadId, configId: id, value: sel.value });
  };
}
document.querySelectorAll(".quick-chip").forEach((chip) => {
  chip.onclick = () => {
    if (state.activeThreadId !== "main") switchThread("main");
    sendPrompt(chip.getAttribute(state.lang === "zh" ? "data-prompt-zh" : "data-prompt-en"));
  };
});

let connectedOnce = false;
let selectionListenerBound = false;
const startWs = () => { if (!connectedOnce) { connectedOnce = true; connect(); } };
if (window.Office?.onReady) {
  window.Office.onReady(() => {
    startWs();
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
