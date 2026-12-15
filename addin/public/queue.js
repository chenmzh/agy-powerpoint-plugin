/**
 * Zero-dependency Codex-style Prompt Queue State Machine.
 * Supports default FIFO queueing while a turn is active, recalling back into
 * the composer for editing, deleting, and priority immediate send (steer).
 */
export function createPromptQueue() {
  let seq = 1;
  let items = [];
  let steerPending = null;

  return {
    enqueue(text, images = []) {
      const clean = String(text || "").trim();
      const imgs = Array.isArray(images) ? images.filter((x) => x && typeof x === "object").map((x) => ({ ...x })) : [];
      if (!clean && !imgs.length) return null;
      const item = { id: `q_${seq++}`, text: clean, images: imgs, createdAt: Date.now() };
      items.push(item);
      return item;
    },

    remove(id) {
      if (steerPending?.id === id) {
        const hit = steerPending;
        steerPending = null;
        return hit;
      }
      const idx = items.findIndex((x) => x.id === id);
      if (idx === -1) return null;
      return items.splice(idx, 1)[0];
    },

    recall(id, currentDraft = "", currentImages = []) {
      const item = this.remove(id);
      if (!item) return null;
      const draft = String(currentDraft || "").trim();
      const nextDraft = item.text && draft ? `${item.text}\n${draft}` : (item.text || draft);
      const nextImages = [...(item.images || []), ...(Array.isArray(currentImages) ? currentImages : [])];
      return { item, nextDraft, nextImages };
    },

    recallLast(currentDraft = "", currentImages = []) {
      if (!items.length) return null;
      return this.recall(items[items.length - 1].id, currentDraft, currentImages);
    },

    requestImmediate(id) {
      const item = this.remove(id);
      if (!item) return null;
      if (steerPending) items.unshift(steerPending);
      steerPending = item;
      return item;
    },

    consumeNext({ allowAutoDrain = true } = {}) {
      if (steerPending) {
        const next = steerPending;
        steerPending = null;
        return { item: next, immediate: true };
      }
      if (!allowAutoDrain || !items.length) return null;
      return { item: items.shift(), immediate: false };
    },

    hasSteerPending() {
      return Boolean(steerPending);
    },

    clear() {
      items = [];
      steerPending = null;
    },

    snapshot() {
      return {
        items: items.map((x) => ({ ...x, images: (x.images || []).map((i) => ({ ...i })) })),
        steerPending: steerPending ? { ...steerPending, images: (steerPending.images || []).map((i) => ({ ...i })) } : null,
      };
    },
  };
}

export const PPT_MCP_TOOLS = new Set([
  "ppt_get_status", "ppt_get_deck_overview", "ppt_get_selection", "ppt_get_slide_detail",
  "ppt_get_slide_image", "ppt_inspect_slide_ooxml", "ppt_read_table", "ppt_update_table_cells",
  "ppt_add_table", "ppt_get_masters", "ppt_update_shape_text", "ppt_format_text_range",
  "ppt_update_shape_geometry", "ppt_update_shape_style", "ppt_set_shape_zorder",
  "ppt_add_textbox", "ppt_add_shape", "ppt_add_line", "ppt_add_image",
  "ppt_group_shapes", "ppt_delete_shape", "ppt_manage_slide", "ppt_insert_rich_slides",
]);

const ALLOWED_MCP_SERVERS = new Set(["powerpoint-live_office", "powerpoint-live", "office"]);
const NON_PPT_TOOL_NAMES = new Set([
  "run_command", "bash", "shell", "terminal", "exec", "execute",
  "edit_file", "write_file", "delete_file", "read_file",
  "replace_file_content", "multi_replace_file_content",
  "run_workflow", "invoke_subagent", "search_web",
]);
const SHELL_OR_FILE_KEYS = ["CommandLine", "command", "cmd", "script", "Path", "file_path", "TargetFile"];
const NON_MCP_PREFIX = /^(?:run|exec|execute|bash|shell|cmd|edit|write|delete|remove|read|cat|ls|rm|mv|cp|curl|python|node|npm)\b/i;

/**
 * Strictly identifies permission requests targeting ONLY our 23 PowerPoint Live MCP tools.
 * Handles Google `agy acp` (`name: "call_mcp_tool"`, `kind: "execute"`, `title: "MCP Tool ppt_..."`,
 * `rawInput: { ServerName, ToolName }`) and external ACP v1 agents while strictly rejecting
 * shell commands, file edits, and other MCP servers (even if arguments mention a `ppt_*` name).
 */
export function isPowerPointMcpToolCall(toolCall) {
  if (!toolCall || typeof toolCall !== "object") return false;

  const explicitNames = [toolCall.name, toolCall.toolName]
    .map((v) => String(v || "").trim().toLowerCase())
    .filter(Boolean);
  if (explicitNames.some((n) => NON_PPT_TOOL_NAMES.has(n))) return false;

  const rawInput = toolCall.rawInput && typeof toolCall.rawInput === "object" ? toolCall.rawInput : null;
  const argsObj = toolCall.args && typeof toolCall.args === "object" ? toolCall.args : null;
  const envelope = rawInput || argsObj;
  if (envelope) {
    if (SHELL_OR_FILE_KEYS.some((k) => k in envelope)) return false;
    const srv = String(envelope.ServerName || envelope.serverName || envelope.server || "").trim().toLowerCase();
    const tn = String(envelope.ToolName || envelope.toolName || envelope.tool || "").trim().toLowerCase();
    if (srv || tn) {
      if (srv && !ALLOWED_MCP_SERVERS.has(srv)) return false;
      return PPT_MCP_TOOLS.has(tn);
    }
  }

  const candidates = [toolCall.toolName, toolCall.name, toolCall.title]
    .map((v) => String(v || "").trim())
    .filter(Boolean);
  if (candidates.some((raw) => NON_MCP_PREFIX.test(raw))) return false;

  for (const raw of candidates) {
    // Strip common MCP prefixes: `MCP Tool `, `MCP tools: `, `Call MCP tool `, `powerpoint-live_office:`, `mcp__powerpoint-live__`
    const stripped = raw
      .replace(/^(?:call\s+)?mcp\s*(?:tools?|call)?(?:\s*[:\-/]\s*|\s+)/i, "")
      .replace(/^(?:mcp__)?(?:powerpoint-live_office|powerpoint-live|office)(?:::|__|:|\/|\.)/i, "")
      .replace(/\s*\([^()]*\)\s*$/, "")
      .trim()
      .toLowerCase();
    if (PPT_MCP_TOOLS.has(stripped)) return true;
  }
  return false;
}

export const TURBO_MODE_VALUE = "__turbo__";

/**
 * Pure permission decision matrix:
 * - `turboMode`: user explicitly enabled Turbo -> approve all ACP permission requests
 * - `trustPptTools`: approve strictly our 23 PowerPoint Live MCP tools
 * - default (both false): always prompt the user
 */
export function shouldAutoApprovePermission(toolCall, { trustPptTools = false, turboMode = false } = {}) {
  if (turboMode) return true;
  if (trustPptTools) return isPowerPointMcpToolCall(toolCall);
  return false;
}

export function pickAllowOptionId(options = [], { preferAlways = false } = {}) {
  const list = Array.isArray(options) ? options : [];
  if (preferAlways) {
    const always = list.find((o) => String(o.kind || "").toLowerCase() === "allow_always" || /always/i.test(String(o.optionId || "")));
    if (always?.optionId) return always.optionId;
  }
  const once = list.find((o) => String(o.kind || "").toLowerCase() === "allow_once" || /^allow/i.test(String(o.optionId || "")));
  if (once?.optionId) return once.optionId;
  const nonReject = list.find((o) => !String(o.kind || "").toLowerCase().startsWith("reject") && !/deny|reject|cancel/i.test(String(o.optionId || "")));
  return nonReject?.optionId || "allow_once";
}
