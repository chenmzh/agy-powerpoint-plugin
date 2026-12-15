/**
 * Zero-I/O pure core: security guards, ACP session state machine,
 * and bounded non-overlapping slide layout solver.
 */
import crypto from "node:crypto";
import path from "node:path";

/* -------------------- 1. Security & Path Invariants -------------------- */

export function safeTokenEqual(a, b) {
  if (typeof a !== "string" || typeof b !== "string" || !a || !b) return false;
  return crypto.timingSafeEqual(
    crypto.createHash("sha256").update(a).digest(),
    crypto.createHash("sha256").update(b).digest()
  );
}

export function isAllowedOrigin(origin, port) {
  return (
    origin === `https://localhost:${port}` ||
    origin === `https://127.0.0.1:${port}` ||
    origin === `https://[::1]:${port}`
  );
}

export function resolveSafeStaticPath(rootDir, rawPathname) {
  if (typeof rawPathname !== "string" || rawPathname.includes("\0")) return null;
  let decoded;
  try {
    decoded = decodeURIComponent(rawPathname);
  } catch {
    return null;
  }
  if (decoded.includes("\0")) return null;
  const segments = (decoded === "/" ? "/taskpane.html" : decoded)
    .replace(/\\/g, "/")
    .split("/")
    .filter(Boolean);
  if (!segments.length || segments.some((s) => s === "." || s === "..")) return null;
  const root = path.resolve(rootDir);
  const abs = path.resolve(root, ...segments);
  const rel = path.relative(root, abs);
  return rel && !rel.startsWith("..") && !path.isAbsolute(rel) ? abs : null;
}

/* -------------------- 2. Pure ACP Session State Machine -------------------- */

export const createSessionModel = () => ({
  initialized: false,
  sessionId: null,
  activeTurn: false,
  turnEpoch: 0,
  activeTurnEpoch: null,
  configOptions: [],
  usage: { used: 0, size: 0 },
  title: "",
  pendingPermissions: new Set(),
});

export function transitionSession(state, ev) {
  const s = { ...state, pendingPermissions: new Set(state.pendingPermissions) };
  const staleSession = Boolean(ev.sessionId && (!s.sessionId || ev.sessionId !== s.sessionId));

  switch (ev.type) {
    case "init":
      s.initialized = true;
      return { state: s, accept: true };
    case "new_session":
      Object.assign(s, {
        sessionId: ev.sessionId,
        activeTurn: false,
        turnEpoch: s.turnEpoch + 1,
        activeTurnEpoch: null,
        configOptions: Array.isArray(ev.configOptions) ? ev.configOptions : [],
        usage: { used: 0, size: 0 },
        title: "",
      });
      s.pendingPermissions.clear();
      return { state: s, accept: true, cancelledPermissions: [...state.pendingPermissions] };
    case "start_turn":
      if (!s.initialized || !s.sessionId || s.activeTurn) {
        return { state: s, accept: false, reason: s.activeTurn ? "TURN_IN_PROGRESS" : "NO_SESSION" };
      }
      s.turnEpoch += 1;
      s.activeTurn = true;
      s.activeTurnEpoch = s.turnEpoch;
      return { state: s, accept: true, epoch: s.turnEpoch };
    case "end_turn":
      if (ev.epoch !== s.activeTurnEpoch) return { state: s, accept: false, stale: true };
      s.activeTurn = false;
      s.activeTurnEpoch = null;
      return { state: s, accept: true };
    case "session_update":
      if (staleSession) return { state: s, accept: false, stale: true };
      if (ev.kind === "config_option_update" && Array.isArray(ev.configOptions)) s.configOptions = ev.configOptions;
      else if (ev.kind === "session_info_update" && typeof ev.title === "string") s.title = ev.title;
      else if (ev.kind === "usage_update") s.usage = { used: Number(ev.used || 0), size: Number(ev.size || 0) };
      return { state: s, accept: true };
    case "add_permission":
      if (staleSession) return { state: s, accept: false, stale: true };
      s.pendingPermissions.add(String(ev.requestId));
      return { state: s, accept: true };
    case "resolve_permission":
      return { state: s, accept: s.pendingPermissions.delete(String(ev.requestId)) };
    case "reset":
      return { state: createSessionModel(), accept: true, cancelledPermissions: [...state.pendingPermissions] };
    default:
      return { state: s, accept: false };
  }
}

/* -------------------- 3. Bounded Non-Overlapping Slide Layout Solver -------------------- */

export const DEFAULT_THEME = {
  fontFace: "Segoe UI",
  titleColor: "1F2937",
  bodyColor: "374151",
  mutedColor: "6B7280",
  accentColor: "C43E1C",
  cardBg: "F8FAFC",
  cardBorder: "E2E8F0",
  surfaceBg: "FFFFFF",
  chartColors: ["C43E1C", "2563EB", "0F766E", "D97706", "7C3AED", "475569"],
};

export function cleanHex(value, fallback) {
  if (typeof value !== "string") return fallback;
  const s = value.trim().replace(/^#/, "");
  return /^[0-9a-fA-F]{6}$/.test(s) ? s.toUpperCase() : fallback;
}

export function clampBox(box, W, H, minSize = 0.1) {
  const num = (v, fb) => (Number.isFinite(Number(v)) ? Number(v) : fb);
  const x = Math.max(0, Math.min(W - minSize, num(box.x, 0.65)));
  const y = Math.max(0, Math.min(H - minSize, num(box.y, 1.4)));
  const w = Math.max(minSize, Math.min(W - x, num(box.w, 3)));
  const h = Math.max(minSize, Math.min(H - y, num(box.h, 1)));
  return { x: +x.toFixed(4), y: +y.toFixed(4), w: +w.toFixed(4), h: +h.toFixed(4) };
}

export const boxesOverlap = (a, b, eps = 1e-4) =>
  a.x < b.x + b.w - eps && a.x + a.w > b.x + eps && a.y < b.y + b.h - eps && a.y + a.h > b.y + eps;

export function computeSlideLayout(spec = {}, aspectRatio = "16:9", themeInput = {}) {
  const dims = aspectRatio === "4:3"
    ? { layout: "LAYOUT_4x3", width: 10.0, height: 7.5 }
    : { layout: "LAYOUT_WIDE", width: 13.333, height: 7.5 };
  const theme = {
    ...DEFAULT_THEME,
    ...themeInput,
    accentColor: cleanHex(themeInput?.accentColor, DEFAULT_THEME.accentColor),
    titleColor: cleanHex(themeInput?.titleColor, DEFAULT_THEME.titleColor),
    bodyColor: cleanHex(themeInput?.bodyColor, DEFAULT_THEME.bodyColor),
  };

  const { width: W, height: H } = dims;
  const M = 0.65;
  const CW = W - M * 2;
  const primitives = [];
  const siblingGroups = [];
  const add = (p, minSize = 0.04) => primitives.push({ ...p, box: clampBox(p.box, W, H, minSize) });
  const addCard = (box) => add({ kind: "shape", shapeType: "roundRect", box, fillColor: theme.cardBg, borderColor: theme.cardBorder, borderWidth: 1, rectRadius: 0.08 });
  const splitX = (x, y, w, h, ratio, gap = 0.32) => {
    const lw = (w - gap) * ratio;
    const boxes = [clampBox({ x, y, w: lw, h }, W, H), clampBox({ x: x + lw + gap, y, w: w - gap - lw, h }, W, H)];
    siblingGroups.push(boxes);
    return boxes;
  };

  const preset = String(spec.layoutPreset || "content").toLowerCase();

  if (preset === "title") {
    if (spec.kicker) add({ kind: "text", text: String(spec.kicker).toUpperCase(), box: { x: M, y: 1.65, w: CW, h: 0.3 }, style: { fontSize: 11.5, bold: true, color: theme.accentColor, charSpacing: 1.8 } });
    add({ kind: "shape", shapeType: "rect", box: { x: M, y: 2.05, w: 1.4, h: 0.08 }, fillColor: theme.accentColor, borderWidth: 0 });
    add({ kind: "text", text: String(spec.title || "Untitled Presentation"), box: { x: M, y: 2.28, w: CW, h: 1.65 }, style: { fontSize: 38, bold: true, color: theme.titleColor } });
    if (spec.subtitle) add({ kind: "text", text: String(spec.subtitle), box: { x: M, y: 4.1, w: CW * 0.86, h: 1.0 }, style: { fontSize: 17, color: theme.mutedColor } });
  } else if (preset !== "custom") {
    let y = 0.4;
    if (spec.kicker) { add({ kind: "text", text: String(spec.kicker).toUpperCase(), box: { x: M, y, w: CW, h: 0.26 }, style: { fontSize: 10.5, bold: true, color: theme.accentColor, charSpacing: 1.5 } }); y += 0.28; }
    if (spec.title) { add({ kind: "text", text: String(spec.title), box: { x: M, y, w: CW, h: 0.58 }, style: { fontSize: 25, bold: true, color: theme.titleColor } }); y += 0.6; }
    if (spec.subtitle) { add({ kind: "text", text: String(spec.subtitle), box: { x: M, y, w: CW, h: 0.34 }, style: { fontSize: 13, color: theme.mutedColor } }); y += 0.38; }
    add({ kind: "shape", shapeType: "rect", box: { x: M, y: y + 0.02, w: 1.15, h: 0.045 }, fillColor: theme.accentColor, borderWidth: 0 });
    const bodyTop = y + 0.22;
    const bottom = spec.footer ? H - 0.56 : H - 0.42;
    const bodyH = Math.max(1.8, bottom - bodyTop);

    if (preset === "two-column" || preset === "comparison") {
      const cols = Array.isArray(spec.columns) ? spec.columns.filter((c) => c && typeof c === "object").slice(0, 3) : [];
      if (cols.length) {
        const gap = 0.3;
        const colW = (CW - gap * (cols.length - 1)) / cols.length;
        const group = [];
        cols.forEach((col, i) => {
          const x = M + i * (colW + gap);
          const box = clampBox({ x, y: bodyTop, w: colW, h: bodyH }, W, H);
          group.push(box);
          addCard(box);
          add({ kind: "shape", shapeType: "rect", box: { x, y: bodyTop, w: colW, h: 0.08 }, fillColor: theme.chartColors[i % theme.chartColors.length], borderWidth: 0 });
          const titleH = col.title ? Math.min(0.42, bodyH * 0.18) : 0;
          if (col.title) add({ kind: "text", text: String(col.title), box: { x: x + 0.22, y: bodyTop + 0.18, w: colW - 0.44, h: titleH }, style: { fontSize: 16, bold: true, color: theme.titleColor } });
          const bTop = bodyTop + 0.18 + (titleH ? titleH + 0.08 : 0);
          add({ kind: "bullets", bullets: col.bullets || (col.text ? [col.text] : []), box: { x: x + 0.2, y: bTop, w: colW - 0.4, h: Math.max(0.5, bodyTop + bodyH - bTop - 0.14) }, fontSize: 13.5 });
        });
        siblingGroups.push(group);
      }
    } else if (preset === "kpi-grid") {
      const cards = Array.isArray(spec.cards) ? spec.cards.filter((c) => c && typeof c === "object").slice(0, 6) : [];
      const hasBullets = Array.isArray(spec.bullets) && spec.bullets.length > 0;
      const gridH = hasBullets ? bodyH * 0.62 : bodyH;
      if (cards.length) {
        const cols = cards.length <= 3 ? cards.length : cards.length === 4 ? 2 : 3;
        const rows = Math.ceil(cards.length / cols);
        const gap = 0.24;
        const cw = (CW - gap * (cols - 1)) / cols;
        const ch = (gridH - gap * (rows - 1)) / rows;
        const group = [];
        cards.forEach((card, i) => {
          const x = M + (i % cols) * (cw + gap);
          const cy = bodyTop + Math.floor(i / cols) * (ch + gap);
          const box = clampBox({ x, y: cy, w: cw, h: ch }, W, H);
          group.push(box);
          addCard(box);
          const px = Math.min(0.2, cw * 0.08), py = Math.min(0.14, ch * 0.1);
          const iw = Math.max(0.4, cw - px * 2), ih = Math.max(0.4, ch - py * 2);
          const hasDelta = Boolean(card.delta || card.note);
          const lh = ih * 0.24, dh = hasDelta ? ih * 0.24 : 0, sg = ih * 0.04;
          const vh = Math.max(0.2, ih - lh - dh - sg * (hasDelta ? 2 : 1));
          const lBox = clampBox({ x: x + px, y: cy + py, w: iw, h: lh }, W, H);
          const vBox = clampBox({ x: x + px, y: lBox.y + lBox.h + sg, w: iw, h: vh }, W, H);
          const slots = [lBox, vBox];
          add({ kind: "text", text: String(card.label || ""), box: lBox, style: { fontSize: 11.5, bold: true, color: theme.mutedColor } });
          add({ kind: "text", text: String(card.value || ""), box: vBox, style: { fontSize: Math.min(28, Math.max(14, vh * 36)), bold: true, color: theme.accentColor } });
          if (hasDelta) {
            const dy = vBox.y + vBox.h + sg;
            const dBox = clampBox({ x: x + px, y: dy, w: iw, h: Math.max(0.14, cy + ch - py - dy) }, W, H);
            slots.push(dBox);
            add({ kind: "text", text: String(card.delta || card.note), box: dBox, style: { fontSize: 11, color: theme.bodyColor } });
          }
          siblingGroups.push(slots);
        });
        siblingGroups.push(group);
      }
      if (hasBullets) {
        const bTop = bodyTop + gridH + 0.18;
        add({ kind: "bullets", bullets: spec.bullets, box: { x: M, y: bTop, w: CW, h: Math.max(0.6, bottom - bTop) }, fontSize: 13.5 });
      }
    } else if (preset === "chart-with-takeaways") {
      const [cBox, sBox] = splitX(M, bodyTop, CW, bodyH, 0.62);
      if (spec.chart) add({ kind: "chart", chart: spec.chart, box: cBox });
      addCard(sBox);
      add({ kind: "text", text: String(spec.takeawaysTitle || "Key Takeaways"), box: { x: sBox.x + 0.22, y: bodyTop + 0.2, w: sBox.w - 0.44, h: 0.38 }, style: { fontSize: 15.5, bold: true, color: theme.titleColor } });
      add({ kind: "bullets", bullets: spec.bullets || [], box: { x: sBox.x + 0.18, y: bodyTop + 0.66, w: sBox.w - 0.36, h: Math.max(0.8, bodyH - 0.82) }, fontSize: 13 });
    } else if (preset === "table") {
      const hasBullets = Array.isArray(spec.bullets) && spec.bullets.length > 0;
      const th = hasBullets ? bodyH * 0.68 : bodyH;
      const tBox = clampBox({ x: M, y: bodyTop, w: CW, h: th }, W, H);
      if (spec.table) add({ kind: "table", table: spec.table, box: tBox });
      if (hasBullets) {
        const bBox = clampBox({ x: M, y: bodyTop + th + 0.18, w: CW, h: Math.max(0.6, bottom - (bodyTop + th + 0.18)) }, W, H);
        siblingGroups.push([tBox, bBox]);
        add({ kind: "bullets", bullets: spec.bullets, box: bBox, fontSize: 13 });
      }
    } else {
      if (spec.table || spec.chart) {
        const [lBox, rBox] = splitX(M, bodyTop, CW, bodyH, 0.49);
        add({ kind: "bullets", bullets: spec.bullets || [], box: lBox, fontSize: 14 });
        add(spec.chart ? { kind: "chart", chart: spec.chart, box: rBox } : { kind: "table", table: spec.table, box: rBox });
      } else {
        add({ kind: "bullets", bullets: spec.bullets || [], box: { x: M, y: bodyTop, w: CW, h: bodyH }, fontSize: 15.5 });
      }
    }
  }

  const addElementList = (items, target, inGroup = false) => {
    const pushItem = (p, minSize = 0.04) => target.push({ ...p, box: clampBox(p.box, W, H, minSize) });
    for (const el of Array.isArray(items) ? items : []) {
      if (!el || typeof el !== "object") continue;
      if (el.kind === "group") {
        const children = [];
        addElementList(el.elements, children, true);
        if (children.length === 0) continue;
        let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
        const collectBounds = (arr) => {
          for (const c of arr) {
            if (c.kind === "group") collectBounds(c.children);
            else if (c.box) {
              minX = Math.min(minX, c.box.x);
              minY = Math.min(minY, c.box.y);
              maxX = Math.max(maxX, c.box.x + c.box.w);
              maxY = Math.max(maxY, c.box.y + c.box.h);
            }
          }
        };
        collectBounds(children);
        const hasExplicit =
          typeof el.x === "number" && typeof el.y === "number" && typeof el.w === "number" && typeof el.h === "number";
        const rawBox = hasExplicit
          ? el
          : { x: minX, y: minY, w: Math.max(0.004, maxX - minX), h: Math.max(0.004, maxY - minY) };
        target.push({
          kind: "group",
          name: el.name || "Group",
          box: clampBox(rawBox, W, H, 0.004),
          rotate: typeof el.rotate === "number" ? el.rotate : undefined,
          children,
        });
        continue;
      }
      const minSz = el.kind === "shape" ? 0.004 : 0.04;
      const box = clampBox(el, W, H, minSz);
      if (el.kind === "table") {
        if (inGroup) {
          throw new Error("Native PowerPoint tables cannot be placed inside a `group` (OOXML noGrp=1). Place tables as top-level slide elements.");
        }
        pushItem({ kind: "table", table: el, box }, minSz);
      } else if (el.kind === "chart") pushItem({ kind: "chart", chart: el, box }, minSz);
      else if (el.kind === "image") {
        pushItem({
          kind: "image",
          name: el.name || null,
          path: el.path || null,
          data: el.data || null,
          box,
          rotate: typeof el.rotate === "number" ? el.rotate : undefined,
          crop: el.crop || null,
          borderRadius: typeof el.borderRadius === "number" ? Math.max(0, Math.min(0.5, el.borderRadius)) : 0,
          borderColor: el.borderColor ? cleanHex(el.borderColor, theme.cardBorder) : null,
          borderWidth: Number(el.borderWidth || 0),
          borderTransparency: Number(el.borderTransparency || 0),
          shadow: el.shadow || null,
        }, minSz);
      } else if (el.kind === "shape") {
        const shapeType = el.shapeType || "roundRect";
        const noFill = el.fillColor === "none" || el.fillColor === null || (shapeType === "line" && el.fillColor === undefined && !el.fillGradient);
        const rectRadius =
          typeof el.cornerRadiusRatio === "number"
            ? Math.max(0, Math.min(0.5, el.cornerRadiusRatio)) * Math.min(box.w, box.h)
            : typeof el.rectRadius === "number"
              ? Math.max(0, el.rectRadius)
              : undefined;
        pushItem({
          kind: "shape",
          name: el.name || null,
          shapeType,
          rectRadius,
          rotate: typeof el.rotate === "number" ? el.rotate : undefined,
          box,
          noFill,
          fillColor: noFill ? null : cleanHex(el.fillColor, theme.cardBg),
          fillTransparency: Number(el.fillTransparency || 0),
          fillGradient: el.fillGradient || null,
          borderColor: el.borderColor ? cleanHex(el.borderColor, theme.cardBorder) : null,
          borderWidth: Number(el.borderWidth ?? (el.borderColor ? 1 : 0)),
          borderTransparency: Number(el.borderTransparency || 0),
          shadow: el.shadow || null,
        }, minSz);
        if (Array.isArray(el.paragraphs) && el.paragraphs.length) {
          pushItem({ kind: "richText", name: el.name || null, paragraphs: el.paragraphs, box, rotate: typeof el.rotate === "number" ? el.rotate : undefined, valign: el.valign || "middle", margin: el.margin, fit: el.fit }, 0.04);
        } else if (el.text) {
          pushItem({ kind: "text", text: String(el.text), box, style: { ...(el.name ? { objectName: el.name } : {}), fontFace: el.fontFace || theme.fontFace, fontSize: Number(el.fontSize || 13), bold: Boolean(el.bold), italic: Boolean(el.italic), color: cleanHex(el.color, theme.titleColor), align: el.align || "center", valign: el.valign || "middle", ...(el.fit ? { fit: el.fit } : {}), ...(typeof el.rotate === "number" ? { rotate: el.rotate } : {}) } }, 0.04);
        }
      } else if (el.kind === "text") {
        if (Array.isArray(el.paragraphs) && el.paragraphs.length) {
          pushItem({ kind: "richText", name: el.name || null, paragraphs: el.paragraphs, box, rotate: typeof el.rotate === "number" ? el.rotate : undefined, valign: el.valign || "top", margin: el.margin, fit: el.fit }, 0.04);
        } else {
          pushItem({ kind: "text", text: String(el.text || ""), box, style: { ...(el.name ? { objectName: el.name } : {}), fontFace: el.fontFace || theme.fontFace, fontSize: Number(el.fontSize || 14), bold: Boolean(el.bold), italic: Boolean(el.italic), color: cleanHex(el.color, theme.bodyColor), align: el.align || "left", valign: el.valign || "top", ...(el.fit ? { fit: el.fit } : {}), ...(el.margin !== undefined ? { margin: el.margin } : {}), ...(typeof el.rotate === "number" ? { rotate: el.rotate } : {}) } }, 0.04);
        }
      }
    }
  };
  addElementList(spec.elements, primitives, false);

  if (spec.footer) add({ kind: "text", text: String(spec.footer), box: { x: M, y: H - 0.4, w: CW, h: 0.24 }, style: { fontSize: 9.5, color: theme.mutedColor } });

  return {
    dims,
    theme,
    background: spec.background ? cleanHex(spec.background, theme.surfaceBg) : null,
    backgroundGradient: spec.backgroundGradient || null,
    notes: spec.notes ? String(spec.notes) : null,
    primitives,
    siblingGroups,
  };
}

/* -------------------- Parallel Slide-Worker Lock Guardrail -------------------- */

export const READ_ONLY_RPC_ACTIONS = new Set([
  "get_status",
  "get_deck_badge",
  "get_deck_overview",
  "get_slide_detail",
  "get_selection",
  "get_slide_image",
  "export_slide_base64",
  "inspect_slide_ooxml",
  "read_table",
  "get_masters",
]);

const SLIDE_SCOPED_WRITE_ACTIONS = new Set([
  "update_shape_text",
  "format_text_range",
  "update_shape_geometry",
  "update_shape_style",
  "set_shape_zorder",
  "update_table_cells",
  "add_table",
  "add_textbox",
  "add_shape",
  "add_line",
  "add_image",
  "group_shapes",
  "delete_shape",
]);

/**
 * Enforces slide-level write isolation for parallel slide-comment workers (`lockSlideId`).
 * - Read actions are unrestricted so every worker can inspect full deck context/theme.
 * - Slide write actions are pinned to `lockSlideId` (stripping drifting `slideIndex`) and reject foreign `slideId`.
 * - Deck-wide destructive operations (`manage_slide` delete/move/add/duplicate, `insert_rich_slides` elsewhere) are rejected.
 */
export function enforceSlideLock(action, params = {}, lockSlideId = null) {
  const lock = String(lockSlideId || "").trim();
  if (!lock || READ_ONLY_RPC_ACTIONS.has(action)) {
    return { allowed: true, params };
  }
  const p = params && typeof params === "object" ? { ...params } : {};

  if (SLIDE_SCOPED_WRITE_ACTIONS.has(action)) {
    if (p.slideId && String(p.slideId) !== lock) {
      return {
        allowed: false,
        error: `Parallel slide worker is locked to slideId "${lock}"; refusing to mutate slideId "${p.slideId}".`,
      };
    }
    delete p.slideIndex;
    p.slideId = lock;
    return { allowed: true, params: p };
  }

  if (action === "insert_rich_slides") {
    if (p.insertAtStart) {
      return {
        allowed: false,
        error: `Parallel slide worker is locked to slideId "${lock}"; insertAtStart is not allowed.`,
      };
    }
    if (!p.replaceSlideId) {
      return {
        allowed: false,
        error: `Parallel slide worker is locked to slideId "${lock}"; insert_rich_slides must set replaceSlideId="${lock}" (adding extra slides is restricted to the main conversation).`,
      };
    }
    if (String(p.replaceSlideId) !== lock) {
      return {
        allowed: false,
        error: `Parallel slide worker is locked to slideId "${lock}"; cannot replace slideId "${p.replaceSlideId}".`,
      };
    }
    if (p.afterSlideId && String(p.afterSlideId) !== lock) {
      return {
        allowed: false,
        error: `Parallel slide worker is locked to slideId "${lock}"; cannot insert after slideId "${p.afterSlideId}".`,
      };
    }
    if (!Array.isArray(p.slides) || p.slides.length !== 1) {
      return {
        allowed: false,
        error: `Parallel slide worker is locked to slideId "${lock}"; replaceSlideId must supply exactly 1 slide (got ${Array.isArray(p.slides) ? p.slides.length : 0}).`,
      };
    }
    return { allowed: true, params: p };
  }

  if (action === "manage_slide") {
    const op = String(p.operation || "").toLowerCase();
    if (op !== "apply_layout" && op !== "select") {
      return {
        allowed: false,
        error: `Parallel slide worker is locked to slideId "${lock}"; manage_slide("${op}") is restricted to the main conversation.`,
      };
    }
    if (p.slideId && String(p.slideId) !== lock) {
      return {
        allowed: false,
        error: `Parallel slide worker is locked to slideId "${lock}"; cannot run manage_slide("${op}") on "${p.slideId}".`,
      };
    }
    delete p.slideIndex;
    p.slideId = lock;
    return { allowed: true, params: p };
  }

  return {
    allowed: false,
    error: `Parallel slide worker locked to slideId "${lock}" cannot execute "${action}".`,
  };
}

/* -------------------- Multimodal Image Attachment Validator -------------------- */

const ALLOWED_IMAGE_MIMES = new Map([
  ["image/png", "png"],
  ["image/jpeg", "jpg"],
  ["image/jpg", "jpg"],
  ["image/webp", "webp"],
  ["image/gif", "gif"],
]);

function detectRasterMagic(buf) {
  if (!Buffer.isBuffer(buf) || buf.length < 12) return null;
  if (buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47 && buf[4] === 0x0d && buf[5] === 0x0a && buf[6] === 0x1a && buf[7] === 0x0a) {
    return "image/png";
  }
  if (buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) {
    return "image/jpeg";
  }
  if (buf[0] === 0x47 && buf[1] === 0x49 && buf[2] === 0x46 && buf[3] === 0x38 && (buf[4] === 0x37 || buf[4] === 0x39) && buf[5] === 0x61) {
    return "image/gif";
  }
  if (buf[0] === 0x52 && buf[1] === 0x49 && buf[2] === 0x46 && buf[3] === 0x46 && buf[8] === 0x57 && buf[9] === 0x45 && buf[10] === 0x42 && buf[11] === 0x50) {
    return "image/webp";
  }
  return null;
}

/**
 * Strictly validates user-attached raster images from the sidebar composer:
 * - Raster allowlist only (PNG/JPEG/WebP/GIF — rejects SVG/HTML/arbitrary blobs via BOTH MIME & magic bytes)
 * - Caps count (default 6), per-image decoded size (default 8 MiB), and total size (default 20 MiB)
 */
export function validateAttachedImages(
  rawImages,
  { maxCount = 6, maxBytesPerImage = 8 * 1024 * 1024, maxTotalBytes = 20 * 1024 * 1024 } = {}
) {
  if (rawImages === undefined || rawImages === null) return [];
  if (!Array.isArray(rawImages)) throw new Error("`images` must be an array.");
  if (rawImages.length > maxCount) throw new Error(`Too many images attached (max ${maxCount} per message).`);

  const out = [];
  let totalBytes = 0;

  for (let i = 0; i < rawImages.length; i++) {
    const item = rawImages[i];
    if (!item || typeof item !== "object") throw new Error(`Invalid image attachment at index ${i}.`);
    const rawMime = String(item.mimeType || "").trim().toLowerCase();
    const declaredExt = ALLOWED_IMAGE_MIMES.get(rawMime);
    if (!declaredExt) {
      throw new Error(`Unsupported image type "${item.mimeType || "unknown"}". Supported: PNG, JPEG, WebP, GIF.`);
    }
    let b64 = String(item.data || "").trim();
    if (b64.startsWith("data:")) {
      const comma = b64.indexOf(",");
      b64 = comma >= 0 ? b64.slice(comma + 1).trim() : "";
    }
    b64 = b64.replace(/\s+/g, "");
    if (!b64 || !/^[A-Za-z0-9+/]+=*$/.test(b64)) {
      throw new Error(`Image attachment #${i + 1} has invalid base64 data.`);
    }
    const pad = b64.endsWith("==") ? 2 : b64.endsWith("=") ? 1 : 0;
    const estBytes = Math.floor((b64.length * 3) / 4) - pad;
    if (estBytes > maxBytesPerImage) {
      throw new Error(`Image attachment #${i + 1} exceeds the ${Math.round(maxBytesPerImage / (1024 * 1024))} MB limit.`);
    }
    const buf = Buffer.from(b64, "base64");
    if (buf.length > maxBytesPerImage) {
      throw new Error(`Image attachment #${i + 1} exceeds the ${Math.round(maxBytesPerImage / (1024 * 1024))} MB limit.`);
    }
    const realMime = detectRasterMagic(buf);
    if (!realMime) {
      throw new Error(`Image attachment #${i + 1} failed raster signature verification (expected valid PNG, JPEG, WebP, or GIF).`);
    }
    totalBytes += buf.length;
    if (totalBytes > maxTotalBytes) {
      throw new Error(`Total attached image size exceeds ${Math.round(maxTotalBytes / (1024 * 1024))} MB.`);
    }
    const cleanName = String(item.name || `image_${i + 1}.${ALLOWED_IMAGE_MIMES.get(realMime)}`)
      .replace(/[/\\<>:"|?*\x00-\x1f]/g, "_")
      .trim()
      .slice(0, 80) || `image_${i + 1}.${ALLOWED_IMAGE_MIMES.get(realMime)}`;

    out.push({
      name: cleanName,
      mimeType: realMime,
      ext: ALLOWED_IMAGE_MIMES.get(realMime),
      data: buf.toString("base64"),
      buffer: buf,
      byteLength: buf.length,
      width: Number.isFinite(Number(item.width)) && Number(item.width) > 0 ? Math.round(Number(item.width)) : null,
      height: Number.isFinite(Number(item.height)) && Number(item.height) > 0 ? Math.round(Number(item.height)) : null,
    });
  }
  return out;
}
