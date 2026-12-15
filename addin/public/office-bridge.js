/**
 * Office.js Live PowerPoint Execution Bridge (O(1) Batched Sync Engine)
 * Supports text shapes, native Tables (PowerPointApi 1.8), Grouped shapes (PowerPointApi 1.8),
 * and template-aware slide insertion (insertSlidesFromBase64).
 * Compatible with Windows Microsoft 365 Apps for business (16.0.20625.20174+ x64 en-US),
 * macOS PowerPoint, and PowerPoint for the Web.
 */

const SHAPE_ALIASES = {
  rectangle: "Rectangle", rect: "Rectangle", roundrectangle: "RoundRectangle",
  roundedrectangle: "RoundRectangle", roundrect: "RoundRectangle", ellipse: "Ellipse",
  oval: "Ellipse", circle: "Ellipse", triangle: "Triangle", rightarrow: "RightArrow",
  leftarrow: "LeftArrow", uparrow: "UpArrow", downarrow: "DownArrow",
  diamond: "Diamond", pentagon: "Pentagon", chevron: "Chevron", callout1: "Callout1",
};

// Known non-text Office.js ShapeTypes: pre-skip textFrame.load() so 100-slide decks with images/charts
// stay strictly O(1) syncs instead of triggering binary-split fault isolation.
const NON_TEXT_SHAPE_TYPES = new Set([
  "image", "picture", "chart", "line", "media", "ink", "graphic",
  "smartart", "ole", "model3d", "unsupported", "table", "group",
]);

const MAX_TABLE_CELLS = 400;
const MAX_GROUP_DEPTH = 4;

const isPowerPointHosted = () => typeof window !== "undefined" && Boolean(window.Office && window.PowerPoint);
const round1 = (v) => Math.round(Number(v || 0) * 10) / 10;
const normHex = (h) => (typeof h === "string" && /^#?[0-9a-fA-F]{6}$/.test(h.trim()) ? `#${h.trim().replace(/^#/, "").toUpperCase()}` : null);
const shapeTypeLower = (shape) => String(shape?.type || "").toLowerCase();

function isTableShape(shape) {
  const enumVal = window.PowerPoint?.ShapeType?.table;
  return (enumVal !== undefined && shape?.type === enumVal) || shapeTypeLower(shape) === "table";
}

function isGroupShape(shape) {
  const enumVal = window.PowerPoint?.ShapeType?.group;
  return (enumVal !== undefined && shape?.type === enumVal) || shapeTypeLower(shape) === "group";
}

function detectApiSupport() {
  const req = window.Office?.context?.requirements;
  if (!req?.isSetSupported) return {};
  const out = {};
  for (const v of ["1.2", "1.3", "1.4", "1.5", "1.6", "1.7", "1.8", "1.9", "1.10"]) {
    try { out[v] = req.isSetSupported("PowerPointApi", v); } catch { out[v] = false; }
  }
  return out;
}

export function getHostInfo() {
  const d = window.Office?.context?.diagnostics;
  return {
    hostedInPowerPoint: isPowerPointHosted(),
    host: d?.host ? String(d.host) : "BrowserPreview",
    platform: d?.platform ? String(d.platform) : (navigator.platform || "unknown"),
    userAgent: navigator.userAgent,
    displayLanguage: window.Office?.context?.displayLanguage || navigator.language || "en-US",
    version: d?.version || null,
    powerPointApi: detectApiSupport(),
  };
}

/** Batched sync with binary-split fault isolation for exotic shapes (SmartArt/Chart/Media). */
async function syncWithIsolation(context, items, queueFn, onFail) {
  if (!items.length) return;
  try {
    for (const item of items) queueFn(item);
    await context.sync();
  } catch {
    if (items.length === 1) return onFail(items[0]);
    const mid = Math.ceil(items.length / 2);
    await syncWithIsolation(context, items.slice(0, mid), queueFn, onFail);
    await syncWithIsolation(context, items.slice(mid), queueFn, onFail);
  }
}

function formatTablePreview(rows) {
  return rows
    .map((r) => r.map((c) => (c === null ? "" : String(c).replace(/\s+/g, " ").trim())).join(" | "))
    .filter((line) => line.replace(/\|/g, "").trim().length > 0)
    .join("\n");
}

/** Batched native PowerPoint Table cell reader (`PowerPointApi 1.8+`, safe on merged cells via isNullObject). */
async function readTablesBatched(context, tableEntries, { maxRowsPerTable = null } = {}) {
  if (!tableEntries.length || !detectApiSupport()["1.8"]) return;

  const tables = [];
  for (const entry of tableEntries) {
    try {
      if (typeof entry.shape.getTable === "function") {
        entry.tableObj = entry.shape.getTable();
        tables.push(entry);
      }
    } catch {}
  }
  if (!tables.length) return;

  await syncWithIsolation(
    context,
    tables,
    (e) => e.tableObj.load("rowCount,columnCount"),
    (e) => { e.tableObj = null; }
  );

  const cellRefs = [];
  for (const e of tables) {
    if (!e.tableObj) continue;
    const rc = Number(e.tableObj.rowCount || 0);
    const cc = Number(e.tableObj.columnCount || 0);
    if (rc <= 0 || cc <= 0) {
      e.tableData = { rowCount: rc, columnCount: cc, rows: [] };
      continue;
    }
    const cellCapRows = Math.max(1, Math.min(rc, Math.floor(MAX_TABLE_CELLS / Math.max(1, cc))));
    const maxRows = typeof maxRowsPerTable === "number" && maxRowsPerTable > 0 ? Math.min(cellCapRows, maxRowsPerTable) : cellCapRows;
    e.tableMeta = { rowCount: rc, columnCount: cc, loadedRows: maxRows, truncated: maxRows < rc, cells: [] };
    for (let r = 0; r < maxRows; r++) {
      const rowCells = [];
      for (let c = 0; c < cc; c++) {
        const cell = e.tableObj.getCellOrNullObject(r, c);
        const ref = { cell, failed: false };
        rowCells.push(ref);
        cellRefs.push(ref);
      }
      e.tableMeta.cells.push(rowCells);
    }
  }

  await syncWithIsolation(
    context,
    cellRefs,
    (ref) => ref.cell.load("text,isNullObject"),
    (ref) => { ref.failed = true; }
  );

  for (const e of tables) {
    if (!e.tableMeta) continue;
    const rows = e.tableMeta.cells.map((rowCells) =>
      rowCells.map((ref) => {
        if (ref.failed) return null;
        try {
          if (ref.cell.isNullObject) return null;
          return ref.cell.text ?? "";
        } catch {
          return null;
        }
      })
    );
    e.tableData = {
      rowCount: e.tableMeta.rowCount,
      columnCount: e.tableMeta.columnCount,
      rows,
      ...(e.tableMeta.truncated ? { truncated: true, loadedRows: e.tableMeta.loadedRows } : {}),
    };
  }
}

/** Recursively expand grouped shapes (`shape.group.shapes`) in batched passes up to MAX_GROUP_DEPTH. */
async function expandGroupsBatched(context, rootEntries, geometrySlideIds) {
  if (!detectApiSupport()["1.8"]) return [];
  const allChildEntries = [];
  let frontier = rootEntries.filter((e) => isGroupShape(e.shape));

  for (let depth = 0; depth < MAX_GROUP_DEPTH && frontier.length > 0; depth++) {
    const validGroups = frontier.filter((e) => {
      try { return Boolean(e.shape.group?.shapes); } catch { return false; }
    });
    if (!validGroups.length) break;

    await syncWithIsolation(
      context,
      validGroups,
      (e) => {
        const needGeo = geometrySlideIds === true || (geometrySlideIds instanceof Set && geometrySlideIds.has(e.slideId));
        e.shape.group.shapes.load(
          needGeo
            ? "items/id,items/name,items/type,items/left,items/top,items/width,items/height"
            : "items/id,items/name,items/type"
        );
      },
      (e) => { e.skipGroup = true; }
    );

    const nextFrontier = [];
    for (const parent of validGroups) {
      if (parent.skipGroup) continue;
      let items = [];
      try { items = parent.shape.group.shapes.items || []; } catch { items = []; }
      parent.childEntries = items.map((childShape) => {
        const childEntry = {
          slideId: parent.slideId,
          shape: childShape,
          skipText: NON_TEXT_SHAPE_TYPES.has(shapeTypeLower(childShape)),
          skipFont: parent.skipFont,
          includeGeometry: parent.includeGeometry,
        };
        allChildEntries.push(childEntry);
        if (isGroupShape(childShape)) nextFrontier.push(childEntry);
        return childEntry;
      });
    }
    frontier = nextFrontier;
  }
  return allChildEntries;
}

/**
 * O(1) constant `context.sync()` inspection across any number of slides.
 * Supports text shapes, native Tables (`table`), and Grouped shapes (`children`),
 * while loading geometry & font ONLY for requested `geometrySlideId` / `fontSlideId`.
 */
async function readSlidesBatched(context, slides, { includeGeometry = false, geometrySlideId = null, fontSlideId = null, maxRowsPerTable = null } = {}) {
  const geoSet = includeGeometry ? true : geometrySlideId ? new Set([geometrySlideId]) : null;
  const fullProps = "items/id,items/name,items/type,items/left,items/top,items/width,items/height";
  const liteProps = "items/id,items/name,items/type";

  for (const slide of slides) {
    const needGeo = geoSet === true || (geoSet instanceof Set && geoSet.has(slide.id));
    slide.shapes.load(needGeo ? fullProps : liteProps);
  }
  await context.sync();

  const rootEntries = slides.flatMap((s) => {
    const needGeo = geoSet === true || (geoSet instanceof Set && geoSet.has(s.id));
    return (s.shapes.items || []).map((shape) => ({
      slideId: s.id,
      shape,
      skipText: NON_TEXT_SHAPE_TYPES.has(shapeTypeLower(shape)),
      skipFont: s.id !== fontSlideId,
      includeGeometry: needGeo,
    }));
  });

  const childEntries = await expandGroupsBatched(context, rootEntries, geoSet);
  const allEntries = [...rootEntries, ...childEntries];

  const textCandidates = allEntries.filter((e) => !e.skipText);
  await syncWithIsolation(context, textCandidates, (e) => e.shape.textFrame.load("hasText"), (e) => { e.skipText = true; });
  const withText = textCandidates.filter((e) => !e.skipText && e.shape.textFrame?.hasText);

  await syncWithIsolation(
    context,
    withText,
    (e) => {
      e.shape.textFrame.textRange.load("text");
      if (!e.skipFont) e.shape.textFrame.textRange.font.load("size,bold,italic,color,name");
    },
    (e) => { e.skipFont = true; e.retryText = true; }
  );

  const retry = withText.filter((e) => e.retryText);
  if (retry.length) {
    await syncWithIsolation(context, retry, (e) => e.shape.textFrame.textRange.load("text"), (e) => { e.skipText = true; });
  }

  // Native PowerPoint Tables (top-level or inside groups)
  const tableEntries = allEntries.filter((e) => isTableShape(e.shape));
  await readTablesBatched(context, tableEntries, { maxRowsPerTable });

  const serializeEntry = (e) => {
    const sh = e.shape;
    let text = null;
    let font = null;
    if (e.tableData) {
      text = formatTablePreview(e.tableData.rows) || null;
    } else if (Array.isArray(e.childEntries)) {
      const children = e.childEntries.map(serializeEntry);
      const childTexts = children.map((c) => (c.text || "").trim()).filter(Boolean);
      return {
        shapeId: sh.id,
        name: sh.name,
        type: String(sh.type || "Group"),
        ...(e.includeGeometry ? { left: round1(sh.left), top: round1(sh.top), width: round1(sh.width), height: round1(sh.height) } : {}),
        text: childTexts.length ? childTexts.join("\n") : null,
        children,
      };
    } else if (!e.skipText && sh.textFrame?.hasText) {
      try { text = sh.textFrame.textRange.text; } catch {}
      if (!e.skipFont) {
        try {
          const f = sh.textFrame.textRange.font;
          font = { name: f.name ?? null, size: f.size ?? null, bold: f.bold ?? null, italic: f.italic ?? null, color: f.color ?? null };
        } catch {}
      }
    }

    return {
      shapeId: sh.id,
      name: sh.name,
      type: String(sh.type || "Unknown"),
      ...(e.includeGeometry ? { left: round1(sh.left), top: round1(sh.top), width: round1(sh.width), height: round1(sh.height) } : {}),
      text,
      ...(e.tableData ? { table: e.tableData } : {}),
      ...(e.slideId === fontSlideId && !e.tableData ? { font } : {}),
    };
  };

  const bySlide = new Map(slides.map((s) => [s.id, []]));
  for (const e of rootEntries) bySlide.get(e.slideId).push(serializeEntry(e));
  return bySlide;
}

async function loadSlidesAndSelection(context) {
  const slides = context.presentation.slides;
  slides.load("items/id");
  await context.sync();
  let selectedIds = [];
  if (detectApiSupport()["1.5"] && typeof context.presentation.getSelectedSlides === "function") {
    try {
      const sel = context.presentation.getSelectedSlides();
      sel.load("items/id");
      await context.sync();
      selectedIds = sel?.items ? sel.items.map((s) => s.id) : [];
    } catch {
      selectedIds = [];
    }
  }
  return { slides: slides.items, selectedIds };
}

function pickTargetSlide(slides, selectedIds, params = {}) {
  if (!slides.length) throw new Error("The active PowerPoint presentation has no slides.");
  let slide;
  if (params.slideId) {
    slide = slides.find((s) => s.id === params.slideId);
    if (!slide) throw new Error(`Slide ID "${params.slideId}" not found.`);
  } else if (params.slideIndex !== undefined && params.slideIndex !== null) {
    if (!Number.isInteger(params.slideIndex) || params.slideIndex < 1 || params.slideIndex > slides.length) {
      throw new Error(`Slide index ${params.slideIndex} out of range (1..${slides.length}).`);
    }
    slide = slides[params.slideIndex - 1];
  } else {
    slide = (selectedIds[0] && slides.find((s) => s.id === selectedIds[0])) || slides[0];
  }
  return { slide, slideId: slide.id, slideIndex: slides.indexOf(slide) + 1, totalSlides: slides.length };
}

const CJK_RE = /[\u3000-\u303F\u3400-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF]/;
const LATIN_ONLY_FONTS = new Set(["segoe ui", "arial", "calibri", "helvetica", "helvetica neue", "inter", "roboto", "aptos"]);
const MAC_ONLY_CJK = new Set(["pingfang sc", "pingfang tc", "hiragino sans gb", "stheiti"]);
const WIN_ONLY_CJK = new Set(["microsoft yahei", "microsoft yahei ui", "微软雅黑", "dengxian", "等线", "simhei", "simsun"]);

function normalizeFontForHost(fontName, text = "") {
  const hasCjk = CJK_RE.test(String(text || ""));
  const plat = String(getHostInfo().platform || "").toLowerCase();
  const isMac = plat.includes("mac") || plat.includes("ios");
  const nativeCjk = isMac ? "PingFang SC" : "Microsoft YaHei";
  if (!fontName) return hasCjk ? nativeCjk : null;
  const low = String(fontName).trim().toLowerCase();
  if (hasCjk && (LATIN_ONLY_FONTS.has(low) || (isMac && WIN_ONLY_CJK.has(low)) || (!isMac && MAC_ONLY_CJK.has(low)))) {
    return nativeCjk;
  }
  return fontName;
}

const applyFont = (font, p, textHint = "") => {
  if (typeof p.fontSize === "number") font.size = p.fontSize;
  if (typeof p.bold === "boolean") font.bold = p.bold;
  if (typeof p.italic === "boolean") font.italic = p.italic;
  if (typeof p.underline === "string" && p.underline) font.underline = p.underline;
  else if (typeof p.underline === "boolean") font.underline = p.underline ? "Single" : "None";
  const resolvedFont = normalizeFontForHost(typeof p.fontName === "string" && p.fontName ? p.fontName : null, textHint);
  if (resolvedFont) font.name = resolvedFont;
  const hex = normHex(p.color || p.textColor);
  if (hex) font.color = hex;
};

async function readSelectionDetail(context) {
  const api = detectApiSupport();
  const out = { selectedShapes: [], selectedText: null };
  if (!api["1.5"]) return out;
  if (typeof context.presentation.getSelectedShapes === "function") {
    try {
      const selShapes = context.presentation.getSelectedShapes();
      selShapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
      let textRange = null;
      if (typeof context.presentation.getSelectedTextRangeOrNullObject === "function") {
        textRange = context.presentation.getSelectedTextRangeOrNullObject();
        textRange.load("isNullObject,text");
      }
      await context.sync();
      out.selectedShapes = (selShapes.items || []).map((sh) => ({
        shapeId: sh.id,
        name: sh.name,
        type: String(sh.type || "Unknown"),
        left: round1(sh.left),
        top: round1(sh.top),
        width: round1(sh.width),
        height: round1(sh.height),
      }));
      if (textRange && !textRange.isNullObject && typeof textRange.text === "string" && textRange.text.length > 0) {
        out.selectedText = textRange.text;
      }
    } catch {}
  }
  return out;
}

const withTargetSlide = (params, fn) =>
  window.PowerPoint.run(async (ctx) => {
    const { slides, selectedIds } = await loadSlidesAndSelection(ctx);
    return fn(ctx, pickTargetSlide(slides, selectedIds, params));
  });

/**
 * Finds a shape by ID on a slide: checks top-level first, then BFS into nested Group shapes (PowerPointApi 1.8+).
 */
async function findShapeOnSlide(ctx, slide, shapeId) {
  slide.shapes.load("items/id,items/name,items/type");
  await ctx.sync();
  const topItems = slide.shapes.items || [];
  const direct = topItems.find((s) => s.id === shapeId);
  if (direct) return { shape: direct, inGroup: false, topItems };

  if (detectApiSupport()["1.8"]) {
    let frontier = topItems.filter((s) => isGroupShape(s));
    for (let depth = 0; depth < MAX_GROUP_DEPTH && frontier.length > 0; depth++) {
      const valid = frontier.filter((g) => { try { return Boolean(g.group?.shapes); } catch { return false; } });
      if (!valid.length) break;
      const failed = new Set();
      await syncWithIsolation(
        ctx,
        valid,
        (g) => g.group.shapes.load("items/id,items/name,items/type"),
        (g) => { failed.add(g); }
      );
      const next = [];
      for (const g of valid) {
        if (failed.has(g)) continue;
        let children = [];
        try { children = g.group.shapes.items || []; } catch { children = []; }
        for (const ch of children) {
          if (ch.id === shapeId) return { shape: ch, inGroup: true, topItems };
          if (isGroupShape(ch)) next.push(ch);
        }
      }
      frontier = next;
    }
  }
  return { shape: null, inGroup: false, topItems };
}

const withTargetShape = (params, fn) =>
  withTargetSlide(params, async (ctx, res) => {
    const { shape, inGroup } = await findShapeOnSlide(ctx, res.slide, params.shapeId);
    if (!shape) throw new Error(`Shape "${params.shapeId}" not found on slide ${res.slideIndex}.`);
    return fn(ctx, res, shape, { inGroup });
  });

const countTablesRecursive = (shapes) =>
  (Array.isArray(shapes) ? shapes : []).reduce(
    (sum, sh) => sum + (sh.table ? 1 : 0) + (Array.isArray(sh.children) ? countTablesRecursive(sh.children) : 0),
    0
  );

const summarizeSlides = (slides, selectedIds, bySlide, maxChars = 240) =>
  slides.map((s, i) => {
    const shapes = bySlide.get(s.id) || [];
    const texts = shapes.map((sh) => (sh.text || "").trim()).filter(Boolean);
    const tableCount = countTablesRecursive(shapes);
    return {
      slideIndex: i + 1, slideId: s.id, selected: selectedIds.includes(s.id), shapeCount: shapes.length,
      ...(tableCount ? { tableCount } : {}),
      title: texts[0] ? texts[0].split(/\r?\n/)[0].slice(0, 120) : `(Slide ${i + 1})`,
      preview: texts.join(" | ").replace(/\s+/g, " ").slice(0, maxChars),
    };
  });

const ZORDER_ALIASES = {
  bringtofront: "BringToFront",
  sendtoback: "SendToBack",
  bringforward: "BringForward",
  sendbackward: "SendBackward",
};

const DASH_ALIASES = {
  solid: "Solid",
  dash: "Dash",
  dot: "RoundDot",
  rounddot: "RoundDot",
  squaredot: "SquareDot",
  dashdot: "DashDot",
  longdash: "LongDash",
  longdashdot: "LongDashDot",
  longdashdotdot: "LongDashDotDot",
};

const CONNECTOR_ALIASES = {
  straight: "Straight",
  elbow: "Elbow",
  curve: "Curve",
};

const HALIGN_ALIASES = { left: "Left", center: "Center", right: "Right", justify: "Justify" };
const VALIGN_ALIASES = { top: "Top", middle: "Middle", center: "Middle", bottom: "Bottom" };

const ACTIONS = {
  /** Ultra-lightweight badge query for sidebar status (ZERO table scanning, active slide title + selection only). */
  get_deck_badge: () =>
    window.PowerPoint.run(async (ctx) => {
      const { slides, selectedIds } = await loadSlidesAndSelection(ctx);
      if (!slides.length) return { slideCount: 0, slideIndex: 0, title: "Empty presentation", selectedShapeCount: 0 };
      const active = pickTargetSlide(slides, selectedIds, {});
      active.slide.shapes.load("items/id,items/type");
      await ctx.sync();
      const textCandidates = (active.slide.shapes.items || [])
        .filter((sh) => !NON_TEXT_SHAPE_TYPES.has(shapeTypeLower(sh)))
        .slice(0, 6);
      let title = `(Slide ${active.slideIndex})`;
      if (textCandidates.length) {
        const failed = new Set();
        await syncWithIsolation(ctx, textCandidates, (sh) => sh.textFrame.load("hasText"), (sh) => failed.add(sh));
        const firstWithText = textCandidates.find((sh) => !failed.has(sh) && sh.textFrame?.hasText);
        if (firstWithText) {
          try {
            firstWithText.textFrame.textRange.load("text");
            await ctx.sync();
            const raw = String(firstWithText.textFrame.textRange.text || "").trim();
            if (raw) title = raw.split(/\r?\n/)[0].slice(0, 80);
          } catch {}
        }
      }
      const sel = await readSelectionDetail(ctx);
      return {
        slideCount: slides.length,
        slideIndex: active.slideIndex,
        slideId: active.slideId,
        title,
        selectedShapeCount: sel.selectedShapes.length,
      };
    }),
  get_deck_overview: (p = {}) =>
    window.PowerPoint.run(async (ctx) => {
      const { slides, selectedIds } = await loadSlidesAndSelection(ctx);
      const bySlide = await readSlidesBatched(ctx, slides, { maxRowsPerTable: 3 });
      return { slideCount: slides.length, selectedSlideIds: selectedIds, slides: summarizeSlides(slides, selectedIds, bySlide, Number(p.maxPreviewChars || 240)) };
    }),
  get_slide_detail: (p = {}) =>
    withTargetSlide(p, async (ctx, res) => {
      const shapes = (await readSlidesBatched(ctx, [res.slide], { includeGeometry: true, fontSlideId: res.slideId })).get(res.slideId) || [];
      return { slideId: res.slideId, slideIndex: res.slideIndex, totalSlides: res.totalSlides, shapeCount: shapes.length, shapes };
    }),
  get_selection: () =>
    window.PowerPoint.run(async (ctx) => {
      const { slides, selectedIds } = await loadSlidesAndSelection(ctx);
      const sel = await readSelectionDetail(ctx);
      const active = slides.length ? pickTargetSlide(slides, selectedIds, {}) : null;
      return {
        slideCount: slides.length,
        activeSlideId: active?.slideId || null,
        activeSlideIndex: active?.slideIndex || null,
        selectedSlideIds: selectedIds,
        selectedShapes: sel.selectedShapes,
        selectedText: sel.selectedText,
      };
    }),
  get_slide_image: (p = {}) =>
    withTargetSlide(p, async (ctx, res) => {
      if (!detectApiSupport()["1.8"] || typeof res.slide.getImageAsBase64 !== "function") {
        throw new Error("Rendering slide screenshots requires PowerPointApi 1.8+ (Microsoft 365).");
      }
      const opts = {};
      if (typeof p.width === "number" && p.width > 0) opts.width = Math.round(p.width);
      else opts.height = Math.round(Number(p.height || 720));
      const img = res.slide.getImageAsBase64(opts);
      await ctx.sync();
      return {
        slideId: res.slideId,
        slideIndex: res.slideIndex,
        totalSlides: res.totalSlides,
        mimeType: "image/png",
        _mcpImage: { data: img.value, mimeType: "image/png" },
      };
    }),
  export_slide_base64: (p = {}) =>
    withTargetSlide(p, async (ctx, res) => {
      if (!detectApiSupport()["1.8"] || typeof res.slide.exportAsBase64 !== "function") {
        throw new Error("Exporting slide OOXML requires PowerPointApi 1.8+ (Microsoft 365).");
      }
      const b64 = res.slide.exportAsBase64();
      await ctx.sync();
      return { slideId: res.slideId, slideIndex: res.slideIndex, totalSlides: res.totalSlides, base64: b64.value };
    }),
  read_table: (p = {}) =>
    withTargetSlide(p, async (ctx, res) => {
      if (!detectApiSupport()["1.8"]) throw new Error("Reading native tables requires PowerPointApi 1.8+ (Microsoft 365).");
      const shapes = (await readSlidesBatched(ctx, [res.slide], { includeGeometry: true })).get(res.slideId) || [];
      const collectTables = (list) =>
        list.flatMap((sh) => [
          ...(sh.table ? [{ shapeId: sh.shapeId, name: sh.name, left: sh.left, top: sh.top, width: sh.width, height: sh.height, ...sh.table }] : []),
          ...(Array.isArray(sh.children) ? collectTables(sh.children) : []),
        ]);
      let tables = collectTables(shapes);
      if (p.shapeId) {
        tables = tables.filter((t) => t.shapeId === p.shapeId);
        if (!tables.length) throw new Error(`Table shape "${p.shapeId}" not found on slide ${res.slideIndex}.`);
      }
      return { slideId: res.slideId, slideIndex: res.slideIndex, tableCount: tables.length, tables };
    }),
  update_table_cells: (p) =>
    withTargetShape(p, async (ctx, res, sh) => {
      if (!detectApiSupport()["1.8"]) throw new Error("Editing native tables requires PowerPointApi 1.8+ (Microsoft 365).");
      if (!isTableShape(sh) || typeof sh.getTable !== "function") {
        throw new Error(`Shape "${p.shapeId}" on slide ${res.slideIndex} is not a Table (type=${sh.type}).`);
      }
      const updates = Array.isArray(p.updates) ? p.updates : [];
      if (!updates.length) throw new Error("update_table_cells requires a non-empty `updates` array.");

      const table = sh.getTable();
      table.load("rowCount,columnCount");
      await ctx.sync();

      const cellChecks = updates.map((u) => {
        const row = Number(u.row);
        const col = Number(u.col);
        if (!Number.isInteger(row) || row < 0 || row >= table.rowCount || !Number.isInteger(col) || col < 0 || col >= table.columnCount) {
          throw new Error(`Cell (${u.row}, ${u.col}) out of bounds for ${table.rowCount}x${table.columnCount} table.`);
        }
        const cell = table.getCellOrNullObject(row, col);
        cell.load("isNullObject");
        return { row, col, text: String(u.text ?? ""), cell };
      });
      await ctx.sync();

      const skippedMerged = [];
      let updatedCount = 0;
      for (const item of cellChecks) {
        if (item.cell.isNullObject) {
          skippedMerged.push({ row: item.row, col: item.col });
          continue;
        }
        item.cell.text = item.text;
        updatedCount += 1;
      }
      await ctx.sync();
      return {
        updated: true,
        slideId: res.slideId,
        slideIndex: res.slideIndex,
        shapeId: sh.id,
        updatedCount,
        ...(skippedMerged.length ? { skippedMergedCells: skippedMerged } : {}),
      };
    }),
  add_table: (p) =>
    withTargetSlide(p, async (ctx, res) => {
      if (!detectApiSupport()["1.8"]) throw new Error("Adding native tables requires PowerPointApi 1.8+ (Microsoft 365).");
      const rawRows = Array.isArray(p.rows) ? p.rows : [];
      const rowCount = Number(p.rowCount || rawRows.length);
      const colCount = Number(p.columnCount || (Array.isArray(rawRows[0]) ? rawRows[0].length : 0));
      if (!Number.isInteger(rowCount) || rowCount < 1 || !Number.isInteger(colCount) || colCount < 1) {
        throw new Error("add_table requires positive rowCount/columnCount or a non-empty 2D `rows` array.");
      }
      // Office.js addTable strictly requires every cell in `values` to be a string (no null/undefined)
      const values = Array.from({ length: rowCount }, (_, r) =>
        Array.from({ length: colCount }, (_, c) => String(rawRows[r]?.[c] ?? ""))
      );
      const sh = res.slide.shapes.addTable(rowCount, colCount, { values });
      for (const k of ["left", "top", "width", "height"]) {
        if (typeof p[k] === "number") sh[k] = p[k];
      }
      sh.load("id,name,left,top,width,height");
      await ctx.sync();
      return { created: true, slideId: res.slideId, slideIndex: res.slideIndex, shapeId: sh.id, name: sh.name, rowCount, columnCount: colCount };
    }),
  get_masters: () =>
    window.PowerPoint.run(async (ctx) => {
      const masters = ctx.presentation.slideMasters;
      masters.load("items/id,items/name");
      await ctx.sync();
      for (const m of masters.items) m.layouts.load("items/id,items/name");
      await ctx.sync();
      return { masterCount: masters.items.length, masters: masters.items.map((m) => ({ slideMasterId: m.id, name: m.name, layouts: (m.layouts?.items || []).map((l) => ({ layoutId: l.id, name: l.name })) })) };
    }),
  update_shape_text: (p) =>
    withTargetShape(p, async (ctx, res, sh) => {
      const txt = String(p.text ?? "");
      sh.textFrame.textRange.text = txt;
      applyFont(sh.textFrame.textRange.font, p, txt);
      await ctx.sync();
      return { updated: true, slideId: res.slideId, slideIndex: res.slideIndex, shapeId: sh.id, shapeName: sh.name };
    }),
  update_shape_geometry: (p) =>
    withTargetShape(p, async (ctx, res, sh) => {
      for (const k of ["left", "top", "width", "height"]) if (typeof p[k] === "number") sh[k] = p[k];
      sh.load("left,top,width,height");
      await ctx.sync();
      return { updated: true, slideId: res.slideId, slideIndex: res.slideIndex, shapeId: sh.id, geometry: { left: sh.left, top: sh.top, width: sh.width, height: sh.height } };
    }),
  add_textbox: (p) =>
    withTargetSlide(p, async (ctx, res) => {
      const txt = String(p.text || "");
      const sh = res.slide.shapes.addTextBox(txt, { left: Number(p.left), top: Number(p.top), width: Number(p.width), height: Number(p.height) });
      applyFont(sh.textFrame.textRange.font, p, txt);
      const fill = normHex(p.fillColor);
      if (fill) sh.fill.setSolidColor(fill);
      sh.load("id,name");
      await ctx.sync();
      return { created: true, slideId: res.slideId, slideIndex: res.slideIndex, shapeId: sh.id, name: sh.name };
    }),
  add_shape: (p) =>
    withTargetSlide(p, async (ctx, res) => {
      const mapped = SHAPE_ALIASES[String(p.shapeType || "Rectangle").toLowerCase().replace(/[^a-z0-9]/g, "")] || p.shapeType || "Rectangle";
      const sh = res.slide.shapes.addGeometricShape(window.PowerPoint.GeometricShapeType?.[mapped] || mapped, { left: Number(p.left), top: Number(p.top), width: Number(p.width), height: Number(p.height) });
      const fill = normHex(p.fillColor), line = normHex(p.lineColor);
      if (fill) sh.fill.setSolidColor(fill);
      if (line) { sh.lineFormat.visible = true; sh.lineFormat.color = line; }
      if (p.text) {
        const txt = String(p.text);
        sh.textFrame.textRange.text = txt;
        applyFont(sh.textFrame.textRange.font, p, txt);
      }
      sh.load("id,name");
      await ctx.sync();
      return { created: true, slideId: res.slideId, slideIndex: res.slideIndex, shapeId: sh.id, name: sh.name };
    }),
  delete_shape: (p) =>
    withTargetShape(p, async (ctx, res, sh) => {
      const shapeName = sh.name;
      sh.delete();
      await ctx.sync();
      return { deleted: true, slideId: res.slideId, slideIndex: res.slideIndex, shapeId: p.shapeId, shapeName };
    }),
  set_shape_zorder: (p) =>
    withTargetShape(p, async (ctx, res, sh) => {
      if (!detectApiSupport()["1.8"] || typeof sh.setZOrder !== "function") {
        throw new Error("Reordering shape z-order requires PowerPointApi 1.8+ (Microsoft 365).");
      }
      const key = String(p.position || "").toLowerCase().replace(/[^a-z]/g, "");
      const mapped = ZORDER_ALIASES[key];
      if (!mapped) throw new Error(`Invalid z-order position "${p.position}". Use bringToFront, sendToBack, bringForward, or sendBackward.`);
      sh.setZOrder(window.PowerPoint.ShapeZOrder?.[key] || mapped);
      await ctx.sync();
      return { updated: true, slideId: res.slideId, slideIndex: res.slideIndex, shapeId: sh.id, shapeName: sh.name, position: mapped };
    }),
  update_shape_style: (p) =>
    withTargetShape(p, async (ctx, res, sh) => {
      if (p.fillClear === true && sh.fill && typeof sh.fill.clear === "function") {
        sh.fill.clear();
      } else {
        const fillHex = normHex(p.fillColor);
        if (fillHex && sh.fill && typeof sh.fill.setSolidColor === "function") sh.fill.setSolidColor(fillHex);
        if (typeof p.fillTransparency === "number" && sh.fill) {
          sh.fill.transparency = Math.max(0, Math.min(1, p.fillTransparency > 1 ? p.fillTransparency / 100 : p.fillTransparency));
        }
      }
      if (sh.lineFormat) {
        if (typeof p.lineVisible === "boolean") sh.lineFormat.visible = p.lineVisible;
        const lineHex = normHex(p.lineColor);
        if (lineHex) {
          sh.lineFormat.visible = true;
          sh.lineFormat.color = lineHex;
        }
        if (typeof p.lineWeight === "number") {
          sh.lineFormat.visible = true;
          sh.lineFormat.weight = p.lineWeight;
        }
        if (typeof p.lineTransparency === "number") {
          sh.lineFormat.transparency = Math.max(0, Math.min(1, p.lineTransparency > 1 ? p.lineTransparency / 100 : p.lineTransparency));
        }
        if (typeof p.lineDashStyle === "string" && p.lineDashStyle) {
          const dk = p.lineDashStyle.toLowerCase().replace(/[^a-z]/g, "");
          const mappedDash = DASH_ALIASES[dk] || p.lineDashStyle;
          sh.lineFormat.visible = true;
          sh.lineFormat.dashStyle = window.PowerPoint.ShapeLineDashStyle?.[dk] || mappedDash;
        }
      }
      if (typeof p.rotation === "number") {
        if (!detectApiSupport()["1.10"]) {
          throw new Error("Modifying shape rotation in place requires PowerPointApi 1.10+ (Microsoft 365 2601+).");
        }
        sh.rotation = p.rotation;
      }
      await ctx.sync();
      return { updated: true, slideId: res.slideId, slideIndex: res.slideIndex, shapeId: sh.id, shapeName: sh.name };
    }),
  format_text_range: (p) =>
    withTargetShape(p, async (ctx, res, sh) => {
      const tf = sh.textFrame;
      if (!tf || !tf.textRange) throw new Error(`Shape "${sh.id}" has no editable textRange.`);
      const hasRange = Number.isInteger(p.start) && p.start >= 0 && Number.isInteger(p.length) && p.length > 0;
      const targetRange = hasRange && typeof tf.textRange.getSubstring === "function"
        ? tf.textRange.getSubstring(p.start, p.length)
        : tf.textRange;
      if (typeof p.replaceText === "string") targetRange.text = p.replaceText;
      applyFont(targetRange.font, p);
      if (typeof p.horizontalAlignment === "string" && targetRange.paragraphFormat) {
        const ak = p.horizontalAlignment.toLowerCase();
        const mapped = HALIGN_ALIASES[ak];
        if (!mapped) throw new Error(`Invalid horizontalAlignment "${p.horizontalAlignment}". Use left, center, right, or justify.`);
        targetRange.paragraphFormat.horizontalAlignment = window.PowerPoint.ParagraphHorizontalAlignment?.[ak] || mapped;
      }
      if (typeof p.bulletVisible === "boolean" && targetRange.paragraphFormat?.bulletFormat) {
        targetRange.paragraphFormat.bulletFormat.visible = p.bulletVisible;
      }
      if (typeof p.verticalAlignment === "string") {
        const vk = p.verticalAlignment.toLowerCase();
        const mapped = VALIGN_ALIASES[vk];
        if (!mapped) throw new Error(`Invalid verticalAlignment "${p.verticalAlignment}". Use top, middle, or bottom.`);
        tf.verticalAlignment = window.PowerPoint.TextVerticalAlignment?.[vk] || mapped;
      }
      await ctx.sync();
      return {
        updated: true,
        slideId: res.slideId,
        slideIndex: res.slideIndex,
        shapeId: sh.id,
        shapeName: sh.name,
        range: hasRange ? { start: p.start, length: p.length } : "full",
      };
    }),
  add_line: (p) =>
    withTargetSlide(p, async (ctx, res) => {
      if (typeof res.slide.shapes.addLine !== "function") {
        throw new Error("slide.shapes.addLine() is not supported by this PowerPoint host.");
      }
      const ck = String(p.connectorType || "straight").toLowerCase();
      const mapped = CONNECTOR_ALIASES[ck] || "Straight";
      const sh = res.slide.shapes.addLine(window.PowerPoint.ConnectorType?.[ck] || mapped, {
        left: Number(p.left),
        top: Number(p.top),
        width: Number(p.width),
        height: Number(p.height),
      });
      if (sh.lineFormat) {
        sh.lineFormat.visible = true;
        const hex = normHex(p.lineColor);
        if (hex) sh.lineFormat.color = hex;
        if (typeof p.lineWeight === "number") sh.lineFormat.weight = p.lineWeight;
        if (typeof p.lineDashStyle === "string" && p.lineDashStyle) {
          const dk = p.lineDashStyle.toLowerCase().replace(/[^a-z]/g, "");
          sh.lineFormat.dashStyle = window.PowerPoint.ShapeLineDashStyle?.[dk] || DASH_ALIASES[dk] || p.lineDashStyle;
        }
      }
      sh.load("id,name");
      await ctx.sync();
      return { created: true, slideId: res.slideId, slideIndex: res.slideIndex, shapeId: sh.id, name: sh.name, connectorType: mapped };
    }),
  add_image: async (p) => {
    const raw = String(p.base64 || "").replace(/^data:[^;]+;base64,/, "").trim();
    if (!raw) throw new Error("add_image requires a base64 image payload (or local file `path`).");
    const doc = window.Office?.context?.document;
    if (!doc || typeof doc.setSelectedDataAsync !== "function") {
      throw new Error("Office.context.document.setSelectedDataAsync() is not available in this host.");
    }
    const before = await withTargetSlide(p, async (ctx, res) => {
      if ((p.slideId || p.slideIndex) && detectApiSupport()["1.5"] && typeof ctx.presentation.setSelectedSlides === "function") {
        ctx.presentation.setSelectedSlides([res.slideId]);
      }
      res.slide.shapes.load("items/id");
      await ctx.sync();
      return { slideId: res.slideId, slideIndex: res.slideIndex, beforeIds: new Set((res.slide.shapes.items || []).map((s) => s.id)) };
    });
    const opts = { coercionType: window.Office?.CoercionType?.Image || "image" };
    if (typeof p.left === "number") opts.imageLeft = p.left;
    if (typeof p.top === "number") opts.imageTop = p.top;
    if (typeof p.width === "number") opts.imageWidth = p.width;
    if (typeof p.height === "number") opts.imageHeight = p.height;
    await new Promise((resolve, reject) => {
      doc.setSelectedDataAsync(raw, opts, (asyncResult) => {
        if (asyncResult?.status === (window.Office?.AsyncResultStatus?.Succeeded || "succeeded")) resolve();
        else reject(new Error(asyncResult?.error?.message || "Failed to insert image onto slide."));
      });
    });
    const after = await withTargetSlide({ slideId: before.slideId }, async (ctx, res) => {
      res.slide.shapes.load("items/id,items/name,items/left,items/top,items/width,items/height");
      await ctx.sync();
      const added = (res.slide.shapes.items || []).find((s) => !before.beforeIds.has(s.id));
      return added
        ? { shapeId: added.id, name: added.name, left: round1(added.left), top: round1(added.top), width: round1(added.width), height: round1(added.height) }
        : { shapeId: null, name: null };
    });
    return { created: true, slideId: before.slideId, slideIndex: before.slideIndex, ...after };
  },
  group_shapes: (p) =>
    withTargetSlide(p, async (ctx, res) => {
      if (!detectApiSupport()["1.8"]) {
        throw new Error("Grouping/ungrouping shapes requires PowerPointApi 1.8+ (Microsoft 365).");
      }
      if (p.operation === "group") {
        res.slide.shapes.load("items/id,items/name,items/type");
        await ctx.sync();
        const items = res.slide.shapes.items || [];
        const ids = Array.isArray(p.shapeIds) ? [...new Set(p.shapeIds.map(String).filter(Boolean))] : [];
        if (ids.length < 2) throw new Error("group_shapes(operation='group') requires at least 2 distinct shapeIds.");
        const byId = new Map(items.map((s) => [s.id, s]));
        const missing = ids.filter((id) => !byId.has(id));
        if (missing.length) throw new Error(`Shape ID(s) not found on slide ${res.slideIndex}: ${missing.join(", ")}`);
        if (typeof res.slide.shapes.addGroup !== "function") {
          throw new Error("slide.shapes.addGroup() is not supported by this PowerPoint host.");
        }
        const grp = res.slide.shapes.addGroup(ids.map((id) => byId.get(id)));
        if (p.name) grp.name = String(p.name);
        grp.load("id,name,type,left,top,width,height");
        await ctx.sync();
        return {
          operation: "group",
          slideId: res.slideId,
          slideIndex: res.slideIndex,
          groupShapeId: grp.id,
          name: grp.name,
          groupedCount: ids.length,
          left: round1(grp.left),
          top: round1(grp.top),
          width: round1(grp.width),
          height: round1(grp.height),
        };
      }
      if (p.operation === "ungroup") {
        if (!p.shapeId) throw new Error("group_shapes(operation='ungroup') requires shapeId.");
        const { shape: target, topItems } = await findShapeOnSlide(ctx, res.slide, p.shapeId);
        if (!target) throw new Error(`Group shape "${p.shapeId}" not found on slide ${res.slideIndex}.`);
        if (!isGroupShape(target) || !target.group || typeof target.group.ungroup !== "function") {
          throw new Error(`Shape "${p.shapeId}" on slide ${res.slideIndex} is not a Group (type=${target.type}).`);
        }
        const beforeIds = new Set(topItems.map((s) => s.id));
        target.group.ungroup();
        res.slide.shapes.load("items/id,items/name,items/type");
        await ctx.sync();
        const afterItems = res.slide.shapes.items || [];
        const released = afterItems
          .filter((s) => !beforeIds.has(s.id))
          .map((s) => ({ shapeId: s.id, name: s.name, type: String(s.type || "") }));
        return {
          operation: "ungroup",
          slideId: res.slideId,
          slideIndex: res.slideIndex,
          ungroupedShapeId: p.shapeId,
          releasedShapes: released,
          shapeCount: afterItems.length,
        };
      }
      throw new Error(`Unsupported group operation: ${p.operation}`);
    }),
  manage_slide: (p) =>
    window.PowerPoint.run(async (ctx) => {
      const { slides, selectedIds } = await loadSlidesAndSelection(ctx);
      if (p.operation === "add") {
        const beforeIds = new Set(slides.map((s) => s.id));
        ctx.presentation.slides.add({ ...(p.slideMasterId ? { slideMasterId: p.slideMasterId } : {}), ...(p.layoutId ? { layoutId: p.layoutId } : {}) });
        const fresh = ctx.presentation.slides;
        fresh.load("items/id");
        await ctx.sync();
        const created = fresh.items.find((s) => !beforeIds.has(s.id)) || fresh.items.at(-1);
        return { operation: "add", slideId: created?.id || null, slideCount: fresh.items.length };
      }
      const picked = pickTargetSlide(slides, selectedIds, p);
      const target = picked.slide;
      if (p.operation === "delete") {
        target.delete();
        const fresh = ctx.presentation.slides;
        fresh.load("items/id");
        await ctx.sync();
        return { operation: "delete", deletedSlideId: picked.slideId, slideCount: fresh.items.length };
      }
      if (p.operation === "select") {
        ctx.presentation.setSelectedSlides([picked.slideId]);
        await ctx.sync();
        return { operation: "select", selectedSlideId: picked.slideId, slideIndex: picked.slideIndex };
      }
      if (p.operation === "move") {
        if (!detectApiSupport()["1.8"] || typeof target.moveTo !== "function") throw new Error("slide.moveTo() requires PowerPointApi 1.8+.");
        if (!Number.isInteger(p.targetIndex) || p.targetIndex < 1 || p.targetIndex > slides.length) {
          throw new Error(`manage_slide(operation='move') requires integer targetIndex between 1 and ${slides.length} (got ${p.targetIndex}).`);
        }
        target.moveTo(p.targetIndex - 1);
        await ctx.sync();
        return { operation: "move", slideId: picked.slideId, newIndex: p.targetIndex };
      }
      if (p.operation === "duplicate") {
        if (!detectApiSupport()["1.8"] || typeof target.exportAsBase64 !== "function") {
          throw new Error("Duplicating a slide requires PowerPointApi 1.8+ (slide.exportAsBase64).");
        }
        const beforeIds = new Set(slides.map((s) => s.id));
        const exported = target.exportAsBase64();
        await ctx.sync();
        const fmt = window.PowerPoint.InsertSlideFormatting || {};
        ctx.presentation.insertSlidesFromBase64(exported.value, {
          formatting: fmt.keepSourceFormatting || "KeepSourceFormatting",
          targetSlideId: picked.slideId,
        });
        const fresh = ctx.presentation.slides;
        fresh.load("items/id");
        await ctx.sync();
        const dup = fresh.items.find((s) => !beforeIds.has(s.id));
        return {
          operation: "duplicate",
          sourceSlideId: picked.slideId,
          duplicatedSlideId: dup?.id || null,
          slideCount: fresh.items.length,
        };
      }
      if (p.operation === "apply_layout") {
        if (!detectApiSupport()["1.8"] || typeof target.applyLayout !== "function") {
          throw new Error("Applying a slide layout requires PowerPointApi 1.8+ (Microsoft 365).");
        }
        if (!p.layoutId) throw new Error("manage_slide(operation='apply_layout') requires layoutId (from ppt_get_masters).");
        const masters = ctx.presentation.slideMasters;
        masters.load("items/id");
        await ctx.sync();
        for (const m of masters.items) m.layouts.load("items/id,items/name");
        await ctx.sync();
        let foundLayout = null;
        for (const m of masters.items) {
          foundLayout = (m.layouts?.items || []).find((l) => l.id === p.layoutId);
          if (foundLayout) break;
        }
        if (!foundLayout) throw new Error(`Layout ID "${p.layoutId}" not found in presentation slide masters.`);
        target.applyLayout(foundLayout);
        await ctx.sync();
        return { operation: "apply_layout", slideId: picked.slideId, layoutId: foundLayout.id, layoutName: foundLayout.name };
      }
      throw new Error(`Unsupported slide operation: ${p.operation}`);
    }),
  insert_slides_base64: (p) =>
    window.PowerPoint.run(async (ctx) => {
      const { slides: beforeSlides, selectedIds } = await loadSlidesAndSelection(ctx);
      const beforeIds = new Set(beforeSlides.map((s) => s.id));
      const replaceTarget = p.replaceSlideId ? beforeSlides.find((s) => s.id === p.replaceSlideId) : null;
      if (p.replaceSlideId && !replaceTarget) throw new Error(`replaceSlideId "${p.replaceSlideId}" not found.`);
      const targetSlideId = p.insertAtStart
        ? null
        : p.replaceSlideId || p.afterSlideId || selectedIds.at(-1) || null;
      const fmt = window.PowerPoint.InsertSlideFormatting || {};
      const formatting = p.formatting === "KeepSourceFormatting" ? fmt.keepSourceFormatting || "KeepSourceFormatting" : fmt.useDestinationTheme || "UseDestinationTheme";
      ctx.presentation.insertSlidesFromBase64(p.base64, { formatting, ...(targetSlideId ? { targetSlideId } : {}) });
      if (replaceTarget) replaceTarget.delete();
      const fresh = ctx.presentation.slides;
      fresh.load("items/id");
      await ctx.sync();
      const insertedSlideIds = fresh.items.filter((s) => !beforeIds.has(s.id)).map((s) => s.id);
      return {
        inserted: true,
        afterSlideId: targetSlideId,
        ...(replaceTarget ? { replacedSlideId: p.replaceSlideId } : {}),
        insertedSlideIds,
        totalSlideCount: fresh.items.length,
      };
    }),
};

let officeRunChain = Promise.resolve();
function enqueueOfficeRun(fn) {
  const next = officeRunChain.then(fn, fn);
  officeRunChain = next.catch(() => {});
  return next;
}

export async function executeOfficeAction(action, params = {}) {
  if (!isPowerPointHosted()) throw new Error("Not running inside Microsoft PowerPoint (browser preview mode).");
  const fn = ACTIONS[action];
  if (!fn) throw new Error(`Unknown Office action: ${action}`);
  return enqueueOfficeRun(() => fn(params));
}

/** Single-`PowerPoint.run` O(1) batched context fetch (active slide detail + current selection + slide outline). */
export async function getQuickActiveContext() {
  if (!isPowerPointHosted()) return null;
  try {
    return await enqueueOfficeRun(() => window.PowerPoint.run(async (ctx) => {
      const { slides, selectedIds } = await loadSlidesAndSelection(ctx);
      if (!slides.length) return { slideCount: 0, selectedSlideIds: [], selectedShapes: [], selectedText: null, activeSlide: null, slideTitles: [] };
      const active = pickTargetSlide(slides, selectedIds);
      const bySlide = await readSlidesBatched(ctx, slides, { geometrySlideId: active.slideId, fontSlideId: active.slideId, maxRowsPerTable: 3 });
      const shapes = bySlide.get(active.slideId) || [];
      const sel = await readSelectionDetail(ctx);
      return {
        slideCount: slides.length,
        selectedSlideIds: selectedIds,
        selectedShapes: sel.selectedShapes,
        ...(sel.selectedText ? { selectedText: sel.selectedText } : {}),
        activeSlide: { slideId: active.slideId, slideIndex: active.slideIndex, totalSlides: slides.length, shapeCount: shapes.length, shapes },
        slideTitles: summarizeSlides(slides, selectedIds, bySlide, 120).map(({ slideIndex, slideId, title, tableCount }) => ({ slideIndex, slideId, title, ...(tableCount ? { tableCount } : {}) })),
      };
    }));
  } catch {
    return null;
  }
}
