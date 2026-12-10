import JSZip from "jszip";
import PptxGenJS from "pptxgenjs";
import { cleanHex, computeSlideLayout } from "./core.mjs";

function buildAlphaXml(transparency) {
  const tr = Number(transparency || 0);
  if (tr <= 0) return "";
  const alpha = Math.max(0, Math.min(100000, Math.round((100 - tr) * 1000)));
  return `<a:alpha val="${alpha}"/>`;
}

function buildGradFillXml(grad) {
  const stops = Array.isArray(grad?.stops) ? grad.stops : [];
  if (!stops.length) return "";
  const gsXml = stops
    .map((s) => {
      const pos = Math.max(0, Math.min(100000, Math.round(Number(s.pos || 0) * 1000)));
      const col = cleanHex(s.color, "000000");
      return `<a:gs pos="${pos}"><a:srgbClr val="${col}">${buildAlphaXml(s.transparency)}</a:srgbClr></a:gs>`;
    })
    .join("");
  const isRadial = String(grad.type || "linear").toLowerCase() === "radial";
  const ftr = grad.fillToRect || {};
  const pct = (v, fb) => Math.max(0, Math.min(100000, Math.round(Number(v ?? fb) * 1000)));
  const geom = isRadial
    ? `<a:path path="circle"><a:fillToRect l="${pct(ftr.l, 50)}" t="${pct(ftr.t, 50)}" r="${pct(ftr.r, 50)}" b="${pct(ftr.b, 50)}"/></a:path>`
    : `<a:lin ang="${Math.round((((Number(grad.angle ?? 90) % 360) + 360) % 360) * 60000)}" scaled="1"/>`;
  return `<a:gradFill rotWithShape="1"><a:gsLst>${gsXml}</a:gsLst>${geom}</a:gradFill>`;
}

function normalizeShadow(sh) {
  if (!sh || typeof sh !== "object") return undefined;
  return {
    type: "outer",
    blur: Number(sh.blur ?? 10),
    offset: Number(sh.offset ?? 4),
    angle: Number(sh.angle ?? 90),
    color: cleanHex(sh.color, "000000"),
    opacity: Number(sh.opacity ?? 0.35),
  };
}

function renderRichText(slide, p, theme) {
  const runs = [];
  const paras = Array.isArray(p.paragraphs) ? p.paragraphs : [];
  paras.forEach((para, pIdx) => {
    const pRuns = Array.isArray(para?.runs) ? para.runs : [];
    const isLastPara = pIdx === paras.length - 1;
    pRuns.forEach((r, rIdx) => {
      const isLastRunInPara = rIdx === pRuns.length - 1;
      const opts = {
        fontFace: r.fontFace || theme.fontFace,
        fontSize: Number(r.fontSize || 12),
        bold: Boolean(r.bold),
        italic: Boolean(r.italic),
        color: cleanHex(r.color, theme.bodyColor),
        ...(rIdx === 0 && para.align ? { align: para.align } : {}),
        ...(Number(r.transparency || 0) > 0 ? { transparency: Number(r.transparency) } : {}),
        ...(typeof r.charSpacing === "number" ? { charSpacing: r.charSpacing } : {}),
        ...(rIdx === 0 && typeof para.spaceBefore === "number" ? { paraSpaceBefore: para.spaceBefore } : {}),
        ...(rIdx === 0 && typeof para.spaceAfter === "number" ? { paraSpaceAfter: para.spaceAfter } : {}),
        ...(isLastRunInPara && !isLastPara ? { breakLine: true } : {}),
      };
      if (rIdx === 0 && typeof para.lineSpacingPct === "number" && para.lineSpacingPct > 0) {
        opts.lineSpacingMultiple = para.lineSpacingPct / 100;
      }
      runs.push({ text: String(r.text ?? ""), options: opts });
    });
  });
  if (!runs.length) return false;
  slide.addText(runs, {
    ...p.box,
    ...(p.name ? { objectName: p.name } : {}),
    ...(typeof p.rotate === "number" ? { rotate: p.rotate } : {}),
    valign: p.valign || "top",
    margin: p.margin ?? 0,
    ...(p.fit ? { fit: p.fit } : {}),
  });
  return true;
}

function renderBullets(slide, bullets, box, theme, fontSize) {
  const clean = Array.isArray(bullets) ? bullets.filter((e) => e !== null && e !== undefined) : [];
  if (clean.length === 0) return false;
  const items = clean.map((entry) => {
    const text =
      typeof entry === "string"
        ? entry
        : `${entry.heading ? `${entry.heading}: ` : ""}${entry.text || ""}`;
    return {
      text,
      options: {
        bullet: true,
        bold: typeof entry === "object" && Boolean(entry.bold),
        paraSpaceAfter: 8,
        fontFace: theme.fontFace,
        fontSize,
        color: theme.bodyColor,
      },
    };
  });
  slide.addText(items, { ...box, valign: "top", margin: [3, 4, 3, 4], fit: "shrink" });
  return true;
}

function renderTable(slide, table, box, theme) {
  const rows = [];
  if (Array.isArray(table.headers) && table.headers.length > 0) {
    rows.push(
      table.headers.map((h) => ({
        text: String(h),
        options: { bold: true, color: "FFFFFF", fill: { color: theme.accentColor }, fontFace: theme.fontFace, fontSize: 12, valign: "middle" },
      }))
    );
  }
  (Array.isArray(table.rows) ? table.rows : []).forEach((row, r) => {
    const cells = Array.isArray(row) ? row : [String(row)];
    rows.push(
      cells.map((cell, c) => ({
        text: String(cell ?? ""),
        options: { bold: c === 0 && Boolean(table.boldFirstColumn), color: theme.bodyColor, fill: { color: r % 2 === 0 ? "FFFFFF" : theme.cardBg }, fontFace: theme.fontFace, fontSize: 11.5, valign: "middle" },
      }))
    );
  });
  if (rows.length === 0) return false;
  slide.addTable(rows, { ...box, border: { type: "solid", color: theme.cardBorder, pt: 0.75 }, margin: [5, 7, 5, 7], autoPage: false });
  return true;
}

function renderChart(pptx, slide, chart, box, theme) {
  const type = pptx.ChartType[String(chart.type || "bar").toLowerCase()] || pptx.ChartType.bar;
  const labels = Array.isArray(chart.labels) ? chart.labels.map(String) : [];
  const data = (Array.isArray(chart.series) ? chart.series : []).map((s) => ({
    name: String(s.name || "Series"),
    labels,
    values: Array.isArray(s.values) ? s.values.map((v) => Number(v) || 0) : [],
  }));
  if (data.length === 0) return false;
  const isRadial = type === pptx.ChartType.pie || type === pptx.ChartType.doughnut;
  slide.addChart(type, data, {
    ...box,
    showTitle: Boolean(chart.title),
    title: chart.title ? String(chart.title) : "",
    titleFontFace: theme.fontFace,
    titleFontSize: 13,
    titleColor: theme.titleColor,
    chartColors: theme.chartColors,
    showLegend: data.length > 1 || isRadial,
    legendPos: "b",
    legendFontFace: theme.fontFace,
    legendFontSize: 10,
    showValue: Boolean(chart.showValue ?? true),
    dataLabelFontSize: 10,
    catAxisLabelFontFace: theme.fontFace,
    catAxisLabelFontSize: 10,
    valAxisLabelFontFace: theme.fontFace,
    valAxisLabelFontSize: 10,
    valGridLine: { color: "E5E7EB", size: 0.5 },
  });
  return true;
}

function escapeXmlAttr(str) {
  return String(str || "").replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

const EMU_PER_IN = 914400;

/** Splits top-level XML child nodes inside <p:spTree> after <p:grpSpPr>. */
function splitSpTreeNodes(body) {
  const nodes = [];
  let pos = 0;
  const len = body.length;
  while (pos < len) {
    while (pos < len && /\s/.test(body[pos])) pos++;
    if (pos >= len) break;
    const openMatch = body.slice(pos).match(/^<(p:[A-Za-z0-9_]+)(?=[\s/>])/);
    if (!openMatch) break;
    const tag = openMatch[1];
    const start = pos;
    const openRe = new RegExp(`<${tag}(?=[\\s/>])[^>]*>`, "g");
    const closeTag = `</${tag}>`;
    let depth = 0;
    let cur = pos;
    while (cur < len) {
      const nextOpen = body.indexOf(`<${tag}`, cur);
      const nextClose = body.indexOf(closeTag, cur);
      if (nextOpen !== -1 && (nextClose === -1 || nextOpen < nextClose)) {
        openRe.lastIndex = nextOpen;
        const m = openRe.exec(body);
        if (m && m.index === nextOpen) {
          cur = nextOpen + m[0].length;
          if (!m[0].endsWith("/>")) depth++;
          if (depth === 0) break;
          continue;
        }
        cur = nextOpen + 1;
        continue;
      }
      if (nextClose !== -1) {
        depth--;
        cur = nextClose + closeTag.length;
        if (depth === 0) break;
        continue;
      }
      cur = len;
      break;
    }
    nodes.push(body.slice(start, cur));
    pos = cur;
  }
  return nodes;
}

function wrapGroupsInSpTree(xml, groups, expectedNodeCount) {
  const treeOpen = xml.indexOf("<p:spTree>");
  const treeClose = xml.lastIndexOf("</p:spTree>");
  if (treeOpen === -1 || treeClose === -1) return xml;
  const inner = xml.slice(treeOpen + "<p:spTree>".length, treeClose);
  const hdrMatch = inner.match(/^[\s\S]*?(?:<\/p:grpSpPr>|<p:grpSpPr\s*\/>)/);
  if (!hdrMatch) return xml;
  const header = hdrMatch[0];
  const body = inner.slice(header.length);
  const nodes = splitSpTreeNodes(body);
  if (nodes.length !== expectedNodeCount) {
    throw new Error(`OOXML group wrapper node count mismatch (expected ${expectedNodeCount}, parsed ${nodes.length}).`);
  }

  let maxId = 1;
  for (const m of xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)) {
    const n = Number(m[1]);
    if (n > maxId) maxId = n;
  }

  const buildRange = (from, to, list) => {
    let out = "";
    let cursor = from;
    for (const g of list) {
      while (cursor < g.startIdx && cursor < to) out += nodes[cursor++];
      const childrenXml = buildRange(g.startIdx, g.endIdx, g.children || []);
      cursor = g.endIdx;
      const x = Math.round(g.box.x * EMU_PER_IN);
      const y = Math.round(g.box.y * EMU_PER_IN);
      const cx = Math.max(1, Math.round(g.box.w * EMU_PER_IN));
      const cy = Math.max(1, Math.round(g.box.h * EMU_PER_IN));
      const rotAttr =
        typeof g.rotate === "number" && g.rotate !== 0
          ? ` rot="${Math.round((((g.rotate % 360) + 360) % 360) * 60000)}"`
          : "";
      const gid = ++maxId;
      out += `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${gid}" name="${escapeXmlAttr(g.name || "Group")}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm${rotAttr}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="${x}" y="${y}"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm></p:grpSpPr>${childrenXml}</p:grpSp>`;
    }
    while (cursor < to) out += nodes[cursor++];
    return out;
  };

  const wrappedBody = buildRange(0, nodes.length, groups);
  return `${xml.slice(0, treeOpen + "<p:spTree>".length)}${header}${wrappedBody}${xml.slice(treeClose)}`;
}

const CJK_RE = /[\u3000-\u303F\u3400-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF]/;
const LATIN_ONLY_FONTS = new Set([
  "segoe ui", "arial", "calibri", "calibri light", "helvetica", "helvetica neue",
  "inter", "roboto", "aptos", "aptos display", "georgia", "times new roman",
  "verdana", "tahoma", "consolas", "sf pro", "sf pro display", "sf pro text",
  "avenir", "montserrat", "lato", "open sans", "trebuchet ms", "cambria",
]);
const MAC_ONLY_CJK = new Set(["pingfang sc", "pingfang tc", "hiragino sans gb", "stheiti", "songti sc", "kaiti sc"]);
const WIN_ONLY_CJK = new Set(["microsoft yahei", "microsoft yahei ui", "微软雅黑", "dengxian", "dengxian light", "等线", "等线 light", "simhei", "simsun", "黑体", "宋体", "microsoft jhenghei"]);

export function resolveHostCjkFont(hostPlatform = process.platform) {
  const p = String(hostPlatform || "").toLowerCase();
  if (p.includes("mac") || p.includes("darwin") || p.includes("ios")) return "PingFang SC";
  return "Microsoft YaHei";
}

function shouldReplaceEaFont(face, isMac) {
  const low = String(face || "").trim().toLowerCase();
  if (!low || LATIN_ONLY_FONTS.has(low)) return true;
  if (isMac && WIN_ONLY_CJK.has(low)) return true;
  if (!isMac && MAC_ONLY_CJK.has(low)) return true;
  return false;
}

/**
 * Fixes PptxGenJS CJK tofu ([?]) & delayed/click-to-render bugs:
 *  - Switches `lang="en-US"` -> `lang="zh-CN"` on runs containing CJK text;
 *  - Replaces Latin-only (`Segoe UI`/`Arial`/`Calibri`) or wrong-OS `<a:ea>` fonts with
 *    the host OS's guaranteed preinstalled CJK font (`PingFang SC` on macOS, `Microsoft YaHei` on Windows)
 *    without broken `pitchFamily`/`charset` metadata, while preserving `<a:latin>` for English/numbers.
 */
function patchCjkFontsInSlideXml(xml, cjkFont, isMac) {
  if (!CJK_RE.test(xml)) return xml;
  return xml.replace(/<a:r>([\s\S]*?)<\/a:r>/g, (runXml) => {
    const tText = [...runXml.matchAll(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g)].map((m) => m[1]).join("");
    if (!CJK_RE.test(tText)) return runXml;
    let next = runXml.replace(/(<a:rPr\b[^>]*?)\blang="en-US"/, '$1lang="zh-CN"');
    const eaMatch = next.match(/<a:ea\b[^>]*\btypeface="([^"]*)"[^>]*\/>/);
    if (eaMatch) {
      if (shouldReplaceEaFont(eaMatch[1], isMac)) {
        next = next.replace(/<a:ea\b[^>]*\/>/, () => `<a:ea typeface="${escapeXmlAttr(cjkFont)}"/>`);
      }
    } else if (/<a:latin\b[^>]*\/>/.test(next)) {
      next = next.replace(/(<a:latin\b[^>]*\/>)/, (_m, lat) => `${lat}<a:ea typeface="${escapeXmlAttr(cjkFont)}"/>`);
    }
    return next;
  });
}

function dedupeSlideShapeIds(xml) {
  const seen = new Set();
  let nextId = 1;
  // First collect max ID so replacements never collide with later existing IDs
  for (const m of xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)) {
    const n = Number(m[1]);
    if (n >= nextId) nextId = n + 1;
  }
  return xml.replace(/(<p:cNvPr\b[^>]*\bid=")(\d+)(")/g, (_full, pre, idStr, suf) => {
    if (!seen.has(idStr)) {
      seen.add(idStr);
      return `${pre}${idStr}${suf}`;
    }
    const fresh = String(nextId++);
    seen.add(fresh);
    return `${pre}${fresh}${suf}`;
  });
}

async function applyOoxmlPostPatches(buffer, slidePatches, hostPlatform = process.platform) {
  const cjkFont = resolveHostCjkFont(hostPlatform);
  const isMac = cjkFont === "PingFang SC";
  const zip = await JSZip.loadAsync(buffer);
  let mutated = false;

  // Replace PptxGenJS's hardcoded `等线` (cloud font on macOS & en-US Windows) with locally preinstalled CJK font
  const themeFile = zip.file("ppt/theme/theme1.xml");
  if (themeFile) {
    const tXml = await themeFile.async("string");
    const patchedTheme = tXml.replace(
      /(<a:font\s+script="Hans"\s+typeface=")[^"]*(")/g,
      (_m, pre, suf) => `${pre}${escapeXmlAttr(cjkFont)}${suf}`
    );
    if (patchedTheme !== tXml) {
      zip.file("ppt/theme/theme1.xml", patchedTheme);
      mutated = true;
    }
  }

  for (let i = 0; i < slidePatches.length; i++) {
    const patch = slidePatches[i];
    const slidePath = `ppt/slides/slide${i + 1}.xml`;
    const file = zip.file(slidePath);
    if (!file) continue;
    const origXml = await file.async("string");
    let xml = origXml;

    if (patch.bgGrad) {
      const bgXml = `<p:bg><p:bgPr>${buildGradFillXml(patch.bgGrad)}<a:effectLst/></p:bgPr></p:bg>`;
      if (/<p:bg>[\s\S]*?<\/p:bg>/.test(xml)) {
        xml = xml.replace(/<p:bg>[\s\S]*?<\/p:bg>/, () => bgXml);
      } else {
        xml = xml.replace("<p:spTree>", () => `${bgXml}<p:spTree>`);
      }
    }

    if (patch.shapeGrads.size > 0) {
      xml = xml.replace(/<p:sp>[\s\S]*?<\/p:sp>/g, (spXml) => {
        const m = spXml.match(/name="(__pl_sh_\d+)"/);
        if (!m) return spXml;
        const info = patch.shapeGrads.get(m[1]);
        if (!info) return spXml;
        const gradXml = buildGradFillXml(info.grad);
        const safeName = `name="${escapeXmlAttr(info.name || "Shape")}"`;
        let next = spXml.replace(`name="${m[1]}"`, () => safeName);
        if (/<\/a:prstGeom>\s*<a:solidFill>[\s\S]*?<\/a:solidFill>/.test(next)) {
          next = next.replace(/<\/a:prstGeom>\s*<a:solidFill>[\s\S]*?<\/a:solidFill>/, () => `</a:prstGeom>${gradXml}`);
        } else {
          next = next.replace("</a:prstGeom>", () => `</a:prstGeom>${gradXml}`);
        }
        return next;
      });
    }

    if (patch.imagePatches.size > 0) {
      xml = xml.replace(/<p:pic>[\s\S]*?<\/p:pic>/g, (picXml) => {
        const m = picXml.match(/descr="(__pl_img_\d+)"/);
        if (!m) return picXml;
        const info = patch.imagePatches.get(m[1]);
        if (!info) return picXml;
        const cropAttrs = info.crop && typeof info.crop === "object"
          ? ["l", "t", "r", "b"]
              .filter((k) => typeof info.crop[k] === "number" && info.crop[k] !== 0)
              .map((k) => `${k}="${Math.round(info.crop[k] * 100000)}"`)
              .join(" ")
          : "";
        const lnXml =
          info.borderWidth > 0 && info.borderColor
            ? `<a:ln w="${Math.round(info.borderWidth * 12700)}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:srgbClr val="${info.borderColor}">${buildAlphaXml(info.borderTransparency)}</a:srgbClr></a:solidFill></a:ln>`
            : `<a:ln><a:noFill/></a:ln>`;

        // Rounded-corner images: emit <p:sp> with <a:prstGeom prst="roundRect"> + <a:blipFill>
        // so rounded clipping + borders render identically in PowerPoint (Win/Mac), Quick Look, Keynote, and LibreOffice.
        if (info.borderRadius > 0) {
          const id = picXml.match(/<p:cNvPr\b[^>]*\bid="(\d+)"/)?.[1] || "99";
          const rId = picXml.match(/<a:blip\b[^>]*\br:embed="([^"]+)"/)?.[1];
          const xfrmXml = picXml.match(/<a:xfrm\b[^>]*>[\s\S]*?<\/a:xfrm>/)?.[0];
          if (rId && xfrmXml) {
            const effectXml = picXml.match(/<a:effectLst[\s\S]*?<\/a:effectLst>/)?.[0] || "<a:effectLst/>";
            const adj = Math.round(info.borderRadius * 100000);
            const srcRectXml = cropAttrs ? `<a:srcRect ${cropAttrs}/>` : "<a:srcRect/>";
            return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${escapeXmlAttr(info.name || "Image")}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrmXml}<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val ${adj}"/></a:avLst></a:prstGeom><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="${rId}"/>${srcRectXml}<a:stretch><a:fillRect/></a:stretch></a:blipFill>${lnXml}${effectXml}</p:spPr></p:sp>`;
          }
        }

        // Always use callback replacers so `$1`, `$&`, `$'` in shape/image names are NEVER expanded!
        const safeDescr = `descr="${escapeXmlAttr(info.name || "")}"`;
        let next = picXml.replace(`descr="${m[1]}"`, () => safeDescr);
        if (info.name) {
          const safeImgName = escapeXmlAttr(info.name);
          next = next.replace(/(<p:cNvPr\b[^>]*\bname=")[^"]*"/, (_full, pre) => `${pre}${safeImgName}"`);
        }
        if (cropAttrs) {
          next = next.replace("<a:stretch>", () => `<a:srcRect ${cropAttrs}/><a:stretch>`);
        }
        if (info.borderWidth > 0 && info.borderColor) {
          next = next.replace("</a:prstGeom>", () => `</a:prstGeom>${lnXml}`);
        }
        return next;
      });
    }

    if (patch.hasRichText) {
      // Fix PptxGenJS bugs: (1) strip invalid duplicate <a:pPr> emitted between runs inside a single <a:p>;
      // (2) strip mismatched inherited <a:endParaRPr/> on non-empty paragraphs so smaller sub-lines keep exact height.
      xml = xml
        .replace(/(<\/a:r>|<a:br\/>)(?:<a:pPr\b[^>]*\/>|<a:pPr\b[^>]*>[\s\S]*?<\/a:pPr>)/g, "$1")
        .replace(/(<\/a:r>)<a:endParaRPr\b[^>]*\/>/g, "$1");
    }

    if (patch.groups.length > 0) {
      xml = wrapGroupsInSpTree(xml, patch.groups, patch.expectedNodeCount);
    }

    // Fix CJK tofu ([?]) & cloud-font delay on both macOS & Windows
    xml = patchCjkFontsInSlideXml(xml, cjkFont, isMac);

    // Guarantee globally unique <p:cNvPr id="..."> on the slide (fixes PptxGenJS table+shape id="2" collision)
    xml = dedupeSlideShapeIds(xml);

    if (xml !== origXml) {
      zip.file(slidePath, xml);
      mutated = true;
    }
  }
  return mutated ? zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }) : buffer;
}

/**
 * Compiles a declarative slide specification into a native, editable .pptx Base64 string
 * (supporting presets, custom editorial layouts, linear/radial OOXML gradients, multi-run rich text,
 * rounded/cropped/framed images, shadows, native tables, charts, and speaker notes).
 */
export async function buildSlidesBase64(input) {
  const slides = Array.isArray(input?.slides) ? input.slides : [];
  if (slides.length === 0) {
    throw new Error("buildSlidesBase64 requires a non-empty `slides` array.");
  }

  const aspectRatio = input.aspectRatio || "16:9";
  const pptx = new PptxGenJS();
  pptx.layout = aspectRatio === "4:3" ? "LAYOUT_4x3" : "LAYOUT_WIDE";
  pptx.author = "PowerPoint Live";
  pptx.title = String(input.title || slides[0]?.title || "Generated Slides");

  const slidePatches = [];
  let tagSeq = 1;

  const renderPrimitives = (slide, list, theme, patch, state, outGroups) => {
    for (const p of list) {
      if (p.kind === "group") {
        const startIdx = state.nodeCount;
        const childGroups = [];
        renderPrimitives(slide, p.children || [], theme, patch, state, childGroups);
        const endIdx = state.nodeCount;
        if (endIdx > startIdx) {
          outGroups.push({
            name: p.name,
            box: p.box,
            rotate: p.rotate,
            startIdx,
            endIdx,
            children: childGroups,
          });
        }
      } else if (p.kind === "text") {
        slide.addText(p.text, { ...p.box, fontFace: theme.fontFace, margin: 0, fit: "shrink", ...p.style });
        state.nodeCount++;
      } else if (p.kind === "richText") {
        if (renderRichText(slide, p, theme)) {
          patch.hasRichText = true;
          state.nodeCount++;
        }
      } else if (p.kind === "shape") {
        const bw = Number(p.borderWidth ?? 0);
        const shapeOpts = {
          ...p.box,
          ...(typeof p.rectRadius === "number" ? { rectRadius: p.rectRadius } : {}),
          ...(typeof p.rotate === "number" ? { rotate: p.rotate } : {}),
          ...(p.shadow ? { shadow: normalizeShadow(p.shadow) } : {}),
          line:
            bw > 0
              ? {
                  color: p.borderColor || p.fillColor || theme.cardBorder,
                  width: bw,
                  ...(p.borderTransparency > 0 ? { transparency: p.borderTransparency } : {}),
                }
              : { type: "none" },
        };
        if (p.fillGradient) {
          const tag = `__pl_sh_${tagSeq++}`;
          shapeOpts.objectName = tag;
          shapeOpts.fill = { color: cleanHex(p.fillGradient.stops?.[0]?.color, "000000") };
          patch.shapeGrads.set(tag, { grad: p.fillGradient, name: p.name });
        } else if (p.noFill) {
          shapeOpts.fill = { type: "none" };
        } else {
          shapeOpts.fill = {
            color: p.fillColor,
            ...(p.fillTransparency > 0 ? { transparency: p.fillTransparency } : {}),
          };
          if (p.name) shapeOpts.objectName = p.name;
        }
        slide.addShape(p.shapeType, shapeOpts);
        state.nodeCount++;
      } else if (p.kind === "image") {
        if (!p.path && !p.data) continue;
        const imgOpts = {
          ...p.box,
          ...(p.path ? { path: p.path } : { data: p.data }),
          ...(typeof p.rotate === "number" ? { rotate: p.rotate } : {}),
          ...(p.shadow ? { shadow: normalizeShadow(p.shadow) } : {}),
        };
        if (p.borderRadius > 0 || p.borderWidth > 0 || p.crop || p.name) {
          const tag = `__pl_img_${tagSeq++}`;
          imgOpts.altText = tag;
          patch.imagePatches.set(tag, {
            name: p.name,
            crop: p.crop,
            borderRadius: p.borderRadius,
            borderColor: p.borderColor,
            borderWidth: p.borderWidth,
            borderTransparency: p.borderTransparency,
          });
        }
        slide.addImage(imgOpts);
        state.nodeCount++;
      } else if (p.kind === "bullets") {
        if (renderBullets(slide, p.bullets, p.box, theme, p.fontSize || 14)) state.nodeCount++;
      } else if (p.kind === "table") {
        if (renderTable(slide, p.table, p.box, theme)) {
          patch.hasTable = true;
          state.nodeCount++;
        }
      } else if (p.kind === "chart") {
        if (renderChart(pptx, slide, p.chart, p.box, theme)) state.nodeCount++;
      }
    }
  };

  for (const spec of slides) {
    const plan = computeSlideLayout(spec, aspectRatio, input.theme);
    const slide = pptx.addSlide();
    const patch = { bgGrad: plan.backgroundGradient, shapeGrads: new Map(), imagePatches: new Map(), hasRichText: false, hasTable: false, groups: [], expectedNodeCount: 0 };
    slidePatches.push(patch);

    if (plan.background && !plan.backgroundGradient) slide.background = { color: plan.background };
    if (plan.notes) slide.addNotes(plan.notes);

    const state = { nodeCount: 0 };
    renderPrimitives(slide, plan.primitives, plan.theme, patch, state, patch.groups);
    patch.expectedNodeCount = state.nodeCount;
  }

  let buf = await pptx.write({ outputType: "nodebuffer" });
  buf = await applyOoxmlPostPatches(buf, slidePatches, input.hostPlatform);
  return { base64: buf.toString("base64"), slideCount: slides.length, byteLength: buf.length };
}

function unescapeXmlText(str) {
  return String(str || "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function extractXmlTextRuns(xml, tagName = "a:t") {
  const out = [];
  const re = new RegExp(`<${tagName}\\b[^>]*>([\\s\\S]*?)<\\/${tagName}>`, "g");
  for (const m of xml.matchAll(re)) out.push(unescapeXmlText(m[1]));
  return out;
}

/**
 * Unpacks an exported single-slide (or full-deck) .pptx Base64 string via JSZip to unlock OOXML metadata
 * that Office.js PowerPointApi 1.8 does not expose directly: slide dimensions, corporate theme colors/fonts,
 * speaker notes, and native chart series data.
 */
export async function inspectSlideBase64(base64) {
  const zip = await JSZip.loadAsync(Buffer.from(String(base64 || ""), "base64"));

  // 1. Slide dimensions (ppt/presentation.xml)
  let slideSize = null;
  const presFile = zip.file("ppt/presentation.xml");
  if (presFile) {
    const pXml = await presFile.async("string");
    const sz = pXml.match(/<p:sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"/) || pXml.match(/<p:sldSz\b[^>]*\bcy="(\d+)"[^>]*\bcx="(\d+)"/);
    if (sz) {
      const cxM = pXml.match(/<p:sldSz\b[^>]*\bcx="(\d+)"/);
      const cyM = pXml.match(/<p:sldSz\b[^>]*\bcy="(\d+)"/);
      const cx = Number(cxM?.[1] || 0);
      const cy = Number(cyM?.[1] || 0);
      const widthIn = Math.round((cx / EMU_PER_IN) * 1000) / 1000;
      const heightIn = Math.round((cy / EMU_PER_IN) * 1000) / 1000;
      const widthPt = Math.round((cx / 12700) * 10) / 10;
      const heightPt = Math.round((cy / 12700) * 10) / 10;
      const ratio = heightIn > 0 ? widthIn / heightIn : 0;
      slideSize = {
        widthPt,
        heightPt,
        widthIn,
        heightIn,
        aspectRatio: Math.abs(ratio - 16 / 9) < 0.05 ? "16:9" : Math.abs(ratio - 4 / 3) < 0.05 ? "4:3" : `${widthIn}:${heightIn}`,
      };
    }
  }

  // 2. Corporate Theme palette & fonts (ppt/theme/theme1.xml)
  let theme = null;
  const themeEntry = Object.keys(zip.files).find((k) => /^ppt\/theme\/theme\d+\.xml$/.test(k));
  if (themeEntry) {
    const tXml = await zip.file(themeEntry).async("string");
    const themeName = tXml.match(/<a:theme\b[^>]*\bname="([^"]*)"/)?.[1] || "Theme";
    const colors = {};
    const clrScheme = tXml.match(/<a:clrScheme\b[^>]*>([\s\S]*?)<\/a:clrScheme>/)?.[1] || "";
    for (const key of ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"]) {
      const block = clrScheme.match(new RegExp(`<a:${key}>([\\s\\S]*?)<\\/a:${key}>`))?.[1] || "";
      const hex = block.match(/val="([0-9A-Fa-f]{6})"/)?.[1] || block.match(/lastClr="([0-9A-Fa-f]{6})"/)?.[1];
      if (hex) colors[key] = `#${hex.toUpperCase()}`;
    }
    const fontScheme = tXml.match(/<a:fontScheme\b[^>]*>([\s\S]*?)<\/a:fontScheme>/)?.[1] || "";
    const majorBlock = fontScheme.match(/<a:majorFont>([\s\S]*?)<\/a:majorFont>/)?.[1] || "";
    const minorBlock = fontScheme.match(/<a:minorFont>([\s\S]*?)<\/a:minorFont>/)?.[1] || "";
    const pickFont = (blk) => ({
      latin: blk.match(/<a:latin\b[^>]*\btypeface="([^"]*)"/)?.[1] || null,
      eastAsian: blk.match(/<a:ea\b[^>]*\btypeface="([^"]*)"/)?.[1] || blk.match(/script="Hans"[^>]*typeface="([^"]*)"/)?.[1] || null,
    });
    theme = { name: unescapeXmlText(themeName), colors, majorFont: pickFont(majorBlock), minorFont: pickFont(minorBlock) };
  }

  // 3. Speaker Notes (ppt/notesSlides/notesSlide*.xml)
  const notePaths = Object.keys(zip.files).filter((k) => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(k)).sort();
  const noteParts = [];
  for (const np of notePaths) {
    const nXml = await zip.file(np).async("string");
    // Only extract from the notes body placeholder (<p:ph type="body"/>) to skip slide number placeholder
    for (const sp of nXml.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)) {
      if (!/type="body"/.test(sp[0])) continue;
      const paras = [];
      for (const p of sp[0].matchAll(/<a:p\b[^>]*>[\s\S]*?<\/a:p>/g)) {
        const line = extractXmlTextRuns(p[0], "a:t").join("");
        if (line.trim()) paras.push(line);
      }
      if (paras.length) noteParts.push(paras.join("\n"));
    }
  }
  const notes = noteParts.join("\n\n");

  // 4. Native Chart Data (ppt/charts/chart*.xml)
  const chartPaths = Object.keys(zip.files).filter((k) => /^ppt\/charts\/chart\d+\.xml$/.test(k)).sort();
  const charts = [];
  for (const cp of chartPaths) {
    const cXml = await zip.file(cp).async("string");
    const typeMatch = cXml.match(/<c:(bar|bar3D|line|line3D|pie|pie3D|doughnut|area|area3D|scatter|bubble|radar|stock)Chart\b/);
    const chartType = typeMatch ? typeMatch[1] : "unknown";
    const titleBlock = cXml.match(/<c:title>([\s\S]*?)<\/c:title>/)?.[1] || "";
    const title = extractXmlTextRuns(titleBlock, "a:t").join("").trim() || null;

    let categories = [];
    const series = [];
    for (const ser of cXml.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)) {
      const sXml = ser[1];
      const txBlock = sXml.match(/<c:tx>([\s\S]*?)<\/c:tx>/)?.[1] || "";
      const sName = extractXmlTextRuns(txBlock, "c:v")[0] || extractXmlTextRuns(txBlock, "a:t")[0] || `Series ${series.length + 1}`;
      const catBlock = sXml.match(/<c:(?:cat|xVal)>([\s\S]*?)<\/c:(?:cat|xVal)>/)?.[1] || "";
      const cats = extractXmlTextRuns(catBlock, "c:v");
      if (cats.length && !categories.length) categories = cats;
      const valBlock = sXml.match(/<c:(?:val|yVal)>([\s\S]*?)<\/c:(?:val|yVal)>/)?.[1] || "";
      const vals = extractXmlTextRuns(valBlock, "c:v").map((v) => {
        const n = Number(v);
        return Number.isFinite(n) ? n : v;
      });
      series.push({ name: sName, values: vals });
    }
    charts.push({ file: cp, type: chartType, title, categories, series });
  }

  return { slideSize, theme, notes, charts };
}
