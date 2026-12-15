import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const OPTIONAL_SKILLS_DIR = path.join(REPO_ROOT, "optional-skills");

const MOD_META = {
  "design-skill": {
    titleZh: "设计 Skill · 高定审美与版式",
    titleEn: "Design Skill · Editorial & Optical Craft",
    summaryZh: "高定配色（黑曜石/暖瓷/香槟金）、60–75% 克制留白、WCAG 对比度与反 AI 廉价排版",
    summaryEn: "High-craft palettes (obsidian/porcelain/brass), calm studio whitespace, WCAG contrast & anti-slop discipline",
    triggers: ["设计skill", "设计 skill", "用设计skill", "美学skill", "高定审美", "反ai味", "design-skill", "design skill"],
    triggerRe: /设计\s*skill|美学\s*skill|高定审美|反\s*ai\s*味|design[\s-]*skill/i,
    pptAdaptation:
      "PowerPoint adaptation: translate this skill's optical/editorial laws (calm 60-75% studio ground, high-craft obsidian/porcelain/brass palettes, strong typographic hierarchy, WCAG >= 4.5:1 contrast, anti-slop hard ban) into native PowerPoint OOXML (`ppt_insert_rich_slides` custom layout, linear/radial gradients, native `<p:grpSp>` groups) and verify visually with `ppt_get_slide_image` rather than outputting WebGL/HTML.",
  },
  "motion-craft-studio": {
    titleZh: "动效工坊 · 光学质感原型",
    titleEn: "Motion Craft Studio · Optical Prototypes",
    summaryZh: "零依赖 60fps 光学质感、精密阻尼与反套路视觉原型",
    summaryEn: "Zero-dependency 60fps optical shaders, horological detents & tactile motion prototypes",
    triggers: ["动效skill", "动效工坊", "光学动效", "motion-craft", "motion craft"],
    triggerRe: /动效\s*skill|动效工坊|光学动效|motion[\s-]*craft/i,
    pptAdaptation:
      "When working inside PowerPoint, apply its material contrast, visual rhythm, and anti-slop craft principles to slide compositions or generate companion standalone HTML prototypes only if explicitly requested.",
  },
  tudoujie: {
    titleZh: "土豆姐工程观 · 极致精简",
    titleEn: "Tudoujie · Minimalist Engineering",
    summaryZh: "删除冗余、保留高信噪比核心表达与结构化验证",
    summaryEn: "Cut bloat ruthlessly, maximize signal density, and verify invariants",
    triggers: ["土豆姐", "土豆姐skill", "tudoujie", "极致精简", "去冗余"],
    triggerRe: /土豆姐|tudoujie|极致精简|极端优化|去冗余/i,
    pptAdaptation:
      "When optimizing slides, apply the same ruthless minimalism: cut filler bullets in half while preserving every key fact/metric, tighten hierarchy, and verify with `ppt_get_slide_image`.",
  },
  "post-completion-audit": {
    titleZh: "独立盲审 · 质检验收",
    titleEn: "Post-Completion Audit · Blind QA",
    summaryZh: "完成后独立盲审页面排版、数据一致性与视觉缺陷，给出 P0/P1/P2 验收结论",
    summaryEn: "Independent blind post-completion QA checking layout, data consistency & visual defects (P0/P1/P2)",
    triggers: ["盲审", "独立审查", "独立审核", "验收skill", "post-completion-audit", "audit skill"],
    triggerRe: /盲审|独立审[查核]|验收\s*skill|post[\s-]*completion[\s-]*audit|audit\s*skill/i,
    pptAdaptation:
      "For PowerPoint decks, audit the rendered slide screenshots (`ppt_get_slide_image`) and raw shape/table data (`ppt_get_slide_detail`, `ppt_read_table`) independently for overflow, overlap, truncation, and numeric consistency.",
  },
};

/**
 * Loads bundled optional skills as zero-setup conversational "Mods" with resolved local SKILL.md paths.
 */
export function loadSkillModsCatalog(skillsDir = OPTIONAL_SKILLS_DIR) {
  const baseDir = path.resolve(skillsDir);
  const manifestPath = path.join(baseDir, "manifest.json");
  if (!fs.existsSync(manifestPath)) return [];
  let realBaseDir;
  try {
    realBaseDir = fs.realpathSync(baseDir);
  } catch {
    return [];
  }
  let manifest;
  try {
    manifest = JSON.parse(fs.readFileSync(manifestPath, "utf8"));
  } catch {
    return [];
  }
  const out = [];
  for (const item of manifest.skills || []) {
    const id = String(item.id || "").trim();
    if (!id || !/^[a-z0-9_-]+$/i.test(id)) continue;
    const skillMd = path.resolve(baseDir, id, "SKILL.md");
    if (!skillMd.startsWith(baseDir + path.sep) || !fs.existsSync(skillMd)) continue;
    let realSkillMd;
    try {
      realSkillMd = fs.realpathSync(skillMd);
    } catch {
      continue;
    }
    if (!realSkillMd.startsWith(realBaseDir + path.sep)) continue;
    const meta = MOD_META[id] || {};
    out.push({
      id,
      category: item.category || "general",
      title: item.title || id,
      titleZh: meta.titleZh || item.title || id,
      titleEn: meta.titleEn || item.title || id,
      summary: item.summary || "",
      summaryZh: meta.summaryZh || item.summary || "",
      summaryEn: meta.summaryEn || item.summary || "",
      triggers: meta.triggers || [id],
      triggerRe: meta.triggerRe || new RegExp(id.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "i"),
      pptAdaptation: meta.pptAdaptation || "",
      skillPath: skillMd,
      defaultEnabled: true,
    });
  }
  return out;
}

/** Public-safe catalog payload sent to sidebar UI (omits internal regexes). */
export function getPublicSkillModsCatalog(skillsDir = OPTIONAL_SKILLS_DIR) {
  return loadSkillModsCatalog(skillsDir).map(({ triggerRe, skillPath, pptAdaptation, ...pub }) => pub);
}

/**
 * Resolves which mods are enabled vs disabled from a user's sidebar Mod selection.
 * - `enabledIds === null | undefined`: use defaultEnabled mods (zero-setup experience).
 * - `Array.isArray(enabledIds)`: strictly enable ONLY valid catalog IDs in that list (supports `[]` = all disabled!).
 */
export function resolveActiveSkillMods(catalog, enabledIds) {
  if (!Array.isArray(catalog) || !catalog.length) return { enabled: [], disabled: [] };
  const allowSet = Array.isArray(enabledIds)
    ? new Set(enabledIds.map((x) => String(x || "").trim()))
    : new Set(catalog.filter((m) => m.defaultEnabled).map((m) => m.id));
  const enabled = [];
  const disabled = [];
  for (const mod of catalog) {
    if (allowSet.has(mod.id)) enabled.push(mod);
    else disabled.push(mod);
  }
  return { enabled, disabled };
}

/** Deterministically detects which enabled mods are explicitly triggered by the user's message. */
export function detectTriggeredSkillMods(userText, enabledMods = []) {
  const text = String(userText || "");
  if (!text || !enabledMods.length) return [];
  return enabledMods.filter((mod) => mod.triggerRe && mod.triggerRe.test(text));
}

/**
 * Builds a compact, progressive-disclosure `<skill_mods>` prompt block:
 * - Zero manual mounting required!
 * - Enabled mods appear with their trigger keywords and absolute `SKILL.md` path.
 * - Triggered mods get an explicit MUST-READ directive so conversational triggers fire 100% reliably.
 * - Disabled mods are explicitly listed as disabled so toggling a Mod OFF truly disables it.
 */
export function buildSkillModsPromptBlock(userText, catalog, enabledIds) {
  const { enabled, disabled } = resolveActiveSkillMods(catalog, enabledIds);
  if (!enabled.length && !disabled.length) return "";

  const triggered = detectTriggeredSkillMods(userText, enabled);
  const lines = ["[PowerPoint Live Skill Mods — Progressive Disclosure]"];

  if (enabled.length) {
    lines.push("Enabled optional Skill Mods (no manual mounting needed; read a mod's `SKILL.md` ONLY when triggered by the user's request):");
    for (const m of enabled) {
      lines.push(`- \`${m.id}\` (triggers: ${m.triggers.slice(0, 5).join(", ")}) -> path: \`${m.skillPath}\``);
    }
  } else {
    lines.push("All optional Skill Mods are currently DISABLED by the user.");
  }

  if (disabled.length) {
    lines.push(`Disabled Skill Mods (user switched OFF — do NOT read or apply): ${disabled.map((m) => m.id).join(", ")}`);
  }

  if (triggered.length) {
    lines.push("");
    lines.push("TRIGGERED IN THIS MESSAGE (MUST read the listed `SKILL.md` file(s) via `read_file` BEFORE editing slides):");
    for (const m of triggered) {
      lines.push(`- **${m.id}**: read \`${m.skillPath}\`${m.pptAdaptation ? `\n  ${m.pptAdaptation}` : ""}`);
    }
  }

  return lines.join("\n");
}
