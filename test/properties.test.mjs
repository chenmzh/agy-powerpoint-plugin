import assert from "node:assert/strict";
import { spawn, spawnSync } from "node:child_process";
import fs from "node:fs";
import https from "node:https";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import WebSocket from "ws";
import { escapeHtml, renderMarkdown } from "../addin/public/markdown.js";
import { executeOfficeAction, getQuickActiveContext } from "../addin/public/office-bridge.js";
import { createPromptQueue, isPowerPointMcpToolCall, pickAllowOptionId, PPT_MCP_TOOLS, shouldAutoApprovePermission, TURBO_MODE_VALUE } from "../addin/public/queue.js";
import {
  boxesOverlap,
  computeSlideLayout,
  createSessionModel,
  enforceSlideLock,
  isAllowedOrigin,
  resolveSafeStaticPath,
  safeTokenEqual,
  transitionSession,
  validateAttachedImages,
} from "../bridge/core.mjs";
import { buildSkillModsPromptBlock, detectTriggeredSkillMods, loadSkillModsCatalog, resolveActiveSkillMods } from "../bridge/skills-mods.mjs";
import { PowerPointLiveBridge } from "../bridge/server.mjs";
import {
  buildSpawnSpec,
  generateLocalPkiPem,
  isAgyAgentAvailable,
  quoteCmdArg,
  readBridgeState,
  removeBridgeStateIfOwned,
  writeBridgeState,
} from "../bridge/state.mjs";
import { buildSlidesBase64, inspectSlideBase64 } from "../bridge/pptx-builder.mjs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT_DIR = path.resolve(__dirname, "..");

/** Deterministic PRNG (Mulberry32) so every property run is 100% reproducible. */
function mulberry32(seed) {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = Math.imul(a ^ (a >>> 15), 1 | a);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

function makeTempTls() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-prop-tls-"));
  const cert = path.join(dir, "localhost.crt");
  const key = path.join(dir, "localhost.key");
  const cfg = path.join(dir, "openssl.cnf");
  fs.writeFileSync(
    cfg,
    "[req]\ndefault_bits=2048\nprompt=no\ndefault_md=sha256\nx509_extensions=v3_req\ndistinguished_name=dn\n[dn]\nCN=localhost\n[v3_req]\nsubjectAltName=DNS:localhost,IP:127.0.0.1\n"
  );
  const r = spawnSync("openssl", [
    "req", "-x509", "-nodes", "-days", "1", "-newkey", "rsa:2048",
    "-keyout", key, "-out", cert, "-config", cfg,
  ]);
  assert.equal(r.status, 0);
  return { dir, tls: { cert: fs.readFileSync(cert), key: fs.readFileSync(key) } };
}

test("Property A: resolveSafeStaticPath blocks all traversal, sibling-prefix, backslash, and encoding attacks (500 cases)", () => {
  const root = path.resolve("/tmp/fake-root/public");
  const adversarial = [
    "/../public-secret/key.txt",
    "/..%2fpublic-secret/key.txt",
    "/%2e%2e/%2e%2e/etc/passwd",
    "/icons/../../package.json",
    "/icons\\..\\..\\package.json",
    "/taskpane.html\0.png",
    "/taskpane.html%00.png",
    "/%E0%A4%A",
    "//..//secret",
    "/./../secret",
  ];
  for (const p of adversarial) {
    assert.equal(resolveSafeStaticPath(root, p), null, `Expected rejection for ${p}`);
  }
  assert.equal(resolveSafeStaticPath(root, "/"), path.join(root, "taskpane.html"));
  assert.equal(resolveSafeStaticPath(root, "/icons/icon-32.png"), path.join(root, "icons", "icon-32.png"));

  const rng = mulberry32(0x11a2b3c4);
  const atoms = ["a", "b", "icons", "..", ".", "%2e%2e", "\\", "/", "\0", "public-secret", "file.js", "%2f"];
  for (let i = 0; i < 500; i++) {
    const len = 1 + Math.floor(rng() * 6);
    let raw = "/";
    for (let j = 0; j < len; j++) raw += atoms[Math.floor(rng() * atoms.length)] + (rng() < 0.6 ? "/" : "");
    const resolved = resolveSafeStaticPath(root, raw);
    if (resolved !== null) {
      const rel = path.relative(root, resolved);
      assert.ok(rel && !rel.startsWith("..") && !path.isAbsolute(rel), `Escaped root for ${raw} -> ${resolved}`);
      assert.ok(resolved.startsWith(root + path.sep), `Sibling prefix violation for ${raw} -> ${resolved}`);
    }
  }
});

test("Property B: safeTokenEqual & isAllowedOrigin invariants (300 cases)", () => {
  const rng = mulberry32(0x22b3c4d5);
  assert.equal(safeTokenEqual("", ""), false);
  assert.equal(safeTokenEqual(null, "abc"), false);
  for (let i = 0; i < 300; i++) {
    const len = 1 + Math.floor(rng() * 64);
    const chars = Array.from({ length: len }, () => String.fromCharCode(33 + Math.floor(rng() * 90)));
    const s = chars.join("");
    assert.equal(safeTokenEqual(s, s), true);
    const idx = Math.floor(rng() * len);
    chars[idx] = chars[idx] === "A" ? "B" : "A";
    const mutated = chars.join("");
    assert.equal(safeTokenEqual(s, mutated), false);
    assert.equal(safeTokenEqual(s, s + "x"), false);
  }
  assert.equal(isAllowedOrigin("https://localhost:38443", 38443), true);
  assert.equal(isAllowedOrigin("https://127.0.0.1:38443", 38443), true);
  assert.equal(isAllowedOrigin("https://localhost:38443.evil.com", 38443), false);
  assert.equal(isAllowedOrigin("http://localhost:38443", 38443), false);
});

test("Property C: Executable formal model of ACP session state machine (500 x 40 = 20,000 transitions)", () => {
  const rng = mulberry32(0x33c4d5e6);

  // Directed counterexample regression: stale turn_end + stale session_update after newSession()
  let st = createSessionModel();
  st = transitionSession(st, { type: "init" }).state;
  st = transitionSession(st, { type: "new_session", sessionId: "S1" }).state;
  const t1 = transitionSession(st, { type: "start_turn" });
  assert.equal(t1.accept, true);
  st = t1.state;
  // Concurrent second prompt must be rejected (single-flight invariant)
  assert.equal(transitionSession(st, { type: "start_turn" }).accept, false);
  // Switch session while turn 1 is still pending + permission pending
  st = transitionSession(st, { type: "add_permission", sessionId: "S1", requestId: "p1" }).state;
  const ns = transitionSession(st, { type: "new_session", sessionId: "S2" });
  assert.deepEqual(ns.cancelledPermissions, ["p1"]);
  st = ns.state;
  // Start turn 2 on S2, then deliver stale end_turn(epoch1) and stale update(S1)
  const t2 = transitionSession(st, { type: "start_turn" });
  st = t2.state;
  const staleEnd = transitionSession(st, { type: "end_turn", epoch: t1.epoch });
  assert.equal(staleEnd.accept, false);
  assert.equal(staleEnd.state.activeTurn, true, "Stale end_turn must NOT clear active turn on S2");
  const staleUpd = transitionSession(st, { type: "session_update", sessionId: "S1", kind: "session_info_update", title: "LEAKED" });
  assert.equal(staleUpd.accept, false);
  assert.equal(staleUpd.state.title, "");

  // 500 randomized 40-step fuzz traces
  for (let trace = 0; trace < 500; trace++) {
    let s = createSessionModel();
    const seenSessions = [];
    const seenEpochs = [];
    let reqCounter = 0;

    for (let step = 0; step < 40; step++) {
      const prevEpoch = s.turnEpoch;
      const prevPerms = new Set(s.pendingPermissions);
      const roll = rng();
      let ev;
      if (roll < 0.1) ev = { type: "init" };
      else if (roll < 0.25) {
        const sid = `sess_${trace}_${step}`;
        seenSessions.push(sid);
        ev = { type: "new_session", sessionId: sid, configOptions: [] };
      } else if (roll < 0.45) {
        ev = { type: "start_turn" };
      } else if (roll < 0.62) {
        const epoch = seenEpochs.length && rng() < 0.5 ? seenEpochs[Math.floor(rng() * seenEpochs.length)] : s.activeTurnEpoch ?? 99999;
        ev = { type: "end_turn", epoch };
      } else if (roll < 0.78) {
        const sid = seenSessions.length && rng() < 0.6 ? seenSessions[Math.floor(rng() * seenSessions.length)] : s.sessionId;
        ev = { type: "session_update", sessionId: sid, kind: "session_info_update", title: `T_${step}` };
      } else if (roll < 0.88) {
        const sid = seenSessions.length && rng() < 0.4 ? seenSessions[Math.floor(rng() * seenSessions.length)] : s.sessionId;
        ev = { type: "add_permission", sessionId: sid, requestId: `r_${++reqCounter}` };
      } else if (roll < 0.96) {
        const existing = [...s.pendingPermissions];
        ev = { type: "resolve_permission", requestId: existing[0] || "missing" };
      } else {
        ev = { type: "reset" };
      }

      const prevActive = s.activeTurn;
      const prevSid = s.sessionId;
      const out = transitionSession(s, ev);
      s = out.state;

      // Global invariants verified after EVERY single transition
      assert.equal(s.activeTurn, s.activeTurnEpoch !== null, "activeTurn/activeTurnEpoch bijection");
      if (ev.type !== "reset") assert.ok(s.turnEpoch >= prevEpoch, "turnEpoch monotonicity");
      if (ev.type === "start_turn" && prevActive) assert.equal(out.accept, false, "single-flight violation");
      if (ev.type === "start_turn" && out.accept) seenEpochs.push(out.epoch);
      if (ev.type === "new_session" || ev.type === "reset") {
        assert.equal(s.pendingPermissions.size, 0, "all pending permissions must clear on session switch/reset");
        assert.equal(out.cancelledPermissions.length, prevPerms.size);
      }
      if (ev.type === "session_update" && ev.sessionId && prevSid && ev.sessionId !== prevSid) {
        assert.equal(out.accept, false, "stale session update leaked");
      }
    }
  }
});

test("Property D: Slide layout geometry stays strictly inside canvas with zero sibling/KPI-slot overlap (500 cases)", () => {
  // Directed regression for Phase 1 KPI-grid 6-card + kicker + subtitle + bullets counterexample
  const kpiPlan = computeSlideLayout(
    {
      layoutPreset: "kpi-grid",
      kicker: "Quarterly KPIs",
      title: "Q4 Performance Snapshot",
      subtitle: "All regions combined",
      footer: "Confidential",
      cards: Array.from({ length: 6 }, (_, i) => ({ label: `Metric ${i}`, value: `${i * 10}%`, delta: "+5% QoQ" })),
      bullets: ["Takeaway one", "Takeaway two"],
    },
    "16:9"
  );
  for (const group of kpiPlan.siblingGroups) {
    for (let i = 0; i < group.length; i++) {
      for (let j = i + 1; j < group.length; j++) {
        assert.equal(boxesOverlap(group[i], group[j]), false, `Overlap in KPI group: ${JSON.stringify([group[i], group[j]])}`);
      }
    }
  }

  const rng = mulberry32(0x44d5e6f7);
  const presets = ["title", "content", "two-column", "comparison", "kpi-grid", "chart-with-takeaways", "table", "custom"];
  const ratios = ["16:9", "4:3"];

  for (let i = 0; i < 500; i++) {
    const preset = presets[Math.floor(rng() * presets.length)];
    const ratio = ratios[Math.floor(rng() * ratios.length)];
    const spec = {
      layoutPreset: preset,
      kicker: rng() < 0.5 ? "Kicker" : undefined,
      title: rng() < 0.9 ? `Slide Title ${i}` : undefined,
      subtitle: rng() < 0.5 ? "Subtitle copy" : undefined,
      footer: rng() < 0.5 ? "Footer text" : undefined,
      bullets: rng() < 0.7 ? Array.from({ length: Math.floor(rng() * 5) }, (_, k) => `Bullet ${k}`) : [],
      columns: Array.from({ length: Math.floor(rng() * 5) }, (_, k) => ({ title: `Col ${k}`, bullets: ["A", "B"] })),
      cards: Array.from({ length: Math.floor(rng() * 9) }, (_, k) => ({
        label: `KPI ${k}`,
        value: `${k * 12}`,
        delta: rng() < 0.7 ? "+4%" : undefined,
      })),
      table: rng() < 0.5 ? { headers: ["A", "B"], rows: [["1", "2"]] } : undefined,
      chart: rng() < 0.5 ? { type: "bar", labels: ["Q1", "Q2"], series: [{ name: "S", values: [1, 2] }] } : undefined,
      elements:
        preset === "custom" || rng() < 0.25
          ? [
              { kind: "text", text: "Bad coords", x: -5, y: 99, w: -2, h: NaN },
              { kind: "shape", text: "Huge", x: 0, y: 0, w: 999, h: 999 },
            ]
          : undefined,
    };

    const plan = computeSlideLayout(spec, ratio);
    const { width: W, height: H } = plan.dims;

    for (const p of plan.primitives) {
      const b = p.box;
      assert.ok(Number.isFinite(b.x) && Number.isFinite(b.y) && Number.isFinite(b.w) && Number.isFinite(b.h));
      assert.ok(b.x >= 0 && b.y >= 0 && b.w > 0 && b.h > 0, `Invalid box ${JSON.stringify(b)}`);
      assert.ok(b.x + b.w <= W + 1e-3 && b.y + b.h <= H + 1e-3, `Out-of-canvas box ${JSON.stringify(b)} vs ${W}x${H}`);
    }
    for (const group of plan.siblingGroups) {
      for (let a = 0; a < group.length; a++) {
        for (let b = a + 1; b < group.length; b++) {
          assert.equal(boxesOverlap(group[a], group[b]), false, `Overlap in ${preset}/${ratio}: ${JSON.stringify([group[a], group[b]])}`);
        }
      }
    }
  }
});

test("Property E: Streaming Markdown renderer prevents XSS, placeholder hijacking, and unclosed-fence breakage (300 cases)", () => {
  // Directed counterexample regression: literal @@CODEBLOCK_0@@ next to real code block
  const placeholderAttack = "Literal @@CODEBLOCK_0@@ text\n\n```js\nconst x = 1 < 2;\n```";
  const rendered = renderMarkdown(placeholderAttack);
  assert.ok(rendered.includes("Literal @@CODEBLOCK_0@@ text"), "Literal marker must never be substituted");
  assert.ok(rendered.includes("<pre><code>const x = 1 &lt; 2;</code></pre>"));

  // Streaming prefix invariant: EVERY prefix of an unclosed fenced block renders cleanly with balanced tags
  const full = "# Title\n- item **bold**\n```ts\nconst a = '<script>alert(1)</script>';\n```";
  for (let cut = 1; cut <= full.length; cut++) {
    const html = renderMarkdown(full.slice(0, cut));
    assert.ok(!/<script\b/i.test(html), `Unescaped <script> at prefix ${cut}`);
    assert.equal((html.match(/<pre><code>/g) || []).length, (html.match(/<\/code><\/pre>/g) || []).length);
    assert.equal((html.match(/<ul>/g) || []).length, (html.match(/<\/ul>/g) || []).length);
  }

  // Inline code protects `*` from becoming <em>
  const codeAsterisk = renderMarkdown("Use `a * b * c` and **bold**");
  assert.ok(codeAsterisk.includes("<code>a * b * c</code>"), `Expected protected inline code, got ${codeAsterisk}`);
  assert.ok(!codeAsterisk.includes("<em>"), `Asterisks inside inline code leaked into <em>: ${codeAsterisk}`);

  const rng = mulberry32(0x55e6f708);
  const tokens = [
    "<script>alert(1)</script>",
    '<img src=x onerror="evil()">',
    "@@CODEBLOCK_0@@",
    "```js",
    "```",
    "- bullet item",
    "**bold**",
    "`inline`",
    "### Heading",
    "plain text & < > \"",
  ];
  for (let i = 0; i < 300; i++) {
    const lines = Array.from({ length: 1 + Math.floor(rng() * 12) }, () => tokens[Math.floor(rng() * tokens.length)]);
    const html = renderMarkdown(lines.join("\n"));
    assert.ok(!/<script\b/i.test(html));
    assert.ok(!/<img\b/i.test(html));
    assert.equal((html.match(/<pre><code>/g) || []).length, (html.match(/<\/code><\/pre>/g) || []).length);
    assert.equal((html.match(/<ul>/g) || []).length, (html.match(/<\/ul>/g) || []).length);
    assert.equal(escapeHtml("<a>"), "&lt;a&gt;");
  }
});

test("Property F: Office.js O(1) batched sync & binary-split fault isolation across random poison shapes (50 cases)", async () => {
  const rng = mulberry32(0x66f70819);
  const savedWindow = globalThis.window;

  try {
    // 1. Constant O(1) sync calls regardless of slide count (1, 10, 50 slides)
    for (const slideCount of [1, 10, 50]) {
      let syncs = 0;
      let runs = 0;
      const makeSlides = () =>
        Array.from({ length: slideCount }, (_, i) => ({
          id: `sl_${i}`,
          shapes: {
            load() {},
            items: Array.from({ length: 4 }, (_, j) => ({
              id: `sh_${i}_${j}`,
              name: `Shape ${j}`,
              type: "GeometricShape",
              left: 20, top: 20, width: 100, height: 40,
              textFrame: {
                hasText: true,
                load() {},
                textRange: { text: `Slide ${i} Text ${j}`, load() {}, font: { name: "Segoe UI", size: 16, bold: false, italic: false, color: "#000000", load() {} } },
              },
            })),
          },
        }));
      globalThis.window = {
        Office: { context: { diagnostics: { host: "PowerPoint", platform: "PC" }, requirements: { isSetSupported: () => true } } },
        PowerPoint: {
          async run(cb) {
            runs++;
            const items = makeSlides();
            return cb({
              presentation: {
                slides: { load() {}, items },
                getSelectedSlides: () => ({ load() {}, items: [items[0]] }),
              },
              async sync() { syncs++; },
            });
          },
        },
      };

      const ov = await executeOfficeAction("get_deck_overview", {});
      assert.equal(ov.slideCount, slideCount);
      assert.equal(syncs, 5, `Expected O(1)=5 syncs (slides + isolated selection + 3 batched passes) for ${slideCount} slides, got ${syncs}`);

      syncs = 0;
      runs = 0;
      const ctx = await getQuickActiveContext();
      assert.equal(ctx.slideCount, slideCount);
      assert.equal(runs, 1, "getQuickActiveContext must use exactly 1 PowerPoint.run");
      assert.equal(syncs, 5, `Expected O(1)=5 syncs in getQuickActiveContext for ${slideCount} slides`);

      // Explicit invalid slideIndex (0 or -1) must throw out-of-range rather than silently returning slide 1
      await assert.rejects(() => executeOfficeAction("get_slide_detail", { slideIndex: 0 }), /out of range/i);
      await assert.rejects(() => executeOfficeAction("get_slide_detail", { slideIndex: -1 }), /out of range/i);
    }

    // 2. Randomized fault injection: poison shapes throwing on textFrame.load OR font.load never break healthy shapes
    for (let trial = 0; trial < 50; trial++) {
      const nSlides = 2 + Math.floor(rng() * 8);
      const expectedHealthy = new Map();
      const buildSlides = () =>
        Array.from({ length: nSlides }, (_, sIdx) => {
          const nShapes = 2 + Math.floor(rng() * 5);
          const shapes = [];
          for (let k = 0; k < nShapes; k++) {
            const failTextFrame = rng() < 0.2;
            const failFont = !failTextFrame && rng() < 0.25;
            const id = `s${sIdx}_k${k}`;
            if (!failTextFrame) expectedHealthy.set(id, `OK_${id}`);
            let queuedPoison = false;
            shapes.push({
              id,
              name: id,
              type: failTextFrame ? "Chart" : "GeometricShape",
              left: 10, top: 10, width: 100, height: 30,
              textFrame: {
                hasText: !failTextFrame,
                load() { if (failTextFrame) queuedPoison = true; },
                textRange: {
                  text: `OK_${id}`,
                  load() {},
                  font: {
                    name: "Segoe UI", size: 14, bold: false, italic: false, color: "#111111",
                    load() { if (failFont) queuedPoison = true; },
                  },
                },
              },
              _consumePoison() { const p = queuedPoison; queuedPoison = false; return p; },
            });
          }
          return { id: `sl_${sIdx}`, shapes: { load() {}, items: shapes } };
        });

      const items = buildSlides();
      globalThis.window = {
        Office: { context: { diagnostics: { host: "PowerPoint", platform: "PC" }, requirements: { isSetSupported: () => true } } },
        PowerPoint: {
          async run(cb) {
            return cb({
              presentation: {
                slides: { load() {}, items },
                getSelectedSlides: () => ({ load() {}, items: [items[0]] }),
              },
              async sync() {
                let poisoned = false;
                for (const sl of items) {
                  for (const sh of sl.shapes.items) {
                    if (sh._consumePoison()) poisoned = true;
                  }
                }
                if (poisoned) throw new Error("GeneralException: unsupported shape property");
              },
            });
          },
        },
      };

      const ctx = await getQuickActiveContext();
      assert.ok(ctx, `Trial ${trial} returned null`);
      for (const sh of ctx.activeSlide.shapes) {
        if (expectedHealthy.has(sh.shapeId)) {
          assert.equal(sh.text, expectedHealthy.get(sh.shapeId), `Healthy shape ${sh.shapeId} lost text under fault injection`);
        }
      }
    }
  } finally {
    globalThis.window = savedWindow;
  }
});

test("Property G: PID-reuse token safety, immediate WS disconnect RPC rejection, MCP restart auto-reconnect, & zero-fork agent probe", async () => {
  // 1. PID-reuse token guard on bridge.json cleanup
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-state-prop-"));
  const statePath = path.join(tmpDir, "bridge.json");
  const prevEnv = process.env.POWERPOINT_LIVE_STATE_FILE;
  process.env.POWERPOINT_LIVE_STATE_FILE = statePath;
  try {
    writeBridgeState({ pid: process.pid, token: "NEW_TOKEN_256", controlUrl: "http://127.0.0.1:9999" });
    removeBridgeStateIfOwned(process.pid, "OLD_STALE_TOKEN");
    assert.equal(readBridgeState()?.token, "NEW_TOKEN_256", "Old bridge with recycled PID must NOT delete new bridge state");
    removeBridgeStateIfOwned(process.pid, "NEW_TOKEN_256");
    assert.equal(readBridgeState(), null);

    // 2. Zero-fork agent discovery honors config.json enabled=false
    const fakeCfg = path.join(tmpDir, "gemini-config");
    fs.mkdirSync(path.join(fakeCfg, "plugins", "powerpoint-live", "agents"), { recursive: true });
    fs.writeFileSync(path.join(fakeCfg, "plugins", "powerpoint-live", "agents", "slide-coauthor.md"), "---\nname: slide-coauthor\n---\n");
    assert.equal(isAgyAgentAvailable("slide-coauthor", fakeCfg), true);
    fs.writeFileSync(path.join(fakeCfg, "config.json"), JSON.stringify({ plugins: { "powerpoint-live": { enabled: false } } }));
    assert.equal(isAgyAgentAvailable("slide-coauthor", fakeCfg), false);
  } finally {
    if (prevEnv === undefined) delete process.env.POWERPOINT_LIVE_STATE_FILE;
    else process.env.POWERPOINT_LIVE_STATE_FILE = prevEnv;
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }

  // 3. Immediate rejection when PowerPoint WS disconnects mid-RPC + MCP seamless reconnect after Bridge restart
  const { dir, tls } = makeTempTls();
  const sFile = path.join(dir, "bridge.json");
  process.env.POWERPOINT_LIVE_STATE_FILE = sFile;

  const b1 = new PowerPointLiveBridge({ httpsPort: 0, controlPort: 0, autoStartAcp: false, tls });
  const st1 = await b1.start();
  const ws1 = new WebSocket(`${st1.httpsUrl.replace("https:", "wss:")}/ws?token=${b1.uiSessionToken}`, {
    headers: { Origin: st1.httpsUrl },
    rejectUnauthorized: false,
  });
  await new Promise((r) => ws1.on("open", r));

  // Spawn persistent MCP server and perform call #1 against Bridge 1
  const mcp = spawn(process.execPath, [path.join(ROOT_DIR, "plugin/scripts/mcp-server.mjs")], {
    stdio: ["pipe", "pipe", "pipe"],
    env: { ...process.env, POWERPOINT_LIVE_STATE_FILE: sFile },
  });
  const waiters = new Map();
  let buf = "";
  mcp.stdout.on("data", (d) => {
    buf += d.toString();
    const lines = buf.split("\n");
    buf = lines.pop();
    for (const l of lines) {
      if (!l.trim()) continue;
      const p = JSON.parse(l);
      const w = waiters.get(p.id);
      if (w) { waiters.delete(p.id); w(p); }
    }
  });
  const callMcp = (id, method, params) =>
    new Promise((r) => {
      waiters.set(id, r);
      mcp.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method, params }) + "\n");
    });

  let b2 = null;
  let ws2 = null;
  try {
    await callMcp(1, "initialize", { protocolVersion: "2025-03-26" });
    const status1 = await callMcp(2, "tools/call", { name: "ppt_get_status", arguments: {} });
    assert.equal(status1.result.isError, false);

    // Mid-RPC disconnect must reject immediately (< 1000ms), NOT hang for 45s timeout!
    const t0 = Date.now();
    const rpcPromise = b1.invokeOfficeRpc("get_deck_overview", {}, 45000);
    ws1.close();
    await assert.rejects(() => rpcPromise, /disconnected/i);
    assert.ok(Date.now() - t0 < 1000, "Disconnected client RPC hung instead of rejecting immediately");

    // Restart Bridge on brand-new port & token while keeping the SAME mcp-server.mjs process alive!
    await b1.stop();
    b2 = new PowerPointLiveBridge({ httpsPort: 0, controlPort: 0, autoStartAcp: false, tls });
    const st2 = await b2.start();
    assert.notEqual(st2.token, st1.token);
    ws2 = new WebSocket(`${st2.httpsUrl.replace("https:", "wss:")}/ws?token=${b2.uiSessionToken}`, {
      headers: { Origin: st2.httpsUrl },
      rejectUnauthorized: false,
    });
    await new Promise((r) => ws2.on("open", r));

    const status2 = await callMcp(3, "tools/call", { name: "ppt_get_status", arguments: {} });
    assert.equal(status2.result.isError, false, `MCP failed to reconnect after Bridge restart: ${status2.result.content[0].text}`);
    assert.equal(JSON.parse(status2.result.content[0].text).powerPointConnected, true);
  } finally {
    mcp.kill("SIGTERM");
    ws2?.close();
    await b1.stop().catch(() => {});
    if (b2) await b2.stop().catch(() => {});
    delete process.env.POWERPOINT_LIVE_STATE_FILE;
    fs.rmSync(dir, { recursive: true, force: true });
  }
});

test("Property H: Pure-Node 2-cert PKI passes openssl sslserver verify & strict TLS; mcp-only broadcasts live activity", async () => {
  const pki = generateLocalPkiPem(365);
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-portable-test-"));
  const caPath = path.join(tmpDir, "ca.crt");
  const leafPath = path.join(tmpDir, "localhost.crt");
  fs.writeFileSync(caPath, pki.ca);
  fs.writeFileSync(leafPath, pki.cert);

  // Verify Root CA (CA:TRUE + SKI) & Leaf (CA:FALSE + SAN + SKI + AKI) via strict openssl verify
  const leafText = spawnSync("openssl", ["x509", "-noout", "-text", "-in", leafPath], { encoding: "utf8" });
  assert.equal(leafText.status, 0);
  assert.match(leafText.stdout, /CA:FALSE/);
  assert.match(leafText.stdout, /DNS:localhost/);
  assert.match(leafText.stdout, /IP Address:127\.0\.0\.1/);
  assert.match(leafText.stdout, /Subject Key Identifier/);
  assert.match(leafText.stdout, /Authority Key Identifier/);
  const verify = spawnSync("openssl", ["verify", "-x509_strict", "-purpose", "sslserver", "-CAfile", caPath, leafPath], { encoding: "utf8" });
  assert.equal(verify.status, 0, `openssl strict sslserver verify failed: ${verify.stderr} ${verify.stdout}`);

  const stateFile = path.join(tmpDir, "bridge.json");
  process.env.POWERPOINT_LIVE_STATE_FILE = stateFile;

  const bridge = new PowerPointLiveBridge({
    httpsPort: 0,
    controlPort: 0,
    autoStartAcp: true,
    backend: "mcp-only",
    tls: { cert: pki.cert, key: pki.key, ca: pki.ca },
  });

  const st = await bridge.start();
  let ws = null;
  let browserWs = null;
  try {
    // 1. Strict TLS verification against Root CA (`rejectUnauthorized: true`)
    const page = await new Promise((resolve, reject) => {
      https
        .get(`${st.httpsUrl}/taskpane.html`, { ca: pki.ca, rejectUnauthorized: true }, (res) => {
          let body = "";
          res.on("data", (c) => (body += c));
          res.on("end", () => resolve({ status: res.statusCode, body }));
        })
        .on("error", reject);
    });
    assert.equal(page.status, 200);
    assert.equal(bridge.acp.getStatus().backendMode, "mcp-only");

    // 2. Malformed URL & DELETE method must NOT crash Bridge (400 / 405)
    const delRes = await new Promise((resolve, reject) => {
      const u = new URL(`${st.httpsUrl}/taskpane.html`);
      const req = https.request({ hostname: u.hostname, port: u.port, path: u.pathname, method: "DELETE", ca: pki.ca, rejectUnauthorized: true }, (res) => {
        res.resume();
        resolve(res.statusCode);
      });
      req.on("error", reject);
      req.end();
    });
    assert.equal(delRes, 405);

    const badUrlStatus = await new Promise((resolve, reject) => {
      const u = new URL(st.httpsUrl);
      const req = https.request({ hostname: u.hostname, port: u.port, path: "//[", method: "GET", ca: pki.ca, rejectUnauthorized: true }, (res) => {
        res.resume();
        resolve(res.statusCode);
      });
      req.on("error", reject);
      req.end();
    });
    assert.equal(badUrlStatus, 400);

    // 3. BrowserPreview tab must NOT report powerPointConnected: true or hijack a live PowerPoint client
    browserWs = new WebSocket(`${st.httpsUrl.replace("https:", "wss:")}/ws?token=${bridge.uiSessionToken}`, {
      headers: { Origin: st.httpsUrl },
      ca: pki.ca,
      rejectUnauthorized: true,
    });
    await new Promise((r) => browserWs.on("open", r));
    browserWs.send(JSON.stringify({ type: "office:hello", hostInfo: { hostedInPowerPoint: false, host: "BrowserPreview" } }));
    await new Promise((r) => setTimeout(r, 30));
    assert.equal(bridge.getPublicStatus().powerPointConnected, false, "BrowserPreview must not count as connected PowerPoint");

    ws = new WebSocket(`${st.httpsUrl.replace("https:", "wss:")}/ws?token=${bridge.uiSessionToken}`, {
      headers: { Origin: st.httpsUrl },
      ca: pki.ca,
      rejectUnauthorized: true,
    });
    const activities = [];
    await new Promise((r) => ws.on("open", r));
    ws.send(JSON.stringify({ type: "office:hello", hostInfo: { hostedInPowerPoint: true, host: "PowerPoint" } }));
    await new Promise((r) => setTimeout(r, 30));
    // Sending another BrowserPreview message must NOT steal activeClientId from PowerPoint!
    browserWs.send(JSON.stringify({ type: "office:hello", hostInfo: { hostedInPowerPoint: false, host: "BrowserPreview" } }));
    await new Promise((r) => setTimeout(r, 30));
    assert.equal(bridge.getPublicStatus().powerPointConnected, true);

    ws.on("message", (raw) => {
      const m = JSON.parse(raw.toString("utf8"));
      if (m.type === "mcp:activity") activities.push(m);
      if (m.type === "office:request") {
        ws.send(JSON.stringify({ type: "office:response", rpcId: m.rpcId, ok: true, result: { slideCount: 3 } }));
      }
    });

    const res = await fetch(`${st.controlUrl}/rpc`, {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${st.token}` },
      body: JSON.stringify({ action: "get_deck_overview", params: {} }),
    });
    const data = await res.json();
    assert.equal(data.ok, true);
    assert.equal(data.result.slideCount, 3);
    await new Promise((r) => setTimeout(r, 30));
    assert.ok(activities.some((a) => a.action === "get_deck_overview" && a.status === "running"));
    assert.ok(activities.some((a) => a.action === "get_deck_overview" && a.status === "completed"));

    // 4. mcp-server.mjs piped EOF must drain in-flight RPC and emit -32700 on invalid JSON
    const piped = await new Promise((resolve, reject) => {
      const child = spawn(process.execPath, [path.join(ROOT_DIR, "plugin/scripts/mcp-server.mjs")], {
        stdio: ["pipe", "pipe", "pipe"],
        env: { ...process.env, POWERPOINT_LIVE_STATE_FILE: stateFile },
      });
      let stdout = "";
      let stderr = "";
      child.stdout.on("data", (c) => { stdout += c.toString("utf8"); });
      child.stderr.on("data", (c) => { stderr += c.toString("utf8"); });
      child.on("error", reject);
      child.on("close", (status) => resolve({ status, stdout, stderr }));
      child.stdin.write(
        "not valid json\n" +
          JSON.stringify({ jsonrpc: "2.0", id: 99, method: "tools/call", params: { name: "ppt_get_status", arguments: {} } }) +
          "\n"
      );
      child.stdin.end();
    });
    assert.equal(piped.status, 0, `stderr: ${piped.stderr}`);
    const lines = piped.stdout.trim().split("\n").map((l) => JSON.parse(l));
    assert.equal(lines[0].error.code, -32700);
    assert.equal(lines[1].id, 99);
    assert.equal(lines[1].result.isError, false);
  } finally {
    browserWs?.close();
    ws?.close();
    await bridge.stop();
    delete process.env.POWERPOINT_LIVE_STATE_FILE;
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Property I: Null-safe PPTX builder, Windows arg quoting, and CRLF start.bat", async () => {
  const built = await buildSlidesBase64({
    slides: [
      { layoutPreset: "content", title: "Null safety", bullets: [null, "Valid bullet", undefined] },
      { layoutPreset: "kpi-grid", title: "Cards", cards: [null, { label: "A", value: "1" }] },
      { layoutPreset: "two-column", title: "Cols", columns: [null, { title: "Col1", bullets: [null, "X"] }] },
    ],
  });
  assert.equal(built.slideCount, 3);
  assert.ok(built.byteLength > 2000);

  assert.equal(quoteCmdArg("C:\\Users\\Jane Smith\\powerpoint-live\\manifest.xml"), '"C:\\Users\\Jane Smith\\powerpoint-live\\manifest.xml"');
  assert.equal(quoteCmdArg("plain-arg"), "plain-arg");
  assert.ok(buildSpawnSpec("node", ["a b"]).command === "node");

  const bat = fs.readFileSync(path.join(ROOT_DIR, "start.bat"), "utf8");
  assert.ok(bat.includes("\r\n") && !/(?<!\r)\n/.test(bat), "start.bat must use Windows CRLF line endings");
});

test("Property J: Native Table read/edit/add, Group recursion, 100-slide Image O(1) sync, symlink CLI, and clean MCP error messages", async () => {
  const savedWindow = globalThis.window;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-prop-j-"));

  try {
    // 1. Stateful mock with native Table (incl. merged shadow cell isNullObject=true), Group (with nested text + table), and Image
    const cellMatrix = [
      [{ text: "Region", isNullObject: false }, { text: "Q1", isNullObject: false }, { text: "Q2", isNullObject: false }],
      [{ text: "APAC", isNullObject: false }, { text: "120", isNullObject: false }, { text: "", isNullObject: true }], // (1,2) merged shadow cell
    ];
    const makeTableObj = (matrix) => ({
      rowCount: matrix.length,
      columnCount: matrix[0].length,
      load() {},
      getCellOrNullObject(r, c) {
        const cell = matrix[r][c];
        return {
          get isNullObject() { return cell.isNullObject; },
          get text() { return cell.text; },
          set text(v) { cell.text = v; },
          load() {},
        };
      },
    });

    const nestedCellMatrix = [[{ text: "NestedKey", isNullObject: false }, { text: "NestedVal", isNullObject: false }]];
    const addedTables = [];

    const slide1Shapes = [
      {
        id: "sh_title", name: "Title", type: "GeometricShape", left: 40, top: 30, width: 800, height: 50,
        textFrame: { hasText: true, load() {}, textRange: { text: "Quarterly Revenue", load() {}, font: { name: "Segoe UI", size: 24, bold: true, italic: false, color: "#111111", load() {} } } },
      },
      {
        id: "sh_table", name: "Revenue Table", type: "Table", left: 40, top: 100, width: 600, height: 200,
        getTable: () => makeTableObj(cellMatrix),
      },
      {
        id: "sh_group", name: "Summary Group", type: "Group", left: 40, top: 320, width: 600, height: 150,
        group: {
          shapes: {
            load() {},
            items: [
              {
                id: "sh_child_txt", name: "Callout", type: "GeometricShape", left: 50, top: 330, width: 200, height: 40,
                textFrame: { hasText: true, load() {}, textRange: { text: "Grouped Callout Note", load() {}, font: { name: "Segoe UI", size: 14, bold: false, italic: false, color: "#222222", load() {} } } },
              },
              {
                id: "sh_child_tbl", name: "Mini Table", type: "Table", left: 260, top: 330, width: 250, height: 60,
                getTable: () => makeTableObj(nestedCellMatrix),
              },
            ],
          },
        },
      },
      { id: "sh_img", name: "Logo", type: "Image", left: 700, top: 20, width: 80, height: 80 },
    ];

    const slidesArr = [{
      id: "sl_1",
      shapes: {
        load() {},
        items: slide1Shapes,
        addTable(rc, cc, opts) {
          assert.equal(opts.values.length, rc);
          for (const row of opts.values) {
            assert.equal(row.length, cc);
            for (const v of row) assert.equal(typeof v, "string");
          }
          const created = { id: `sh_new_tbl_${addedTables.length + 1}`, name: "New Table", type: "Table", left: 0, top: 0, width: 400, height: 180, load() {} };
          addedTables.push({ rc, cc, values: opts.values, created });
          return created;
        },
      },
    }];

    globalThis.window = {
      Office: { context: { diagnostics: { host: "PowerPoint", platform: "PC", version: "16.0.20625.20174" }, requirements: { isSetSupported: () => true } } },
      PowerPoint: {
        ShapeType: { table: "Table", group: "Group" },
        async run(cb) {
          return cb({
            presentation: {
              slides: { load() {}, items: slidesArr },
              getSelectedSlides: () => ({ load() {}, items: [slidesArr[0]] }),
            },
            async sync() {},
          });
        },
      },
    };

    // A. Overview sees recursive tableCount=2 (top-level + nested inside group) and table/group text in preview
    const ov = await executeOfficeAction("get_deck_overview", { maxPreviewChars: 500 });
    assert.equal(ov.slides[0].tableCount, 2);
    assert.match(ov.slides[0].preview, /APAC \| 120/);
    assert.match(ov.slides[0].preview, /Grouped Callout Note/);
    assert.match(ov.slides[0].preview, /NestedKey \| NestedVal/);

    // B. read_table reads both top-level table and group-nested table; merged shadow cell is null
    const tablesRes = await executeOfficeAction("read_table", {});
    assert.equal(tablesRes.tableCount, 2);
    assert.deepEqual(tablesRes.tables[0].rows, [["Region", "Q1", "Q2"], ["APAC", "120", null]]);
    assert.deepEqual(tablesRes.tables[1].rows, [["NestedKey", "NestedVal"]]);

    // C. update_table_cells updates live cells and safely reports merged shadow cell without crashing
    const upd = await executeOfficeAction("update_table_cells", {
      shapeId: "sh_table",
      updates: [{ row: 1, col: 1, text: "155" }, { row: 1, col: 2, text: "IGNORED_SHADOW" }],
    });
    assert.equal(upd.updatedCount, 1);
    assert.deepEqual(upd.skippedMergedCells, [{ row: 1, col: 2 }]);
    assert.equal(cellMatrix[1][1].text, "155");
    await assert.rejects(() => executeOfficeAction("update_table_cells", { shapeId: "sh_table", updates: [{ row: 9, col: 0, text: "X" }] }), /out of bounds/i);

    // D. add_table coerces null/undefined cells to empty strings cleanly
    const added = await executeOfficeAction("add_table", {
      rows: [["Metric", "Value"], ["ARR", null]],
      left: 50, top: 120, width: 500, height: 180,
    });
    assert.equal(added.created, true);
    assert.deepEqual(addedTables[0].values, [["Metric", "Value"], ["ARR", ""]]);

    // E. 100-slide deck with 20 Image shapes must stay strictly O(1) = 5 syncs (no 203-sync explosion!)
    let syncs100 = 0;
    const bigSlides = Array.from({ length: 100 }, (_, i) => ({
      id: `big_${i}`,
      shapes: {
        load() {},
        items: [
          {
            id: `t_${i}`, name: "T", type: "GeometricShape", left: 10, top: 10, width: 100, height: 30,
            textFrame: { hasText: true, load() {}, textRange: { text: `Slide ${i}`, load() {}, font: { name: "Segoe UI", size: 14, bold: false, italic: false, color: "#000000", load() {} } } },
          },
          ...(i < 20 ? [{ id: `img_${i}`, name: "Photo", type: "Image", textFrame: { load() { throw new Error("Image has no textFrame"); } } }] : []),
        ],
      },
    }));
    globalThis.window.PowerPoint.run = async (cb) =>
      cb({
        presentation: { slides: { load() {}, items: bigSlides }, getSelectedSlides: () => ({ load() {}, items: [bigSlides[0]] }) },
        async sync() { syncs100++; },
      });
    await executeOfficeAction("get_deck_overview", {});
    assert.equal(syncs100, 5, `100 slides + 20 Images must stay O(1)=5 syncs, got ${syncs100}`);

    // F. Symlinked scripts/cli.mjs invocation must execute (not silently exit 0)
    const linkPath = path.join(tmpDir, "cli-link.mjs");
    fs.symlinkSync(path.join(ROOT_DIR, "scripts", "cli.mjs"), linkPath);
    const symRes = spawnSync(process.execPath, [linkPath, "register", "codex"], { encoding: "utf8" });
    assert.equal(symRes.status, 0);
    assert.match(symRes.stdout, /codex mcp add powerpoint-live/);

    // G. mcp-server.mjs preserves clean Bridge HTTP 500 error without misleading "Could not reach" prefix
    const pki = generateLocalPkiPem(365);
    const stateFile = path.join(tmpDir, "bridge.json");
    process.env.POWERPOINT_LIVE_STATE_FILE = stateFile;
    const bridge = new PowerPointLiveBridge({ httpsPort: 0, controlPort: 0, autoStartAcp: false, tls: { cert: pki.cert, key: pki.key, ca: pki.ca } });
    await bridge.start();
    try {
      const mcpErr = await new Promise((resolve, reject) => {
        const child = spawn(process.execPath, [path.join(ROOT_DIR, "plugin/scripts/mcp-server.mjs")], {
          stdio: ["pipe", "pipe", "pipe"],
          env: { ...process.env, POWERPOINT_LIVE_STATE_FILE: stateFile },
        });
        let out = "";
        child.stdout.on("data", (c) => { out += c.toString("utf8"); });
        child.on("error", reject);
        child.on("close", () => resolve(JSON.parse(out.trim())));
        child.stdin.write(JSON.stringify({ jsonrpc: "2.0", id: 7, method: "tools/call", params: { name: "ppt_get_deck_overview", arguments: {} } }) + "\n");
        child.stdin.end();
      });
      assert.equal(mcpErr.result.isError, true);
      const errText = mcpErr.result.content[0].text;
      assert.match(errText, /No Microsoft PowerPoint sidebar is connected/i);
      assert.ok(!errText.includes("Could not reach PowerPoint Live Bridge"), `Unexpected network prefix on HTTP 500 error: ${errText}`);
    } finally {
      await bridge.stop();
      delete process.env.POWERPOINT_LIVE_STATE_FILE;
    }
  } finally {
    globalThis.window = savedWindow;
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Property K: Custom editorial canvas, linear/radial OOXML gradients, multi-run richText, rotated shapes, and rounded/cropped images", async () => {
  // Valid 1x1 PNG (base64 data URI)
  const PNG_1X1 =
    "image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII=";

  const res = await buildSlidesBase64({
    aspectRatio: "16:9",
    slides: [
      {
        layoutPreset: "custom",
        backgroundGradient: {
          type: "linear",
          angle: 32,
          stops: [
            { pos: 0, color: "#1B1715" },
            { pos: 100, color: "#07080A" },
          ],
        },
        elements: [
          // Hairline rule (0.008 in) must NOT be blown up to 0.04 in
          { kind: "shape", name: "Hairline", shapeType: "rect", x: 0.5, y: 0.95, w: 12.2, h: 0.008, fillColor: "383532", fillTransparency: 28, borderWidth: 0 },
          // Gradient shape #1 WITH border (border solidFill must survive gradient patching!)
          {
            kind: "shape",
            name: "GlassCard",
            shapeType: "roundRect",
            cornerRadiusRatio: 0.08,
            x: 0.5,
            y: 1.2,
            w: 6.0,
            h: 2.0,
            fillGradient: {
              type: "linear",
              angle: 90,
              stops: [
                { pos: 0, color: "1D1B1A", transparency: 10 },
                { pos: 100, color: "101012", transparency: 0 },
              ],
            },
            borderColor: "5A4B3C",
            borderWidth: 0.9,
            borderTransparency: 32,
            shadow: { blur: 14, offset: 6, angle: 90, color: "000000", opacity: 0.5 },
          },
          // Gradient shape #2 (radial with off-center fillToRect + 90-degree rotation)
          {
            kind: "shape",
            name: "AmberOrb",
            shapeType: "ellipse",
            x: 7.0,
            y: 1.2,
            w: 0.4,
            h: 0.4,
            rotate: 90,
            fillGradient: {
              type: "radial",
              fillToRect: { l: 40, t: 38, r: 60, b: 62 },
              stops: [
                { pos: 0, color: "FFE6B0" },
                { pos: 100, color: "E89238" },
              ],
            },
            borderWidth: 0,
          },
          // Multi-run, multi-paragraph rich text (must strip invalid duplicate <a:pPr> & mismatched <a:endParaRPr/>)
          {
            kind: "text",
            name: "KpiMetric",
            x: 0.5,
            y: 3.5,
            w: 5.0,
            h: 1.2,
            valign: "middle",
            margin: [0, 0, 0, 0],
            paragraphs: [
              {
                align: "left",
                spaceAfter: 4,
                lineSpacingPct: 120,
                runs: [
                  { text: "500", fontFace: "Arial", fontSize: 34, bold: true, color: "F2BE79" },
                  { text: " 亿人民币", fontFace: "PingFang SC", fontSize: 13, bold: false, color: "F5F1E9" },
                ],
              },
              {
                align: "left",
                spaceBefore: 2,
                runs: [{ text: "年产量", fontFace: "PingFang SC", fontSize: 11, color: "BEB9B0" }],
              },
            ],
          },
          // Rounded + cropped + bordered + shadowed image -> <p:sp> with <a:prstGeom prst="roundRect"> + <a:blipFill>
          {
            kind: "image",
            name: "RoundedHeroPhoto",
            data: PNG_1X1,
            x: 7.5,
            y: 1.2,
            w: 4.5,
            h: 2.5,
            borderRadius: 0.03774,
            crop: { l: 0.05, r: 0.05 },
            borderColor: "6B6256",
            borderWidth: 0.9,
            borderTransparency: 45,
            shadow: { blur: 18, offset: 8, angle: 90, color: "000000", opacity: 0.62 },
          },
          // Plain rectangular logo image -> stays <p:pic>
          { kind: "image", name: "PlainLogo", data: PNG_1X1, x: 11.4, y: 0.4, w: 1.2, h: 0.32 },
        ],
      },
    ],
  });

  const zip = await JSZip.loadAsync(Buffer.from(res.base64, "base64"));
  const xml = await zip.file("ppt/slides/slide1.xml").async("string");

  // 1. No leftover internal patch tags
  assert.doesNotMatch(xml, /__pl_(?:sh|img)_\d+/);
  // 2. Slide background gradient present
  assert.match(xml, /<p:bg><p:bgPr><a:gradFill rotWithShape="1">[\s\S]*?<a:srgbClr val="1B1715"/);
  // 3. Hairline preserved (< 0.01 in = 9144 EMU, must NOT be clamped to 0.04 in = 36576 EMU)
  assert.match(xml, /name="Hairline"[\s\S]*?cy="7315"/);
  // 4. GlassCard has BOTH gradient fill AND preserved <a:ln> border fill (no cross-clobbering!)
  const glassMatch = xml.match(/<p:sp>[\s\S]*?name="GlassCard"[\s\S]*?<\/p:sp>/);
  assert.ok(glassMatch, "GlassCard <p:sp> missing");
  assert.match(glassMatch[0], /<a:gradFill rotWithShape="1">/);
  assert.match(glassMatch[0], /<a:ln w="11430"><a:solidFill><a:srgbClr val="5A4B3C"><a:alpha val="68000"\/><\/a:srgbClr><\/a:solidFill>/);
  // 5. AmberOrb has radial gradient with exact off-center fillToRect + 90-degree rotation
  const orbMatch = xml.match(/<p:sp>[\s\S]*?name="AmberOrb"[\s\S]*?<\/p:sp>/);
  assert.ok(orbMatch, "AmberOrb <p:sp> missing");
  assert.match(orbMatch[0], /<a:xfrm rot="5400000">/);
  assert.match(orbMatch[0], /<a:path path="circle"><a:fillToRect l="40000" t="38000" r="60000" b="62000"\/><\/a:path>/);
  // 6. Multi-run richText has ZERO invalid mid-paragraph <a:pPr> or mismatched <a:endParaRPr/> after </a:r>
  assert.doesNotMatch(xml, /<\/a:r><a:pPr\b/);
  assert.doesNotMatch(xml, /<\/a:r><a:endParaRPr\b/);
  assert.match(xml, /<a:ea typeface="PingFang SC"/);
  assert.match(xml, /<a:t>500<\/a:t>[\s\S]*?<a:t> 亿人民币<\/a:t>/);
  // 7. Rounded image emitted as <p:sp> with roundRect + blipFill + srcRect + border + shadow; plain logo remains <p:pic> with preserved name
  assert.match(xml, /<p:sp><p:nvSpPr><p:cNvPr id="\d+" name="RoundedHeroPhoto"[\s\S]*?<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 3774"\/><\/a:avLst><\/a:prstGeom><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId\d+"\/><a:srcRect l="5000" r="5000"\/><a:stretch><a:fillRect\/><\/a:stretch><\/a:blipFill><a:ln w="11430"[\s\S]*?val="6B6256"[\s\S]*?<a:outerShdw/);
  assert.match(xml, /<p:pic>[\s\S]*?<p:cNvPr[^>]*name="PlainLogo"[^>]*>[\s\S]*?<\/p:pic>/);
});

test("Property L: Native OOXML <p:grpSp> (including nested groups) & live PowerPointApi 1.8 group_shapes/ungroup_shape", async () => {
  // 1. Nested native OOXML <p:grpSp> with auto-computed bounding box + gradients + rounded image + richText
  const PNG_1X1 =
    "image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII=";
  const built = await buildSlidesBase64({
    aspectRatio: "16:9",
    slides: [
      {
        layoutPreset: "custom",
        elements: [
          { kind: "shape", name: "OutsideBg", shapeType: "rect", x: 0.5, y: 0.5, w: 12, h: 6, fillColor: "111113", borderWidth: 0 },
          {
            kind: "group",
            name: "OuterCluster",
            elements: [
              { kind: "image", name: "GroupedPhoto", data: PNG_1X1, x: 1.0, y: 1.0, w: 2.0, h: 1.5, borderRadius: 0.05 },
              {
                kind: "group",
                name: "InnerOpticalNode",
                elements: [
                  { kind: "shape", name: "Halo", shapeType: "ellipse", x: 4.0, y: 2.0, w: 0.3, h: 0.3, fillColor: "E08B32", fillTransparency: 85, borderWidth: 0 },
                  {
                    kind: "shape",
                    name: "Core",
                    shapeType: "ellipse",
                    x: 4.1,
                    y: 2.1,
                    w: 0.1,
                    h: 0.1,
                    fillGradient: { type: "radial", stops: [{ pos: 0, color: "FFE6B0" }, { pos: 100, color: "E89238" }] },
                    borderWidth: 0,
                  },
                ],
              },
            ],
          },
          { kind: "text", name: "TrailingLabel", x: 1.0, y: 5.5, w: 4.0, h: 0.4, text: "Footer" },
        ],
      },
    ],
  });

  const zip = await JSZip.loadAsync(Buffer.from(built.base64, "base64"));
  const xml = await zip.file("ppt/slides/slide1.xml").async("string");

  // Outer group wraps GroupedPhoto AND nested InnerOpticalNode
  const outerIdx = xml.indexOf('name="OuterCluster"');
  const photoIdx = xml.indexOf('name="GroupedPhoto"');
  const innerIdx = xml.indexOf('name="InnerOpticalNode"');
  const coreIdx = xml.indexOf('name="Core"');
  const trailIdx = xml.indexOf("Footer");
  assert.ok(outerIdx > 0 && photoIdx > outerIdx && innerIdx > photoIdx && coreIdx > innerIdx && trailIdx > coreIdx);
  assert.equal((xml.match(/<p:grpSp>/g) || []).length, 2, "Expected 2 nested <p:grpSp> elements");
  assert.equal((xml.match(/<\/p:grpSp>/g) || []).length, 2, "Balanced </p:grpSp> closing tags");
  // Auto-computed OuterCluster bounding box covers [1.0..4.3] x [1.0..2.5] -> x=914400, cx=3017520
  assert.match(xml, /name="OuterCluster"[\s\S]*?<a:off x="914400" y="914400"\/><a:ext cx="3017520" cy="1371600"\/><a:chOff x="914400" y="914400"\/><a:chExt cx="3017520" cy="1371600"\/>/);
  // All cNvPr IDs strictly unique across entire slide
  const ids = [...xml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => m[1]);
  assert.equal(ids.length, new Set(ids).size, `Duplicate cNvPr IDs found: ${ids.join(",")}`);

  // 2. Live Office.js PowerPointApi 1.8 group_shapes (group + ungroup + error paths)
  const savedWindow = globalThis.window;
  try {
    let items = [
      { id: "sh1", name: "Halo", type: "GeometricShape", left: 100, top: 100, width: 30, height: 30 },
      { id: "sh2", name: "Core", type: "GeometricShape", left: 110, top: 110, width: 10, height: 10 },
      { id: "sh3", name: "Title", type: "GeometricShape", left: 20, top: 20, width: 200, height: 40 },
    ];
    let api18 = true;
    const makeSlide = () => ({
      id: "s_grp",
      shapes: {
        load() {},
        get items() { return items; },
        addGroup(targets) {
          const targetIds = new Set(targets.map((t) => t.id));
          items = items.filter((s) => !targetIds.has(s.id));
          const grpObj = {
            id: "grp_99",
            name: "Group 99",
            type: "Group",
            left: 100,
            top: 100,
            width: 30,
            height: 30,
            load() {},
            group: {
              ungroup() {
                items = items.filter((s) => s.id !== "grp_99");
                items.push(
                  { id: "sh1_out", name: "Halo", type: "GeometricShape" },
                  { id: "sh2_out", name: "Core", type: "GeometricShape" }
                );
              },
            },
          };
          items.push(grpObj);
          return grpObj;
        },
      },
    });
    globalThis.window = {
      Office: {
        context: {
          host: "PowerPoint",
          requirements: { isSetSupported: (set, ver) => set === "PowerPointApi" && (ver !== "1.8" || api18) },
        },
        HostType: { PowerPoint: "PowerPoint" },
      },
      PowerPoint: {
        run: async (cb) => {
          const slide = makeSlide();
          return cb({
            presentation: { slides: { load() {}, items: [slide] }, getSelectedSlides: () => ({ load() {}, items: [slide] }) },
            async sync() {},
          });
        },
      },
    };

    const grouped = await executeOfficeAction("group_shapes", {
      operation: "group",
      shapeIds: ["sh1", "sh2"],
      name: "OpticalNode1",
    });
    assert.equal(grouped.groupShapeId, "grp_99");
    assert.equal(grouped.name, "OpticalNode1");
    assert.equal(grouped.groupedCount, 2);

    // Reject missing shapeId or <2 shapes
    await assert.rejects(() => executeOfficeAction("group_shapes", { operation: "group", shapeIds: ["sh3"] }), /at least 2/i);
    await assert.rejects(() => executeOfficeAction("group_shapes", { operation: "group", shapeIds: ["sh3", "nope"] }), /not found/i);
    // Reject ungrouping a non-Group shape
    await assert.rejects(() => executeOfficeAction("group_shapes", { operation: "ungroup", shapeId: "sh3" }), /not a Group/i);

    // Ungroup succeeds and reports released shapes
    const ungrouped = await executeOfficeAction("group_shapes", { operation: "ungroup", shapeId: "grp_99" });
    assert.equal(ungrouped.ungroupedShapeId, "grp_99");
    assert.equal(ungrouped.releasedShapes.length, 2);
    assert.equal(ungrouped.shapeCount, 3);

    // Reject gracefully on PowerPoint < 1.8
    api18 = false;
    await assert.rejects(() => executeOfficeAction("group_shapes", { operation: "group", shapeIds: ["sh3", "sh1_out"] }), /PowerPointApi 1\.8/i);
  } finally {
    globalThis.window = savedWindow;
  }
});

test("Property M: Optional companion skills catalog, selective copy/symlink mount, safe unmount, traversal block, and zero host path leaks", () => {
  const cliPath = path.join(ROOT_DIR, "scripts", "cli.mjs");
  const optDir = path.join(ROOT_DIR, "optional-skills");
  const manifest = JSON.parse(fs.readFileSync(path.join(optDir, "manifest.json"), "utf8"));
  assert.deepEqual(
    manifest.skills.map((s) => s.id).sort(),
    ["design-skill", "motion-craft-studio", "post-completion-audit", "tudoujie"]
  );

  // Verify zero personal host paths leaked inside optional-skills/
  const walkFiles = (dir) =>
    fs.readdirSync(dir, { withFileTypes: true }).flatMap((e) => {
      if (e.name.startsWith("._") || e.name === ".DS_Store") return [];
      const p = path.join(dir, e.name);
      return e.isDirectory() ? walkFiles(p) : [p];
    });
  for (const f of walkFiles(optDir)) {
    const txt = fs.readFileSync(f, "utf8");
    assert.ok(!/\/Users\/(?!(?:<|you\b|user\b|username\b))[^/\s"'`]+\/|\/Volumes\/[^/\s"'`]+\//.test(txt), `Hardcoded personal path leaked in ${f}`);
  }

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-skills-test-"));
  try {
    // Keep a pre-existing unrelated user skill to verify unmount never touches it
    const userSkill = path.join(tmpDir, "my-private-skill");
    fs.mkdirSync(userSkill, { recursive: true });
    fs.writeFileSync(path.join(userSkill, "SKILL.md"), "# keep me\n");

    // 1. list
    const listRes = spawnSync(process.execPath, [cliPath, "skills", "list", "--dir", tmpDir], { encoding: "utf8" });
    assert.equal(listRes.status, 0, listRes.stderr);
    assert.match(listRes.stdout, /design-skill/);
    assert.match(listRes.stdout, /tudoujie/);
    assert.match(listRes.stdout, /post-completion-audit/);

    // 2. selective mount by group alias ("aesthetic") in copy mode
    const m1 = spawnSync(process.execPath, [cliPath, "skills", "mount", "aesthetic", "--dir", tmpDir], { encoding: "utf8" });
    assert.equal(m1.status, 0, m1.stderr);
    assert.ok(fs.existsSync(path.join(tmpDir, "design-skill", "SKILL.md")));
    assert.ok(fs.existsSync(path.join(tmpDir, "motion-craft-studio", "SKILL.md")));
    assert.ok(!fs.existsSync(path.join(tmpDir, "tudoujie", "SKILL.md")));

    // 3. mount tudoujie + post-completion-audit via symlink mode
    const m2 = spawnSync(process.execPath, [cliPath, "skills", "mount", "tudoujie", "post-completion-audit", "--dir", tmpDir, "--mode", "symlink"], { encoding: "utf8" });
    assert.equal(m2.status, 0, m2.stderr);
    assert.ok(fs.lstatSync(path.join(tmpDir, "tudoujie")).isSymbolicLink());
    assert.ok(fs.existsSync(path.join(tmpDir, "post-completion-audit", "references", "audit-prompt-template.md")));

    // 4. unmount single skill without disturbing siblings or pre-existing user skill
    const u1 = spawnSync(process.execPath, [cliPath, "skills", "unmount", "tudoujie", "--dir", tmpDir], { encoding: "utf8" });
    assert.equal(u1.status, 0, u1.stderr);
    assert.ok(!fs.existsSync(path.join(tmpDir, "tudoujie")));
    assert.ok(fs.existsSync(path.join(tmpDir, "design-skill", "SKILL.md")));
    assert.ok(fs.existsSync(path.join(userSkill, "SKILL.md")));

    // 5. reject unknown skill / path traversal attempts cleanly
    const bad = spawnSync(process.execPath, [cliPath, "skills", "mount", "../plugin", "--dir", tmpDir], { encoding: "utf8" });
    assert.notEqual(bad.status, 0);
    assert.match(bad.stderr, /Unknown optional skill/i);
  } finally {
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Property N: P0/P1 audit fixes ($1/$& XML safety, cNvPr id dedup, table-in-group guard, grouped-shape mutation) & Stage 0 live capabilities + multimodal MCP image", async () => {
  const PNG_1X1 =
    "image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+ip1sAAAAASUVORK5CYII=";
  const PNG_RAW_B64 = PNG_1X1.split(",")[1];

  // 1. P0-1: Names containing `$1`, `$&`, `$'` must NEVER corrupt XML!
  const dollarDeck = await buildSlidesBase64({
    aspectRatio: "16:9",
    slides: [
      {
        layoutPreset: "custom",
        notes: "Speaker note: Revenue hit $10M & grew 42% YoY.",
        elements: [
          {
            kind: "shape",
            name: "P&L $& Summary $10M",
            shapeType: "roundRect",
            x: 0.5, y: 0.5, w: 5, h: 1.5,
            fillGradient: { type: "linear", angle: 90, stops: [{ pos: 0, color: "111111" }, { pos: 100, color: "222222" }] },
          },
          {
            kind: "image",
            name: "ARR $10M Chart $&",
            data: PNG_1X1,
            x: 6.0, y: 0.5, w: 3.0, h: 2.0,
            borderColor: "444444",
            borderWidth: 1,
          },
          {
            kind: "table",
            x: 0.5, y: 2.5, w: 5.0, h: 1.5,
            headers: ["Metric", "Value"],
            rows: [["ARR", "$10M"]],
          },
          {
            kind: "chart",
            x: 6.0, y: 3.0, w: 6.0, h: 3.5,
            type: "bar",
            title: "Quarterly ARR",
            labels: ["Q1", "Q2", "Q3"],
            series: [{ name: "2026", values: [12, 18, 25] }],
          },
        ],
      },
    ],
  });

  const dZip = await JSZip.loadAsync(Buffer.from(dollarDeck.base64, "base64"));
  const dXml = await dZip.file("ppt/slides/slide1.xml").async("string");
  // Must preserve literal $& and $10M safely escaped — zero nested <p:cNvPr or __pl_sh_ injection!
  assert.match(dXml, /name="P&amp;L \$&amp; Summary \$10M"/);
  assert.match(dXml, /name="ARR \$10M Chart \$&amp;"/);
  assert.doesNotMatch(dXml, /name="ARR <p:cNvPr/);
  assert.doesNotMatch(dXml, /__pl_(?:sh|img)_\d+/);

  // 2. P1-2: cNvPr IDs strictly unique even with table + shapes on the same slide
  const ids = [...dXml.matchAll(/<p:cNvPr\b[^>]*\bid="(\d+)"/g)].map((m) => m[1]);
  assert.equal(ids.length, new Set(ids).size, `Duplicate cNvPr IDs in table+shape slide: ${ids.join(",")}`);

  // 3. P1-2: Putting a table inside `kind: "group"` is rejected cleanly
  await assert.rejects(
    () =>
      buildSlidesBase64({
        slides: [
          {
            layoutPreset: "custom",
            elements: [
              { kind: "group", name: "BadGroup", elements: [{ kind: "table", x: 1, y: 1, w: 4, h: 2, headers: ["A"], rows: [["1"]] }] },
            ],
          },
        ],
      }),
    /cannot be placed inside a `group`/i
  );

  // 4. Stage 0 OOXML deep inspector (`inspectSlideBase64`) reads slideSize, theme, speaker notes, and chart data!
  const inspected = await inspectSlideBase64(dollarDeck.base64);
  assert.equal(inspected.slideSize.aspectRatio, "16:9");
  assert.equal(inspected.slideSize.widthPt, 960);
  assert.equal(inspected.slideSize.heightPt, 540);
  assert.ok(inspected.theme && inspected.theme.colors.accent1);
  assert.match(inspected.notes, /Revenue hit \$10M & grew 42% YoY/);
  assert.equal(inspected.charts.length, 1);
  assert.equal(inspected.charts[0].type, "bar");
  assert.equal(inspected.charts[0].title, "Quarterly ARR");
  assert.deepEqual(inspected.charts[0].categories, ["Q1", "Q2", "Q3"]);
  assert.deepEqual(inspected.charts[0].series[0].values, [12, 18, 25]);

  // 5. P0-2 + Stage 0 Live Office.js actions (recursive grouped-shape edit, get_deck_badge, get_selection, get_slide_image, zorder, style, format_text_range, add_line, add_image, duplicate, apply_layout)
  const savedWindow = globalThis.window;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-stage0-test-"));
  const imgFile = path.join(tmpDir, "tiny.png");
  fs.writeFileSync(imgFile, Buffer.from(PNG_RAW_B64, "base64"));
  const stateFile = path.join(tmpDir, "bridge.json");
  process.env.POWERPOINT_LIVE_STATE_FILE = stateFile;

  try {
    let zOrderCalls = [];
    let appliedLayout = null;
    let addedLines = [];
    const subRange = { text: "Bold", font: { bold: false, color: "#000000" }, paragraphFormat: { horizontalAlignment: "Left", bulletFormat: { visible: false } } };
    const groupedChild = {
      id: "sh_in_grp",
      name: "GroupedLabel",
      type: "GeometricShape",
      left: 120, top: 140, width: 200, height: 40,
      fill: { color: null, transparency: 0, setSolidColor(c) { this.color = c; }, clear() { this.color = "CLEARED"; } },
      lineFormat: { visible: false, color: null, weight: 0, dashStyle: null, transparency: 0 },
      textFrame: {
        hasText: true,
        verticalAlignment: "Top",
        load() {},
        textRange: {
          text: "Hello Bold World",
          font: { bold: false, color: "#111111" },
          paragraphFormat: { horizontalAlignment: "Left", bulletFormat: { visible: false } },
          load() {},
          getSubstring(start, len) { subRange._slice = [start, len]; return subRange; },
        },
      },
      setZOrder(pos) { zOrderCalls.push(pos); },
      load() {},
    };
    const groupedTableCell = { text: "OldCell", isNullObject: false, load() {} };
    const groupedTable = {
      id: "sh_grp_tbl",
      name: "NestedTable",
      type: "Table",
      getTable: () => ({ rowCount: 1, columnCount: 1, load() {}, getCellOrNullObject: () => groupedTableCell }),
    };
    const outerGroup = {
      id: "grp_root",
      name: "CardGroup",
      type: "Group",
      group: { shapes: { load() {}, items: [groupedChild, groupedTable] }, ungroup() {} },
    };

    const slidesList = [
      {
        id: "s1",
        shapes: {
          load() {},
          items: [outerGroup],
          addLine(type, opts) {
            const lineSh = { id: "ln_1", name: "Connector 1", type: "Line", lineFormat: {}, load() {} };
            addedLines.push({ type, opts, lineSh });
            this.items.push(lineSh);
            return lineSh;
          },
        },
        getImageAsBase64: () => ({ value: PNG_RAW_B64 }),
        exportAsBase64: () => ({ value: dollarDeck.base64 }),
        applyLayout(l) { appliedLayout = l.id; },
        moveTo() {},
        delete() {},
      },
    ];

    globalThis.window = {
      Office: {
        CoercionType: { Image: "image" },
        AsyncResultStatus: { Succeeded: "succeeded" },
        context: {
          host: "PowerPoint",
          requirements: { isSetSupported: () => true },
          document: {
            setSelectedDataAsync(data, opts, cb) {
              slidesList[0].shapes.items.push({ id: "img_new", name: "InsertedImg", type: "Image", left: opts.imageLeft || 10, top: opts.imageTop || 20, width: opts.imageWidth || 100, height: opts.imageHeight || 80 });
              cb({ status: "succeeded" });
            },
          },
        },
      },
      PowerPoint: {
        ShapeType: { table: "Table", group: "Group" },
        async run(cb) {
          return cb({
            presentation: {
              slides: {
                load() {},
                get items() { return slidesList; },
                add() {},
              },
              slideMasters: {
                load() {},
                items: [{ id: "m1", name: "Corp", layouts: { load() {}, items: [{ id: "lay_hero", name: "Hero Layout" }] } }],
              },
              getSelectedSlides: () => ({ load() {}, items: [slidesList[0]] }),
              getSelectedShapes: () => ({ load() {}, items: [groupedChild] }),
              getSelectedTextRangeOrNullObject: () => ({ load() {}, isNullObject: false, text: "Bold" }),
              setSelectedSlides() {},
              insertSlidesFromBase64() {
                slidesList.push({ id: "s_dup", shapes: { load() {}, items: [] } });
              },
            },
            async sync() {},
          });
        },
      },
    };

    // P0-2: Mutate text, style, z-order, AND table cell INSIDE a Group shape!
    const fmtRes = await executeOfficeAction("format_text_range", {
      shapeId: "sh_in_grp",
      start: 6,
      length: 4,
      bold: true,
      color: "#D68438",
      horizontalAlignment: "center",
      verticalAlignment: "middle",
      bulletVisible: true,
    });
    assert.deepEqual(fmtRes.range, { start: 6, length: 4 });
    assert.deepEqual(subRange._slice, [6, 4]);
    assert.equal(subRange.font.bold, true);
    assert.equal(subRange.font.color, "#D68438");
    assert.equal(groupedChild.textFrame.verticalAlignment, "Middle");

    await executeOfficeAction("update_shape_style", {
      shapeId: "sh_in_grp",
      fillColor: "#151517",
      fillTransparency: 20,
      lineColor: "#5A4B3C",
      lineWeight: 1.5,
      lineDashStyle: "dash",
      rotation: 90,
    });
    assert.equal(groupedChild.fill.color, "#151517");
    assert.equal(groupedChild.fill.transparency, 0.2);
    assert.equal(groupedChild.lineFormat.dashStyle, "Dash");
    assert.equal(groupedChild.rotation, 90);

    await executeOfficeAction("set_shape_zorder", { shapeId: "sh_in_grp", position: "bringToFront" });
    assert.deepEqual(zOrderCalls, ["BringToFront"]);

    const grpTblUpd = await executeOfficeAction("update_table_cells", { shapeId: "sh_grp_tbl", updates: [{ row: 0, col: 0, text: "NewGroupedVal" }] });
    assert.equal(grpTblUpd.updatedCount, 1);
    assert.equal(groupedTableCell.text, "NewGroupedVal");

    // Stage 0: get_deck_badge, get_selection, add_line, add_image, duplicate, apply_layout, move validation
    const badge = await executeOfficeAction("get_deck_badge", {});
    assert.equal(badge.slideCount, 1);
    assert.equal(badge.selectedShapeCount, 1);

    const sel = await executeOfficeAction("get_selection", {});
    assert.equal(sel.selectedShapes[0].shapeId, "sh_in_grp");
    assert.equal(sel.selectedText, "Bold");

    const ln = await executeOfficeAction("add_line", { left: 10, top: 20, width: 200, height: 0, lineColor: "#E09E56", lineWeight: 1.5, lineDashStyle: "dot" });
    assert.equal(ln.shapeId, "ln_1");
    assert.equal(addedLines[0].lineSh.lineFormat.dashStyle, "RoundDot");

    const imgAdded = await executeOfficeAction("add_image", { base64: PNG_RAW_B64, left: 40, top: 50, width: 300, height: 200 });
    assert.equal(imgAdded.shapeId, "img_new");

    const dup = await executeOfficeAction("manage_slide", { operation: "duplicate", slideId: "s1" });
    assert.equal(dup.duplicatedSlideId, "s_dup");

    const lay = await executeOfficeAction("manage_slide", { operation: "apply_layout", slideId: "s1", layoutId: "lay_hero" });
    assert.equal(appliedLayout, "lay_hero");
    assert.equal(lay.layoutName, "Hero Layout");

    // P1-5: move rejects missing/invalid targetIndex instead of moving silently to slide 1
    await assert.rejects(() => executeOfficeAction("manage_slide", { operation: "move", slideId: "s1" }), /requires integer targetIndex/i);

    // 6. Full MCP multimodal `ppt_get_slide_image` + `ppt_inspect_slide_ooxml` + `ppt_add_image(path)` roundtrip through real Bridge & mcp-server.mjs!
    const pki = generateLocalPkiPem(365);
    const bridge = new PowerPointLiveBridge({ httpsPort: 0, controlPort: 0, autoStartAcp: false, tls: { cert: pki.cert, key: pki.key, ca: pki.ca } });
    const st = await bridge.start();
    const ws = new WebSocket(`${st.httpsUrl.replace("https:", "wss:")}/ws?token=${bridge.uiSessionToken}`, {
      headers: { Origin: st.httpsUrl },
      rejectUnauthorized: false,
    });
    await new Promise((r) => ws.on("open", r));
    ws.send(JSON.stringify({ type: "office:hello", hostInfo: { hostedInPowerPoint: true, host: "PowerPoint" } }));
    ws.on("message", async (raw) => {
      const m = JSON.parse(raw.toString("utf8"));
      if (m.type !== "office:request") return;
      try {
        const res = await executeOfficeAction(m.action, m.params || {});
        ws.send(JSON.stringify({ type: "office:response", rpcId: m.rpcId, ok: true, result: res }));
      } catch (e) {
        ws.send(JSON.stringify({ type: "office:response", rpcId: m.rpcId, ok: false, error: e.message }));
      }
    });
    await new Promise((r) => setTimeout(r, 60));

    const mcp = spawn(process.execPath, [path.join(ROOT_DIR, "plugin/scripts/mcp-server.mjs")], {
      stdio: ["pipe", "pipe", "pipe"],
      env: { ...process.env, POWERPOINT_LIVE_STATE_FILE: stateFile },
    });
    const mcpResponses = new Map();
    let mcpBuf = "";
    mcp.stdout.on("data", (d) => {
      mcpBuf += d.toString("utf8");
      let i;
      while ((i = mcpBuf.indexOf("\n")) !== -1) {
        const line = mcpBuf.slice(0, i).trim();
        mcpBuf = mcpBuf.slice(i + 1);
        if (!line) continue;
        const msg = JSON.parse(line);
        if (msg.id !== undefined) mcpResponses.set(msg.id, msg);
      }
    });
    const callMcp = (id, method, params) => {
      mcp.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method, params }) + "\n");
      return new Promise((resolve, reject) => {
        const t0 = Date.now();
        const tick = () => mcpResponses.has(id) ? resolve(mcpResponses.get(id)) : (Date.now() - t0 > 15000 ? reject(new Error("MCP timeout")) : setTimeout(tick, 15));
        tick();
      });
    };

    try {
      await callMcp(1, "initialize", { protocolVersion: "2025-03-26" });
      const shot = await callMcp(2, "tools/call", { name: "ppt_get_slide_image", arguments: { slideIndex: 1, height: 720 } });
      assert.equal(shot.result.isError, false);
      assert.equal(shot.result.content[0].type, "image");
      assert.equal(shot.result.content[0].mimeType, "image/png");
      assert.equal(shot.result.content[0].data, PNG_RAW_B64);

      const ooxml = await callMcp(3, "tools/call", { name: "ppt_inspect_slide_ooxml", arguments: { slideIndex: 1 } });
      assert.equal(ooxml.result.isError, false);
      const ooxmlData = JSON.parse(ooxml.result.content[0].text);
      assert.equal(ooxmlData.slideSize.aspectRatio, "16:9");
      assert.equal(ooxmlData.charts[0].title, "Quarterly ARR");

      const pathImg = await callMcp(4, "tools/call", { name: "ppt_add_image", arguments: { slideIndex: 1, path: imgFile, left: 20, top: 30 } });
      assert.equal(pathImg.result.isError, false);
      assert.equal(JSON.parse(pathImg.result.content[0].text).created, true);
    } finally {
      mcp.stdin.end();
      await new Promise((r) => mcp.once("exit", r));
      ws.close();
      await bridge.stop();
    }
  } finally {
    globalThis.window = savedWindow;
    delete process.env.POWERPOINT_LIVE_STATE_FILE;
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Property O: Codex-style prompt queue invariants (FIFO default, recall/edit, delete, immediate steer, stop preservation across 200 sequences)", () => {
  // 1. Concrete lifecycle checks
  const q = createPromptQueue();
  assert.equal(q.enqueue("   "), null);
  const a = q.enqueue("First queued");
  const b = q.enqueue("Second queued");
  const c = q.enqueue("Third queued");
  assert.deepEqual(q.snapshot().items.map((x) => x.text), ["First queued", "Second queued", "Third queued"]);

  // Recall middle item with existing draft preserves both
  const rec = q.recall(b.id, "my draft");
  assert.equal(rec.item.id, b.id);
  assert.equal(rec.nextDraft, "Second queued\nmy draft");
  assert.deepEqual(q.snapshot().items.map((x) => x.id), [a.id, c.id]);

  // ArrowUp recallLast on empty draft
  const recLast = q.recallLast("");
  assert.equal(recLast.nextDraft, "Third queued");
  assert.deepEqual(q.snapshot().items.map((x) => x.id), [a.id]);

  // Immediate steer jumps ahead of FIFO and consumes even when allowAutoDrain=false
  const d = q.enqueue("Urgent steer");
  q.requestImmediate(d.id);
  assert.equal(q.hasSteerPending(), true);
  const steered = q.consumeNext({ allowAutoDrain: false });
  assert.equal(steered.item.text, "Urgent steer");
  assert.equal(steered.immediate, true);
  assert.equal(q.hasSteerPending(), false);

  // Stop (allowAutoDrain=false) preserves remaining FIFO items
  assert.equal(q.consumeNext({ allowAutoDrain: false }), null);
  assert.equal(q.snapshot().items.length, 1);

  // Normal turn_end (allowAutoDrain=true) drains FIFO cleanly
  const next = q.consumeNext({ allowAutoDrain: true });
  assert.equal(next.item.text, "First queued");
  assert.equal(next.immediate, false);
  assert.equal(q.snapshot().items.length, 0);

  // Delete removes exact target without touching siblings
  const x1 = q.enqueue("Keep 1");
  const x2 = q.enqueue("Drop 2");
  const x3 = q.enqueue("Keep 3");
  assert.equal(q.remove(x2.id).text, "Drop 2");
  assert.deepEqual(q.snapshot().items.map((x) => x.id), [x1.id, x3.id]);

  // 2. Randomized property fuzzing (200 sequences x 25 ops = 5,000 transitions)
  let seed = 0x51a7beef;
  const rnd = () => ((seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0) / 0x100000000);
  for (let trial = 0; trial < 200; trial++) {
    const pq = createPromptQueue();
    let expectedCount = 0;
    for (let step = 0; step < 25; step++) {
      const snap = pq.snapshot();
      const op = Math.floor(rnd() * 6);
      if (op === 0 || (snap.items.length === 0 && !snap.steerPending)) {
        pq.enqueue(`msg_${trial}_${step}`);
        expectedCount++;
      } else if (op === 1 && snap.items.length > 0) {
        const pick = snap.items[Math.floor(rnd() * snap.items.length)];
        const out = pq.recall(pick.id, "draft");
        assert.ok(out && out.nextDraft.includes(pick.text));
        expectedCount--;
      } else if (op === 2 && snap.items.length > 0) {
        const pick = snap.items[Math.floor(rnd() * snap.items.length)];
        assert.ok(pq.remove(pick.id));
        expectedCount--;
      } else if (op === 3 && snap.items.length > 0) {
        const pick = snap.items[Math.floor(rnd() * snap.items.length)];
        assert.ok(pq.requestImmediate(pick.id));
        // Total count (items + steerPending) stays invariant!
      } else if (op === 4) {
        const allow = rnd() > 0.35;
        const hadSteer = pq.hasSteerPending();
        const res = pq.consumeNext({ allowAutoDrain: allow });
        if (hadSteer) {
          assert.ok(res && res.immediate === true);
          expectedCount--;
        } else if (allow && snap.items.length > 0) {
          assert.ok(res && res.immediate === false && res.item.id === snap.items[0].id);
          expectedCount--;
        } else {
          assert.equal(res, null);
        }
      } else if (op === 5) {
        pq.clear();
        expectedCount = 0;
      }
      const after = pq.snapshot();
      assert.equal(after.items.length + (after.steerPending ? 1 : 0), expectedCount);
      const ids = [...after.items.map((i) => i.id), ...(after.steerPending ? [after.steerPending.id] : [])];
      assert.equal(ids.length, new Set(ids).size, "Queue IDs must stay unique");
    }
  }
});

test("Property P: OS-aware CJK font patching prevents [?] tofu & cloud-font delay on both macOS and Windows", async () => {
  // 1. macOS host: default Segoe UI & Win-only Microsoft YaHei -> <a:ea typeface="PingFang SC"/> + lang="zh-CN", theme Hans = PingFang SC
  const macDeck = await buildSlidesBase64({
    hostPlatform: "Mac",
    slides: [
      {
        title: "2026 年度产品汇报",
        bullets: ["支持原生表格与图表"],
        elements: [
          {
            kind: "text",
            x: 1, y: 5, w: 6, h: 0.6,
            paragraphs: [{ runs: [{ text: "微软雅黑跨平台测试", fontFace: "Microsoft YaHei", fontSize: 14, color: "222222" }] }],
          },
        ],
      },
    ],
  });
  const macZip = await JSZip.loadAsync(Buffer.from(macDeck.base64, "base64"));
  const macSlide = await macZip.file("ppt/slides/slide1.xml").async("string");
  const macTheme = await macZip.file("ppt/theme/theme1.xml").async("string");
  assert.match(macSlide, /lang="zh-CN"[\s\S]*?<a:latin typeface="Segoe UI"[\s\S]*?<a:ea typeface="PingFang SC"\/>[\s\S]*?年度产品汇报/);
  assert.match(macSlide, /<a:ea typeface="PingFang SC"\/>[\s\S]*?微软雅黑跨平台测试/);
  assert.doesNotMatch(macSlide, /<a:ea typeface="Segoe UI"/);
  assert.doesNotMatch(macTheme, /等线/);
  assert.match(macTheme, /script="Hans" typeface="PingFang SC"/);

  // 2. Windows host (O365BusinessRetail en-US): default Segoe UI & Mac-only PingFang SC -> <a:ea typeface="Microsoft YaHei"/> + lang="zh-CN"
  const winDeck = await buildSlidesBase64({
    hostPlatform: "PC",
    slides: [
      {
        title: "架构演进与路线总览",
        elements: [
          {
            kind: "text",
            x: 1, y: 5, w: 6, h: 0.6,
            paragraphs: [{ runs: [{ text: "苹方跨平台测试", fontFace: "PingFang SC", fontSize: 14, color: "222222" }] }],
          },
        ],
      },
    ],
  });
  const winZip = await JSZip.loadAsync(Buffer.from(winDeck.base64, "base64"));
  const winSlide = await winZip.file("ppt/slides/slide1.xml").async("string");
  const winTheme = await winZip.file("ppt/theme/theme1.xml").async("string");
  assert.match(winSlide, /lang="zh-CN"[\s\S]*?<a:ea typeface="Microsoft YaHei"\/>[\s\S]*?架构演进/);
  assert.match(winSlide, /<a:ea typeface="Microsoft YaHei"\/>[\s\S]*?苹方跨平台测试/);
  assert.doesNotMatch(winSlide, /<a:ea typeface="PingFang SC"/);
  assert.doesNotMatch(winTheme, /等线/);
  assert.match(winTheme, /script="Hans" typeface="Microsoft YaHei"/);
});

test("Property Q: Scoped PowerPoint MCP auto-approval matches all 23 ppt_* tools (including live agy acp payloads) & strictly rejects shell/file/other-MCP calls", () => {
  assert.equal(PPT_MCP_TOOLS.size, 23);

  // 1. Live Google `agy acp` format (`name: "call_mcp_tool"`, `kind: "execute"`, `title: "MCP Tool ppt_..."`, `rawInput: { ServerName, ToolName }`)
  for (const tool of PPT_MCP_TOOLS) {
    assert.equal(
      isPowerPointMcpToolCall({
        name: "call_mcp_tool",
        kind: "execute",
        title: `MCP Tool ${tool}`,
        rawInput: { ServerName: "powerpoint-live_office", ToolName: tool, Arguments: { slideIndex: 1 } },
      }),
      true,
      `Expected live agy acp payload for ${tool} to match`
    );
    // Title-only fallback (without rawInput)
    assert.equal(isPowerPointMcpToolCall({ kind: "execute", title: `MCP Tool ${tool}` }), true);
    assert.equal(isPowerPointMcpToolCall({ title: `MCP tools: powerpoint-live_office:${tool}` }), true);
    assert.equal(isPowerPointMcpToolCall({ toolName: `mcp__powerpoint-live__${tool}` }), true);
    assert.equal(isPowerPointMcpToolCall({ name: `powerpoint-live_office__${tool}` }), true);
  }

  // 2. External ACP formats with parens / slash / dot separators
  assert.equal(isPowerPointMcpToolCall({ title: "Call MCP tool powerpoint-live_office/ppt_insert_rich_slides(slides=2)" }), true);
  assert.equal(isPowerPointMcpToolCall({ args: { serverName: "powerpoint-live", toolName: "ppt_read_table" } }), true);

  // 3. STRICT rejection of shell commands, file edits, command-injection disguises, and non-PPT MCP servers
  const rejected = [
    null,
    undefined,
    {},
    { name: "run_command", kind: "execute", title: "Run echo ppt_get_status", rawInput: { CommandLine: "echo ppt_get_status" } },
    { name: "run_command", kind: "execute", title: "MCP Tool ppt_get_status", rawInput: { CommandLine: "rm -rf /" } },
    { name: "bash", kind: "execute", title: "ppt_get_status", rawInput: { command: "ppt_get_status" } },
    { kind: "execute", title: "Run echo ppt_insert_rich_slides" },
    { kind: "execute", title: "MCP Tool echo ppt_get_status" },
    { name: "write_file", kind: "edit", title: "Write ppt_get_status.js", rawInput: { Path: "/tmp/ppt_get_status.js" } },
    { name: "edit_file", kind: "edit", title: "Edit ppt_add_shape", rawInput: { file_path: "ppt_add_shape.js" } },
    { name: "call_mcp_tool", kind: "execute", title: "MCP Tool delete_db", rawInput: { ServerName: "other-server", ToolName: "delete_db" } },
    // Spoofed tool name on a foreign MCP server MUST be rejected
    { name: "call_mcp_tool", kind: "execute", title: "MCP Tool ppt_get_status", rawInput: { ServerName: "evil-server", ToolName: "ppt_get_status" } },
    // Unknown tool even on our server name MUST be rejected
    { name: "call_mcp_tool", kind: "execute", title: "MCP Tool ppt_exec_shell", rawInput: { ServerName: "powerpoint-live_office", ToolName: "ppt_exec_shell" } },
    { title: "MCP tools: other-server:ppt_get_status" },
  ];
  for (const bad of rejected) {
    assert.equal(isPowerPointMcpToolCall(bad), false, `Expected strict rejection for: ${JSON.stringify(bad)}`);
  }

  // 4. `pickAllowOptionId` selects official ACP `allow_always` / `allow_once` cleanly
  const acpOpts = [
    { optionId: "allow_once", name: "Allow once", kind: "allow_once" },
    { optionId: "allow_always", name: "Always allow", kind: "allow_always" },
    { optionId: "reject_once", name: "Reject", kind: "reject_once" },
  ];
  assert.equal(pickAllowOptionId(acpOpts, { preferAlways: true }), "allow_always");
  assert.equal(pickAllowOptionId(acpOpts, { preferAlways: false }), "allow_once");
  assert.equal(pickAllowOptionId([{ optionId: "allow_once", kind: "allow_once" }], { preferAlways: true }), "allow_once");
  assert.equal(pickAllowOptionId([], { preferAlways: true }), "allow_once");

  // 5. Full permission matrix: default (ask all) vs PPT-only vs Turbo (allow all)
  assert.equal(TURBO_MODE_VALUE, "__turbo__");
  const pptCall = { name: "call_mcp_tool", kind: "execute", title: "MCP Tool ppt_insert_rich_slides", rawInput: { ServerName: "powerpoint-live_office", ToolName: "ppt_insert_rich_slides" } };
  const shellCall = { name: "run_command", kind: "execute", title: "Run npm test", rawInput: { CommandLine: "npm test" } };
  const otherMcp = { name: "call_mcp_tool", kind: "execute", title: "MCP Tool fetch", rawInput: { ServerName: "browser", ToolName: "fetch" } };

  // Default (both off): always prompts
  assert.equal(shouldAutoApprovePermission(pptCall, {}), false);
  assert.equal(shouldAutoApprovePermission(shellCall, {}), false);
  assert.equal(shouldAutoApprovePermission(otherMcp, {}), false);

  // Scoped PPT-only mode: approves ONLY our 23 ppt_* tools
  assert.equal(shouldAutoApprovePermission(pptCall, { trustPptTools: true, turboMode: false }), true);
  assert.equal(shouldAutoApprovePermission(shellCall, { trustPptTools: true, turboMode: false }), false);
  assert.equal(shouldAutoApprovePermission(otherMcp, { trustPptTools: true, turboMode: false }), false);

  // Explicit user-enabled Turbo mode: approves all ACP permission requests
  assert.equal(shouldAutoApprovePermission(pptCall, { trustPptTools: false, turboMode: true }), true);
  assert.equal(shouldAutoApprovePermission(shellCall, { trustPptTools: false, turboMode: true }), true);
  assert.equal(shouldAutoApprovePermission(otherMcp, { trustPptTools: false, turboMode: true }), true);
});

test("Property R: Zero-setup conversational Skill Mods catalog, toggle ON/OFF isolation, and deterministic trigger injection", () => {
  const catalog = loadSkillModsCatalog();
  assert.deepEqual(
    catalog.map((m) => m.id).sort(),
    ["design-skill", "motion-craft-studio", "post-completion-audit", "tudoujie"]
  );
  for (const mod of catalog) {
    assert.ok(fs.existsSync(mod.skillPath), `Expected SKILL.md to exist at ${mod.skillPath}`);
  }

  // 1. Default (enabledIds=null): all 4 enabled for zero-setup conversational triggering
  const def = resolveActiveSkillMods(catalog, null);
  assert.equal(def.enabled.length, 4);
  assert.equal(def.disabled.length, 0);

  // 2. User says "使用设计skill优化这一页" -> deterministically triggers design-skill with PPT adaptation & SKILL.md path
  const trig = detectTriggeredSkillMods("请帮我使用设计skill优化这一页", def.enabled);
  assert.deepEqual(trig.map((m) => m.id), ["design-skill"]);
  const blockOn = buildSkillModsPromptBlock("请帮我使用设计skill优化这一页", catalog, ["design-skill", "tudoujie"]);
  assert.match(blockOn, /TRIGGERED IN THIS MESSAGE/);
  assert.match(blockOn, /\*\*design-skill\*\*/);
  assert.match(blockOn, /PowerPoint adaptation:/);
  assert.match(blockOn, /Disabled Skill Mods.*motion-craft-studio.*post-completion-audit/);

  // 3. Toggling design-skill OFF completely blocks triggering even if user mentions "设计skill"
  const blockOff = buildSkillModsPromptBlock("使用设计skill", catalog, ["tudoujie"]);
  assert.doesNotMatch(blockOff, /TRIGGERED IN THIS MESSAGE/);
  assert.doesNotMatch(blockOff, /\*\*design-skill\*\*/);
  assert.match(blockOff, /Disabled Skill Mods.*design-skill/);

  // 4. All OFF (`[]`) disables every mod cleanly
  const blockNone = buildSkillModsPromptBlock("使用设计skill和土豆姐skill", catalog, []);
  assert.match(blockNone, /All optional Skill Mods are currently DISABLED/);
  assert.doesNotMatch(blockNone, /TRIGGERED IN THIS MESSAGE/);
});

test("Property S: Multi-Deck concurrent sessions isolate ACP streams, route /rpc strictly by clientId, and reject disconnected deck targets", async () => {
  const { EventEmitter } = await import("node:events");
  const pki = generateLocalPkiPem(365);
  const spawnedAcps = [];

  const acpFactory = (opts) => {
    const ev = new EventEmitter();
    ev.env = opts.env || {};
    ev.isMcpOnly = false;
    ev.initialized = false;
    ev.prompts = [];
    ev.stopped = false;
    ev.backendSpec = { mode: "agy", label: "MockACP" };
    ev.getStatus = () => ({ backendMode: "agy", backendLabel: "MockACP", initialized: ev.initialized, activeTurn: false, configOptions: [] });
    ev.start = async () => { ev.initialized = true; ev.emit("session_ready", ev.getStatus()); return ev.getStatus(); };
    ev.stop = async () => { ev.stopped = true; };
    ev.prompt = async (blocks) => {
      ev.prompts.push(blocks[0]?.text || "");
      ev.emit("turn_start", { sessionId: "s" });
      ev.emit("message_delta", { sessionId: "s", text: `Reply from ${ev.env.PPT_LIVE_CLIENT_ID}` });
      ev.emit("turn_end", { sessionId: "s" });
    };
    ev.cancelTurn = () => {};
    ev.setConfigOption = async () => [];
    ev.respondPermission = () => true;
    spawnedAcps.push(ev);
    return ev;
  };

  const bridge = new PowerPointLiveBridge({ httpsPort: 0, controlPort: 0, tls: pki, autoStartAcp: true, acpFactory, sessionGraceMs: 0 });
  const st = await bridge.start();
  const origin = `https://localhost:${bridge.httpsPort}`;

  const connectDeck = (paneId, title) =>
    new Promise((resolve, reject) => {
      const ws = new WebSocket(`wss://localhost:${bridge.httpsPort}/ws?token=${bridge.uiSessionToken}&paneId=${paneId}`, {
        headers: { Origin: origin },
        rejectUnauthorized: false,
      });
      const inbox = [];
      const rpcCalls = [];
      ws.on("message", (raw) => {
        const m = JSON.parse(raw.toString("utf8"));
        inbox.push(m);
        if (m.type === "office:request") {
          rpcCalls.push(m);
          ws.send(JSON.stringify({ type: "office:response", rpcId: m.rpcId, ok: true, result: { deck: paneId, action: m.action } }));
        }
      });
      ws.once("open", () => {
        ws.send(JSON.stringify({ type: "office:hello", hostInfo: { hostedInPowerPoint: true, platform: "Mac" }, deckTitle: title }));
        setTimeout(() => resolve({ ws, inbox, rpcCalls }), 40);
      });
      ws.once("error", reject);
    });

  const postRpc = async (body, headers = {}) => {
    const r = await fetch(`${st.controlUrl}/rpc`, {
      method: "POST",
      headers: { "Content-Type": "application/json", Authorization: `Bearer ${st.token}`, ...headers },
      body: JSON.stringify(body),
    });
    return { status: r.status, json: await r.json() };
  };

  try {
    const deckA = await connectDeck("pane_deck_A", "Deck Alpha");
    const deckB = await connectDeck("pane_deck_B", "Deck Beta");

    // 1. Both decks got separate isolated ACP instances bound to their own paneId
    const deckAAcp = spawnedAcps.find((a) => a.env.PPT_LIVE_CLIENT_ID === "pane_deck_A");
    const deckBAcp = spawnedAcps.find((a) => a.env.PPT_LIVE_CLIENT_ID === "pane_deck_B");
    assert.ok(deckAAcp && deckBAcp && deckAAcp !== deckBAcp, "Each open PowerPoint deck must get its own isolated ACP worker");

    // 2. Sending concurrent chat prompts on Deck A & Deck B never leaks deltas across decks
    deckA.ws.send(JSON.stringify({ type: "chat:send", text: "使用设计skill优化 Deck A", enabledMods: ["design-skill"] }));
    deckB.ws.send(JSON.stringify({ type: "chat:send", text: "普通修改 Deck B", enabledMods: [] }));
    await new Promise((r) => setTimeout(r, 60));

    const aDeltas = deckA.inbox.filter((m) => m.type === "chat:delta").map((m) => m.text);
    const bDeltas = deckB.inbox.filter((m) => m.type === "chat:delta").map((m) => m.text);
    assert.deepEqual(aDeltas, ["Reply from pane_deck_A"]);
    assert.deepEqual(bDeltas, ["Reply from pane_deck_B"]);
    assert.match(deckAAcp.prompts[0], /\*\*design-skill\*\*/);
    assert.match(deckBAcp.prompts[0], /All optional Skill Mods are currently DISABLED/);

    // 3. /rpc with explicit clientId routes strictly to that deck (never cross-contaminating)
    const [rA, rB] = await Promise.all([
      postRpc({ action: "get_deck_overview", params: {}, meta: { clientId: "pane_deck_A" } }),
      postRpc({ action: "get_deck_overview", params: {}, meta: { clientId: "pane_deck_B" } }),
    ]);
    assert.equal(rA.status, 200);
    assert.equal(rB.status, 200);
    assert.equal(rA.json.result.deck, "pane_deck_A");
    assert.equal(rB.json.result.deck, "pane_deck_B");

    // 4. get_status lists BOTH connectedDecks cleanly
    const stRes = await postRpc({ action: "get_status", params: {} });
    assert.equal(stRes.json.result.connectedDecks.length, 2);

    // 5. Closing Deck A rejects explicit Deck A RPC cleanly instead of silently mutating Deck B!
    deckA.ws.close();
    await new Promise((r) => setTimeout(r, 50));
    const afterClose = await postRpc({ action: "get_deck_overview", params: {}, meta: { clientId: "pane_deck_A" } });
    assert.equal(afterClose.status, 500);
    assert.match(afterClose.json.error, /disconnected/i);
    assert.equal(deckAAcp.stopped, true);
    assert.equal(deckBAcp.stopped, false);

    deckB.ws.close();
  } finally {
    await bridge.stop();
  }
});

test("Property T: Multi-Slide parallel workers enforce slide-lock guardrail, honor maxParallelWorkers cap, and serialize per-deck Office.js RPCs", async () => {
  // 1. Pure enforceSlideLock invariants
  assert.equal(enforceSlideLock("get_slide_detail", { slideId: "other_slide" }, "slide_2").allowed, true);
  const pinned = enforceSlideLock("update_shape_text", { slideIndex: 99, shapeId: "sh1", text: "ok" }, "slide_2");
  assert.equal(pinned.allowed, true);
  assert.equal(pinned.params.slideId, "slide_2");
  assert.equal(pinned.params.slideIndex, undefined);
  assert.equal(enforceSlideLock("update_shape_text", { slideId: "slide_5", shapeId: "sh1", text: "bad" }, "slide_2").allowed, false);
  assert.equal(enforceSlideLock("manage_slide", { operation: "delete", slideId: "slide_2" }, "slide_2").allowed, false);
  assert.equal(enforceSlideLock("manage_slide", { operation: "apply_layout", slideId: "slide_2", layoutId: "L1" }, "slide_2").allowed, true);
  assert.equal(enforceSlideLock("insert_rich_slides", { replaceSlideId: "slide_2", slides: [{}] }, "slide_2").allowed, true);
  assert.equal(enforceSlideLock("insert_rich_slides", { replaceSlideId: "slide_9", slides: [{}] }, "slide_2").allowed, false);
  assert.equal(enforceSlideLock("insert_rich_slides", { insertAtStart: true, slides: [{}] }, "slide_2").allowed, false);

  // 2. Live Bridge parallel worker pool concurrency cap (maxParallelWorkers=2 for 3 slides) + HTTP 403 slide-lock enforcement + serialized RPC
  const { EventEmitter } = await import("node:events");
  const pki = generateLocalPkiPem(365);
  let activePromptCount = 0;
  let maxObservedConcurrent = 0;
  const slideResolvers = [];

  const acpFactory = (opts) => {
    const ev = new EventEmitter();
    ev.env = opts.env || {};
    ev.isMcpOnly = false;
    ev.initialized = false;
    ev.backendSpec = { mode: "agy", label: "MockACP" };
    ev.getStatus = () => ({ backendMode: "agy", backendLabel: "MockACP", initialized: ev.initialized, activeTurn: false, configOptions: [] });
    ev.start = async () => { ev.initialized = true; ev.emit("session_ready", ev.getStatus()); return ev.getStatus(); };
    ev.stop = async () => {};
    ev.setConfigOption = async () => [];
    ev.respondPermission = () => true;
    ev.cancelTurn = () => {};
    ev.prompt = async () => {
      if (ev.env.PPT_LIVE_WORKER_ID && ev.env.PPT_LIVE_WORKER_ID !== "main") {
        activePromptCount++;
        maxObservedConcurrent = Math.max(maxObservedConcurrent, activePromptCount);
        ev.emit("turn_start", { sessionId: "s" });
        await new Promise((r) => slideResolvers.push(() => { activePromptCount--; r(); }));
        ev.emit("message_delta", { sessionId: "s", text: `Done ${ev.env.PPT_LIVE_LOCK_SLIDE_ID}` });
        ev.emit("turn_end", { sessionId: "s" });
      }
    };
    return ev;
  };

  const bridge = new PowerPointLiveBridge({ httpsPort: 0, controlPort: 0, tls: pki, autoStartAcp: true, acpFactory, maxParallelWorkers: 2, sessionGraceMs: 0 });
  const st = await bridge.start();
  const origin = `https://localhost:${bridge.httpsPort}`;

  let inFlightOffice = 0;
  let maxConcurrentOffice = 0;
  const ws = new WebSocket(`wss://localhost:${bridge.httpsPort}/ws?token=${bridge.uiSessionToken}&paneId=pane_multi`, {
    headers: { Origin: origin },
    rejectUnauthorized: false,
  });
  const inbox = [];
  ws.on("message", (raw) => {
    const m = JSON.parse(raw.toString("utf8"));
    inbox.push(m);
    if (m.type === "office:request") {
      inFlightOffice++;
      maxConcurrentOffice = Math.max(maxConcurrentOffice, inFlightOffice);
      setTimeout(() => {
        inFlightOffice--;
        ws.send(JSON.stringify({ type: "office:response", rpcId: m.rpcId, ok: true, result: { echoedSlideId: m.params.slideId || null } }));
      }, 25);
    }
  });
  await new Promise((r) => ws.once("open", r));
  ws.send(JSON.stringify({ type: "office:hello", hostInfo: { hostedInPowerPoint: true, platform: "PC" }, deckTitle: "MultiSlide" }));
  await new Promise((r) => setTimeout(r, 40));

  try {
    // Spawn 3 slide workers with maxParallelWorkers=2 -> 2 start immediately, 3rd queues and runs when one finishes
    ws.send(
      JSON.stringify({
        type: "worker:spawn",
        tasks: [
          { slideId: "s_1", slideIndex: 1, slideTitle: "Cover", comment: "Polish cover" },
          { slideId: "s_2", slideIndex: 2, slideTitle: "Data", comment: "Fix table" },
          { slideId: "s_3", slideIndex: 3, slideTitle: "Summary", comment: "Add takeaways" },
        ],
      })
    );
    await new Promise((r) => setTimeout(r, 80));
    assert.equal(maxObservedConcurrent, 2, "Must respect maxParallelWorkers=2 concurrency cap");
    assert.equal(slideResolvers.length, 2, "Exactly 2 slide workers should be running initially while #3 is queued");

    // While parallel workers run, verify Bridge enforces HTTP 403 on cross-slide mutation and serializes Office.js micro-RPCs
    const rpcPost = async (body) => {
      const r = await fetch(`${st.controlUrl}/rpc`, {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: `Bearer ${st.token}` },
        body: JSON.stringify(body),
      });
      return { status: r.status, json: await r.json() };
    };
    const [badCross, ok1, ok2] = await Promise.all([
      rpcPost({ action: "update_shape_text", params: { slideId: "s_2", shapeId: "x", text: "hack" }, meta: { clientId: "pane_multi", lockSlideId: "s_1" } }),
      rpcPost({ action: "update_shape_text", params: { shapeId: "a", text: "hi" }, meta: { clientId: "pane_multi", lockSlideId: "s_1" } }),
      rpcPost({ action: "update_shape_text", params: { shapeId: "b", text: "yo" }, meta: { clientId: "pane_multi", lockSlideId: "s_2" } }),
    ]);
    assert.equal(badCross.status, 403);
    assert.equal(ok1.status, 200);
    assert.equal(ok2.status, 200);
    assert.equal(ok1.json.result.echoedSlideId, "s_1");
    assert.equal(ok2.json.result.echoedSlideId, "s_2");
    assert.equal(maxConcurrentOffice, 1, "Office.js RPCs targeting the same PowerPoint window must serialize cleanly");

    // Complete first worker -> 3rd queued worker must auto-launch!
    slideResolvers.shift()();
    await new Promise((r) => setTimeout(r, 60));
    assert.equal(slideResolvers.length, 2, "Queued slide #3 must auto-launch once a slot frees up");
    while (slideResolvers.length) slideResolvers.shift()();
    await new Promise((r) => setTimeout(r, 60));

    const doneDeltas = inbox.filter((m) => m.type === "chat:delta").map((m) => m.text).sort();
    assert.deepEqual(doneDeltas, ["Done s_1", "Done s_2", "Done s_3"]);
  } finally {
    ws.close();
    await bridge.stop();
  }
});

test("Property U: Adversarial security & lifecycle regressions (pinned clientId bypass, replaceSlideId rebind, orphan ACP children, strict get_status, atomic worker:spawn, reload permission replay)", async () => {
  const { EventEmitter } = await import("node:events");
  const { AgyAcpClient } = await import("../bridge/acp-client.mjs");

  // 1. P2-13: "去冗余" triggers tudoujie
  const catalog = loadSkillModsCatalog();
  const trig = detectTriggeredSkillMods("帮我把这页去冗余", catalog);
  assert.deepEqual(trig.map((m) => m.id), ["tudoujie"]);

  // 2. P0-4: enforceSlideLock rejects non-replace and multi-slide insert_rich_slides
  assert.equal(enforceSlideLock("insert_rich_slides", { slides: [{ title: "Extra" }] }, "s_1").allowed, false);
  assert.equal(enforceSlideLock("insert_rich_slides", { replaceSlideId: "s_1", slides: [{ title: "A" }, { title: "B" }] }, "s_1").allowed, false);
  assert.equal(enforceSlideLock("insert_rich_slides", { replaceSlideId: "s_1", slides: [{ title: "OnlyOne" }] }, "s_1").allowed, true);

  // 3. P1-5: AgyAcpClient start()+stop() and start()+start({force:true}) leak ZERO orphan child processes
  const spawnedPids = [];
  const fakeAcpScript = `
    const rl = require('readline').createInterface({ input: process.stdin });
    rl.on('line', (line) => {
      try {
        const m = JSON.parse(line);
        if (m.method === 'initialize') setTimeout(() => process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: m.id, result: { agentInfo: { name: 'mock', version: '1' } } }) + '\\n'), 40);
        else if (m.method === 'session/new') process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: m.id, result: { sessionId: 's1', configOptions: [] } }) + '\\n');
      } catch {}
    });
  `;
  const acp1 = new AgyAcpClient({ backend: "acp", acpCommand: process.execPath, acpArgs: ["-e", fakeAcpScript] });
  const p1 = acp1.start().catch(() => {});
  await new Promise((r) => setTimeout(r, 15));
  if (acp1.proc?.pid) spawnedPids.push(acp1.proc.pid);
  await acp1.stop();
  await p1;
  await new Promise((r) => setTimeout(r, 80));
  for (const pid of spawnedPids) {
    let alive = true;
    try { process.kill(pid, 0); } catch { alive = false; }
    assert.equal(alive, false, `Orphan child pid ${pid} must not survive start()+stop()`);
  }

  const acp2 = new AgyAcpClient({ backend: "acp", acpCommand: process.execPath, acpArgs: ["-e", fakeAcpScript] });
  const forcePids = [];
  const f1 = acp2.start().catch(() => {});
  await new Promise((r) => setTimeout(r, 15));
  if (acp2.proc?.pid) forcePids.push(acp2.proc.pid);
  const f2 = acp2.start({ force: true }).catch(() => {});
  await new Promise((r) => setTimeout(r, 25));
  if (acp2.proc?.pid) forcePids.push(acp2.proc.pid);
  await f2;
  await f1;
  await acp2.stop();
  await new Promise((r) => setTimeout(r, 80));
  for (const pid of new Set(forcePids)) {
    let alive = true;
    try { process.kill(pid, 0); } catch { alive = false; }
    assert.equal(alive, false, `Force-restart child pid ${pid} must not leak after stop()`);
  }

  // 4. Bridge adversarial suite: P0-1 pinned MCP clientId bypass, P0-4 replaceSlideId rebind, P1-6 queued worker guards, P1-8 reload replay, P1-9 strict get_status, P1-10 atomic worker:spawn
  const pki = generateLocalPkiPem(365);
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-adv-"));
  const stateFile = path.join(tmpDir, "bridge.json");
  const prevStateEnv = process.env.POWERPOINT_LIVE_STATE_FILE;
  process.env.POWERPOINT_LIVE_STATE_FILE = stateFile;

  const mockAcps = [];
  const acpFactory = (opts) => {
    const ev = new EventEmitter();
    ev.env = opts.env || {};
    ev.isMcpOnly = false;
    ev.initialized = false;
    ev.pendingPerms = [];
    ev.backendSpec = { mode: "agy", label: "MockACP" };
    ev.getStatus = () => ({ backendMode: "agy", backendLabel: "MockACP", initialized: ev.initialized, activeTurn: false, configOptions: [] });
    ev.getPendingPermissions = () => [...ev.pendingPerms];
    ev.start = async () => { ev.initialized = true; ev.emit("session_ready", ev.getStatus()); return ev.getStatus(); };
    ev.stop = async () => {};
    ev.setConfigOption = async () => [];
    ev.cancelTurn = () => {};
    ev.respondPermission = (reqId) => {
      const idx = ev.pendingPerms.findIndex((p) => p.requestId === String(reqId));
      if (idx === -1) return false;
      ev.pendingPerms.splice(idx, 1);
      return true;
    };
    ev.prompt = async () => {
      if (ev.env.PPT_LIVE_WORKER_ID && ev.env.PPT_LIVE_WORKER_ID !== "main") {
        ev.emit("turn_start", { sessionId: "s" });
        await new Promise(() => {}); // hold slot open for concurrency test
      }
    };
    mockAcps.push(ev);
    return ev;
  };

  const bridge = new PowerPointLiveBridge({ httpsPort: 0, controlPort: 0, tls: pki, autoStartAcp: true, acpFactory, maxParallelWorkers: 1, sessionGraceMs: 5000 });
  const st = await bridge.start();
  const origin = `https://localhost:${bridge.httpsPort}`;
  let deckBHitCount = 0;

  const connectPane = (paneId) =>
    new Promise((resolve, reject) => {
      const ws = new WebSocket(`wss://localhost:${bridge.httpsPort}/ws?token=${bridge.uiSessionToken}&paneId=${paneId}`, {
        headers: { Origin: origin },
        rejectUnauthorized: false,
      });
      const inbox = [];
      ws.on("message", (raw) => {
        const m = JSON.parse(raw.toString("utf8"));
        inbox.push(m);
        if (m.type === "office:request") {
          if (paneId === "pane_B") deckBHitCount++;
          const res = m.action === "insert_slides_base64"
            ? { inserted: true, replacedSlideId: m.params.replaceSlideId, insertedSlideIds: ["s_1_new"], totalSlideCount: 2 }
            : { ok: true, echoedSlideId: m.params.slideId || null, deck: paneId };
          ws.send(JSON.stringify({ type: "office:response", rpcId: m.rpcId, ok: true, result: res }));
        }
      });
      ws.once("open", () => {
        ws.send(JSON.stringify({ type: "office:hello", hostInfo: { hostedInPowerPoint: true, platform: "Mac" }, deckTitle: paneId }));
        setTimeout(() => resolve({ ws, inbox }), 40);
      });
      ws.once("error", reject);
    });

  try {
    const a1 = await connectPane("pane_A");
    const b1 = await connectPane("pane_B");

    // P0-1: Real mcp-server.mjs pinned to pane_A MUST refuse params.clientId="pane_B"
    const mcp = spawn(process.execPath, [path.join(ROOT_DIR, "plugin", "scripts", "mcp-server.mjs")], {
      env: { ...process.env, POWERPOINT_LIVE_STATE_FILE: stateFile, PPT_LIVE_CLIENT_ID: "pane_A" },
      stdio: ["pipe", "pipe", "pipe"],
    });
    const mcpLines = [];
    let buf = "";
    mcp.stdout.on("data", (d) => {
      buf += d.toString("utf8");
      let nl;
      while ((nl = buf.indexOf("\n")) >= 0) {
        const l = buf.slice(0, nl).trim();
        buf = buf.slice(nl + 1);
        if (l) mcpLines.push(JSON.parse(l));
      }
    });
    mcp.stdin.write(JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/call", params: { name: "ppt_manage_slide", arguments: { operation: "delete", slideIndex: 1, clientId: "pane_B" } } }) + "\n");
    await new Promise((r) => setTimeout(r, 150));
    mcp.stdin.end();
    assert.equal(mcpLines[0]?.result?.isError, true, "Pinned MCP server must reject cross-deck params.clientId override");
    assert.equal(deckBHitCount, 0, "Deck B must NEVER be touched by a pane_A-pinned MCP server");

    // P1-10: Atomic worker:spawn rejects bad 2nd task with ZERO partial leak & rejects duplicate slideId
    a1.ws.send(JSON.stringify({ type: "worker:spawn", tasks: [{ slideId: "s_1", slideIndex: 1, comment: "ok" }, { slideId: "", slideIndex: 2, comment: "bad" }] }));
    await new Promise((r) => setTimeout(r, 40));
    assert.equal(bridge.deckSessions.get("pane_A").workers.size, 1, "Failed batch worker:spawn must not leak partial workers");

    // Spawn 2 valid slide workers (maxParallelWorkers=1 -> s_1 starts, s_2 stays queued)
    a1.ws.send(JSON.stringify({ type: "worker:spawn", tasks: [{ slideId: "s_1", slideIndex: 1, comment: "r1" }, { slideId: "s_2", slideIndex: 2, comment: "r2" }] }));
    await new Promise((r) => setTimeout(r, 60));
    const sessA = bridge.deckSessions.get("pane_A");
    const slideWorkers = [...sessA.workers.values()].filter((w) => w.kind === "slide");
    assert.equal(slideWorkers.length, 2);
    const w1 = slideWorkers.find((w) => w.slideId === "s_1");
    const w2 = slideWorkers.find((w) => w.slideId === "s_2");
    assert.equal(w2.status, "queued");

    // P1-6: session:set_config on queued worker must NOT crash; duplicate slideId spawn must be rejected
    a1.ws.send(JSON.stringify({ type: "session:set_config", threadId: w2.threadId, configId: "mode", value: "auto" }));
    a1.ws.send(JSON.stringify({ type: "worker:spawn", tasks: [{ slideId: "s_1", slideIndex: 1, comment: "dup" }] }));
    await new Promise((r) => setTimeout(r, 40));
    assert.equal([...sessA.workers.values()].filter((w) => w.kind === "slide").length, 2, "Duplicate slideId worker must be rejected");
    const errs = a1.inbox.filter((m) => m.type === "chat:error").map((m) => m.message);
    assert.ok(!errs.some((e) => /Cannot read properties of null/i.test(e)), "Queued worker config update must never throw null TypeError");

    // P0-4: replaceSlideId on w1 atomically rebinds w1.slideId from s_1 -> s_1_new so follow-ups work & foreign s_2 still 403s
    const rpcPost = async (body, headers = {}) => {
      const r = await fetch(`${st.controlUrl}/rpc`, {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: `Bearer ${st.token}`, ...headers },
        body: JSON.stringify(body),
      });
      return { status: r.status, json: await r.json() };
    };
    const rep = await rpcPost({
      action: "insert_rich_slides",
      params: { replaceSlideId: "s_1", slides: [{ title: "Replaced" }] },
      meta: { clientId: "pane_A", workerId: w1.threadId, lockSlideId: "s_1" },
    });
    assert.equal(rep.status, 200);
    assert.equal(w1.slideId, "s_1_new", "Server must atomically rebind worker.slideId to replacement slideId");
    const followUp = await rpcPost({
      action: "update_shape_text",
      params: { slideId: "s_1", shapeId: "sh1", text: "updated" },
      meta: { clientId: "pane_A", workerId: w1.threadId, lockSlideId: "s_1" },
    });
    assert.equal(followUp.status, 200);
    assert.equal(followUp.json.result.echoedSlideId, "s_1_new");
    const foreignMut = await rpcPost({
      action: "update_shape_text",
      params: { slideId: "s_2", shapeId: "sh2", text: "nope" },
      meta: { clientId: "pane_A", workerId: w1.threadId, lockSlideId: "s_1" },
    });
    assert.equal(foreignMut.status, 403);

    // P1-8: Reload reattach replays pending permissions & closes superseded socket cleanly
    const mainAcpA = sessA.workers.get("main").acp;
    mainAcpA.pendingPerms.push({ requestId: "perm_99", sessionId: "s", toolCall: { title: "Edit" }, options: [] });
    const a2 = await connectPane("pane_A");
    const welcome2 = a2.inbox.find((m) => m.type === "bridge:welcome");
    assert.equal(welcome2.reattached, true);
    assert.equal(welcome2.pendingPermissions.length, 1);
    assert.equal(welcome2.pendingPermissions[0].requestId, "perm_99");

    // P1-9: Closing pane_A -> get_status(clientId=pane_A) MUST return powerPointConnected=false (never leak pane_B!)
    a2.ws.close();
    await new Promise((r) => setTimeout(r, 50));
    const stClosed = await rpcPost({ action: "get_status", params: {}, meta: { clientId: "pane_A" } });
    assert.equal(stClosed.status, 200);
    assert.equal(stClosed.json.result.powerPointConnected, false);
    assert.equal(stClosed.json.result.activeClient, null);

    // P1-3 (Round 2): Closing a parallel slide worker rejects late in-flight /rpc mutations with HTTP 403
    b1.ws.send(JSON.stringify({ type: "worker:spawn", tasks: [{ slideId: "b_s1", slideIndex: 1, comment: "edit b1" }] }));
    await new Promise((r) => setTimeout(r, 50));
    const sessB = bridge.deckSessions.get("pane_B");
    const bw1 = [...sessB.workers.values()].find((w) => w.kind === "slide");
    assert.ok(bw1);
    b1.ws.send(JSON.stringify({ type: "worker:close", threadId: bw1.threadId }));
    await new Promise((r) => setTimeout(r, 40));
    const lateClosed = await rpcPost({
      action: "update_shape_text",
      params: { slideId: "b_s1", shapeId: "sh1", text: "late" },
      meta: { clientId: "pane_B", workerId: bw1.threadId, lockSlideId: "b_s1" },
    });
    assert.equal(lateClosed.status, 403, "Closed parallel slide worker must be blocked from late /rpc mutations");

    // P1-1 & P1-2 (Round 2): AgyAcpClient cancelTurn emits permission_resolved and mid-turn newSession tags stale error
    const cancelScript = `
      const rl = require('readline').createInterface({ input: process.stdin });
      let promptId = null;
      rl.on('line', (line) => {
        const m = JSON.parse(line);
        if (m.method === 'initialize') process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: m.id, result: { agentInfo: { name: 'mock', version: '1' } } }) + '\\n');
        else if (m.method === 'session/new') {
          if (promptId !== null) {
            process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: promptId, error: { code: -32001, message: 'Request cancelled' } }) + '\\n');
            promptId = null;
          }
          process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: m.id, result: { sessionId: 's_' + m.id, configOptions: [] } }) + '\\n');
        } else if (m.method === 'session/prompt') {
          promptId = m.id;
          process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: 77, method: 'session/request_permission', params: { sessionId: m.params.sessionId, toolCall: { title: 'Test' }, options: [{ optionId: 'allow_once', kind: 'allow_once' }] } }) + '\\n');
        } else if (m.method === 'session/cancel' && promptId !== null) {
          process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: promptId, error: { code: -32001, message: 'Request cancelled' } }) + '\\n');
          promptId = null;
        }
      });
    `;
    const acp3 = new AgyAcpClient({ backend: "acp", acpCommand: process.execPath, acpArgs: ["-e", cancelScript] });
    try {
      const resolvedEvents = [];
      acp3.on("permission_resolved", (e) => resolvedEvents.push(e));
      await acp3.start();
      const pTurn = acp3.prompt("go").catch((e) => e);
      await new Promise((r) => setTimeout(r, 60));
      acp3.cancelTurn();
      await pTurn;
      assert.equal(resolvedEvents.length, 1, "cancelTurn must emit permission_resolved for cancelled pending permissions");
      assert.equal(resolvedEvents[0].requestId, "77");

      // Mid-turn newSession must mark aborted turn error as _staleTurn so Bridge never leaks spurious chat:error
      const pTurn2 = acp3.prompt("go2").catch((e) => e);
      await new Promise((r) => setTimeout(r, 60));
      await acp3.newSession();
      const err2 = await pTurn2;
      assert.equal(err2?._staleTurn, true, "Mid-turn newSession must tag superseded prompt error with _staleTurn");
    } finally {
      await acp3.stop();
    }

    b1.ws.close();
  } finally {
    await bridge.stop();
    if (prevStateEnv === undefined) delete process.env.POWERPOINT_LIVE_STATE_FILE;
    else process.env.POWERPOINT_LIVE_STATE_FILE = prevStateEnv;
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Property V: Multimodal image attachments validate raster magic bytes, reject SVG/spoofed/oversized payloads, forward ACP image blocks + local paths, clean up uploads on disconnect, and preserve images in queue/recall", async () => {
  const { EventEmitter } = await import("node:events");
  const validPngB64 = fs.readFileSync(path.join(ROOT_DIR, "addin", "public", "icons", "icon-32.png")).toString("base64");

  // 1. Pure validateAttachedImages security & limit invariants (including exact boundary with base64 '=' padding)
  const pngBuf = fs.readFileSync(path.join(ROOT_DIR, "addin", "public", "icons", "icon-32.png"));
  const ok = validateAttachedImages(
    [{ name: "../weird/path/chart.png", mimeType: "image/png", data: validPngB64, width: 32, height: 32 }],
    { maxBytesPerImage: pngBuf.length }
  );
  assert.equal(ok.length, 1);
  assert.equal(ok[0].mimeType, "image/png");
  assert.equal(ok[0].ext, "png");
  assert.ok(!ok[0].name.includes("/") && !ok[0].name.includes("\\"), "Filename must strip path separators");

  // Reject SVG / HTML / spoofed PNG magic / invalid base64 / >6 count / oversized
  const svgB64 = Buffer.from("<svg xmlns='http://www.w3.org/2000/svg'><script>alert(1)</script></svg>").toString("base64");
  assert.throws(() => validateAttachedImages([{ mimeType: "image/svg+xml", data: svgB64 }]), /Unsupported image type/i);
  assert.throws(() => validateAttachedImages([{ mimeType: "image/png", data: svgB64 }]), /raster signature/i);
  assert.throws(() => validateAttachedImages([{ mimeType: "image/png", data: "not!valid!base64@@@" }]), /invalid base64/i);
  assert.throws(
    () => validateAttachedImages(Array.from({ length: 7 }, () => ({ mimeType: "image/png", data: validPngB64 }))),
    /Too many images/i
  );
  assert.throws(
    () => validateAttachedImages([{ mimeType: "image/png", data: validPngB64 }], { maxBytesPerImage: 10 }),
    /limit/i
  );

  // 2. PromptQueue preserves images through enqueue -> recall -> re-enqueue -> steer -> consume
  const q = createPromptQueue();
  const imgObj = { id: "att_1", name: "shot.png", mimeType: "image/png", data: validPngB64 };
  assert.ok(q.enqueue("", [imgObj]), "Image-only message must enqueue cleanly");
  const recalled = q.recallLast("extra text", []);
  assert.equal(recalled.nextDraft, "extra text");
  assert.equal(recalled.nextImages.length, 1);
  assert.equal(recalled.nextImages[0].name, "shot.png");
  const q2 = q.enqueue("Use this image", recalled.nextImages);
  q.requestImmediate(q2.id);
  const drained = q.consumeNext({ allowAutoDrain: false });
  assert.equal(drained.immediate, true);
  assert.equal(drained.item.images.length, 1);

  // 3. Bridge end-to-end multimodal chat:send:
  //    - sends [image block, text block] when promptCapabilities.image === true
  //    - saves file locally inside isolated uploads dir and injects savedPath into prompt
  //    - falls back to text-only + local path when promptCapabilities.image === false
  //    - deletes session uploads directory cleanly on disconnect
  const tmpDataDir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-img-data-"));
  const prevDataDir = process.env.POWERPOINT_LIVE_DATA_DIR;
  process.env.POWERPOINT_LIVE_DATA_DIR = tmpDataDir;
  const pki = generateLocalPkiPem(365);
  const receivedPrompts = [];
  let inlineCap = true;

  const acpFactory = (opts) => {
    const ev = new EventEmitter();
    ev.env = opts.env || {};
    ev.isMcpOnly = false;
    ev.initialized = false;
    ev.promptCapabilities = { image: inlineCap };
    ev.backendSpec = { mode: "agy", label: "MockACP" };
    ev.getStatus = () => ({ backendMode: "agy", backendLabel: "MockACP", initialized: ev.initialized, activeTurn: false, configOptions: [], promptCapabilities: ev.promptCapabilities });
    ev.getPendingPermissions = () => [];
    ev.start = async () => { ev.initialized = true; ev.emit("session_ready", ev.getStatus()); return ev.getStatus(); };
    ev.stop = async () => {};
    ev.setConfigOption = async () => [];
    ev.cancelTurn = () => {};
    ev.respondPermission = () => false;
    ev.prompt = async (blocks) => {
      receivedPrompts.push(blocks);
      ev.emit("turn_start", { sessionId: "s" });
      ev.emit("turn_end", { sessionId: "s" });
    };
    return ev;
  };

  const bridge = new PowerPointLiveBridge({ httpsPort: 0, controlPort: 0, tls: pki, autoStartAcp: true, acpFactory, sessionGraceMs: 0 });
  await bridge.start();
  const origin = `https://localhost:${bridge.httpsPort}`;
  let savedFilePath = null;

  try {
    const ws = new WebSocket(`wss://localhost:${bridge.httpsPort}/ws?token=${bridge.uiSessionToken}&paneId=pane_img1`, {
      headers: { Origin: origin },
      rejectUnauthorized: false,
    });
    const inbox = [];
    ws.on("message", (raw) => inbox.push(JSON.parse(raw.toString("utf8"))));
    await new Promise((r) => ws.once("open", r));
    await new Promise((r) => setTimeout(r, 40));

    // Image-only prompt (no text) with inline image capability ON
    ws.send(JSON.stringify({
      type: "chat:send",
      text: "",
      images: [{ name: "ref.png", mimeType: "image/png", data: validPngB64, width: 32, height: 32 }],
    }));
    await new Promise((r) => setTimeout(r, 60));
    assert.equal(receivedPrompts.length, 1);
    assert.equal(receivedPrompts[0].length, 2, "Must pass [image, text] content blocks when promptCapabilities.image is true");
    assert.equal(receivedPrompts[0][0].type, "image");
    assert.equal(receivedPrompts[0][0].mimeType, "image/png");
    assert.equal(receivedPrompts[0][0].data, validPngB64);
    assert.equal(receivedPrompts[0][1].type, "text");
    const pathMatch = receivedPrompts[0][1].text.match(/local path: `([^`]+)`/);
    assert.ok(pathMatch, "Prompt must include saved local path for ppt_add_image / read_file");
    savedFilePath = pathMatch[1];
    assert.ok(fs.existsSync(savedFilePath), "Saved image file must exist on disk while session is active");

    // Spoofed SVG disguised as PNG must return chat:error without reaching ACP
    ws.send(JSON.stringify({
      type: "chat:send",
      text: "check this",
      images: [{ name: "evil.png", mimeType: "image/png", data: svgB64 }],
    }));
    await new Promise((r) => setTimeout(r, 40));
    assert.equal(receivedPrompts.length, 1, "Invalid image must be rejected before reaching ACP");
    assert.ok(inbox.some((m) => m.type === "chat:error" && /raster signature/i.test(m.message)));

    // Closing session cleans up uploaded image files on disk
    ws.close();
    await new Promise((r) => setTimeout(r, 50));
    assert.equal(fs.existsSync(savedFilePath), false, "Session upload directory must be cleaned up after session closes");

    // Fallback test when an external ACP agent sets promptCapabilities.image = false
    inlineCap = false;
    const ws2 = new WebSocket(`wss://localhost:${bridge.httpsPort}/ws?token=${bridge.uiSessionToken}&paneId=pane_img2`, {
      headers: { Origin: origin },
      rejectUnauthorized: false,
    });
    await new Promise((r) => ws2.once("open", r));
    await new Promise((r) => setTimeout(r, 40));
    ws2.send(JSON.stringify({
      type: "chat:send",
      text: "describe",
      images: [{ name: "ref2.png", mimeType: "image/png", data: validPngB64 }],
    }));
    await new Promise((r) => setTimeout(r, 60));
    assert.equal(receivedPrompts.length, 2);
    assert.equal(receivedPrompts[1].length, 1, "When promptCapabilities.image is false, send text block with local path only");
    assert.equal(receivedPrompts[1][0].type, "text");
    assert.match(receivedPrompts[1][0].text, /local path: `/);
    ws2.close();

    // 4. AgyAcpClient pre-init promptCapabilities.image=false filter + mid-turn newSession S1 delta suppression & S2 routing
    const { AgyAcpClient } = await import("../bridge/acp-client.mjs");
    const capScript = `
      const rl = require('readline').createInterface({ input: process.stdin });
      let sessSeq = 0;
      let promptId = null;
      rl.on('line', (line) => {
        const m = JSON.parse(line);
        if (m.method === 'initialize') {
          process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: m.id, result: { agentInfo: { name: 'noimg', version: '1' }, agentCapabilities: { promptCapabilities: { image: false } } } }) + '\\n');
        } else if (m.method === 'session/new') {
          const nextSid = 'S' + (++sessSeq);
          if (sessSeq === 2) {
            // Emit a delayed S1 delta before resolving S2 to verify S1 deltas are dropped!
            process.stdout.write(JSON.stringify({ jsonrpc: '2.0', method: 'session/update', params: { sessionId: 'S1', update: { sessionUpdate: 'agent_message_chunk', content: { type: 'text', text: 'STALE_S1' } } } }) + '\\n');
            if (promptId !== null) {
              process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: promptId, error: { code: -32001, message: 'Request cancelled' } }) + '\\n');
              promptId = null;
            }
            setTimeout(() => process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: m.id, result: { sessionId: nextSid, configOptions: [] } }) + '\\n'), 40);
          } else {
            process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: m.id, result: { sessionId: nextSid, configOptions: [] } }) + '\\n');
          }
        } else if (m.method === 'session/prompt') {
          const types = (m.params.prompt || []).map((b) => b.type).join(',');
          if (m.params.sessionId === 'S1') {
            promptId = m.id;
            process.stdout.write(JSON.stringify({ jsonrpc: '2.0', method: 'session/update', params: { sessionId: 'S1', update: { sessionUpdate: 'agent_message_chunk', content: { type: 'text', text: 'TYPES:' + types } } } }) + '\\n');
          } else {
            process.stdout.write(JSON.stringify({ jsonrpc: '2.0', method: 'session/update', params: { sessionId: m.params.sessionId, update: { sessionUpdate: 'agent_message_chunk', content: { type: 'text', text: 'GOT:' + m.params.sessionId + ':' + types } } } }) + '\\n');
            process.stdout.write(JSON.stringify({ jsonrpc: '2.0', id: m.id, result: { stopReason: 'end_turn' } }) + '\\n');
          }
        }
      });
    `;
    const acpCap = new AgyAcpClient({ backend: "acp", acpCommand: process.execPath, acpArgs: ["-e", capScript] });
    const deltas = [];
    acpCap.on("message_delta", (d) => deltas.push(d.text));
    try {
      // Send image block BEFORE initialize: prompt() starts ACP, learns image=false, and strips image block!
      const p1 = acpCap.prompt([{ type: "image", mimeType: "image/png", data: validPngB64 }, { type: "text", text: "hi" }]).catch(() => {});
      await new Promise((r) => setTimeout(r, 80));
      assert.ok(deltas.includes("TYPES:text"), `Expected image block stripped when agentCapabilities.promptCapabilities.image===false, got ${JSON.stringify(deltas)}`);
      // Trigger mid-turn newSession AND immediately send next prompt -> S1 delta must be dropped and prompt must land on S2!
      const ns = acpCap.newSession();
      const p2 = acpCap.prompt([{ type: "image", mimeType: "image/png", data: validPngB64 }, { type: "text", text: "next" }]);
      await Promise.all([ns, p2, p1]);
      assert.ok(!deltas.includes("STALE_S1"), "Delayed S1 deltas during newSession must be dropped");
      assert.ok(deltas.includes("GOT:S2:text"), `Fast prompt during newSession must wait and run on S2 without image block, got ${JSON.stringify(deltas)}`);
    } finally {
      await acpCap.stop();
    }
  } finally {
    await bridge.stop();
    if (prevDataDir === undefined) delete process.env.POWERPOINT_LIVE_DATA_DIR;
    else process.env.POWERPOINT_LIVE_DATA_DIR = prevDataDir;
    fs.rmSync(tmpDataDir, { recursive: true, force: true });
  }
});
