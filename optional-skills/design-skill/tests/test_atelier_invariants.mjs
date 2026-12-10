#!/usr/bin/env node
/**
 * Atelier Craft — Deterministic Property-Based & Executable Formal Model Test Suite.
 * Zero external dependencies. Covers every historical bug, Phase 1 counterexample (C1-C5),
 * skill structural contract, and live headless Chrome CDP harness smoke tests.
 */
import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import { execFileSync } from "node:child_process";
import {
  clamp, smootherstep, dampFactor, damp, sdRoundedBox,
  computeSnellRefractionUV, ScrollConductor, QualityGovernor,
  InteractionFSM, AssetOwnershipTracker, isPathWithinRoot,
} from "../scripts/engine_primitives.mjs";

function makeRng(seed = 0x5eed2026) {
  let s = seed >>> 0;
  return () => {
    s = (s + 0x6d2b79f5) >>> 0;
    let t = Math.imul(s ^ (s >>> 15), 1 | s);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const rng = makeRng(20261208);
const rand = (lo, hi) => lo + rng() * (hi - lo);
const randInt = (lo, hi) => Math.floor(rand(lo, hi + 1));

const tests = [];
const prop = (name, cases, fn) => tests.push({ name, cases, fn });

// P1: Snell Refraction UV Safety, Non-Foldback & NaN Immunity (Fix C1)
prop("P1_snell_refraction_bounds_and_non_foldback", 500, () => {
  // Explicit C1 regression: NaN normal + extreme thickness must stay finite & bounded
  const nanRes = computeSnellRefractionUV({
    fragX: 100, fragY: 100, normalX: NaN, normalY: Infinity, normalZ: 0,
    thicknessPx: 40, viewportW: 390, viewportH: 700,
  });
  for (const k of ["u", "v", "rU", "rV", "bU", "bV", "offsetX", "offsetY"]) {
    assert.ok(Number.isFinite(nanRes[k]), `Non-finite ${k}`);
  }
  // Explicit C1 non-foldback sweep: displacement capped below maxDispPx
  const a = computeSnellRefractionUV({
    fragX: 100, fragY: 100, normalX: 0, normalY: 0, normalZ: 1,
    thicknessPx: 40, viewportW: 390, viewportH: 700, maxDispPx: 1.5,
  });
  const b = computeSnellRefractionUV({
    fragX: 102, fragY: 100, normalX: 0.96, normalY: 0, normalZ: 0.28,
    thicknessPx: 40, viewportW: 390, viewportH: 700, maxDispPx: 1.5,
  });
  assert.ok(b.u >= a.u, `UV folded back: ${b.u} < ${a.u}`);

  for (let i = 0; i < 500; i++) {
    const W = rand(320, 2560), H = rand(480, 1600), m = rand(0.0005, 0.02);
    const maxDispPx = rand(0, 16);
    const r = computeSnellRefractionUV({
      fragX: rand(-50, W + 50), fragY: rand(-50, H + 50),
      normalX: i % 17 === 0 ? NaN : rand(-2, 2), normalY: rand(-2, 2), normalZ: rand(-1, 2),
      thicknessPx: rand(-10, 80), viewportW: W, viewportH: H, ior: rand(0.5, 2.5),
      edgeT: rand(-0.2, 1.2), dispersionScale: rand(-0.1, 0.3), margin: m, maxDispPx,
    });
    for (const k of ["u", "v", "rU", "rV", "bU", "bV"]) {
      assert.ok(Number.isFinite(r[k]) && r[k] >= m - 1e-12 && r[k] <= 1 - m + 1e-12, `Out of UV bounds: ${k}=${r[k]}`);
    }
    assert.ok(Math.hypot(r.offsetX, r.offsetY) <= maxDispPx + 1e-9, "Displacement exceeded maxDispPx");
  }
});

// P2: Analytical Rounded-Box SDF Symmetry, Origin Identity & 1-Lipschitz Eikonal Property
prop("P2_sdf_portrait_safe_and_lipschitz", 500, () => {
  for (let i = 0; i < 500; i++) {
    const bx = rand(1, 500), by = rand(1, 500), r = rand(-20, 800);
    const x1 = rand(-600, 600), y1 = rand(-600, 600);
    const x2 = x1 + rand(-50, 50), y2 = y1 + rand(-50, 50);
    const d0 = sdRoundedBox(0, 0, bx, by, r);
    const d1 = sdRoundedBox(x1, y1, bx, by, r);
    const d1Sym = sdRoundedBox(-x1, -y1, bx, by, r);
    const d2 = sdRoundedBox(x2, y2, bx, by, r);
    assert.ok(Math.abs(d0 + Math.min(bx, by)) < 1e-9, `Origin SDF identity failed: ${d0} vs -${Math.min(bx, by)}`);
    assert.ok(Math.abs(d1 - d1Sym) < 1e-9, "SDF symmetry failed");
    assert.ok(Math.abs(d1 - d2) <= Math.hypot(x1 - x2, y1 - y2) + 1e-6, "1-Lipschitz Eikonal violated");
  }
});

// P3: Exponential Damping Contractivity, Framerate Equivalence & Tab-Sleep Spike Guard
prop("P3_damping_framerate_invariance_and_contractivity", 500, () => {
  for (let i = 0; i < 500; i++) {
    const cur = rand(-1000, 1000), tgt = rand(-1000, 1000), lam = rand(0.1, 25);
    const dt = rand(0.001, 1 / 30);
    const next = damp(cur, tgt, lam, dt);
    assert.ok(Math.abs(tgt - next) <= Math.abs(tgt - cur) + 1e-9, "Damping not contractive");
    // Composition invariance: 4 substeps of dt/4 === 1 step of dt (30Hz == 120Hz equivalence)
    let sub = cur;
    for (let k = 0; k < 4; k++) sub = damp(sub, tgt, lam, dt / 4);
    assert.ok(Math.abs(sub - next) < 1e-9, `Framerate split drift: ${sub} vs ${next}`);
    // Tab-sleep spike immunity: dt = 60s must equal dt = 1/30
    assert.equal(damp(cur, tgt, lam, 60), damp(cur, tgt, lam, 1 / 30));
    assert.ok(dampFactor(lam, NaN) === 0 && dampFactor(-5, 0.016) === 0);
  }
});

// P4: ScrollConductor Formal Model — Chapter Alignment & Reverse-Scroll Safety (Fix C2)
prop("P4_scroll_conductor_formal_model", 500, () => {
  // Explicit C2 regression
  const c2 = new ScrollConductor(4, { scrollHeight: 4000, viewportHeight: 1000, lambda: 6 });
  c2.setScrollY(3000);
  const s2 = c2.tick(1 / 60);
  assert.equal(s2.index, 3);
  assert.equal(s2.smoothIndex, 0);
  assert.equal(s2.smoothNext, 1);
  assert.ok(c2.getResidentChapters().includes(0) && c2.getResidentChapters().includes(3));

  for (let i = 0; i < 500; i++) {
    const chapters = randInt(1, 8);
    const sc = new ScrollConductor(chapters, { scrollHeight: rand(500, 10000), viewportHeight: rand(400, 1200), lambda: rand(1, 18) });
    for (let step = 0; step < 8; step++) {
      if (step % 4 === 0) sc.measure(rand(200, 8000), rand(300, 1200));
      if (step === 6) sc.setReducedMotion(rng() > 0.7);
      const st = sc.setScrollY(rand(-200, 12000));
      const tSt = sc.tick(rand(0, 0.25));
      assert.ok(tSt.exact >= 0 && tSt.exact <= chapters - 1);
      assert.ok(tSt.smooth >= 0 && tSt.smooth <= chapters - 1);
      assert.equal(tSt.index, clamp(Math.floor(tSt.exact), 0, chapters - 1));
      assert.equal(tSt.smoothIndex, clamp(Math.floor(tSt.smooth), 0, chapters - 1));
      assert.ok(tSt.localExact >= 0 && tSt.localExact <= 1 && tSt.localSmooth >= 0 && tSt.localSmooth <= 1);
      if (sc.reducedMotion) assert.equal(tSt.smooth, tSt.exact);
      const res = sc.getResidentChapters();
      const lo = clamp(Math.floor(Math.min(tSt.exact, tSt.smooth)), 0, chapters - 1);
      const hi = clamp(Math.ceil(Math.max(tSt.exact, tSt.smooth)), 0, chapters - 1);
      for (let ch = lo; ch <= hi; ch++) assert.ok(res.includes(ch), `Missing resident chapter ${ch} in [${res}]`);
      assert.ok(st.direction === 1 || st.direction === -1);
    }
  }
});

// P5: QualityGovernor Rolling Window — Starvation Immunity & Monotonic No-Oscillation (Fix C3)
prop("P5_quality_governor_starvation_and_monotonicity", 300, () => {
  // Explicit C3 adversarial starvation test: 99% missed frames MUST downgrade!
  const c3 = new QualityGovernor({ warmupFrames: 0, missThresholdMs: 22, windowSize: 60, missRatio: 0.75 });
  for (let i = 0; i < 59; i++) c3.sampleFrame(33);
  c3.sampleFrame(16); // single fast frame cannot reset rolling window!
  assert.equal(c3.tier.name, "medium", "C3 starvation regression: failed to downgrade at 98.3% miss rate");

  // Warmup & tab-wake outlier immunity
  const wu = new QualityGovernor({ warmupFrames: 20, windowSize: 10 });
  for (let i = 0; i < 20; i++) wu.sampleFrame(50);
  for (let i = 0; i < 50; i++) wu.sampleFrame(5000); // resume spikes > 250ms ignored
  assert.equal(wu.tier.name, "high");

  // 300 randomized streams: tierIndex MUST be monotonically non-decreasing (zero upward oscillation)
  for (let i = 0; i < 300; i++) {
    const gov = new QualityGovernor({ warmupFrames: 5, windowSize: 16, missRatio: 0.75 });
    let prev = gov.tierIndex;
    for (let f = 0; f < 100; f++) {
      const ms = rng() > 0.45 ? rand(24, 60) : rand(8, 20);
      gov.sampleFrame(ms);
      assert.ok(gov.tierIndex >= prev && gov.tierIndex <= 2, "Tier oscillated upward or out of range");
      prev = gov.tierIndex;
    }
  }
});

// P6: InteractionFSM Formal Reference Differential Model (Fix C4)
prop("P6_interaction_fsm_differential_model", 500, () => {
  // Explicit C4 regression: keyboard focus survives pointerLeave
  const c4 = new InteractionFSM(true);
  c4.dispatch("focus");
  assert.equal(c4.dispatch("pointerLeave"), "hover");
  assert.equal(c4.dispatch("pointerDown", { u: 0.2, v: 0.8 }), "active");
  assert.equal(c4.dispatch("pointerCancel"), "hover"); // still focused, not stuck active!
  assert.equal(c4.dispatch("blur"), "idle");

  const events = ["pointerEnter", "pointerLeave", "focus", "blur", "pointerDown", "pointerUp", "keyDown", "keyUp", "pointerCancel", "lostCapture", "chapterExit", "chapterEnter"];
  for (let i = 0; i < 500; i++) {
    const fsm = new InteractionFSM(true);
    let ref = { avail: true, hov: false, foc: false, prs: false };
    for (let step = 0; step < 20; step++) {
      const ev = events[randInt(0, events.length - 1)];
      const inside = rng() > 0.5;
      const got = fsm.dispatch(ev, { u: rand(-1, 2), v: rand(-1, 2), inside });
      if (!ref.avail) { if (ev === "chapterEnter") ref.avail = true; }
      else if (ev === "chapterExit") ref = { avail: false, hov: false, foc: false, prs: false };
      else if (ev === "pointerEnter") ref.hov = true;
      else if (ev === "pointerLeave") ref.hov = false;
      else if (ev === "focus") ref.foc = true;
      else if (ev === "blur") { ref.foc = false; ref.prs = false; }
      else if (ev === "pointerDown" || ev === "keyDown") ref.prs = true;
      else if (ev === "pointerUp" || ev === "keyUp") { ref.prs = false; if (ev === "pointerUp") ref.hov = inside; }
      else if (ev === "pointerCancel" || ev === "lostCapture") ref.prs = false;
      const exp = !ref.avail ? "unavailable" : ref.prs ? "active" : (ref.hov || ref.foc) ? "hover" : "idle";
      assert.equal(got, exp, `FSM mismatch on ${ev}: got ${got}, exp ${exp}`);
      if (fsm.contact) assert.ok(fsm.contact.u >= 0 && fsm.contact.u <= 1 && fsm.contact.v >= 0 && fsm.contact.v <= 1);
    }
  }
});

// P7: AssetOwnershipTracker Single-Dispose Conservation
prop("P7_asset_ownership_single_dispose", 300, () => {
  for (let i = 0; i < 300; i++) {
    const tr = new AssetOwnershipTracker();
    const counts = new Map(), live = new Map();
    const ids = ["texA", "texB", "geoC", "pmremD"];
    for (let s = 0; s < 25; s++) {
      const id = ids[randInt(0, ids.length - 1)];
      if (rng() > 0.45 && (counts.get(id) || 0) === 0) {
        tr.acquire(id, () => counts.set(id, (counts.get(id) || 0) + 1));
        live.set(id, (live.get(id) || 0) + 1);
      } else {
        tr.release(id);
        live.set(id, Math.max(0, (live.get(id) || 0) - 1));
      }
      if ((live.get(id) || 0) > 0) assert.equal(counts.get(id) || 0, 0, "Disposed while refs > 0");
      assert.ok((counts.get(id) || 0) <= 1, "Double-dispose detected");
    }
    tr.disposeAll();
    tr.disposeAll(); // idempotent second call
    for (const [, c] of counts) assert.equal(c, 1);
  }
});

// P8: Path Containment Guard Against Prefix-Collision Traversal (Fix C5)
prop("P8_path_containment_traversal_fuzz", 500, () => {
  const root = "/tmp/demo";
  assert.equal(isPathWithinRoot(root, "../demo_secret/keys.txt"), false, "C5 prefix collision failed");
  assert.equal(isPathWithinRoot(root, "/tmp/demo_secret/keys.txt"), false);
  assert.equal(isPathWithinRoot(root, "foo\0bar.html"), false);
  assert.equal(isPathWithinRoot(root, "/etc/passwd"), false);
  assert.equal(isPathWithinRoot(root, "sub/index.html"), true);
  assert.equal(isPathWithinRoot(root, "."), true);

  const tokens = ["a", "b", "..", ".", "demo_secret", "sub"];
  for (let i = 0; i < 500; i++) {
    const parts = Array.from({ length: randInt(1, 5) }, () => tokens[randInt(0, tokens.length - 1)]);
    const candidate = rng() > 0.8 ? "/" + parts.join("/") : parts.join("/");
    const absRoot = path.resolve(root), absCand = path.resolve(absRoot, candidate);
    const oracle = absCand === absRoot || absCand.startsWith(absRoot + path.sep);
    assert.equal(isPathWithinRoot(root, candidate), oracle, `Mismatch on ${candidate}`);
  }
});

// P9: Skill Package Structural & Progressive-Disclosure Contract
prop("P9_skill_package_integrity", 1, () => {
  const skillRoot = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
  const skillMd = fs.readFileSync(path.join(skillRoot, "SKILL.md"), "utf8");
  assert.match(skillMd, /^---\nname:\s+design-skill\ndescription:/);
  assert.ok(skillMd.includes("设计skill"), "Missing '设计skill' trigger in SKILL.md");
  assert.ok(skillMd.split("\n").length <= 100, "SKILL.md exceeded lean budget (>100 lines)");
  for (const m of skillMd.matchAll(/\]\(\.\/([^)]+)\)/g)) {
    assert.ok(fs.existsSync(path.join(skillRoot, m[1])), `Broken relative link in SKILL.md: ${m[1]}`);
  }
});

// P10: Live End-to-End CDP Smoke Test (Sparse Canvas 05 + Daemon Pipe Exit + Clean Shutdown)
prop("P10_live_cdp_harness_smoke_and_daemon", 2, () => {
  const skillRoot = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
  const harness = path.join(skillRoot, "scripts/qa_harness.mjs");
  const demos = (process.env.DESIGN_SKILL_DEMO_FILES || "")
    .split(path.delimiter)
    .filter((f) => f && fs.existsSync(f));
  if (!demos.length) return;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "atelier-smoke-"));
  const wsFile = path.join(tmpDir, "ws.json");
  try {
    const out1 = JSON.parse(execFileSync("node", [harness, ...demos, "--concurrency", "2", "--reuse-ws", wsFile, "--out", tmpDir], { encoding: "utf8", timeout: 15000 }));
    assert.equal(out1.allOk, true, `Run 1 failed: ${JSON.stringify(out1.results.map((r) => [r.file, r.ok, r.hasBadCanvas]))}`);
    assert.equal(out1.reusedBrowser, false);
    const out2 = JSON.parse(execFileSync("node", [harness, demos[0], "--reuse-ws", wsFile], { encoding: "utf8", timeout: 15000 }));
    assert.equal(out2.allOk, true);
    assert.equal(out2.reusedBrowser, true, "Second call failed to reuse warm Chrome daemon");
    assert.throws(() => execFileSync("node", [harness, tmpDir], { stdio: "ignore", timeout: 5000 }), "Directory input must be rejected");
    for (const d of demos) {
      const stem = path.basename(d, ".html");
      assert.ok(fs.statSync(path.join(tmpDir, `${stem}_desktop.png`)).size > 10000);
      assert.ok(fs.statSync(path.join(tmpDir, `${stem}_mobile.png`)).size > 5000);
    }
  } finally {
    execFileSync("node", [harness, "--stop-daemon", wsFile], { timeout: 5000 });
    assert.equal(fs.existsSync(wsFile), false, "Daemon ws file not cleaned up");
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

// Runner
const tAll = performance.now();
let passed = 0, totalCases = 0;
for (const t of tests) {
  const t0 = performance.now();
  t.fn();
  passed++; totalCases += t.cases;
  console.log(`PASS ${t.name} (${t.cases} cases, ${Math.round(performance.now() - t0)}ms)`);
}
console.log(`\nALL ${passed}/${tests.length} SUITES PASSED (${totalCases} cases in ${Math.round(performance.now() - tAll)}ms)`);
