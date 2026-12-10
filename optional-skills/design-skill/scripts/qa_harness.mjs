#!/usr/bin/env node
/**
 * Atelier Craft — High-Speed Reused-Tab Headless Chrome CDP Visual QA Harness.
 * Single browser + single HTTP server + persistent worker-tab reuse (zero background-tab
 * RAF throttling, zero macOS Metal multi-window deadlock) + event-driven readiness +
 * optional pipe-free warm-browser reuse (--reuse-ws / --stop-daemon).
 */
import http from "node:http";
import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import { spawn } from "node:child_process";
import { isPathWithinRoot } from "./engine_primitives.mjs";

const MIME = {
  ".html": "text/html; charset=utf-8", ".js": "application/javascript; charset=utf-8", ".mjs": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8", ".svg": "image/svg+xml", ".png": "image/png", ".jpg": "image/jpeg",
  ".webp": "image/webp", ".json": "application/json", ".woff2": "font/woff2", ".glb": "model/gltf-binary",
};
const CHROMES = [
  process.env.CHROME_PATH, "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
  "/Applications/Chromium.app/Contents/MacOS/Chromium", "/usr/bin/google-chrome", "/usr/bin/chromium", "/usr/bin/chromium-browser",
].filter(Boolean);

function parseArgs(argv) {
  const o = { outDir: null, concurrency: 1, reuseWs: null, stopDaemon: null, files: [] };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    if (a === "--out") o.outDir = path.resolve(argv[++i]);
    else if (a === "--concurrency") o.concurrency = Math.max(1, Number(argv[++i]) || 1);
    else if (a === "--reuse-ws") o.reuseWs = path.resolve(argv[++i]);
    else if (a === "--stop-daemon") o.stopDaemon = path.resolve(argv[++i]);
    else if (!a.startsWith("--")) o.files.push(path.resolve(a));
  }
  return o;
}

function commonRoot(files) {
  let root = path.dirname(files[0]);
  for (const f of files.slice(1)) {
    while (!isPathWithinRoot(root, f)) { const p = path.dirname(root); if (p === root) break; root = p; }
  }
  return root;
}

function startServer(rootDir) {
  return new Promise((res, rej) => {
    const server = http.createServer((req, r) => {
      let dec;
      try { dec = decodeURIComponent((req.url || "/").split("?")[0]); } catch { r.writeHead(400); return r.end(); }
      const full = path.resolve(rootDir, dec.replace(/^\/+/, ""));
      if (!isPathWithinRoot(rootDir, full) || !fs.existsSync(full) || fs.statSync(full).isDirectory()) { r.writeHead(404); return r.end(); }
      r.writeHead(200, { "Content-Type": MIME[path.extname(full).toLowerCase()] || "application/octet-stream" });
      fs.createReadStream(full).pipe(r);
    });
    server.on("error", rej).listen(0, "127.0.0.1", () => res({ server, port: server.address().port }));
  });
}

async function launchChrome(userDataDir, detached = false) {
  const bin = CHROMES.find((c) => fs.existsSync(c));
  if (!bin) throw new Error("Chrome binary not found; set CHROME_PATH.");
  const logFile = path.join(userDataDir, "chrome.stderr.log");
  const fd = fs.openSync(logFile, "w");
  const proc = spawn(bin, [
    "--headless=new", "--disable-gpu-sandbox", "--enable-webgl", "--ignore-gpu-blocklist",
    "--no-sandbox", "--disable-background-timer-throttling", "--disable-renderer-backgrounding",
    "--remote-debugging-port=0", `--user-data-dir=${userDataDir}`, "about:blank",
  ], { stdio: ["ignore", "ignore", fd], detached });
  fs.closeSync(fd);

  const deadline = Date.now() + 15000;
  while (Date.now() < deadline) {
    if (proc.exitCode !== null) throw new Error(`Chrome exited (${proc.exitCode}):\n${fs.readFileSync(logFile, "utf8")}`);
    const m = fs.readFileSync(logFile, "utf8").match(/DevTools listening on (ws:\/\/[^\s]+)/);
    if (m) return { proc, wsUrl: m[1] };
    await new Promise((r) => setTimeout(r, 15));
  }
  try { proc.kill("SIGKILL"); } catch {}
  throw new Error("Chrome startup timeout");
}

class CDPBrowser {
  constructor(wsUrl) { this.ws = new WebSocket(wsUrl); this.nextId = 1; this.pending = new Map(); this.handlers = new Map(); }
  async connect() {
    await new Promise((res, rej) => { this.ws.addEventListener("open", res, { once: true }); this.ws.addEventListener("error", rej, { once: true }); });
    this.ws.addEventListener("message", (evt) => {
      const msg = JSON.parse(evt.data);
      if (msg.id && this.pending.has(msg.id)) {
        const { res, rej } = this.pending.get(msg.id); this.pending.delete(msg.id);
        msg.error ? rej(new Error(msg.error.message || JSON.stringify(msg.error))) : res(msg.result);
      } else if (msg.method && msg.sessionId) this.handlers.get(msg.sessionId)?.(msg.method, msg.params);
    });
  }
  send(method, params = {}, sessionId) {
    const id = this.nextId++;
    return new Promise((res, rej) => {
      this.pending.set(id, { res, rej });
      this.ws.send(JSON.stringify(sessionId ? { id, method, params, sessionId } : { id, method, params }));
    });
  }
  close() { try { this.ws.close(); } catch {} }
}

const PROBE_EXPR = `(async () => {
  await (document.fonts?.ready ?? Promise.resolve());
  await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
  const canvases = [...document.querySelectorAll('canvas')];
  const canvasStats = canvases.map((c) => {
    const rect = c.getBoundingClientRect();
    let nonFlat = null, sampleMean = null;
    try {
      const p = document.createElement('canvas'); p.width = 64; p.height = 64;
      const g = p.getContext('2d', { willReadFrequently: true }); g.drawImage(c, 0, 0, 64, 64);
      const d = g.getImageData(0, 0, 64, 64).data;
      let minL = 255, maxL = 0, minA = 255, maxA = 0, sum = 0;
      for (let i = 0; i < d.length; i += 4) {
        const a = d[i + 3], l = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
        if (a > 0) { if (l < minL) minL = l; if (l > maxL) maxL = l; }
        if (a < minA) minA = a; if (a > maxA) maxA = a;
        sum += l;
      }
      nonFlat = (maxL >= minL ? maxL - minL : 0) > 4 || (maxA - minA) > 2;
      sampleMean = +(sum / (d.length / 4)).toFixed(1);
    } catch (e) { nonFlat = 'unreadable:' + e.message; }
    return { id: c.id || null, cssW: Math.round(rect.width), cssH: Math.round(rect.height),
      bufW: c.width, bufH: c.height, dprOk: rect.width <= 0 || c.width <= Math.ceil(rect.width * 2) + 2, nonFlat, sampleMean };
  });
  return { title: document.title, docScrollW: document.documentElement.scrollWidth, canvasCount: canvases.length, canvasStats };
})()`;

async function inspectViewport(cdp, sid, label, w, h, mobile, stem, outDir, timings) {
  const t0 = performance.now();
  await cdp.send("Emulation.setDeviceMetricsOverride", { width: w, height: h, deviceScaleFactor: 2, mobile }, sid);
  await Promise.all([
    cdp.send("Input.dispatchMouseEvent", { type: "mouseMoved", x: w * 0.35, y: h * 0.45 }, sid),
    cdp.send("Input.dispatchMouseEvent", { type: "mousePressed", x: w * 0.52, y: h * 0.5, button: "left", clickCount: 1 }, sid),
    cdp.send("Input.dispatchMouseEvent", { type: "mouseMoved", x: w * 0.64, y: h * 0.48, buttons: 1 }, sid),
    cdp.send("Input.dispatchMouseEvent", { type: "mouseReleased", x: w * 0.64, y: h * 0.48, button: "left", clickCount: 1 }, sid),
  ]);
  const diag = await cdp.send("Runtime.evaluate", { expression: PROBE_EXPR, awaitPromise: true, returnByValue: true }, sid);
  timings[`${label}_ready_probe_ms`] = Math.round(performance.now() - t0);

  let screenshotBytes = 0, savedPath = null;
  if (outDir) {
    const tShot = performance.now();
    const shot = await cdp.send("Page.captureScreenshot", { format: "png", optimizeForSpeed: true }, sid);
    const buf = Buffer.from(shot.data, "base64");
    savedPath = path.join(outDir, `${stem}_${label}.png`);
    fs.writeFileSync(savedPath, buf);
    screenshotBytes = buf.length;
    timings[`${label}_shot_ms`] = Math.round(performance.now() - tShot);
  }
  return { viewport: `${w}x${h}`, screenshotBytes, screenshotPath: savedPath, dom: diag.result?.value || null };
}

async function runWorker(cdp, nextFile, results, rootDir, port, outDir) {
  const { targetId } = await cdp.send("Target.createTarget", { url: "about:blank" });
  const { sessionId: sid } = await cdp.send("Target.attachToTarget", { targetId, flatten: true });
  let state = { errs: [], excs: [], ext: [], onLoad: () => {} };
  cdp.handlers.set(sid, (m, p) => {
    if (m === "Page.loadEventFired") state.onLoad();
    else if (m === "Runtime.consoleAPICalled" && p.type === "error") state.errs.push((p.args || []).map((a) => a.value ?? a.description ?? "").join(" "));
    else if (m === "Runtime.exceptionThrown") state.excs.push(p.exceptionDetails?.exception?.description || p.exceptionDetails?.text || "Exception");
    else if (m === "Network.requestWillBeSent" && /^https?:\/\//i.test(p?.request?.url || "") && !p.request.url.startsWith(`http://127.0.0.1:${port}/`)) state.ext.push(p.request.url);
  });
  try {
    await Promise.all([cdp.send("Page.enable", {}, sid), cdp.send("Runtime.enable", {}, sid), cdp.send("Network.enable", {}, sid)]);
    for (let item; (item = nextFile()); ) {
      const { index, file } = item, t0 = performance.now(), timings = {};
      const stem = path.basename(file, path.extname(file));
      const relUrl = path.relative(rootDir, file).split(path.sep).map(encodeURIComponent).join("/");
      let resolveLoad;
      const loadDone = new Promise((r) => { resolveLoad = r; });
      state = { errs: [], excs: [], ext: [], onLoad: resolveLoad };

      await Promise.all([
        cdp.send("Emulation.setEmulatedMedia", { features: [] }, sid),
        cdp.send("Emulation.setDeviceMetricsOverride", { width: 1280, height: 800, deviceScaleFactor: 2, mobile: false }, sid),
      ]);
      const tNav = performance.now();
      await cdp.send("Page.navigate", { url: `http://127.0.0.1:${port}/${relUrl}` }, sid);
      await Promise.race([loadDone, new Promise((r) => setTimeout(r, 4000))]);
      timings.navigate_ms = Math.round(performance.now() - tNav);

      const desktop = await inspectViewport(cdp, sid, "desktop", 1280, 800, false, stem, outDir, timings);
      const mobile = await inspectViewport(cdp, sid, "mobile", 390, 700, true, stem, outDir, timings);

      const tRm = performance.now();
      await cdp.send("Emulation.setEmulatedMedia", { features: [{ name: "prefers-reduced-motion", value: "reduce" }] }, sid);
      const rmDom = (await cdp.send("Runtime.evaluate", { expression: PROBE_EXPR, awaitPromise: true, returnByValue: true }, sid)).result?.value || null;
      timings.reduced_motion_ms = Math.round(performance.now() - tRm);

      const views = [{ d: desktop.dom, w: 1280 }, { d: mobile.dom, w: 390 }, { d: rmDom, w: 390 }];
      const hasBadCanvas = views.some(({ d }) => d?.canvasCount > 0 && d.canvasStats.some((c) => c.nonFlat !== true));
      const hasBadDpr = views.some(({ d }) => d?.canvasCount > 0 && d.canvasStats.some((c) => c.dprOk !== true));
      const hasOverflow = views.some(({ d, w }) => d && d.docScrollW > w + 1);
      const ok = !state.errs.length && !state.excs.length && !hasBadCanvas && !hasBadDpr && !hasOverflow;
      timings.total_ms = Math.round(performance.now() - t0);
      results[index] = { file, ok, consoleErrors: state.errs, exceptions: state.excs, externalRequests: state.ext, hasBadCanvas, hasBadDpr, hasOverflow, timings, desktop, mobile };
    }
  } finally {
    cdp.handlers.delete(sid);
    await cdp.send("Target.closeTarget", { targetId }).catch(() => {});
  }
}

async function acquireBrowser(reuseWs) {
  if (reuseWs && fs.existsSync(reuseWs)) {
    try {
      const cdp = new CDPBrowser(JSON.parse(fs.readFileSync(reuseWs, "utf8")).wsUrl);
      await cdp.connect();
      return { cdp, proc: null, userDataDir: null, reused: true };
    } catch { try { fs.unlinkSync(reuseWs); } catch {} }
  }
  const userDataDir = fs.mkdtempSync(path.join(os.tmpdir(), "atelier-qa-"));
  const { proc, wsUrl } = await launchChrome(userDataDir, Boolean(reuseWs));
  if (reuseWs) {
    fs.mkdirSync(path.dirname(reuseWs), { recursive: true });
    fs.writeFileSync(reuseWs, JSON.stringify({ pid: proc.pid, wsUrl, userDataDir }));
    proc.unref();
  }
  const cdp = new CDPBrowser(wsUrl);
  await cdp.connect();
  return { cdp, proc, userDataDir, reused: false };
}

async function main() {
  const o = parseArgs(process.argv.slice(2));
  if (o.stopDaemon) {
    if (fs.existsSync(o.stopDaemon)) {
      const info = JSON.parse(fs.readFileSync(o.stopDaemon, "utf8"));
      try { process.kill(info.pid, "SIGKILL"); } catch {}
      try { fs.rmSync(info.userDataDir, { recursive: true, force: true }); } catch {}
      try { fs.unlinkSync(o.stopDaemon); } catch {}
    }
    return;
  }
  if (!o.files.length) { console.error("Usage: node qa_harness.mjs <a.html> [b.html...] [--out dir] [--concurrency N] [--reuse-ws file]"); process.exit(1); }
  for (const f of o.files) if (!fs.existsSync(f) || !fs.statSync(f).isFile()) throw new Error(`HTML file not found: ${f}`);
  if (o.outDir) fs.mkdirSync(o.outDir, { recursive: true });

  const t0 = performance.now(), rootDir = commonRoot(o.files);
  const [{ server, port }, browser] = await Promise.all([startServer(rootDir), acquireBrowser(o.reuseWs)]);
  const launchMs = Math.round(performance.now() - t0);
  try {
    const results = new Array(o.files.length);
    let idx = 0;
    const nextFile = () => (idx < o.files.length ? { index: idx, file: o.files[idx++] } : null);
    await Promise.all(Array.from({ length: Math.min(o.concurrency, o.files.length) }, () => runWorker(browser.cdp, nextFile, results, rootDir, port, o.outDir)));
    const allOk = results.every((r) => r.ok);
    const out = JSON.stringify({ totalMs: Math.round(performance.now() - t0), launchMs, reusedBrowser: browser.reused, allOk, count: results.length, results }, null, 2);
    process.stdout.write(out + "\n");
    process.exitCode = allOk ? 0 : 2;
  } finally {
    browser.cdp.close();
    server.closeAllConnections?.();
    server.close();
    if (!o.reuseWs) {
      try { browser.proc?.kill("SIGKILL"); } catch {}
      try { browser.userDataDir && fs.rmSync(browser.userDataDir, { recursive: true, force: true }); } catch {}
    }
    process.exit(process.exitCode ?? 0);
  }
}

main().catch((e) => { console.error(e); process.exit(1); });
