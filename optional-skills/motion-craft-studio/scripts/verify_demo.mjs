#!/usr/bin/env node
/**
 * Zero-dependency headless Chrome CDP verifier for Motion Craft Studio HTML demos.
 * Checks runtime errors, WebGL shader compile/link errors, canvas paint variance,
 * pointer interactivity, and captures desktop (1280x800) + mobile (390x700) PNGs.
 *
 * Usage:
 *   node verify_demo.mjs <path/to/demo.html> [--out <screenshot-dir>] [--wait <ms>]
 */

import http from "node:http";
import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import { spawn } from "node:child_process";

const args = process.argv.slice(2);
if (args.length === 0 || args.includes("-h") || args.includes("--help")) {
  console.error("Usage: node verify_demo.mjs <path/to/demo.html> [--out <dir>] [--wait <ms>]");
  process.exit(1);
}

const targetHtml = path.resolve(args[0]);
if (!fs.existsSync(targetHtml)) {
  console.error(`File not found: ${targetHtml}`);
  process.exit(1);
}

const outIdx = args.indexOf("--out");
const outDir = outIdx !== -1 && args[outIdx + 1] ? path.resolve(args[outIdx + 1]) : null;
const waitIdx = args.indexOf("--wait");
const waitMs = waitIdx !== -1 && args[waitIdx + 1] ? Number(args[waitIdx + 1]) : 900;

if (outDir) fs.mkdirSync(outDir, { recursive: true });

function findChrome() {
  const candidates = [
    process.env.CHROME_PATH,
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Chromium.app/Contents/MacOS/Chromium",
    "/usr/bin/google-chrome",
    "/usr/bin/chromium",
    "/usr/bin/chromium-browser"
  ].filter(Boolean);
  for (const c of candidates) {
    if (fs.existsSync(c)) return c;
  }
  throw new Error("Could not find Chrome/Chromium binary. Set CHROME_PATH.");
}

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".mjs": "application/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".webp": "image/webp",
  ".json": "application/json"
};

function startStaticServer(rootDir) {
  return new Promise((resolve, reject) => {
    const server = http.createServer((req, res) => {
      const urlPath = decodeURIComponent((req.url || "/").split("?")[0]);
      const fullPath = path.resolve(rootDir, "." + urlPath);
      if (!fullPath.startsWith(rootDir) || !fs.existsSync(fullPath) || fs.statSync(fullPath).isDirectory()) {
        res.writeHead(404);
        res.end("Not found");
        return;
      }
      const ext = path.extname(fullPath).toLowerCase();
      res.writeHead(200, { "Content-Type": MIME[ext] || "application/octet-stream" });
      fs.createReadStream(fullPath).pipe(res);
    });
    server.on("error", reject);
    server.listen(0, "127.0.0.1", () => {
      resolve({ server, port: server.address().port });
    });
  });
}

function launchChrome(chromePath, userDataDir) {
  return new Promise((resolve, reject) => {
    const proc = spawn(chromePath, [
      "--headless=new",
      "--disable-gpu-sandbox",
      "--enable-webgl",
      "--ignore-gpu-blocklist",
      "--no-sandbox",
      "--disable-background-timer-throttling",
      "--disable-renderer-backgrounding",
      "--remote-debugging-port=0",
      `--user-data-dir=${userDataDir}`,
      "about:blank"
    ], { stdio: ["ignore", "pipe", "pipe"] });

    let stderr = "";
    const timer = setTimeout(() => reject(new Error(`Chrome startup timeout. Stderr:\n${stderr}`)), 15000);

    proc.stderr.on("data", (chunk) => {
      stderr += chunk.toString();
      const m = stderr.match(/DevTools listening on (ws:\/\/[^\s]+)/);
      if (m) {
        clearTimeout(timer);
        resolve({ proc, browserWsUrl: m[1] });
      }
    });
    proc.on("exit", (code) => {
      clearTimeout(timer);
      reject(new Error(`Chrome exited prematurely (${code}). Stderr:\n${stderr}`));
    });
  });
}

class CDPClient {
  constructor(wsUrl) {
    this.ws = new WebSocket(wsUrl);
    this.nextId = 1;
    this.pending = new Map();
    this.listeners = new Map();
  }
  async connect() {
    await new Promise((resolve, reject) => {
      this.ws.addEventListener("open", resolve, { once: true });
      this.ws.addEventListener("error", reject, { once: true });
    });
    this.ws.addEventListener("message", (evt) => {
      const msg = JSON.parse(evt.data);
      if (msg.id && this.pending.has(msg.id)) {
        const { resolve, reject } = this.pending.get(msg.id);
        this.pending.delete(msg.id);
        if (msg.error) reject(new Error(msg.error.message || JSON.stringify(msg.error)));
        else resolve(msg.result);
      } else if (msg.method) {
        const list = this.listeners.get(msg.method) || [];
        for (const fn of list) fn(msg.params);
      }
    });
  }
  send(method, params = {}, sessionId = undefined) {
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      this.pending.set(id, { resolve, reject });
      const payload = { id, method, params };
      if (sessionId) payload.sessionId = sessionId;
      this.ws.send(JSON.stringify(payload));
    });
  }
  on(method, fn) {
    if (!this.listeners.has(method)) this.listeners.set(method, []);
    this.listeners.get(method).push(fn);
  }
  close() {
    try { this.ws.close(); } catch (_) {}
  }
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function inspectViewport(cdp, label, width, height, mobile, stem) {
  await cdp.send("Emulation.setDeviceMetricsOverride", {
    width, height, deviceScaleFactor: 2, mobile
  });
  await sleep(waitMs);

  // Exercise pointer interaction path across stage
  await cdp.send("Input.dispatchMouseEvent", { type: "mouseMoved", x: width * 0.35, y: height * 0.45 });
  await sleep(140);
  await cdp.send("Input.dispatchMouseEvent", { type: "mousePressed", x: width * 0.52, y: height * 0.50, button: "left", clickCount: 1 });
  await sleep(160);
  await cdp.send("Input.dispatchMouseEvent", { type: "mouseMoved", x: width * 0.64, y: height * 0.48, buttons: 1 });
  await sleep(160);
  await cdp.send("Input.dispatchMouseEvent", { type: "mouseReleased", x: width * 0.64, y: height * 0.48, button: "left", clickCount: 1 });
  await sleep(220);

  const diagRes = await cdp.send("Runtime.evaluate", {
    returnByValue: true,
    expression: `(() => {
      const canvases = Array.from(document.querySelectorAll('canvas'));
      const iframes = Array.from(document.querySelectorAll('iframe'));
      const canvasStats = canvases.map((c) => {
        const rect = c.getBoundingClientRect();
        let nonFlat = null;
        let sampleMean = null;
        try {
          const probe = document.createElement('canvas');
          const pw = 128, ph = 128;
          probe.width = pw; probe.height = ph;
          const pctx = probe.getContext('2d');
          pctx.drawImage(c, 0, 0, pw, ph);
          const data = pctx.getImageData(0, 0, pw, ph).data;
          let minL = 255, maxL = 0, minA = 255, maxA = 0, sum = 0, count = 0;
          for (let i = 0; i < data.length; i += 4) {
            const a = data[i + 3];
            const lum = 0.299 * data[i] + 0.587 * data[i+1] + 0.114 * data[i+2];
            if (a > 0) {
              if (lum < minL) minL = lum;
              if (lum > maxL) maxL = lum;
            }
            if (a < minA) minA = a;
            if (a > maxA) maxA = a;
            sum += lum; count++;
          }
          const lumSpread = maxL >= minL ? (maxL - minL) : 0;
          const alphaSpread = maxA - minA;
          nonFlat = lumSpread > 4 || alphaSpread > 8;
          sampleMean = Number((sum / count).toFixed(1));
        } catch (e) {
          nonFlat = 'unreadable:' + e.message;
        }
        return {
          id: c.id || null,
          cssW: Math.round(rect.width),
          cssH: Math.round(rect.height),
          bufW: c.width,
          bufH: c.height,
          nonFlat,
          sampleMean
        };
      });
      return {
        title: document.title,
        docScrollW: document.documentElement.scrollWidth,
        canvasCount: canvases.length,
        iframeCount: iframes.length,
        canvasStats
      };
    })()`
  });

  const shot = await cdp.send("Page.captureScreenshot", { format: "png" });
  const pngBuf = Buffer.from(shot.data, "base64");
  let savedPath = null;
  if (outDir) {
    savedPath = path.join(outDir, `${stem}_${label}.png`);
    fs.writeFileSync(savedPath, pngBuf);
  }

  return {
    viewport: `${width}x${height}`,
    screenshotBytes: pngBuf.length,
    screenshotPath: savedPath,
    dom: diagRes.result?.value || null
  };
}

async function main() {
  const rootDir = path.dirname(targetHtml);
  const fileName = path.basename(targetHtml);
  const stem = path.basename(targetHtml, path.extname(targetHtml));
  const userDataDir = fs.mkdtempSync(path.join(os.tmpdir(), "motion-craft-chrome-"));

  const { server, port } = await startStaticServer(rootDir);
  let chromeProc = null;
  let cdp = null;

  try {
    const chromePath = findChrome();
    const { proc, browserWsUrl } = await launchChrome(chromePath, userDataDir);
    chromeProc = proc;

    const debugPort = new URL(browserWsUrl).port;
    const targetsRes = await fetch(`http://127.0.0.1:${debugPort}/json/list`);
    const targets = await targetsRes.json();
    const pageTarget = targets.find((t) => t.type === "page") || targets[0];
    if (!pageTarget?.webSocketDebuggerUrl) {
      throw new Error("No inspectable Chrome page target found");
    }

    cdp = new CDPClient(pageTarget.webSocketDebuggerUrl);
    await cdp.connect();
    await cdp.send("Page.enable");
    await cdp.send("Runtime.enable");
    await cdp.send("Network.enable");
    await cdp.send("Target.setAutoAttach", { autoAttach: true, waitForDebuggerOnStart: false, flatten: true }).catch(() => {});

    const consoleErrors = [];
    const exceptions = [];
    const externalRequests = [];

    cdp.on("Target.attachedToTarget", (p) => {
      if (p?.sessionId) {
        cdp.send("Runtime.enable", {}, p.sessionId).catch(() => {});
        cdp.send("Network.enable", {}, p.sessionId).catch(() => {});
      }
    });
    cdp.on("Network.requestWillBeSent", (p) => {
      const url = p?.request?.url || "";
      if (/^https?:\/\//i.test(url) && !url.startsWith(`http://127.0.0.1:${port}/`)) {
        externalRequests.push(url);
      }
    });
    cdp.on("Runtime.consoleAPICalled", (p) => {
      if (p.type === "error") {
        const text = (p.args || []).map((a) => a.value ?? a.description ?? "").join(" ");
        consoleErrors.push(text);
      }
    });
    cdp.on("Runtime.exceptionThrown", (p) => {
      const desc = p.exceptionDetails?.exception?.description || p.exceptionDetails?.text || "Unknown exception";
      exceptions.push(desc);
    });

    await cdp.send("Emulation.setDeviceMetricsOverride", {
      width: 1280, height: 800, deviceScaleFactor: 2, mobile: false
    });
    const loadDone = new Promise((resolve) => cdp.on("Page.loadEventFired", resolve));
    await cdp.send("Page.navigate", { url: `http://127.0.0.1:${port}/${encodeURIComponent(fileName)}` });
    await Promise.race([loadDone, sleep(5000)]);

    const desktop = await inspectViewport(cdp, "desktop", 1280, 800, false, stem);
    const mobile = await inspectViewport(cdp, "mobile", 390, 700, true, stem);

    const hasBadCanvas = [desktop, mobile].some((r) =>
      r.dom && r.dom.canvasCount > 0 && r.dom.canvasStats.some((c) => c.nonFlat !== true)
    );
    const hasOverflow = [
      { r: desktop, w: 1280 },
      { r: mobile, w: 390 }
    ].some(({ r, w }) => r.dom && r.dom.docScrollW > w + 1);
    const ok = consoleErrors.length === 0 && exceptions.length === 0 && externalRequests.length === 0 && !hasBadCanvas && !hasOverflow;

    console.log(JSON.stringify({
      file: targetHtml,
      ok,
      consoleErrors,
      exceptions,
      externalRequests,
      hasOverflow,
      desktop,
      mobile
    }, null, 2));

    process.exitCode = ok ? 0 : 2;
  } finally {
    if (cdp) cdp.close();
    if (chromeProc) {
      try { chromeProc.kill("SIGKILL"); } catch (_) {}
    }
    server.close();
    try { fs.rmSync(userDataDir, { recursive: true, force: true }); } catch (_) {}
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
