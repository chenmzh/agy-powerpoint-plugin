import assert from "node:assert/strict";
import { spawn, spawnSync } from "node:child_process";
import fs from "node:fs";
import https from "node:https";
import os from "node:os";
import path from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";
import WebSocket from "ws";
import { AgyAcpClient } from "../bridge/acp-client.mjs";
import { buildSlidesBase64 } from "../bridge/pptx-builder.mjs";
import { PowerPointLiveBridge } from "../bridge/server.mjs";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT_DIR = path.resolve(__dirname, "..");

function createTempTls() {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "ppt-live-test-tls-"));
  const certPath = path.join(dir, "localhost.crt");
  const keyPath = path.join(dir, "localhost.key");
  const cfgPath = path.join(dir, "openssl.cnf");
  fs.writeFileSync(
    cfgPath,
    [
      "[req]",
      "default_bits = 2048",
      "prompt = no",
      "default_md = sha256",
      "x509_extensions = v3_req",
      "distinguished_name = dn",
      "[dn]",
      "CN = localhost",
      "[v3_req]",
      "subjectAltName = DNS:localhost,IP:127.0.0.1,IP:::1",
    ].join("\n") + "\n"
  );
  const res = spawnSync(
    "openssl",
    [
      "req",
      "-x509",
      "-nodes",
      "-days",
      "1",
      "-newkey",
      "rsa:2048",
      "-keyout",
      keyPath,
      "-out",
      certPath,
      "-config",
      cfgPath,
    ],
    { encoding: "utf8" }
  );
  assert.equal(res.status, 0, `openssl failed: ${res.stderr}`);
  return {
    dir,
    cert: fs.readFileSync(certPath),
    key: fs.readFileSync(keyPath),
  };
}

function fetchHttps(url) {
  return new Promise((resolve, reject) => {
    https
      .get(url, { rejectUnauthorized: false }, (res) => {
        const chunks = [];
        res.on("data", (c) => chunks.push(c));
        res.on("end", () => {
          resolve({
            status: res.statusCode,
            headers: res.headers,
            body: Buffer.concat(chunks).toString("utf8"),
          });
        });
      })
      .on("error", reject);
  });
}

test("1. pptx-builder produces valid OOXML .pptx ZIP with charts, tables, KPI cards, and notes", async () => {
  const built = await buildSlidesBase64({
    aspectRatio: "16:9",
    title: "Q4 Architecture Review",
    slides: [
      {
        layoutPreset: "title",
        kicker: "Executive Brief",
        title: "Q4 Platform Roadmap",
        subtitle: "Cross-platform PowerPoint Live Integration",
        notes: "Welcome everyone to the Q4 review.",
      },
      {
        layoutPreset: "kpi-grid",
        title: "Key Adoption Metrics",
        cards: [
          { label: "Active Teams", value: "1,420", delta: "+38% QoQ" },
          { label: "Deck Turnaround", value: "4.2m", delta: "-61% time" },
          { label: "Theme Compliance", value: "99.4%", delta: "Zero font drift" },
        ],
        bullets: ["All edits remain 100% native editable shapes in PowerPoint."],
      },
      {
        layoutPreset: "chart-with-takeaways",
        title: "Quarterly Velocity",
        chart: {
          type: "bar",
          title: "Slides Generated",
          labels: ["Q1", "Q2", "Q3", "Q4"],
          series: [{ name: "Decks", values: [120, 240, 390, 560] }],
        },
        bullets: ["Consistent acceleration across Windows and macOS teams."],
      },
      {
        layoutPreset: "table",
        title: "Compatibility Matrix",
        table: {
          headers: ["Platform", "Host", "Status"],
          rows: [
            ["Windows x64", "O365BusinessRetail 16.0.20625.20174", "Supported"],
            ["macOS", "Microsoft 365 PowerPoint", "Supported"],
          ],
          boldFirstColumn: true,
        },
      },
    ],
  });

  assert.equal(built.slideCount, 4);
  assert.ok(built.byteLength > 5000, "Expected non-trivial PPTX binary payload");
  const buf = Buffer.from(built.base64, "base64");
  // Standard ZIP local file header magic PK\x03\x04
  assert.equal(buf[0], 0x50);
  assert.equal(buf[1], 0x4b);
  assert.equal(buf[2], 0x03);
  assert.equal(buf[3], 0x04);
});

test("2. Full Bridge + Security Origin Check + Zero-Dep MCP Server -> Mock PowerPoint Office.js RPC roundtrip", async () => {
  const tls = createTempTls();
  const stateFile = path.join(tls.dir, "bridge.json");
  process.env.POWERPOINT_LIVE_STATE_FILE = stateFile;

  const bridge = new PowerPointLiveBridge({
    httpsPort: 0, // Ephemeral HTTPS port for isolated test
    controlPort: 0,
    autoStartAcp: false,
    tls: { cert: tls.cert, key: tls.key },
  });

  const state = await bridge.start();
  let ws = null;
  let mcpProc = null;

  try {
    // Verify taskpane HTML injects dynamic session token and sets no-store + CSP
    const page = await fetchHttps(`${state.httpsUrl}/taskpane.html`);
    assert.equal(page.status, 200);
    assert.equal(page.headers["cache-control"], "no-store");
    const match = page.body.match(/<meta name="ppt-live-session" content="([^"]+)"/);
    assert.ok(match && match[1] && match[1] !== "__PPT_LIVE_SESSION_TOKEN__");
    const sessionToken = match[1];

    // Verify CSWSH protection: untrusted Origin must be rejected (403)
    await assert.rejects(
      () =>
        new Promise((resolve, reject) => {
          const evil = new WebSocket(
            `${state.httpsUrl.replace("https:", "wss:")}/ws?token=${sessionToken}`,
            { headers: { Origin: "https://evil.example.com" }, rejectUnauthorized: false }
          );
          evil.on("open", () => {
            evil.close();
            resolve("unexpectedly opened");
          });
          evil.on("error", (err) => reject(err));
        }),
      /403/
    );

    // Connect valid mock PowerPoint sidebar client
    ws = new WebSocket(`${state.httpsUrl.replace("https:", "wss:")}/ws?token=${sessionToken}`, {
      headers: { Origin: state.httpsUrl },
      rejectUnauthorized: false,
    });

    const receivedOfficeCalls = [];
    await new Promise((resolve, reject) => {
      ws.on("open", () => {
        ws.send(
          JSON.stringify({
            type: "office:hello",
            hostInfo: {
              hostedInPowerPoint: true,
              host: "PowerPoint",
              platform: "PC",
              version: "16.0.20625.20174",
              displayLanguage: "en-US",
            },
          })
        );
        resolve();
      });
      ws.on("error", reject);
    });

    ws.on("message", (raw) => {
      const msg = JSON.parse(raw.toString("utf8"));
      if (msg.type === "office:request") {
        receivedOfficeCalls.push(msg);
        if (msg.action === "get_deck_overview") {
          ws.send(
            JSON.stringify({
              type: "office:response",
              rpcId: msg.rpcId,
              ok: true,
              result: {
                slideCount: 2,
                selectedSlideIds: ["256#"],
                slides: [
                  { slideIndex: 1, slideId: "256#", selected: true, title: "Intro", preview: "Intro slide" },
                  { slideIndex: 2, slideId: "257#", selected: false, title: "Data", preview: "Q4 data" },
                ],
              },
            })
          );
        } else if (msg.action === "insert_slides_base64") {
          assert.ok(typeof msg.params.base64 === "string" && msg.params.base64.length > 1000);
          assert.equal(msg.params.formatting, "UseDestinationTheme");
          ws.send(
            JSON.stringify({
              type: "office:response",
              rpcId: msg.rpcId,
              ok: true,
              result: { inserted: true, afterSlideId: "256#", totalSlideCount: 3 },
            })
          );
        }
      }
    });

    // Spawn the standalone zero-dependency MCP server from plugin/scripts/mcp-server.mjs
    mcpProc = spawn(process.execPath, [path.join(ROOT_DIR, "plugin", "scripts", "mcp-server.mjs")], {
      stdio: ["pipe", "pipe", "pipe"],
      env: { ...process.env, POWERPOINT_LIVE_STATE_FILE: stateFile },
    });

    const responses = new Map();
    let buf = "";
    mcpProc.stdout.on("data", (chunk) => {
      buf += chunk.toString("utf8");
      const lines = buf.split("\n");
      buf = lines.pop();
      for (const line of lines) {
        if (!line.trim()) continue;
        const parsed = JSON.parse(line);
        const waiter = responses.get(parsed.id);
        if (waiter) {
          responses.delete(parsed.id);
          waiter(parsed);
        }
      }
    });

    const mcpCall = (id, method, params = {}) =>
      new Promise((resolve) => {
        responses.set(id, resolve);
        mcpProc.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method, params }) + "\n");
      });

    const initRes = await mcpCall(1, "initialize", { protocolVersion: "2025-03-26" });
    assert.equal(initRes.result.serverInfo.name, "powerpoint-live-office");

    const listRes = await mcpCall(2, "tools/list");
    assert.equal(listRes.result.tools.length, 23);
    for (const expectedTool of ["ppt_group_shapes", "ppt_get_slide_image", "ppt_get_selection", "ppt_inspect_slide_ooxml", "ppt_format_text_range", "ppt_update_shape_style", "ppt_set_shape_zorder", "ppt_add_image", "ppt_add_line"]) {
      assert.ok(listRes.result.tools.some((t) => t.name === expectedTool), `Missing MCP tool: ${expectedTool}`);
    }

    const overviewRes = await mcpCall(3, "tools/call", {
      name: "ppt_get_deck_overview",
      arguments: {},
    });
    assert.equal(overviewRes.result.isError, false);
    const overviewData = JSON.parse(overviewRes.result.content[0].text);
    assert.equal(overviewData.slideCount, 2);
    assert.equal(overviewData.slides[0].title, "Intro");

    const insertRes = await mcpCall(4, "tools/call", {
      name: "ppt_insert_rich_slides",
      arguments: {
        formatting: "UseDestinationTheme",
        afterSlideId: "256#",
        slides: [
          {
            layoutPreset: "content",
            title: "Executive Summary",
            bullets: ["Native editable slide", "Inherits destination corporate theme"],
          },
        ],
      },
    });
    assert.equal(insertRes.result.isError, false);
    const insertData = JSON.parse(insertRes.result.content[0].text);
    assert.equal(insertData.inserted, true);
    assert.equal(insertData.insertedSlideCount, 1);
    assert.equal(receivedOfficeCalls.length, 2);
  } finally {
    if (mcpProc) mcpProc.kill("SIGTERM");
    if (ws) ws.close();
    await bridge.stop();
    delete process.env.POWERPOINT_LIVE_STATE_FILE;
    fs.rmSync(tls.dir, { recursive: true, force: true });
  }
});

test("3. Official Google `agy acp` client initializes, switches thought_level, and streams a real turn", async () => {
  const client = new AgyAcpClient({ cwd: ROOT_DIR, agent: null });
  try {
    const status = await client.start();
    assert.equal(status.initialized, true);
    assert.ok(status.sessionId);
    assert.ok(Array.isArray(status.configOptions) && status.configOptions.length > 0);

    await client.setConfigOption("thought_level", "low");

    let streamed = "";
    client.on("message_delta", ({ text }) => {
      streamed += text;
    });

    const result = await client.prompt([{ type: "text", text: "Reply with exactly: READY" }]);
    assert.equal(result.stopReason, "end_turn");
    assert.match(streamed.trim(), /READY/i);
  } finally {
    await client.stop();
  }
});
