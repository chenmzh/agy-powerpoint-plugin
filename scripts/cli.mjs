#!/usr/bin/env node
/**
 * Unified cross-platform, cross-agent CLI for PowerPoint Live (Windows / macOS / Linux):
 *   node scripts/cli.mjs start [--backend auto|agy|acp|mcp-only] [--acp-cmd <bin>] [--acp-args "<args>"] [--port <n>]
 *   node scripts/cli.mjs bootstrap [--port <n>]
 *   node scripts/cli.mjs setup [--skip-cert-trust] [--skip-plugin-install]
 *   node scripts/cli.mjs sideload [install|uninstall] [--port <n>] [--method Developer|TrustedCatalog] [--clear-cache]
 *   node scripts/cli.mjs register [all|antigravity|claude-code|codex|gemini-cli|cursor|windsurf|vscode|generic] [--apply]
 *   node scripts/cli.mjs skills [list|mount|unmount] [all|aesthetic|engineering|<skill>...] [--target auto|all|agy|claude|codex|gemini|agents|project] [--dir <path>] [--mode copy|symlink]
 *   node scripts/cli.mjs validate
 *   node scripts/cli.mjs icons
 *   node scripts/cli.mjs dist
 */
import { spawnSync } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import zlib from "node:zlib";
import { fileURLToPath } from "node:url";
import { parseArgString } from "../bridge/acp-client.mjs";
import { PowerPointLiveBridge } from "../bridge/server.mjs";
import {
  DEFAULT_HTTPS_PORT,
  generateFallbackCert,
  getStateDir,
  resolveAgyCommand,
  resolveCertFiles,
  resolveExecutable,
  spawnSyncCrossPlatform,
} from "../bridge/state.mjs";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const PLUGIN_DIR = path.join(ROOT, "plugin");
const MCP_SCRIPT = path.join(PLUGIN_DIR, "scripts", "mcp-server.mjs");
const MANIFEST = path.join(ROOT, "addin", "manifest.xml");
const ICONS_DIR = path.join(ROOT, "addin", "public", "icons");
const OPTIONAL_SKILLS_DIR = path.join(ROOT, "optional-skills");
const DIST_DIR = path.join(ROOT, "dist");
const MAC_WEF = path.join(os.homedir(), "Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef/powerpoint-live-manifest.xml");
const INSTALL_STATE_PATH = () => path.join(getStateDir(), "install.json");
const IS_WIN = process.platform === "win32";
const IS_MAC = process.platform === "darwin";

function getFlag(args, name, fallback = null) {
  for (let i = 0; i < args.length; i++) {
    if (args[i] === name && args[i + 1] !== undefined) return args[i + 1];
    if (args[i].startsWith(`${name}=`)) return args[i].slice(name.length + 1);
  }
  return fallback;
}

function parsePort(raw, fallback = DEFAULT_HTTPS_PORT) {
  if (raw === null || raw === undefined || raw === "") return fallback;
  const n = Number(raw);
  if (!Number.isInteger(n) || n < 1 || n > 65535) {
    throw new Error(`Invalid port "${raw}". Expected an integer between 1 and 65535.`);
  }
  return n;
}

function execStep(label, cmd, args, { shell = false, allowFail = false } = {}) {
  console.log(`\n==> ${label}`);
  const r = spawnSyncCrossPlatform(cmd, args, { cwd: ROOT, stdio: "inherit", shell });
  if (r.status !== 0 && !allowFail) process.exit(r.status || 1);
  return r.status === 0;
}

function cleanAppleDouble(dir = PLUGIN_DIR) {
  if (IS_MAC && fs.existsSync(dir)) spawnSync("dot_clean", ["-m", dir], { stdio: "ignore" });
}

/* -------------------- Shared CRC32 + Zero-Dep PNG & ZIP Builders -------------------- */

const CRC = Uint32Array.from({ length: 256 }, (_, n) => {
  let c = n;
  for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
  return c >>> 0;
});

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const head = Buffer.alloc(8);
  head.writeUInt32BE(data.length, 0);
  head.write(type, 4, "ascii");
  const crc = Buffer.alloc(4);
  crc.writeUInt32BE(crc32(Buffer.concat([head.subarray(4), data])), 0);
  return Buffer.concat([head, data, crc]);
}

function inRR(x, y, rx, ry, rw, rh, r) {
  const dx = x - Math.max(rx + r, Math.min(x, rx + rw - r));
  const dy = y - Math.max(ry + r, Math.min(y, ry + rh - r));
  return dx * dx + dy * dy <= r * r;
}

function sampleIcon(u, v) {
  const x = u * 256, y = v * 256, bdx = x - 192, bdy = y - 76, bd = Math.hypot(bdx, bdy);
  if (bd <= 26) {
    if (bd > 22) return [255, 255, 255, 255];
    return Math.pow(Math.abs(bdx) / 15, 0.55) + Math.pow(Math.abs(bdy) / 15, 0.55) <= 1 ? [255, 200, 62, 255] : [29, 36, 51, 255];
  }
  if (!inRR(x, y, 26, 26, 204, 204, 44)) return [0, 0, 0, 0];
  if (inRR(x, y, 64, 72, 132, 106, 14)) {
    if (inRR(x, y, 80, 88, 62, 12, 6)) return [196, 62, 28, 255];
    if (inRR(x, y, 80, 112, 52, 8, 4)) return [120, 86, 78, 255];
    if (inRR(x, y, 80, 128, 44, 8, 4)) return [150, 118, 110, 255];
    if (inRR(x, y, 80, 144, 38, 8, 4)) return [172, 144, 138, 255];
    if (inRR(x, y, 144, 132, 10, 24, 3)) return [224, 109, 68, 255];
    if (inRR(x, y, 158, 120, 10, 36, 3)) return [196, 62, 28, 255];
    if (inRR(x, y, 172, 108, 10, 48, 3)) return [140, 38, 18, 255];
    const t = (x + y - 136) / 240;
    return [255, Math.round(255 - t * 18), Math.round(255 - t * 24), 255];
  }
  const t = Math.max(0, Math.min(1, (x + y - 52) / 408));
  return [Math.round(210 - t * 70), Math.round(71 - t * 33), Math.round(38 - t * 20), 255];
}

function cmdIcons() {
  fs.mkdirSync(ICONS_DIR, { recursive: true });
  for (const size of [16, 32, 64, 80, 128]) {
    const stride = size * 4;
    const raw = Buffer.alloc((stride + 1) * size);
    for (let y = 0; y < size; y++) {
      for (let x = 0; x < size; x++) {
        let r = 0, g = 0, b = 0, a = 0;
        for (let sy = 0; sy < 4; sy++) {
          for (let sx = 0; sx < 4; sx++) {
            const [pr, pg, pb, pa] = sampleIcon((x + (sx + 0.5) / 4) / size, (y + (sy + 0.5) / 4) / size);
            r += pr * (pa / 255); g += pg * (pa / 255); b += pb * (pa / 255); a += pa;
          }
        }
        const alpha = a / 16;
        if (alpha > 0.5) {
          const inv = 255 / a, idx = y * (stride + 1) + 1 + x * 4;
          raw[idx] = Math.min(255, Math.round(r * inv));
          raw[idx + 1] = Math.min(255, Math.round(g * inv));
          raw[idx + 2] = Math.min(255, Math.round(b * inv));
          raw[idx + 3] = Math.min(255, Math.round(alpha));
        }
      }
    }
    const ihdr = Buffer.alloc(13);
    ihdr.writeUInt32BE(size, 0); ihdr.writeUInt32BE(size, 4); ihdr[8] = 8; ihdr[9] = 6;
    const png = Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), pngChunk("IHDR", ihdr), pngChunk("IDAT", zlib.deflateSync(raw, { level: 9 })), pngChunk("IEND", Buffer.alloc(0))]);
    fs.writeFileSync(path.join(ICONS_DIR, `icon-${size}.png`), png);
  }
  console.log(`Generated ribbon PNG icons in ${ICONS_DIR}`);
}

function encodeDosDateTime(date = new Date()) {
  const yr = Math.max(1980, Math.min(2107, date.getUTCFullYear()));
  const dosDate = ((yr - 1980) << 9) | ((date.getUTCMonth() + 1) << 5) | date.getUTCDate();
  const dosTime = (date.getUTCHours() << 11) | (date.getUTCMinutes() << 5) | Math.floor(date.getUTCSeconds() / 2);
  return { dosDate, dosTime };
}

/** Zero-dependency pure-Node ZIP builder (valid MS-DOS timestamps + POSIX 0755 bits). */
export function writeZipFile(outPath, entries) {
  const { dosDate, dosTime } = encodeDosDateTime();
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const { name, data, executable } of entries) {
    const nameBuf = Buffer.from(name.replace(/\\/g, "/"), "utf8");
    const comp = zlib.deflateRawSync(data, { level: 6 });
    const crc = crc32(data);
    const lfh = Buffer.alloc(30);
    lfh.writeUInt32LE(0x04034b50, 0);
    lfh.writeUInt16LE(20, 4);
    lfh.writeUInt16LE(0x0800, 6);
    lfh.writeUInt16LE(8, 8);
    lfh.writeUInt16LE(dosTime, 10);
    lfh.writeUInt16LE(dosDate, 12);
    lfh.writeUInt32LE(crc, 14);
    lfh.writeUInt32LE(comp.length, 18);
    lfh.writeUInt32LE(data.length, 22);
    lfh.writeUInt16LE(nameBuf.length, 26);

    const cdh = Buffer.alloc(46);
    cdh.writeUInt32LE(0x02014b50, 0);
    cdh.writeUInt16LE(0x0314, 4);
    cdh.writeUInt16LE(20, 6);
    cdh.writeUInt16LE(0x0800, 8);
    cdh.writeUInt16LE(8, 10);
    cdh.writeUInt16LE(dosTime, 12);
    cdh.writeUInt16LE(dosDate, 14);
    cdh.writeUInt32LE(crc, 16);
    cdh.writeUInt32LE(comp.length, 20);
    cdh.writeUInt32LE(data.length, 24);
    cdh.writeUInt16LE(nameBuf.length, 28);
    cdh.writeUInt32LE(((executable ? 0o100755 : 0o100644) << 16) >>> 0, 38);
    cdh.writeUInt32LE(offset, 42);

    localParts.push(lfh, nameBuf, comp);
    centralParts.push(cdh, nameBuf);
    offset += lfh.length + nameBuf.length + comp.length;
  }

  const centralBuf = Buffer.concat(centralParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(centralBuf.length, 12);
  eocd.writeUInt32LE(offset, 16);

  fs.mkdirSync(path.dirname(outPath), { recursive: true });
  fs.writeFileSync(outPath, Buffer.concat([...localParts, centralBuf, eocd]));
}

/* -------------------- OS User-Store Root CA Trust (No Admin/Sudo) -------------------- */

function trustRootCaInUserStore(caCertPath) {
  if (IS_WIN) {
    const ok = execStep(
      "Trusting Local Root CA in Windows CurrentUser Root store (no admin required)",
      "certutil.exe",
      ["-user", "-addstore", "Root", caCertPath],
      { allowFail: true }
    );
    if (!ok) {
      console.warn(`[warn] Could not trust Root CA automatically. Run manually:\n  certutil -user -addstore Root "${caCertPath}"`);
    }
    return ok;
  }
  if (IS_MAC) {
    const loginKeychain = path.join(os.homedir(), "Library", "Keychains", "login.keychain-db");
    // NOTE: Omit `-d` (admin store) so trust applies to the current user without sudo/admin privileges!
    const ok = execStep(
      "Trusting Local Root CA in macOS user login Keychain (no sudo required)",
      "security",
      ["add-trusted-cert", "-r", "trustRoot", "-k", loginKeychain, caCertPath],
      { allowFail: true }
    );
    if (!ok) {
      console.warn(`[warn] Could not trust Root CA automatically. Run manually:\n  security add-trusted-cert -r trustRoot -k "${loginKeychain}" "${caCertPath}"`);
    }
    return ok;
  }
  console.log(`\n[linux] Generated Local Root CA at ${caCertPath}.`);
  console.log("  For PowerPoint on the Web (Chrome/Edge/Firefox on Linux), trust the Root CA:");
  console.log(`  certutil -d sql:$HOME/.pki/nssdb -A -t "CT,," -n "PowerPoint Live Local Root CA" -i "${caCertPath}"`);
  return true;
}

function getManifestForPort(port) {
  if (Number(port) === 38443) return MANIFEST;
  const out = path.join(getStateDir(), `manifest-${port}.xml`);
  fs.mkdirSync(path.dirname(out), { recursive: true });
  fs.writeFileSync(out, fs.readFileSync(MANIFEST, "utf8").replaceAll("https://localhost:38443", `https://localhost:${port}`));
  return out;
}

function readInstallState() {
  try { return JSON.parse(fs.readFileSync(INSTALL_STATE_PATH(), "utf8")); } catch { return {}; }
}

function writeInstallState(patch) {
  const filePath = INSTALL_STATE_PATH();
  fs.mkdirSync(path.dirname(filePath), { recursive: true, mode: 0o700 });
  const merged = { ...readInstallState(), ...patch, updatedAt: new Date().toISOString() };
  fs.writeFileSync(filePath, JSON.stringify(merged, null, 2) + "\n");
}

function mergeJsonFile(filePath, sectionKey, entryKey, entryValue) {
  let existing = {};
  if (fs.existsSync(filePath)) {
    const raw = fs.readFileSync(filePath, "utf8").trim();
    if (raw) existing = JSON.parse(raw);
  }
  if (!existing || typeof existing !== "object" || Array.isArray(existing)) {
    throw new Error(`Cannot merge into non-object JSON file: ${filePath}`);
  }
  existing[sectionKey] = { ...(existing[sectionKey] || {}), [entryKey]: entryValue };
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  fs.writeFileSync(filePath, JSON.stringify(existing, null, 2) + "\n");
}

/* -------------------- Commands: validate, setup, bootstrap, register, sideload, start, dist -------------------- */

function cmdValidate() {
  cleanAppleDouble();
  const agy = resolveAgyCommand();
  if (agy.found) {
    execStep("Google Antigravity strict plugin validation", agy.command, ["plugin", "validate", "--strict", PLUGIN_DIR], { shell: agy.shell });
  } else {
    console.log("\n==> Skipping `agy plugin validate` (`agy` CLI not installed; validating plugin.json schema locally).");
    const manifest = JSON.parse(fs.readFileSync(path.join(PLUGIN_DIR, "plugin.json"), "utf8"));
    if (!/^[a-z0-9]+(-[a-z0-9]+)*$/.test(manifest.name || "")) throw new Error("Invalid plugin.json name");
  }
  // Invoke office-addin-manifest's JS CLI directly via Node (avoids Windows npx.cmd shell quoting issues!)
  const manifestCli = path.join(ROOT, "node_modules", "office-addin-manifest", "lib", "cli.js");
  if (fs.existsSync(manifestCli)) {
    execStep("Microsoft Office Add-in manifest validation", process.execPath, [manifestCli, "validate", MANIFEST]);
  }
  for (const s of [16, 32, 64, 80, 128]) {
    if (!fs.existsSync(path.join(ICONS_DIR, `icon-${s}.png`))) {
      console.error(`Missing icon-${s}.png`);
      process.exit(1);
    }
  }
  console.log("\nAll available plugin & manifest checks passed.");
}

function cmdSetup(args = []) {
  if (Number(process.versions.node.split(".")[0]) < 20) throw new Error(`Node.js >= 20 required (got ${process.versions.node})`);
  if (!fs.existsSync(path.join(ICONS_DIR, "icon-16.png"))) cmdIcons();

  const detected = ["agy", "claude", "codex", "gemini", "opencode"].filter((bin) => resolveExecutable(bin).found);
  console.log(`\n==> Detected local agent CLIs: ${detected.length ? detected.join(", ") : "none (Universal MCP Bridge mode ready)"}`);

  let certInfo = resolveCertFiles();
  if (!certInfo || (certInfo.source === "local-pki" && (!certInfo.ca || !fs.existsSync(certInfo.ca)))) {
    const pki = generateFallbackCert(undefined, { force: true });
    console.log(`\n==> Generated pure-Node 2-cert PKI:\n    Root CA : ${pki.ca}\n    Server  : ${pki.cert}`);
    if (!args.includes("--skip-cert-trust")) {
      const trusted = trustRootCaInUserStore(pki.ca);
      writeInstallState({ certTrusted: trusted, caPath: pki.ca });
    }
    certInfo = resolveCertFiles();
  } else {
    console.log(`\n==> Found existing TLS certificate (${certInfo.source}): ${certInfo.cert}`);
    if (certInfo.source === "local-pki" && certInfo.ca && !readInstallState().certTrusted && !args.includes("--skip-cert-trust")) {
      const trusted = trustRootCaInUserStore(certInfo.ca);
      writeInstallState({ certTrusted: trusted, caPath: certInfo.ca, certSource: certInfo.source });
    } else if (certInfo.source !== "local-pki") {
      writeInstallState({ certTrusted: true, certSource: certInfo.source });
    }
  }

  cmdValidate();
  const agy = resolveAgyCommand();
  if (agy.found && !args.includes("--skip-plugin-install")) {
    execStep("Installing Antigravity plugin (`agy plugin install ./plugin`)", agy.command, ["plugin", "install", PLUGIN_DIR], { shell: agy.shell });
    writeInstallState({ agyPluginInstalledFrom: PLUGIN_DIR });
  }
  console.log("\nSetup complete!");
  console.log("  1. Sideload into PowerPoint : npm run sideload");
  console.log("  2. Register with your agent : npm run register -- all");
  console.log("  3. Start the live bridge    : npm start");
}

/**
 * Idempotent one-click launcher bootstrap (called by `start.bat` & `start.sh`):
 * guarantees TLS cert trust, AGY plugin install (if `agy` exists), and PowerPoint sideload
 * pointing to THIS exact directory even if another cert pre-existed or the folder was moved!
 */
function cmdBootstrap(args = []) {
  const port = parsePort(getFlag(args, "--port"), DEFAULT_HTTPS_PORT);
  const manifestPath = getManifestForPort(port);
  const st = readInstallState();
  const cert = resolveCertFiles();
  const agy = resolveAgyCommand();

  const needsSetup =
    !cert ||
    (cert.source === "local-pki" && (!cert.ca || !fs.existsSync(cert.ca))) ||
    !st.certTrusted ||
    (agy.found && st.agyPluginInstalledFrom !== PLUGIN_DIR);

  if (needsSetup) cmdSetup([]);

  const needsSideload =
    (IS_WIN || IS_MAC) &&
    (st.sideloadedManifest !== manifestPath || (IS_MAC && !fs.existsSync(MAC_WEF)));

  if (needsSideload) cmdSideload(["install", "--port", String(port)]);
}

function buildAgentConfigs() {
  const mcpPath = MCP_SCRIPT;
  const serverEntry = { command: "node", args: [mcpPath] };
  const vscodeEntry = { type: "stdio", command: "node", args: [mcpPath] };
  const mcpJson = { mcpServers: { "powerpoint-live": serverEntry } };
  const vscodeJson = { servers: { "powerpoint-live": vscodeEntry } };
  const tomlPath = mcpPath.replace(/\\/g, "\\\\");
  return {
    antigravity: { title: "Google Antigravity (agy)", text: `agy plugin install "${PLUGIN_DIR}"` },
    "claude-code": {
      title: "Claude Code",
      text: `# Option 1 — CLI:\nclaude mcp add powerpoint-live -- node "${mcpPath}"\n\n# Option 2 — .mcp.json:\n${JSON.stringify(mcpJson, null, 2)}`,
      serverEntry,
    },
    codex: {
      title: "OpenAI Codex CLI",
      text: `# Option 1 — CLI:\ncodex mcp add powerpoint-live -- node "${mcpPath}"\n\n# Option 2 — ~/.codex/config.toml:\n[mcp_servers.powerpoint-live]\ncommand = "node"\nargs = ["${tomlPath}"]`,
    },
    "gemini-cli": { title: "Gemini CLI (~/.gemini/settings.json)", text: JSON.stringify(mcpJson, null, 2) },
    cursor: { title: "Cursor (~/.cursor/mcp.json or .cursor/mcp.json)", text: JSON.stringify(mcpJson, null, 2), serverEntry },
    windsurf: { title: "Windsurf (~/.codeium/windsurf/mcp_config.json)", text: JSON.stringify(mcpJson, null, 2) },
    vscode: { title: "VS Code Copilot (.vscode/mcp.json)", text: JSON.stringify(vscodeJson, null, 2), vscodeEntry },
    generic: { title: "Any MCP-compatible Agent (Claude Desktop / Zed / OpenCode / Cline)", text: JSON.stringify(mcpJson, null, 2) },
  };
}

function cmdRegister(args) {
  const target = (args.find((a) => !a.startsWith("-")) || "all").toLowerCase();
  const apply = args.includes("--apply");
  const configs = buildAgentConfigs();

  if (target === "all") {
    for (const [key, cfg] of Object.entries(configs)) console.log(`\n=== ${cfg.title} (${key}) ===\n${cfg.text}`);
    console.log(`\nTip: Run \`node scripts/cli.mjs register <agent> --apply\` to apply supported configs safely (merges existing JSON).`);
    return;
  }

  const entry = configs[target];
  if (!entry) {
    console.error(`Unknown agent "${target}". Supported: all, ${Object.keys(configs).join(", ")}`);
    process.exit(1);
  }
  console.log(`\n=== ${entry.title} ===\n${entry.text}\n`);
  if (!apply) return;

  if (target === "antigravity") {
    cleanAppleDouble();
    const agy = resolveAgyCommand();
    if (!agy.found) {
      console.error("`agy` CLI was not found on PATH. Install Antigravity CLI first or use another agent target.");
      process.exit(1);
    }
    execStep("Installing Antigravity plugin", agy.command, ["plugin", "install", PLUGIN_DIR], { shell: agy.shell });
  } else if (target === "claude-code") {
    const claude = resolveExecutable("claude");
    if (claude.found) {
      execStep("Registering MCP in Claude Code", claude.command, ["mcp", "add", "powerpoint-live", "--", "node", MCP_SCRIPT], { shell: claude.shell });
    } else {
      const out = path.join(process.cwd(), ".mcp.json");
      mergeJsonFile(out, "mcpServers", "powerpoint-live", entry.serverEntry);
      console.log(`Merged powerpoint-live into ${out}`);
    }
  } else if (target === "codex") {
    const codex = resolveExecutable("codex");
    if (codex.found) {
      execStep("Registering MCP in Codex CLI", codex.command, ["mcp", "add", "powerpoint-live", "--", "node", MCP_SCRIPT], { shell: codex.shell });
    } else {
      console.log("`codex` CLI not found on PATH; paste the TOML block above into ~/.codex/config.toml.");
    }
  } else if (target === "cursor") {
    const out = path.join(process.cwd(), ".cursor", "mcp.json");
    mergeJsonFile(out, "mcpServers", "powerpoint-live", entry.serverEntry);
    console.log(`Merged powerpoint-live into ${out}`);
  } else if (target === "vscode") {
    const out = path.join(process.cwd(), ".vscode", "mcp.json");
    mergeJsonFile(out, "servers", "powerpoint-live", entry.vscodeEntry);
    console.log(`Merged powerpoint-live into ${out}`);
  } else {
    console.log(`Note: --apply is manual-paste for "${target}". Copy the JSON block above into your ${entry.title} config.`);
  }
}

function cmdSideload(args = []) {
  const op = (args.find((a) => !a.startsWith("-")) || "install").toLowerCase();
  const port = parsePort(getFlag(args, "--port"), DEFAULT_HTTPS_PORT);
  const manifestPath = getManifestForPort(port);

  if (IS_MAC) {
    try {
      if (op === "uninstall" || op === "remove") {
        if (fs.existsSync(MAC_WEF)) fs.unlinkSync(MAC_WEF);
        writeInstallState({ sideloadedManifest: null });
        return console.log(`Removed macOS manifest (${MAC_WEF}).`);
      }
      fs.mkdirSync(path.dirname(MAC_WEF), { recursive: true });
      fs.copyFileSync(manifestPath, MAC_WEF);
      writeInstallState({ sideloadedManifest: manifestPath });
      return console.log(`Installed macOS manifest -> ${MAC_WEF}\nRestart PowerPoint, then open Home -> PowerPoint Live -> Open Sidebar.`);
    } catch (err) {
      if (err?.code === "EPERM" || err?.code === "EACCES") {
        console.error(`\n[macOS TCC] This terminal/agent does not have permission to write inside PowerPoint's sandbox container:\n  ${path.dirname(MAC_WEF)}`);
        console.error("\nRun this once in macOS Terminal.app (or grant Full Disk Access in System Settings -> Privacy & Security):");
        console.error(`  mkdir -p "${path.dirname(MAC_WEF)}" && cp "${manifestPath}" "${MAC_WEF}"\n`);
        process.exit(1);
      }
      throw err;
    }
  }
  if (IS_WIN) {
    const psArgs = ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", path.join(ROOT, "scripts/windows-sideload.ps1"), "-ManifestPath", manifestPath];
    if (op === "uninstall" || op === "remove") psArgs.push("-Uninstall");
    if (args.includes("--clear-cache")) psArgs.push("-ClearCache");
    const method = getFlag(args, "--method");
    if (method) psArgs.push("-Method", method);
    execStep("Windows Office 16.0 sideload", "powershell.exe", psArgs);
    writeInstallState({ sideloadedManifest: op === "uninstall" || op === "remove" ? null : manifestPath });
    return;
  }
  console.log("Linux / PowerPoint for the Web sideloading:");
  console.log("  1. Open https://www.office.com/launch/powerpoint in Chrome/Edge.");
  console.log("  2. Click Home -> Add-ins -> More Add-ins -> Upload My Add-in.");
  console.log(`  3. Select: ${manifestPath}`);
}

async function cmdStart(args = []) {
  if (!resolveCertFiles()) {
    const fb = generateFallbackCert();
    console.warn(`[warn] Generated local PKI cert at ${fb.cert}. Run \`npm run setup\` once to trust ${fb.ca} in your OS.`);
  }
  const cert = resolveCertFiles();
  const port = parsePort(getFlag(args, "--port"), DEFAULT_HTTPS_PORT);
  const backend = getFlag(args, "--backend", process.env.POWERPOINT_LIVE_BACKEND || "auto");
  const acpCommand = getFlag(args, "--acp-cmd", process.env.POWERPOINT_LIVE_ACP_CMD || "");
  const acpArgs = parseArgString(getFlag(args, "--acp-args", process.env.POWERPOINT_LIVE_ACP_ARGS || ""));

  const bridge = new PowerPointLiveBridge({
    httpsPort: port,
    cwd: process.env.POWERPOINT_LIVE_CWD || ROOT,
    autoStartAcp: true,
    backend,
    acpCommand,
    acpArgs,
  });
  if (process.env.DEBUG_ACP) bridge.acp.on("stderr", (l) => process.stderr.write(`[acp] ${l}\n`));
  const st = await bridge.start();
  const modeInfo = bridge.acp.backendSpec;

  console.log(`\nPowerPoint Live Bridge running`);
  console.log(`  Sidebar : ${st.httpsUrl}/taskpane.html`);
  console.log(`  TLS     : ${cert.source} (${cert.cert})`);
  console.log(`  Control : ${st.controlUrl} (127.0.0.1 bearer-auth)`);
  console.log(`  Backend : ${modeInfo.label} (${modeInfo.mode})`);
  console.log(`  MCP     : node "${MCP_SCRIPT}"`);
  console.log(`\nOpen PowerPoint -> Home -> PowerPoint Live -> Open Sidebar. Press Ctrl+C to stop.\n`);

  let stopping = false;
  const stop = async () => { if (!stopping) { stopping = true; await bridge.stop(); process.exit(0); } };
  process.on("SIGINT", stop);
  process.on("SIGTERM", stop);
}

function collectFiles(absDir, zipPrefix, entries, filterFn = () => true) {
  for (const ent of fs.readdirSync(absDir, { withFileTypes: true })) {
    if (ent.name === ".DS_Store" || ent.name.startsWith("._")) continue;
    const abs = path.join(absDir, ent.name);
    const rel = `${zipPrefix}/${ent.name}`;
    if (!filterFn(abs, rel, ent)) continue;
    if (ent.isDirectory()) collectFiles(abs, rel, entries, filterFn);
    else if (ent.isFile()) {
      const executable = /\.(sh|command)$/.test(ent.name) || rel.endsWith("/scripts/cli.mjs") || rel.endsWith("/scripts/mcp-server.mjs");
      entries.push({ name: rel, data: fs.readFileSync(abs), executable });
    }
  }
}

function cmdDist() {
  cleanAppleDouble(ROOT);
  if (!fs.existsSync(path.join(ICONS_DIR, "icon-16.png"))) cmdIcons();

  const prefix = "powerpoint-live";
  const topFiles = ["package.json", "package-lock.json", "README.md", "PORTABLE_GUIDE.md", "start.bat", "start.sh", "start.command"];
  const topDirs = ["plugin", "bridge", "addin", "scripts", "optional-skills"];

  const baseEntries = [];
  for (const f of topFiles) {
    const abs = path.join(ROOT, f);
    if (fs.existsSync(abs)) {
      baseEntries.push({ name: `${prefix}/${f}`, data: fs.readFileSync(abs), executable: /\.(sh|command)$/.test(f) });
    }
  }
  for (const d of topDirs) collectFiles(path.join(ROOT, d), `${prefix}/${d}`, baseEntries);

  const portableZip = path.join(DIST_DIR, "powerpoint-live-portable.zip");
  writeZipFile(portableZip, baseEntries);

  const lock = JSON.parse(fs.readFileSync(path.join(ROOT, "package-lock.json"), "utf8"));
  const prodEntries = [...baseEntries];
  const prodPkgPaths = Object.entries(lock.packages || {})
    .filter(([k, v]) => k.startsWith("node_modules/") && !v.dev && !v.devOptional)
    .map(([k]) => k);

  for (const pkgRel of prodPkgPaths) {
    const absPkg = path.join(ROOT, pkgRel);
    if (!fs.existsSync(absPkg)) continue;
    collectFiles(absPkg, `${prefix}/${pkgRel}`, prodEntries, (_abs, rel) => {
      if (rel.endsWith(".map")) return false;
      return !rel.slice(`${prefix}/${pkgRel}/`.length).startsWith("node_modules");
    });
  }

  const offlineZip = path.join(DIST_DIR, "powerpoint-live-offline.zip");
  writeZipFile(offlineZip, prodEntries);
  cleanAppleDouble(DIST_DIR);

  const fmtSize = (p) => `${(fs.statSync(p).size / 1024).toFixed(1)} KB`;
  console.log(`\nBuilt portable release archives in ${DIST_DIR}:`);
  console.log(`  1. ${path.basename(portableZip)} (${fmtSize(portableZip)}, ${baseEntries.length} files) — lightweight source + launchers`);
  console.log(`  2. ${path.basename(offlineZip)} (${fmtSize(offlineZip)}, ${prodEntries.length} files, ${prodPkgPaths.length} pure-JS prod deps) — zero-npm-install offline bundle`);
}

function isDirectEntry() {
  if (!process.argv[1]) return false;
  try {
    return fs.realpathSync(process.argv[1]) === fs.realpathSync(fileURLToPath(import.meta.url));
  } catch {
    return path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
  }
}

/* -------------------- Optional Companion Skills (list / mount / unmount) -------------------- */

const SKILL_TARGETS = {
  antigravity: { aliases: ["agy"], label: "Google Antigravity", dir: () => path.join(os.homedir(), ".gemini", "config", "skills"), cli: "agy" },
  "claude-code": { aliases: ["claude"], label: "Claude Code", dir: () => path.join(os.homedir(), ".claude", "skills"), cli: "claude" },
  codex: { aliases: [], label: "OpenAI Codex CLI", dir: () => path.join(os.homedir(), ".codex", "skills"), cli: "codex" },
  "gemini-cli": { aliases: ["gemini"], label: "Gemini CLI", dir: () => path.join(os.homedir(), ".gemini", "skills"), cli: "gemini" },
  agents: { aliases: ["universal", "opencode", "cursor", "windsurf"], label: "Universal (~/.agents/skills)", dir: () => path.join(os.homedir(), ".agents", "skills"), cli: null },
  project: { aliases: ["local"], label: "Current Project (.agents/skills)", dir: () => path.join(process.cwd(), ".agents", "skills"), cli: null },
};

function loadOptionalSkillsCatalog() {
  const mf = path.join(OPTIONAL_SKILLS_DIR, "manifest.json");
  if (!fs.existsSync(mf)) throw new Error(`Optional skills catalog not found at ${mf}`);
  const catalog = JSON.parse(fs.readFileSync(mf, "utf8"));
  const byId = new Map((catalog.skills || []).map((s) => [s.id, s]));
  return { catalog, byId };
}

function resolveSkillTargets(targetArg, customDir) {
  if (customDir) return [{ key: "custom", label: `Custom (${path.resolve(customDir)})`, dir: path.resolve(customDir) }];
  const raw = (targetArg || "auto").toLowerCase();
  if (raw === "all") {
    return ["antigravity", "claude-code", "codex", "gemini-cli", "agents"].map((k) => ({ key: k, label: SKILL_TARGETS[k].label, dir: SKILL_TARGETS[k].dir() }));
  }
  if (raw === "auto") {
    const detected = [];
    for (const k of ["antigravity", "claude-code", "codex", "gemini-cli", "agents"]) {
      const t = SKILL_TARGETS[k];
      const d = t.dir();
      if ((t.cli && resolveExecutable(t.cli).found) || fs.existsSync(d) || fs.existsSync(path.dirname(d))) {
        detected.push({ key: k, label: t.label, dir: d });
      }
    }
    return detected.length
      ? detected
      : [
          { key: "antigravity", label: SKILL_TARGETS.antigravity.label, dir: SKILL_TARGETS.antigravity.dir() },
          { key: "agents", label: SKILL_TARGETS.agents.label, dir: SKILL_TARGETS.agents.dir() },
        ];
  }
  const out = [];
  for (const token of raw.split(",").map((s) => s.trim()).filter(Boolean)) {
    const matchKey = Object.keys(SKILL_TARGETS).find((k) => k === token || SKILL_TARGETS[k].aliases.includes(token));
    if (!matchKey) {
      throw new Error(`Unknown skill target "${token}". Supported: auto, all, ${Object.keys(SKILL_TARGETS).join(", ")}`);
    }
    if (!out.some((x) => x.key === matchKey)) {
      out.push({ key: matchKey, label: SKILL_TARGETS[matchKey].label, dir: SKILL_TARGETS[matchKey].dir() });
    }
  }
  return out;
}

function copyDirClean(src, dst) {
  fs.mkdirSync(dst, { recursive: true });
  for (const ent of fs.readdirSync(src, { withFileTypes: true })) {
    if (ent.name === ".DS_Store" || ent.name.startsWith("._")) continue;
    const s = path.join(src, ent.name);
    const d = path.join(dst, ent.name);
    if (ent.isDirectory()) copyDirClean(s, d);
    else if (ent.isFile()) fs.copyFileSync(s, d);
  }
}

function parsePositionalSkillArgs(args) {
  const out = [];
  for (let i = 0; i < args.length; i++) {
    const a = args[i];
    if (a === "--target" || a === "--dir" || a === "--mode") { i++; continue; }
    if (a.startsWith("--")) continue;
    out.push(a);
  }
  return out;
}

function resolveRequestedSkillIds(names, catalog, byId) {
  const requested = new Set();
  for (const raw of names) {
    const key = String(raw || "").trim();
    if (!key) continue;
    if (catalog.groups?.[key]) {
      for (const id of catalog.groups[key]) requested.add(id);
    } else if (byId.has(key)) {
      requested.add(key);
    } else {
      throw new Error(`Unknown optional skill or group "${key}". Available: all, ${Object.keys(catalog.groups || {}).join(", ")}, ${[...byId.keys()].join(", ")}`);
    }
  }
  return [...requested];
}

function cmdSkills(args = []) {
  const { catalog, byId } = loadOptionalSkillsCatalog();
  const positional = parsePositionalSkillArgs(args);
  const op = (positional[0] || "list").toLowerCase();
  const targetFlag = getFlag(args, "--target", "auto");
  const customDir = getFlag(args, "--dir", null);
  const mode = getFlag(args, "--mode", "copy").toLowerCase();
  if (mode !== "copy" && mode !== "symlink") throw new Error(`Invalid --mode "${mode}". Use "copy" or "symlink".`);

  const targets = resolveSkillTargets(targetFlag, customDir);

  if (op === "list") {
    console.log("\nBundled Optional Companion Skills:");
    for (const s of catalog.skills) {
      const mountedIn = targets.filter((t) => fs.existsSync(path.join(t.dir, s.id, "SKILL.md"))).map((t) => t.key);
      const badge = mountedIn.length ? `mounted (${mountedIn.join(", ")})` : "not mounted";
      console.log(`  - ${s.id.padEnd(22)} [${s.category}] ${s.title}  — ${badge}`);
      console.log(`      ${s.summary}`);
    }
    console.log("\nSkill groups: all | aesthetic (design-skill, motion-craft-studio) | engineering (tudoujie, post-completion-audit)");
    console.log("Examples:");
    console.log("  node scripts/cli.mjs skills mount all --target agy");
    console.log("  node scripts/cli.mjs skills mount design-skill tudoujie --target claude");
    console.log("  node scripts/cli.mjs skills mount aesthetic --target auto --mode symlink");
    console.log("  node scripts/cli.mjs skills unmount tudoujie --target agy");
    return;
  }

  if (op !== "mount" && op !== "install" && op !== "unmount" && op !== "remove") {
    throw new Error(`Unknown skills action "${op}". Use: list, mount, unmount.`);
  }
  const names = positional.slice(1);
  if (!names.length) {
    throw new Error(`Specify skill name(s) or group to ${op} (e.g. \`all\`, \`aesthetic\`, \`design-skill\`, \`tudoujie\`, \`post-completion-audit\`).`);
  }
  const skillIds = resolveRequestedSkillIds(names, catalog, byId);

  for (const t of targets) {
    const baseDir = path.resolve(t.dir);
    if (op === "mount" || op === "install") {
      fs.mkdirSync(baseDir, { recursive: true });
      for (const id of skillIds) {
        const src = path.join(OPTIONAL_SKILLS_DIR, id);
        const dst = path.resolve(baseDir, id);
        if (!dst.startsWith(baseDir + path.sep)) throw new Error(`Refusing unsafe path: ${dst}`);
        fs.rmSync(dst, { recursive: true, force: true });
        if (mode === "symlink") {
          fs.symlinkSync(src, dst, IS_WIN ? "junction" : "dir");
        } else {
          copyDirClean(src, dst);
        }
        console.log(`[mounted:${mode}] ${id} -> ${dst} (${t.label})`);
      }
    } else {
      for (const id of skillIds) {
        const dst = path.resolve(baseDir, id);
        if (!dst.startsWith(baseDir + path.sep)) throw new Error(`Refusing unsafe path: ${dst}`);
        if (fs.existsSync(dst) || fs.lstatSync(dst, { throwIfNoEntry: false })) {
          fs.rmSync(dst, { recursive: true, force: true });
          console.log(`[unmounted] ${id} <- ${dst} (${t.label})`);
        } else {
          console.log(`[skip] ${id} not mounted in ${dst}`);
        }
      }
    }
  }
}

if (isDirectEntry()) {
  const [cmd = "start", ...rest] = process.argv.slice(2);
  const handlers = {
    start: () => cmdStart(rest),
    bootstrap: () => cmdBootstrap(rest),
    setup: () => cmdSetup(rest),
    sideload: () => cmdSideload(rest),
    register: () => cmdRegister(rest),
    skills: () => cmdSkills(rest),
    validate: cmdValidate,
    icons: cmdIcons,
    dist: cmdDist,
  };
  if (!handlers[cmd]) {
    console.error("Usage: node scripts/cli.mjs <start|bootstrap|setup|sideload|register|skills|validate|icons|dist>");
    process.exit(1);
  }
  await handlers[cmd]();
}
