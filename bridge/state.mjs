import crypto from "node:crypto";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { spawn, spawnSync } from "node:child_process";

export const DEFAULT_HTTPS_PORT = Number(process.env.POWERPOINT_LIVE_PORT || 38443);
export const PLUGIN_VERSION = "1.0.0";

export const getStateDir = () =>
  process.env.POWERPOINT_LIVE_DATA_DIR || path.join(os.homedir(), ".powerpoint-live");

export const getBridgeStatePath = () =>
  process.env.POWERPOINT_LIVE_STATE_FILE || path.join(getStateDir(), "bridge.json");

export function writeBridgeState(state) {
  const filePath = getBridgeStatePath();
  fs.mkdirSync(path.dirname(filePath), { recursive: true, mode: 0o700 });
  const tmpPath = `${filePath}.${process.pid}.tmp`;
  fs.writeFileSync(tmpPath, JSON.stringify(state, null, 2) + "\n", { mode: 0o600 });
  fs.renameSync(tmpPath, filePath);
  if (process.platform !== "win32") {
    try { fs.chmodSync(filePath, 0o600); } catch {}
  }
  return filePath;
}

export function readBridgeState() {
  try { return JSON.parse(fs.readFileSync(getBridgeStatePath(), "utf8")); } catch { return null; }
}

/** Verifies BOTH pid and 256-bit token so PID reuse never deletes a live successor's state. */
export function removeBridgeStateIfOwned(pid = process.pid, token = null) {
  try {
    const existing = readBridgeState();
    if (existing && existing.pid === pid && (!token || existing.token === token)) {
      fs.unlinkSync(getBridgeStatePath());
    }
  } catch {}
}

export function resolveCertFiles() {
  const localDir = path.join(getStateDir(), "certs");
  const candidates = [
    { cert: process.env.POWERPOINT_LIVE_CERT, key: process.env.POWERPOINT_LIVE_KEY, ca: process.env.POWERPOINT_LIVE_CA || null, source: "env" },
    {
      cert: path.join(os.homedir(), ".office-addin-dev-certs", "localhost.crt"),
      key: path.join(os.homedir(), ".office-addin-dev-certs", "localhost.key"),
      ca: path.join(os.homedir(), ".office-addin-dev-certs", "ca.crt"),
      source: "office-addin-dev-certs",
    },
    {
      cert: path.join(localDir, "localhost.crt"),
      key: path.join(localDir, "localhost.key"),
      ca: path.join(localDir, "ca.crt"),
      source: "local-pki",
    },
  ];
  return candidates.find((c) => c.cert && c.key && fs.existsSync(c.cert) && fs.existsSync(c.key)) || null;
}

/* ---- Zero-Dep Pure Node.js 2-Cert PKI (Local Root CA -> CA:FALSE Leaf SAN Cert) ---- */

function derLen(n) {
  if (n < 128) return Buffer.from([n]);
  const bytes = [];
  for (let v = n; v > 0; v >>= 8) bytes.unshift(v & 0xff);
  return Buffer.from([0x80 | bytes.length, ...bytes]);
}
const derTag = (tag, body) => Buffer.concat([Buffer.from([tag]), derLen(body.length), body]);
const derSeq = (...items) => derTag(0x30, Buffer.concat(items));
const derSet = (...items) => derTag(0x31, Buffer.concat(items));
const derOctet = (buf) => derTag(0x04, buf);
const derUtf8 = (str) => derTag(0x0c, Buffer.from(str, "utf8"));
const derBitStr = (buf, unused = 0) => derTag(0x03, Buffer.concat([Buffer.from([unused]), buf]));
const derInt = (buf) => {
  let b = Buffer.isBuffer(buf) ? buf : Buffer.from([buf]);
  while (b.length > 1 && b[0] === 0 && (b[1] & 0x80) === 0) b = b.subarray(1);
  if (b[0] & 0x80) b = Buffer.concat([Buffer.from([0x00]), b]);
  return derTag(0x02, b);
};
function derOid(dotStr) {
  const parts = dotStr.split(".").map(Number);
  const out = [parts[0] * 40 + parts[1]];
  for (let i = 2; i < parts.length; i++) {
    let v = parts[i];
    const enc = [v & 0x7f];
    while ((v >>>= 7) > 0) enc.unshift((v & 0x7f) | 0x80);
    out.push(...enc);
  }
  return derTag(0x06, Buffer.from(out));
}
function derTime(date) {
  const p = (n, w = 2) => String(n).padStart(w, "0");
  const yr = date.getUTCFullYear();
  const tail = `${p(date.getUTCMonth() + 1)}${p(date.getUTCDate())}${p(date.getUTCHours())}${p(date.getUTCMinutes())}${p(date.getUTCSeconds())}Z`;
  // RFC 5280: UTCTime through 2049, GeneralizedTime for >= 2050
  return yr < 2050
    ? derTag(0x17, Buffer.from(`${String(yr).slice(-2)}${tail}`, "ascii"))
    : derTag(0x18, Buffer.from(`${p(yr, 4)}${tail}`, "ascii"));
}
const toPem = (label, der) =>
  `-----BEGIN ${label}-----\n${der.toString("base64").match(/.{1,64}/g).join("\n")}\n-----END ${label}-----\n`;

function extractSpkiKeyId(spkiDer) {
  // SHA-1 of the SubjectPublicKeyInfo DER gives a deterministic 20-byte SKI/AKI identifier
  return crypto.createHash("sha1").update(spkiDer).digest();
}

function makeSerial() {
  const serial = crypto.randomBytes(16);
  serial[0] &= 0x7f;
  if (serial[0] === 0) serial[0] = 1;
  return serial;
}

const SIG_ALG_SHA256_RSA = derSeq(derOid("1.2.840.113549.1.1.11"), Buffer.from([0x05, 0x00]));
const derExt = (oid, val, critical = false) =>
  derSeq(derOid(oid), ...(critical ? [Buffer.from([0x01, 0x01, 0xff])] : []), derOctet(val));

function signX509({ subject, issuer, publicKey, signingKey, days, extensions }) {
  const spki = publicKey.export({ type: "spki", format: "der" });
  const now = Date.now();
  const tbs = derSeq(
    derTag(0xa0, derInt(2)), // X.509 v3
    derInt(makeSerial()),
    SIG_ALG_SHA256_RSA,
    issuer,
    derSeq(derTime(new Date(now - 86400_000)), derTime(new Date(now + days * 86400_000))),
    subject,
    spki,
    derTag(0xa3, derSeq(...extensions))
  );
  const sig = crypto.sign("sha256", tbs, signingKey);
  return toPem("CERTIFICATE", derSeq(tbs, SIG_ALG_SHA256_RSA, derBitStr(sig, 0)));
}

/**
 * Generates a standards-compliant 2-cert PKI (RFC 5280 / WebPKI / Chromium / Firefox NSS / Apple WKWebView):
 * - Local Root CA (`ca`, 10 years): CA:TRUE (pathLen:0), keyCertSign+cRLSign, SKI
 * - Server Leaf (`cert`, 365 days < 398d limit): CA:FALSE, digitalSignature+keyEncipherment,
 *   EKU serverAuth, SAN (DNS:localhost, IP:127.0.0.1, IP:::1), SKI + AKI pointing to Root CA.
 */
export function generateLocalPkiPem(leafDays = 365) {
  const caKeys = crypto.generateKeyPairSync("rsa", { modulusLength: 2048 });
  const leafKeys = crypto.generateKeyPairSync("rsa", { modulusLength: 2048 });
  const caSki = extractSpkiKeyId(caKeys.publicKey.export({ type: "spki", format: "der" }));
  const leafSki = extractSpkiKeyId(leafKeys.publicKey.export({ type: "spki", format: "der" }));

  const caName = derSeq(
    derSet(derSeq(derOid("2.5.4.10"), derUtf8("PowerPoint Live Local Dev"))),
    derSet(derSeq(derOid("2.5.4.3"), derUtf8("PowerPoint Live Local Root CA")))
  );
  const leafName = derSeq(
    derSet(derSeq(derOid("2.5.4.10"), derUtf8("PowerPoint Live Local Dev"))),
    derSet(derSeq(derOid("2.5.4.3"), derUtf8("localhost")))
  );

  // CA KeyUsage: keyCertSign (bit 5) + cRLSign (bit 6) -> 0b00000110 = 0x06, unused bits = 1
  const caCert = signX509({
    subject: caName,
    issuer: caName,
    publicKey: caKeys.publicKey,
    signingKey: caKeys.privateKey,
    days: 3650,
    extensions: [
      derExt("2.5.29.19", derSeq(Buffer.from([0x01, 0x01, 0xff]), derInt(0)), true), // BasicConstraints CA:TRUE, pathlen:0
      derExt("2.5.29.15", derBitStr(Buffer.from([0x06]), 1), true),                  // KeyUsage: keyCertSign, cRLSign
      derExt("2.5.29.14", derOctet(caSki), false),                                   // SubjectKeyIdentifier
    ],
  });

  // Leaf KeyUsage: digitalSignature (bit 0) + keyEncipherment (bit 2) -> 0b10100000 = 0xa0, unused bits = 5
  const sanVal = derSeq(
    derTag(0x82, Buffer.from("localhost", "ascii")),
    derTag(0x87, Buffer.from([127, 0, 0, 1])),
    derTag(0x87, Buffer.from([0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 1]))
  );
  const leafCert = signX509({
    subject: leafName,
    issuer: caName,
    publicKey: leafKeys.publicKey,
    signingKey: caKeys.privateKey,
    days: leafDays,
    extensions: [
      derExt("2.5.29.19", derSeq(), true),                                      // BasicConstraints CA:FALSE
      derExt("2.5.29.15", derBitStr(Buffer.from([0xa0]), 5), true),             // KeyUsage: digitalSignature, keyEncipherment
      derExt("2.5.29.37", derSeq(derOid("1.3.6.1.5.5.7.3.1")), false),          // EKU: serverAuth
      derExt("2.5.29.17", sanVal, false),                                       // SAN
      derExt("2.5.29.14", derOctet(leafSki), false),                            // SubjectKeyIdentifier
      derExt("2.5.29.35", derSeq(derTag(0x80, caSki)), false),                  // AuthorityKeyIdentifier
    ],
  });

  return {
    ca: caCert,
    cert: leafCert,
    key: leafKeys.privateKey.export({ type: "pkcs8", format: "pem" }),
    caKey: caKeys.privateKey.export({ type: "pkcs8", format: "pem" }),
  };
}

/** Backwards-compatible alias returning { ca, cert, key }. */
export const generateSelfSignedCertPem = (days = 365) => generateLocalPkiPem(days);

export function generateFallbackCert(certDir = path.join(getStateDir(), "certs"), { force = false } = {}) {
  fs.mkdirSync(certDir, { recursive: true, mode: 0o700 });
  const ca = path.join(certDir, "ca.crt");
  const cert = path.join(certDir, "localhost.crt");
  const key = path.join(certDir, "localhost.key");
  if (!force && fs.existsSync(ca) && fs.existsSync(cert) && fs.existsSync(key)) {
    return { ca, cert, key };
  }
  const pem = generateLocalPkiPem(365);
  fs.writeFileSync(ca, pem.ca, { mode: 0o644 });
  fs.writeFileSync(cert, pem.cert, { mode: 0o644 });
  fs.writeFileSync(key, pem.key, { mode: 0o600 });
  return { ca, cert, key };
}

/* -------------------- Windows-Safe Cross-OS Process Spawning -------------------- */

export function quoteCmdArg(arg) {
  const s = String(arg);
  if (/^[a-zA-Z0-9_./:@\\=-]+$/.test(s)) return s;
  return `"${s.replace(/(\\*)"/g, '$1$1\\"').replace(/(\\+)$/, "$1$1")}"`;
}

/**
 * Safely spawns executables across Windows, macOS, and Linux — including Windows
 * `.cmd`/`.bat` wrappers when paths or arguments contain spaces (avoids Node DEP0190 & cmd splitting).
 */
export function buildSpawnSpec(command, args = [], useShell = false) {
  if (process.platform === "win32" && (useShell || /\.(cmd|bat)$/i.test(command))) {
    const cmdLine = `"${[quoteCmdArg(command), ...args.map(quoteCmdArg)].join(" ")}"`;
    return {
      command: process.env.ComSpec || "cmd.exe",
      args: ["/d", "/s", "/c", cmdLine],
      options: { shell: false, windowsVerbatimArguments: true },
    };
  }
  return { command, args, options: { shell: false } };
}

export function spawnCrossPlatform(command, args, opts = {}) {
  const { shell = false, ...rest } = opts;
  const spec = buildSpawnSpec(command, args, shell);
  return spawn(spec.command, spec.args, { ...rest, ...spec.options });
}

export function spawnSyncCrossPlatform(command, args, opts = {}) {
  const { shell = false, ...rest } = opts;
  const spec = buildSpawnSpec(command, args, shell);
  return spawnSync(spec.command, spec.args, { ...rest, ...spec.options });
}

export function resolveExecutable(name, envOverride = null) {
  if (envOverride) return { command: envOverride, shell: /\.(cmd|bat)$/i.test(envOverride), found: true };
  if (process.platform === "win32") {
    const res = spawnSync("where.exe", [name], { encoding: "utf8" });
    if (res.status === 0 && res.stdout) {
      const lines = res.stdout.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
      const exe = lines.find((l) => l.toLowerCase().endsWith(".exe"));
      if (exe) return { command: exe, shell: false, found: true };
      const cmd = lines.find((l) => /\.(cmd|bat)$/i.test(l));
      if (cmd) return { command: cmd, shell: true, found: true };
      if (lines[0]) return { command: lines[0], shell: false, found: true };
    }
    return { command: `${name}.exe`, shell: false, found: false };
  }
  const res = spawnSync("which", [name], { encoding: "utf8" });
  const foundPath = res.status === 0 ? res.stdout.trim().split(/\r?\n/)[0] : "";
  return { command: foundPath || name, shell: false, found: Boolean(foundPath) };
}

export const resolveAgyCommand = () => resolveExecutable("agy", process.env.AGY_BIN || null);

export function isAgyAgentAvailable(agentName, configRoot = path.join(os.homedir(), ".gemini", "config")) {
  if (!agentName) return false;
  if (
    fs.existsSync(path.join(configRoot, "agents", `${agentName}.md`)) ||
    fs.existsSync(path.join(configRoot, "agents", agentName, "agent.md"))
  ) return true;
  let pluginPrefs = {};
  try { pluginPrefs = JSON.parse(fs.readFileSync(path.join(configRoot, "config.json"), "utf8")).plugins || {}; } catch {}
  const pluginsDir = path.join(configRoot, "plugins");
  if (!fs.existsSync(pluginsDir)) return false;
  for (const ent of fs.readdirSync(pluginsDir, { withFileTypes: true })) {
    if (!ent.isDirectory() || pluginPrefs[ent.name]?.enabled === false) continue;
    const pDir = path.join(pluginsDir, ent.name);
    if (
      fs.existsSync(path.join(pDir, "agents", `${agentName}.md`)) ||
      fs.existsSync(path.join(pDir, "agents", agentName, "agent.md"))
    ) return true;
  }
  return false;
}
