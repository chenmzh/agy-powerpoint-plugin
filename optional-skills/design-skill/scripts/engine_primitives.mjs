/**
 * Atelier Craft — Pure Zero-I/O Runtime Primitives & Formal Invariant Guards.
 */
import path from "node:path";

const fin = (x, fb = 0) => (Number.isFinite(x) ? x : fb);
export const clamp = (v, lo, hi) => (Number.isFinite(v) ? (v < lo ? lo : v > hi ? hi : v) : lo);

export function smootherstep(e0, e1, x) {
  const d = e1 - e0;
  if (!Number.isFinite(d) || Math.abs(d) < 1e-12) return fin(x, e0) < e0 ? 0 : 1;
  const t = clamp((x - e0) / d, 0, 1);
  return t * t * t * (t * (t * 6 - 15) + 10);
}

export const dampFactor = (lambda, dt, maxDt = 1 / 30) =>
  1 - Math.exp(-Math.max(0, fin(lambda)) * clamp(fin(dt), 0, Math.max(0, fin(maxDt, 1 / 30))));

export const damp = (cur, target, lambda, dt, maxDt = 1 / 30) =>
  fin(cur) + (fin(target) - fin(cur)) * dampFactor(lambda, dt, maxDt);

export function sdRoundedBox(px, py, halfW, halfH, r) {
  const bx = Math.max(0, fin(halfW)), by = Math.max(0, fin(halfH));
  const rc = clamp(fin(r), 0, Math.min(bx, by));
  const qx = Math.abs(fin(px)) - bx + rc, qy = Math.abs(fin(py)) - by + rc;
  return Math.min(Math.max(qx, qy), 0) + Math.hypot(Math.max(qx, 0), Math.max(qy, 0)) - rc;
}

/** Snell liquid-glass UV refraction with Lipschitz-safe displacement bound (Fix C1). */
export function computeSnellRefractionUV(p) {
  const W = Math.max(1, fin(p.viewportW, 1)), H = Math.max(1, fin(p.viewportH, 1));
  const m = clamp(fin(p.margin, 0.001), 0, 0.25);
  const fx = clamp(fin(p.fragX), 0, W), fy = clamp(fin(p.fragY), 0, H);
  const nx0 = fin(p.normalX), ny0 = fin(p.normalY), nz0 = fin(p.normalZ, 1);
  const nLen = Math.hypot(nx0, ny0, nz0) || 1;
  const nx = nx0 / nLen, ny = ny0 / nLen, nz = Math.max(0.001, Math.abs(nz0 / nLen));
  const eta = 1 / Math.max(1, fin(p.ior, 1.46));
  const denom = Math.max(Math.sqrt(Math.max(0.0225, 1 - eta * eta * Math.max(0, 1 - nz * nz))), 0.15);
  const k = Math.max(0, fin(p.thicknessPx)) * (-eta) / denom;
  let ox = k * nx, oy = k * ny;
  const maxDisp = Math.max(0, fin(p.maxDispPx, Math.min(13, Math.min(W, H) * 0.03)));
  const mag = Math.hypot(ox, oy);
  if (mag > maxDisp && mag > 1e-9) { const s = maxDisp / mag; ox *= s; oy *= s; }

  const bu = clamp(fx / W, m, 1 - m), bv = clamp(fy / H, m, 1 - m);
  const u = clamp((fx + ox) / W, m, 1 - m), v = clamp((fy + oy) / H, m, 1 - m);
  const g = smootherstep(0.68, 1, fin(p.edgeT, 0.5)) * clamp(fin(p.dispersionScale, 0.045), 0, 0.2);
  const dx = (u - bu) * g, dy = (v - bv) * g;
  return { u, v, offsetX: ox, offsetY: oy, rU: clamp(u + dx, m, 1 - m), rV: clamp(v + dy, m, 1 - m), bU: clamp(u - dx, m, 1 - m), bV: clamp(v - dy, m, 1 - m) };
}

/** Reversible ScrollConductor with aligned exact + smooth chapter indices (Fix C2). */
export class ScrollConductor {
  constructor(chapterCount, opts = {}) {
    if (!Number.isInteger(chapterCount) || chapterCount < 1) throw new Error("chapterCount >= 1 required");
    this.chapterCount = chapterCount; this.maxIndex = chapterCount - 1;
    this.lambda = Math.max(0, fin(opts.lambda, 8));
    this.reducedMotion = Boolean(opts.reducedMotion);
    this.exact = 0; this.smooth = 0; this.direction = 1;
    this.scrollHeight = Math.max(0, fin(opts.scrollHeight, 1000));
    this.viewportHeight = Math.max(1, fin(opts.viewportHeight, 800));
  }
  measure(scrollH, viewH) {
    this.scrollHeight = Math.max(0, fin(scrollH));
    this.viewportHeight = Math.max(1, fin(viewH, 1));
    this.exact = clamp(this.exact, 0, this.maxIndex);
    this.smooth = clamp(this.smooth, 0, this.maxIndex);
  }
  setScrollY(scrollY) {
    const maxS = Math.max(0, this.scrollHeight - this.viewportHeight);
    const next = maxS <= 0 ? 0 : clamp(fin(scrollY) / maxS, 0, 1) * this.maxIndex;
    if (Math.abs(next - this.exact) > 1e-6) this.direction = next >= this.exact ? 1 : -1;
    this.exact = next;
    if (this.reducedMotion) this.smooth = next;
    return this.getState();
  }
  setReducedMotion(on) { this.reducedMotion = Boolean(on); if (this.reducedMotion) this.smooth = this.exact; }
  tick(dt) {
    this.smooth = this.reducedMotion ? this.exact : damp(this.smooth, this.exact, this.lambda, dt);
    if (Math.abs(this.exact - this.smooth) < 1e-5) this.smooth = this.exact;
    return this.getState();
  }
  getResidentChapters() {
    const set = new Set();
    const lo = clamp(Math.floor(Math.min(this.exact, this.smooth)), 0, this.maxIndex);
    const hi = clamp(Math.ceil(Math.max(this.exact, this.smooth)), 0, this.maxIndex);
    for (let i = lo; i <= hi; i++) set.add(i);
    const near = Math.round(this.exact);
    for (const c of [near + this.direction, near + this.direction * 2]) set.add(clamp(c, 0, this.maxIndex));
    return [...set].sort((a, b) => a - b);
  }
  getState() {
    const idx = clamp(Math.floor(this.exact), 0, this.maxIndex);
    const sIdx = clamp(Math.floor(this.smooth), 0, this.maxIndex);
    return {
      exact: this.exact, smooth: this.smooth, direction: this.direction,
      index: idx, next: clamp(idx + 1, 0, this.maxIndex), localExact: this.maxIndex ? clamp(this.exact - idx, 0, 1) : 0,
      smoothIndex: sIdx, smoothNext: clamp(sIdx + 1, 0, this.maxIndex), localSmooth: this.maxIndex ? clamp(this.smooth - sIdx, 0, 1) : 0,
    };
  }
}

export const QUALITY_TIERS = [
  { name: "high", dpr: 1.75, shadows: 2048, particles: 1.0, reflections: true, post: "full" },
  { name: "medium", dpr: 1.35, shadows: 1024, particles: 0.55, reflections: false, post: "lite" },
  { name: "low", dpr: 1.0, shadows: 0, particles: 0.2, reflections: false, post: "grade" },
];

/** Monotonic rolling-window QualityGovernor immune to starvation & oscillation (Fix C3). */
export class QualityGovernor {
  constructor(opts = {}) {
    const idx = QUALITY_TIERS.findIndex((t) => t.name === (opts.initialTier || "high"));
    this.tierIndex = idx >= 0 ? idx : 0;
    this.warmupFrames = Math.max(0, fin(opts.warmupFrames, 30));
    this.missThresholdMs = Math.max(1, fin(opts.missThresholdMs, 22));
    this.windowSize = Math.max(4, Math.floor(fin(opts.windowSize, 120)));
    this.missRatio = clamp(fin(opts.missRatio, 0.75), 0.1, 1);
    this.outlierCapMs = Math.max(this.missThresholdMs, fin(opts.outlierCapMs, 250));
    this.ring = new Uint8Array(this.windowSize);
    this.cursor = 0; this.filled = 0; this.missSum = 0; this.framesSeen = 0; this.downgradeCount = 0;
  }
  get tier() { return QUALITY_TIERS[this.tierIndex]; }
  sampleFrame(ms) {
    if (!Number.isFinite(ms) || ms < 0 || ms > this.outlierCapMs || ++this.framesSeen <= this.warmupFrames) return this.tier;
    const miss = ms > this.missThresholdMs ? 1 : 0;
    if (this.filled < this.windowSize) this.filled++;
    else this.missSum -= this.ring[this.cursor];
    this.ring[this.cursor] = miss; this.missSum += miss;
    this.cursor = (this.cursor + 1) % this.windowSize;
    if (this.filled === this.windowSize && this.missSum / this.windowSize >= this.missRatio && this.tierIndex < QUALITY_TIERS.length - 1) {
      this.tierIndex++; this.downgradeCount++;
      this.ring.fill(0); this.cursor = this.filled = this.missSum = 0;
    }
    return this.tier;
  }
}

/** Unified Pointer + Keyboard Interaction FSM with orthogonal hover/focus (Fix C4). */
export class InteractionFSM {
  constructor(available = true) {
    this.available = Boolean(available);
    this.hovered = this.focused = this.pressed = false; this.contact = null;
  }
  get state() { return !this.available ? "unavailable" : this.pressed ? "active" : (this.hovered || this.focused) ? "hover" : "idle"; }
  setAvailability(on) {
    this.available = Boolean(on);
    if (!this.available) { this.hovered = this.focused = this.pressed = false; this.contact = null; }
    return this.state;
  }
  dispatch(ev, p = {}) {
    if (!this.available) return ev === "chapterEnter" ? this.setAvailability(true) : this.state;
    if (ev === "chapterExit") return this.setAvailability(false);
    if (ev === "pointerEnter") this.hovered = true;
    else if (ev === "pointerLeave") { this.hovered = false; if (!this.pressed) this.contact = null; }
    else if (ev === "focus") this.focused = true;
    else if (ev === "blur") { this.focused = this.pressed = false; this.contact = null; }
    else if (ev === "pointerDown" || ev === "keyDown") {
      this.pressed = true; this.contact = { u: clamp(fin(p.u, 0.5), 0, 1), v: clamp(fin(p.v, 0.5), 0, 1) };
    } else if (ev === "pointerUp" || ev === "keyUp") {
      this.pressed = false;
      if (ev === "pointerUp" && p.inside !== undefined) this.hovered = Boolean(p.inside);
      if (!this.hovered && !this.focused) this.contact = null;
    } else if (ev === "pointerCancel" || ev === "lostCapture") { this.pressed = false; this.contact = null; }
    return this.state;
  }
}

/** Ref-counted GPU resource ownership guard preventing double-dispose. */
export class AssetOwnershipTracker {
  constructor() { this.records = new Map(); }
  acquire(id, disposeFn) {
    const r = this.records.get(id);
    if (r) { if (r.disposed) throw new Error(`Already disposed: ${id}`); return ++r.refs; }
    this.records.set(id, { refs: 1, disposeFn, disposed: false, disposeCalls: 0 });
    return 1;
  }
  release(id) {
    const r = this.records.get(id);
    if (!r || r.disposed || --r.refs > 0) return false;
    r.refs = 0; r.disposed = true; r.disposeCalls++; r.disposeFn?.(id);
    return true;
  }
  disposeAll() {
    let n = 0;
    for (const [id, r] of this.records) if (!r.disposed) { r.refs = 0; r.disposed = true; r.disposeCalls++; r.disposeFn?.(id); n++; }
    return n;
  }
}

/** Strict root-containment path guard preventing prefix-collision traversal (Fix C5). */
export function isPathWithinRoot(rootDir, targetPath) {
  if (typeof rootDir !== "string" || typeof targetPath !== "string" || targetPath.includes("\0")) return false;
  const absRoot = path.resolve(rootDir);
  const rel = path.relative(absRoot, path.resolve(absRoot, targetPath));
  return rel === "" || (!rel.startsWith("..") && !path.isAbsolute(rel));
}
