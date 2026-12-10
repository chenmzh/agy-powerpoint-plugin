# Physics, Closed-Loop Choreography & Performance Primitives

## Table of Contents
1. [Deterministic Closed-Loop Contract](#1-deterministic-closed-loop-contract)
2. [Easing, Analytical Derivatives & Damping](#2-easing-analytical-derivatives--damping)
3. [Seamless Pointer Takeover (`interactBlend`)](#3-seamless-pointer-takeover-interactblend)
4. [Aspect-Locked Layout Math (Desktop + Mobile Portrait)](#4-aspect-locked-layout-math-desktop--mobile-portrait)
5. [Zero-Allocation Canvas 2D & 3D Projection](#5-zero-allocation-canvas-2d--3d-projection)
6. [Velocity-Coupled Squash, Stretch & Elevation](#6-velocity-coupled-squash-stretch--elevation)

---

## 1. Deterministic Closed-Loop Contract

Structure every component around a single entry point:

```js
renderAt(phase, dt, deterministic = false)
```

- `phase` wraps smoothly in `[0, 1)` over `duration` seconds (`5.0`–`8.0s`).
- **Rule of Integer Harmonics**: Every autonomous periodic term MUST multiply `aLoop = phase * TWO_PI` by an **exact integer** (`1.0`, `2.0`, `3.0`, `-2.0`) so frame `phase = 0.0` and frame `phase = 1.0` match in both position and velocity with zero seam.
- **Choreographed Beats**: For multi-state animations (e.g., hold → strike → bloom → settle), partition `[0, 1)` explicitly and ensure the end state equals the start state:
  ```js
  // Example: 0.00..0.15 hold -> 0.15..0.40 act -> 0.40..0.72 sustain -> 0.72..0.92 return -> 0.92..1.00 hold
  ```
- When `deterministic === true`, bypass all stateful pointer interpolation so headless frame exporters can render exact reproducible frames at any `phase`.

---

## 2. Easing, Analytical Derivatives & Damping

Never use raw linear interpolation or default CSS `ease-in-out` for hero motion. Use C²-continuous curves whose acceleration is continuous everywhere:

```js
const TWO_PI = Math.PI * 2;
const clamp = (v, lo, hi) => Math.max(lo, Math.min(hi, v));
const lerp = (a, b, t) => a + (b - a) * t;

// C2 quintic smootherstep: zero velocity & zero acceleration at endpoints
function smootherstep(t) {
  t = clamp(t, 0, 1);
  return t * t * t * (t * (t * 6 - 15) + 10);
}

// Exact derivative of smootherstep (peaks at 1.875 when t = 0.5)
function smootherstepDeriv(t) {
  t = clamp(t, 0, 1);
  return 30 * t * t * (t - 1) * (t - 1);
}

// Tactile spring-quintic with controlled overshoot (0.04..0.07)
function springQuint(t, overshoot = 0.055) {
  t = clamp(t, 0, 1);
  const s = smootherstep(t);
  return s + Math.sin(t * Math.PI) * Math.sin(t * Math.PI * 2.0) * overshoot * (1 - t);
}

// Frame-rate-independent exponential damping (works identically at 60Hz, 120Hz, 144Hz)
function dampFactor(k, dt) {
  return 1 - Math.exp(-k * Math.min(dt, 0.05));
}
```

For physical recoil, magnetic snap, or plucked strings, use a semi-implicit 2nd-order spring-damper clamped to `dt <= 0.05`:
```js
function stepSpring(state, target, stiffness, damping, dt) {
  const h = Math.min(dt, 0.033);
  const force = (target - state.x) * stiffness - state.v * damping;
  state.v += force * h;
  state.x += state.v * h;
  return state.x;
}
```

---

## 3. Seamless Pointer Takeover (`interactBlend`)

Never hard-switch `if (pointerActive) pos = mouseX; else pos = autoX;` — that causes an ugly snap on `pointerenter` and `pointerleave`. Blend continuously:

```js
interactBlend = lerp(interactBlend, pointerActive ? 1 : 0, dampFactor(7.5, dt));
const targetX = lerp(auto.x, manualX, interactBlend);
const targetY = lerp(auto.y, manualY, interactBlend);

const prevX = curX;
curX = lerp(curX, targetX, dampFactor(14.0, dt));
curY = lerp(curY, targetY, dampFactor(14.0, dt));

// Velocity blends smoothly between analytical auto velocity and damped pointer velocity
const instVx = clamp(((curX - prevX) / Math.max(dt, 0.004)) * 0.45, -1, 1);
curVx = lerp(curVx, lerp(auto.vx, instVx, interactBlend), dampFactor(14.0, dt));
```

Always set `touch-action: none; user-select: none;` on `.stage` and use unified `pointerdown` / `pointerenter` / `pointermove` / `pointerup` / `pointerleave` events (plus `setPointerCapture` for drag gestures) so desktop mouse, trackpad, and mobile touch all work identically.

---

## 4. Aspect-Locked Layout Math (Desktop + Mobile Portrait)

Design every component against a canonical virtual reference width (e.g., `640px`), then derive **one uniform scale `sc`**:

```js
function getLayout(w, h) {
  const safeW = Math.max(2, w);
  const safeH = Math.max(2, h);
  const aspect = safeW / safeH;
  // Slightly enlarge hero subject on tall mobile screens while preventing overflow
  const portraitBoost = aspect < 1 ? clamp(1.0 + (1.0 - aspect) * 0.48, 1.0, 1.24) : 1.0;
  const fitW = Math.min(safeW * portraitBoost, safeH * 1.55);
  const sc = fitW / 640;
  return { fitW, sc, cx: safeW * 0.5, cy: safeH * 0.5, aspect };
}
```

Rules:
- Multiply ALL margins, typography sizes, stroke widths, radii, shadow offsets, and shader refraction distances by `sc`.
- For WebGL pixel coordinates, remember `gl_FragCoord` / `v_uv * u_res` has `y = 0` at the **bottom**, whereas DOM `clientY` has `y = 0` at the **top** (`glY = height - domY`).
- Keep interactive bounds inside `cx ± fitW * 0.42` so nothing clips off the left/right edges at `390×700`.

---

## 5. Zero-Allocation Canvas 2D & 3D Projection

When rendering dense grids, kinetic Moiré lines, or 3D projections in Canvas 2D:

```js
// Pre-allocate once during setup
const N = COLS * ROWS;
const baseX = new Float32Array(N);
const baseZ = new Float32Array(N);
const scratch = { x: 0, y: 0, z: 0, p: 1 };

// Reuse scratch object inside renderAt — zero GC pressure
function project3D(x, y, z, rx, ry, focal, camZ, cx, cy, out) {
  const cyr = Math.cos(ry), syr = Math.sin(ry);
  const x1 = x * cyr + z * syr;
  const z1 = -x * syr + z * cyr;
  const cxr = Math.cos(rx), sxr = Math.sin(rx);
  const y2 = y * cxr - z1 * sxr;
  const z2 = y * sxr + z1 * cxr;
  const persp = focal / Math.max(z2 + camZ, 50);
  out.x = cx + x1 * persp;
  out.y = cy + y2 * persp;
  out.z = z2;
  out.p = persp;
}
```

Canvas 2D visual craft helpers:
- Tracked typography: manually advance character-by-character with `ctx.measureText(ch).width + trackingPx` for editorial precision.
- Crisp hairlines: keep stroke widths `>= Math.max(1.0, 1.1 * sc)` at backing-store resolution so lines never shimmer on DPR=1 displays.

---

## 6. Velocity-Coupled Squash, Stretch & Elevation

Static rigid shapes look digital. Couple speed `absV = clamp(Math.abs(vel), 0, 1)` to geometry and lighting:
- **Squash & stretch**: `halfW = baseW * (1 + 0.18 * absV)`, `halfH = baseH * (1 - 0.05 * absV)`.
- **Shadow elevation**: Shift shadow further down and widen penumbra blur proportional to `absV` or `u_lift` so fast-moving elements feel physically airborne.
- **Secondary micro-response**: Pair primary motion with a restrained secondary cue (e.g., paper fiber shimmer, micro-caption readout update, subtle radial floor bounce) so motion feels physically grounded rather than pasted on.
