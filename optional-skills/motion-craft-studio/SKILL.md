---
name: motion-craft-studio
description: >-
  Build zero-dependency, 60fps interactive visual effects, optical shaders, and jewelry-grade
  physical UI motion components in standalone single-file HTML using native WebGL2
  (#version 300 es) and Canvas 2D. Use when creating high-craft web visual effects, custom
  optical materials (amber refraction, jade subsurface scattering, brushed brass/aluminum,
  ceramic detents, horological micro-instruments, dichroic crystal), multi-demo motion
  showcases, or porting finalized motion specs into React/Vue/Next.js without AI-slop aesthetics.
---

# Motion Craft Studio

Engineer gallery-grade, 60fps interactive visual effects and tactile micro-instruments with zero external runtime dependencies. Finalize geometry, optical materials, shadows, and physical feel inside a standalone single-file HTML sandbox first; port into application frameworks only after visual sign-off.

## Core Workflow

1. **Lock Craftsmanship & Visual World First (Mandatory Gate)**
   - Read [references/craftsmanship-laws.md](./references/craftsmanship-laws.md) and [references/anti-slop-and-divergence.md](./references/anti-slop-and-divergence.md) BEFORE writing code.
   - Lock five invariants up front:
     1. **Focal Artifact & Whitespace**: One hero physical object occupying **25%–45%** of the stage inside **60%–75% calm studio ground** (never full-bleed noise, muddy blurs, or blinding stripes).
     2. **Surface Base**: Max 2 serene architectural/studio tones (never default to AI purple-pink neon OR clone cold sky-blue `#38BDF8` on plain white/black unless asked).
     3. **Physical Material**: Honest light transport — Beer-Lambert amber/crystal refraction, jade subsurface scattering, brushed anodized aluminum/brass, matte ceramic, or crisp horological steel.
     4. **Shadow & Rim Stack**: Dual grounding shadow (tight contact shadow + wide soft penumbra) + consistent overhead-left key light + razor-sharp **1px chamfered rim catchlight**.
     5. **Tactile Instrument Grammar**: Weighted detents, optical sliding loupes, spring-loaded switches, rotary crowns, or resonant horology — covetable artifacts people want in real products, not freehand doodle toys.

2. **Select the Right Native Rendering Pipeline**
   Pick the lightest native pipeline that separates **infinite-resolution sharpness** from **optical/material shading**:
   - **Pipeline A — Static Canvas 2D Bake + Single-Pass WebGL2 SDF**: Crisp typography, graduations, or emblems baked once to offscreen Canvas 2D (`texImage2D` on resize + `document.fonts.ready`), sampled through an analytical `#version 300 es` fullscreen-triangle lens/crystal/material shader.
   - **Pipeline B — Dynamic Canvas 2D + `texSubImage2D` + WebGL2**: Pre-allocated offscreen Canvas 2D updated per frame (`texSubImage2D`, zero reallocation) beneath a WebGL2 optical body (e.g., sliding amber/crystal thumb magnifying live tracks and active fills).
   - **Pipeline C — Dual-Layer Canvas Stack**: Bottom WebGL2 canvas renders machined metallic/jade/crystal SDF material & shadows; top transparent Canvas 2D renders razor-sharp hairline ticks, engraved indicators, and whisper-quiet tabular telemetry using identical layout coordinates.
   - **Pipeline D — Pure Canvas 2D + Pre-allocated `Float32Array`**: Zero WebGL, zero per-frame heap allocation. Ideal for Dieter Rams / Braun anodized aluminum instruments, precision mechanical watch escapements, and ultra-crisp micro-graduated tactile faders.
   - *(Use Ping-Pong FBO simulation ONLY when explicitly needed for fluid/heat physics, and always frame it inside a razor-sharp machined instrument housing so hero edges stay sub-pixel crisp.)*

3. **Build on the Deterministic Dual-Mode Engine**
   - Start from [assets/single-file-template.html](./assets/single-file-template.html) (single pieces) or [assets/studio-grid-template.html](./assets/studio-grid-template.html) (multi-demo showcase).
   - Pull verified GLSL material equations from [references/shaders-and-optics.md](./references/shaders-and-optics.md) and motion/layout primitives from [references/physics-and-loop.md](./references/physics-and-loop.md).
   - Every piece MUST expose `renderAt(phase, dt, deterministic = false)`:
     - `phase ∈ [0, 1)` drives a **mathematically closed idle loop** (exact integer harmonics of `2π` or matched start/end keyframes).
     - Pointer/drag/click input takes over smoothly via `interactBlend` + frame-rate-independent damping `dampFactor(k, dt) = 1 - Math.exp(-k * Math.min(dt, 0.05))`, and returns gracefully to idle on `pointerleave`.

4. **Enforce 6 Production Stability Invariants**
   - **Dynamic DPR Cap**: `const getDPR = () => Math.min(window.devicePixelRatio || 1, 2);` evaluated inside `resize()`.
   - **Aspect-Locked Scaling**: Derive ALL coordinates, radii, strokes, and bevels from one uniform `fitW` / `sc` (and DPR-scaled CSS typography so desktop `@2x` text never shrinks to tiny pixels); clamp SDF corner radii with `min(halfSize.x, halfSize.y)`.
   - **Font-Ready Rebuild**: Re-bake any offscreen static text texture inside `document.fonts?.ready.then(rebuildTexture)`.
   - **Zero Per-Frame Allocations**: Pre-allocate offscreen canvases, `Float32Array` buffers, and scratch vectors outside `renderAt`.
   - **Live Tuning Bridge**: Handle `window.postMessage` `{ type: "STUDIO_TUNE", speed, paused, phase }`.
   - **WebGL Context Budget**: In showcases, mount at most **1 active WebGL iframe** (or <= 4 lazy-mounted cells) to prevent browser `CONTEXT_LOST_WEBGL`.

5. **Verify Programmatically AND Visually (Frozen Product-Photo Gate)**
   Run the bundled headless-Chrome CDP verifier on every standalone HTML file:
   ```bash
   node ~/.gemini/config/skills/motion-craft-studio/scripts/verify_demo.mjs <path/to/demo.html> --out /tmp/verify_shots
   ```
   - Confirm **`ok: true`**, **0 console errors**, **0 uncaught exceptions**, **0 WebGL shader errors**, and non-flat DPR-capped buffers.
   - Visually inspect BOTH desktop (`1280×800`) and mobile portrait (`390×700`) PNG screenshots against **Law 7 (Frozen Product Photograph Gate)** in [references/craftsmanship-laws.md](./references/craftsmanship-laws.md): check whitespace ratio, edge razor-sharpness, shadow grounding, 1px rim speculars, typography balance, and mobile fit. Fix any visual flaw before shipping.

6. **Two-Stage Framework Handoff (When Porting to React / Vue / Next.js)**
   - Port only after standalone HTML passes visual sign-off. Preserve all GLSL uniforms, material constants, `getLayout()` math, palettes, and damping curves verbatim.

## Bundled Resources

- [references/craftsmanship-laws.md](./references/craftsmanship-laws.md) — The 7 non-negotiable Studio Craftsmanship Laws (whitespace ratio, sub-pixel sharpness, dual shadows, 1px chamfered rim lighting, chromatic restraint, tactile instrument grammar, frozen photo gate).
- [references/shaders-and-optics.md](./references/shaders-and-optics.md) — GLSL ES 3.00 fullscreen triangle, SDF math, Beer-Lambert optical amber/crystal, subsurface-scattered carved jade, brushed brass/anodized aluminum, optical prism dispersion, and micro-grain substrates.
- [references/physics-and-loop.md](./references/physics-and-loop.md) — Closed-loop phase math, C² `smootherstep` & derivative, `springQuint`, 2nd-order spring-damper, `dampFactor`, `interactBlend`, aspect-locked `fitW`, and `Float32Array` zero-allocation Canvas 2D.
- [references/anti-slop-and-divergence.md](./references/anti-slop-and-divergence.md) — Luxury industrial & jewelry material worlds, anti-slop bans, tactile interaction grammars, and WebGL gallery virtualization.
- [assets/single-file-template.html](./assets/single-file-template.html) — Hardened zero-dependency standalone HTML starter shell.
- [assets/studio-grid-template.html](./assets/studio-grid-template.html) — Single-active-iframe interactive showcase shell with speed/pause/mobile preview toggles.
- [scripts/verify_demo.mjs](./scripts/verify_demo.mjs) — Zero-dependency Node + headless Chrome CDP verifier & dual-viewport screenshotter.
