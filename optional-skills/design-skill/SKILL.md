---
name: design-skill
description: >-
  设计skill（高定光学、材质、3D 滚动世界与 Awwwards 视觉工程技能，适配 AGY + Gemini 4 Neon）。
  Use whenever the user mentions "设计skill" / "设计 skill" / "用设计skill" / "美学skill",
  or asks for high-craft optical/tactile UI, Snell/Beer-Lambert refraction, liquid glass,
  jade/brass/ceramic shaders, Three.js/WebGPU 3D scroll worlds, ink/particle effects, or blind-critic Cook QA.
---

# 设计 Skill — Optical, Tactile & 3D Web Engineering

Engineer museum-grade interactive web artifacts and 3D experiences beyond flat CSS templates.

## 1. Five Core Laws
1. **Aesthetics > Geometry**: Lock HDRI/`RoomEnvironment`, `ACESFilmicToneMapping`, `SRGBColorSpace`, dual grounding shadows (tight contact + wide penumbra), and `1px` chamfered rim catchlights before adding polygons.
2. **Physical Material Honesty**: Use real optical math (Snell `IOR 1.46`, Beer-Lambert absorption, wrap SSS, anisotropic lathe sheen) instead of muddy CSS `backdrop-filter` or stacked `shadowBlur`. Never set `metalness > 0` without `scene.environment`.
3. **Poster-Grade Frozen Frames**: Every static frame at desktop (`1280×800`) and mobile (`390×700`) must survive as a product photograph (`60–75%` calm studio ground for focal artifacts, WCAG AA `>= 4.5:1` legibility).
4. **One Signature Moment**: Perfect one optical/spatial interaction verb (refraction, press wave, ink reveal, particle dissolve, detents, or scroll camera); keep surrounding UI whisper-quiet.
5. **Anti-Slop Hard Ban**: No neon purple-pink SaaS gradients, cloned `#38BDF8` sky-blue glass, 50/50 template heroes with eyebrow kickers/`01` counters/decorative pills, `transition: all`, unstyled Inter defaults, or production `OrbitControls`.

## 2. Lane Router (Load ONE Reference On Demand)

| Lane | Scope | Load Reference |
| :--- | :--- | :--- |
| **A — Tactile Artifact** | Standalone WebGL2 SDF / Canvas 2D physical hardware, loupes, dials, jewelry UI | [optical-materials.md](./references/optical-materials.md) |
| **B — Refractive / Ink Web** | Liquid-glass buttons/panels, press waves, ink-brush scroll, dither hover, liquid-metal border | [optical-materials.md](./references/optical-materials.md) |
| **C — 3D Scroll World** | Awwwards/Lusion Three.js or WebGPU/TSL scrollytelling, HDRI sets, hover particle dissolve | [scroll-worlds-3d.md](./references/scroll-worlds-3d.md) |
| **D — Cook & Blind Jury** | Reference matching, Awwwards scoring, multi-round autonomous visual refinement | [cook-and-jury.md](./references/cook-and-jury.md) |

## 3. Runtime Invariants (All Lanes)
- **Primitives**: Reuse [engine_primitives.mjs](./scripts/engine_primitives.mjs) (`damp`, `sdRoundedBox`, `computeSnellRefractionUV`, `ScrollConductor`, `QualityGovernor`, `InteractionFSM`, `AssetOwnershipTracker`).
- **DPR & Resize**: Cap DPR at `min(devicePixelRatio, 2)` (`<= 1.35` mobile); re-measure on width/orientation `ResizeObserver` (ignore touch URL-bar height jitter) and `document.fonts.ready`.
- **Zero-Jank GPU**: Link all GLSL programs before checking `COMPILE_STATUS` (`KHR_parallel_shader_compile`); run 1×1 warm-up or `compileAsync` before reveal; zero per-frame allocations, scene traversal, or `console.log` inside RAF.
- **Scroll & Input**: Single scroll owner (remove CSS `scroll-behavior: smooth`); separate `exact` state (DOM/ARIA/availability) from damped `smooth` state (visuals/camera); keep semantic DOM controls & `:focus-visible` above WebGL; reset press state on `pointercancel`/`blur`/`lostCapture`.
- **Resilience**: Handle `prefers-reduced-motion: reduce`, `visibilitychange` pause, `webglcontextlost` fallback, ref-counted teardown, and `<= 1` active WebGL `<iframe>` per gallery.

## 4. Mandatory Verification & Escalation Gate
Serve over HTTP (never `file://` for importmaps/fonts) and run the multiplexed CDP QA harness:

```bash
node ~/.gemini/config/skills/design-skill/scripts/qa_harness.mjs <a.html> [b.html...] --out /tmp/design_shots
```

Confirm `allOk: true` (0 console/shader errors, non-flat canvases, DPR-capped buffers, 0 overflow, reduced-motion clean), then inspect desktop & mobile PNGs via `read_file` against Law 3. For reference matching or SOTD polish, escalate to Lane D ([cook-and-jury.md](./references/cook-and-jury.md)) with a zero-context `invoke_subagent` blind critic.
