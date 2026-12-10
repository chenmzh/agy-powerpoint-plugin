# Anti-Slop Aesthetic Discipline & Luxury Material Divergence Matrix

## Table of Contents
1. [Banned AI-Slop & Amateur Craft Tropes](#1-banned-ai-slop--amateur-craft-tropes)
2. [Divergence Matrix: 7 Covetable Non-Blue Material Worlds](#2-divergence-matrix-7-covetable-non-blue-material-worlds)
3. [Tactile Micro-Instrument Interaction Grammars](#3-tactile-micro-instrument-interaction-grammars)
4. [Multi-Demo Showcase & WebGL Context Virtualization](#4-multi-demo-showcase--webgl-context-virtualization)

---

## 1. Banned AI-Slop & Amateur Craft Tropes

Unless explicitly requested by the user, NEVER produce:
- **Purple / magenta / cyan neon SaaS gradients** (`#7C3AED` → `#EC4899` glow blobs on `#0F172A`).
- **Cloning cold sky-blue `#38BDF8` Apple glass** as the default skin — inherit the optical/physics rigor, NOT that narrow color identity.
- **Muddy CSS `backdrop-filter: blur()`** masquerading as physical refraction.
- **Full-bleed visual fatigue**: blinding high-frequency zebra stripes, chaotic full-screen rainbow/green-magenta oil slicks, oversized blurry heatmap smears, or muddy Gaussian-blurred FBO blobs pretending to be ink/paint.
- **Cheap 2000s Photoshop Bevel & Emboss**: stacked gray `shadowBlur` strokes that make text look puffy instead of razor-cut.
- **Unmotivated floating particles / bokeh / doodle toys** lacking crisp physical housing or instrument purpose.

**Golden Refinement Formula**:
> **65%+ spotless studio negative space** + **1 razor-sharp machined/optical focal artifact (25%–45% area)** + **Dual grounding shadows** + **1px directional chamfer catchlight** + **Max 2 surface tones & 1 restrained material accent**.

---

## 2. Divergence Matrix: 7 Covetable Non-Blue Material Worlds

Pick across these luxury industrial, horological, and architectural worlds so every piece looks gallery-worthy AND stays 100% distinct from cold-blue clear glass:

| World | Studio Ground | Hero Chassis / Medium | Restrained Accent | Signature Physical Phenomenon | Best Pipeline |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **1. Kyoto Ceramic & Honey Amber (温润瓷白 · 蜂蜜琥珀)** | Warm Porcelain `#F7F4EE` | Optical Honey Amber Resin (`exp(-σ·depth)`) | Warm Cognac Caustic `#D97706` + Ink `#181715` | Beer-Lambert thickness absorption + convex bezel refraction magnifying serif/hairline scale | Pipeline A/B (Canvas 2D + WebGL2 SDF) |
| **2. Imperial Carved Jade (深墨玉台 · 冰种翡翠)** | Deep Ink Slate `#0A100E` | Subsurface-Scattered Carved Jade `#0F5C4A` | Soft Celadon SSS `#5EEAD4` + Gold Hairline `#D9C084` | Waxy wrap-diffuse + luminous thin-rim subsurface scatter + weighted tactile toggle/pill | Pipeline C (WebGL2 Jade SDF + 2D hairline HUD) |
| **3. Braun / Dieter Rams Anodized Aluminum (博朗拉丝铝 · 国际橙)** | Warm Studio Gray `#ECEAE3` | Bead-Blasted / Brushed Aluminum `#DFDDD5` | International Signal Orange `#E84C22` | Machined recessed track + weighted physical detent ticks + spring-damped fader cap | Pipeline D (Pure Canvas 2D `Float32Array`) |
| **4. Leica Brass & Matte Vulcanite (徕卡暗钛 · 香槟黄铜)** | Matte Obsidian Charcoal `#11100F` | Lathe-Turned Champagne Brass `#C8A86B` | Fine Engraved Ivory `#F3EFE6` + Ruby Index `#C93B2B` | Conical sunburst anisotropic lathe sheen + detented mechanical aperture/exposure ring | Pipeline C (WebGL2 Aniso Metal + 2D crisp ticks) |
| **5. Swiss Horology Skeleton Escapement (瑞士机械腕表 · 擒纵轮系)** | Archival Warm Linen `#F4F1EA` | Rhodium Steel `#8C9199` + Rose-Gold Gear `#C9946B` | Blued-Steel / Ruby Jewel Bearing `#B91C3C` | Real harmonic balance-wheel oscillation + hairspring breathing + crisp jewel-bearing depth | Pipeline D (Pure Canvas 2D zero-alloc) |
| **6. Smoked Quartz & Champagne AR Prism (烟晶切面 · 香槟增透膜)** | Warm Dark Taupe `#141210` | Faceted Octagonal Smoked Crystal | Restrained AR Champagne-Pearl Coating (`62%` sat) | Faceted crystal edge refraction + multi-angle anti-reflective coating glint over editorial type | Pipeline A (Canvas 2D bake + WebGL2 Prism) |
| **7. Matte Basalt & Molten Gold Kintsugi (玄武岩 · 金缮微裂)** | Deep Warm Basalt `#121110` | Hand-Honed Stone Slab `#1C1B19` | Molten 24k Gold Seam `#E2B857` | Micro-normal stone relief + anisotropic molten gold vein catching a raking studio lamp | Pipeline A/C (WebGL2 SDF seam + Ward gold BRDF) |

---

## 3. Tactile Micro-Instrument Interaction Grammars

Every demo should feel like an **irresistible physical object** with a clear tactile affordance:
1. **Weighted Detented Slider / Fader**: Dragging snaps softly across magnetic precision notches (`stepSpring` micro-recoil at each major tick) with velocity-coupled lift shadow.
2. **Optical Sliding Loupe / Bar**: Gliding horizontally/freely bends high-contrast serif typography or engraved scales through Beer-Lambert amber or smoked crystal.
3. **Mechanical Rotary Crown / Exposure Ring**: Dragging circularly rotates lathe-turned brass markings with damped angular inertia and crisp click-stop stops (`f/1.4 → f/16`).
4. **Subsurface Tactile Capsule / Pill**: Dragging or clicking morphs a carved jade/porcelain capsule with smooth `smin` tension and shifting internal subsurface light glow.
5. **Horological Regulator / Acoustic Lever**: Dragging tilts an escapement speed regulator (`-5s/d` to `+5s/d`) or plucks a tensioned brass tuning reed with damped harmonic resonance.

---

## 4. Multi-Demo Showcase & WebGL Context Virtualization

- **Hard Rule**: Never mount more than **1 active live WebGL2 `<iframe>`** in a showcase shell (browsers evict contexts beyond ~8–12).
- **Showcase Design Standards**:
  - Give the outer shell quiet museum restraint matching the artifacts (matte warm dark `#10100F` or archival studio light `#F5F3EE`, `1px` crisp hairlines, generous padding, zero visual clutter).
  - Always expose `STUDIO_TUNE` (`0.5× / 1× / 1.6×` speed, `Pause/Resume`), `Desktop / Mobile (390px)` live frame toggle, keyboard `←/→` switching, and `Standalone ↗`.
  - On narrow screens (`<= 860px`), enforce `grid-template-columns: minmax(0, 1fr)` and `min-width: 0; overflow: hidden;` on the horizontal rail so mobile viewports never overflow horizontally.
