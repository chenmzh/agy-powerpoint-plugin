# Studio Craftsmanship Laws (Luxury Industrial & Jewelry-Grade Bar)

Technical novelty alone produces "creative coding demos." Covetable, production-grade motion design requires ruthless visual restraint, sub-pixel geometry, and physical studio lighting. Every piece MUST satisfy all 7 laws.

## Law 1 — Focal Artifact + 60%–75% Calm Studio Negative Space
- Place **one** exquisitely proportioned hero object at optical center occupying **25%–45%** of viewport area.
- Surround it with **60%–75% calm, spotless studio ground** (subtle `<= 6%` radial studio cyclorama vignette or `<= 2%` ultra-fine ceramic/rag grain).
- **Never** cover the viewport with full-bleed high-frequency stripes, blurry FBO clouds, or chaotic multi-color noise.

## Law 2 — Sub-Pixel Analytical Geometry (Zero Muddy Edges)
- Compute every primary silhouette, chamfer, dial tick, and optical bevel **analytically** via 2D SDF (`aa = 1.15 * sc`) or razor-sharp DPR-aware vector paths.
- **Banned for hero edges**:
  - Low-resolution FBO blurs masquerading as primary objects;
  - Stacked Canvas 2D `shadowBlur` bevels (produces cheap 2000s "Photoshop Emboss" puffiness);
  - Jagged polar singularities (`atan` pinching at `r = 0`).

## Law 3 — Dual-Shadow Physical Grounding
Every floating or raised object MUST cast two layered shadows onto the studio surface:
1. **Contact shadow**: tight, crisp, dark (`blur ≈ 6–10 * sc`, small offset `2–4 * sc`), anchoring weight directly underneath.
2. **Ambient penumbra**: wide, soft, subtly surface-tinted (`blur ≈ 24–42 * sc`, offset `10–18 * sc`), expanding dynamically when the object lifts, stretches, or moves (`u_vel` / `u_lift`).

Recessed tracks/wells MUST invert this logic: a dark inner top lip shadow (`1.5–2.5 * sc`) paired with a bright razor-thin `1px` specular catchlight along the bottom rim.

## Law 4 — One Key Light + 1px Chamfered Specular Rim
- Lock lighting to one coherent overhead-left studio key (`dirKey = normalize(vec2(-0.58, 0.81))`) and one quiet opposing bounce (`dirBounce = -dirKey`, intensity `<= 40%` of key).
- Give every machined chassis, glass lens, jewel bevel, or recessed bezel a **1px–1.5px directional chamfer catchlight** (`smoothstep(0.90, 0.99, edgeT)`). This micro-bevel is what separates machined hardware from flat vector art.

## Law 5 — Material Honesty & Chromatic Restraint
- **Maximum 2 neutral/architectural base tones + 1 physically motivated material accent**.
- Prefer physical light transport over synthetic saturation:
  - **Honey Amber / Smoked Quartz / Jade**: Beer-Lambert thickness absorption `exp(-sigma * depth)` + crisp convex rim refraction (`pow(edgeT, 2.05)`) + subtle internal caustic glow.
  - **Brushed Brass / Anodized Aluminum / Matte Ceramic**: Ultra-fine anisotropic brush streaks (`2%–4%` luminance modulation, never noisy gravel) + clean directional specular roll-off.
  - **Editorial Print / Horology**: Crisp engraved hairline graduations, tabular monospace numerals, and metallic or vermilion micro-accents limited to `< 8%` of canvas area.
- **Hard ban on visual fatigue**: No garish neon magenta-green oil slicks, no oversized saturated orange blobs, no eye-straining full-screen zebra patterns.

## Law 6 — Tactile Micro-Instrument Grammar (Covetable Usability)
- Design **tactile instruments and UI hardware** that users immediately want to touch and drop into real interfaces (e.g., weighted detented faders with tick snapping, amber optical loupes over serif type, brass mechanical aperture/exposure rings, jade subsurface-scattered tactile pills, horological escapement regulators, ceramic rotary encoders).
- Keep HUD/micro-typography **whisper-quiet**: DPR-scaled `10–12 CSS px` tabular monospace at `38%–58%` opacity, cleanly parked in outer margins with zero overlap against the hero object.

## Law 7 — The "Frozen Product Photograph" Gate
Before calling any demo finished, inspect its frozen desktop (`1280×800`) and mobile (`390×700`) PNG screenshots and apply a brutal art-director test:
- *Would this single still frame look believable in a Leica, Braun, Teenage Engineering, Hermès, or Apple industrial design monograph?*
- If it looks like a muddy shader experiment, a drawing canvas toy, or visually fatiguing math art, **reject and refine** until geometry, shadows, material speculars, and breathing space feel museum-grade.
