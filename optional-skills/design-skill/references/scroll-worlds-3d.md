# Persistent 3D Scroll Worlds & Awwwards Architecture (Lane C)

## 1. Locked Stack & Single-File Importmap
```html
<script type="importmap">{ "imports": {
  "three": "https://unpkg.com/three@0.170.0/build/three.module.js",
  "three/addons/": "https://unpkg.com/three@0.170.0/examples/jsm/",
  "gsap": "https://esm.sh/gsap@3.12.5",
  "gsap/ScrollTrigger": "https://esm.sh/gsap@3.12.5/ScrollTrigger",
  "lenis": "https://unpkg.com/lenis@1.1.0/dist/lenis.mjs"
}}</script>
```
- Use Three.js built-in `EffectComposer` (avoid standalone `postprocessing@6.36.0` — broken `Material.onBeforeRender()` in r170) and built-in `MeshPhysicalMaterial` (`transmission: 1, dispersion: 1.2, ior: 1.46`).
- Upgrade to `three/webgpu` + `three/tsl` when scenes need compute particles (>100k), procedural water/clouds, or node post-processing (with WebGL2 fallback). Compress GLBs with Draco/Meshopt and textures with KTX2.

## 2. Six Proven 3D Archetypes (Commit to One)

| Archetype | Spatial Grammar | Lineage |
| :--- | :--- | :--- |
| **Object Showcase** | Hero sculpture; scroll orbits & macro-zooms | Apple Hardware, Bonhomme |
| **Room Walkthrough** | Centripetal spline through architectural set | Igloo Inc., Bruno Simon |
| **Endless Parallax / Tunnel** | Repeating road/corridor + distant hills + scroll fisheye | Active Theory, Cloud Pass |
| **Vertical Descent** | Scroll drops through stratified optical layers | 14islands |
| **Landscape Flyover** | Terrain/topography traverse + volumetric fog | Lusion, Saltmere |
| **Particle Dissolve Specimen** | Area-weighted surface grains erupting on raycast hit | Resn, Saltmere Crane |

## 3. Lighting, Photorealism & Post-Processing Order
Lock these IN ORDER before judging any material:
1. **Color pipeline**: `outputColorSpace = SRGBColorSpace`, `toneMapping = ACESFilmicToneMapping`, `exposure = 1.0–1.2`, `PCFSoftShadowMap`. Assign `SRGBColorSpace` to `baseColor`/`emissiveMap` and `NoColorSpace` to `normal`/`roughness`/`metalness`/`ao` maps.
2. **Environment map**: Process HDRI via `PMREMGenerator` (or `RoomEnvironment` offline fallback) -> `scene.environment`, then dispose source & generator.
3. **Key light & physical craft**: Add one broad directional key casting soft grounding shadows. Fix **silhouette & joints** (wall thickness, fasteners, grounded feet) -> **roughness response** -> **localized contact wear** (polished grips, dusty seams; never uniform procedural grunge).
4. **Post chain**: `RenderPass` -> `UnrealBloomPass` (`strength 0.35–0.45, radius 0.4, threshold 0.82`) -> `Vignette ShaderPass` -> `OutputPass` -> `Film Grain ShaderPass` (`~0.03–0.05`, ALWAYS last).

## 4. Persistent World Graph, Camera Rig & Streaming
- **Named groups**: `world -> { environment, landmarks, chapterSets, interactives, atmosphere }`. Build flat registries at load time; never `scene.traverse()` in RAF.
- **Scroll Conductor**: Wire Lenis -> `ScrollTrigger.update` and drive all subsystems from one `ScrollConductor` (`exact` for DOM/ARIA/availability/prefetch; `smooth` + `smoothIndex`/`smoothNext` for camera/fog/light).
- **Camera Rig**: `cameraRig -> pathRig (CatmullRomCurve3 centripetal 0.5 pos + target lookAt, never Euler lerp) -> inputRig (damped pointer parallax) -> camera`. Author dedicated mobile camera endpoints; emergency tall-screen guard: `tall = max(0, H/W - 1.15)` pulls camera back along view dir.
- **Reverse-Safe Streaming**: Keep `getResidentChapters()` loaded (covers `[floor(min(exact,smooth)), ceil(max(exact,smooth))]` + 2-step lookahead). Never retire persistent landmarks; call `await renderer.compileAsync(scene, camera)` before reveal.

## 5. Area-Weighted Hover Particle Dissolve
1. Keep intact original mesh on `INTERACTIVE_LAYER` as raycast proxy throughout dissolve (zero flickering hits).
2. Sample points by **triangle area** (cumulative area table + barycentric `[1-u, u*(1-v), u*v]`, `u = sqrt(rand)`), caching rest pos, normal, and seed once.
3. Evaluate the IDENTICAL erosion threshold (`distToBrush / radius + noise(restPos)`) in solid fragment + shadow passes (clip) and point pass (overlap fade-in).
4. Damp brush (`lambda 16`), exposure up (`7–8/s`), down (`3–4/s`). Partition drift (`65%` close, `26%` mid, `9%` far) and multiply ALL offsets by `exposure` so rest return is exact.

## 6. Quality Governor & Signature Audio
- **Tiers** (`QualityGovernor`): `high (dpr 1.75, shadow 2048, full)` -> `medium (1.35, 1024, lite)` -> `low (1.0, 0, grade)`. Monotonic rolling-window downgrade (never frame-to-frame oscillation); cut DPR & post passes before geometry.
- **Audio (Optional)**: User-gesture gated, default **OFF** on first visit/mobile, persistent corner mute (`localStorage`), ambient `-18 to -24 dB`, SFX `-12 to -18 dB`, pause on hidden tab.
