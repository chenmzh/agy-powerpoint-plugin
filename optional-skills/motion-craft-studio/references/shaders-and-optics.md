# Shaders & Luxury Optical Material Recipes (GLSL ES 3.00)

## Table of Contents
1. [Fullscreen Triangle Vertex Shader & WebGL2 Bootstrap](#1-fullscreen-triangle-vertex-shader--webgl2-bootstrap)
2. [Core 2D Analytical SDF & Smooth Fusion Primitives](#2-core-2d-analytical-sdf--smooth-fusion-primitives)
3. [Material 1 — Beer-Lambert Optical Amber / Smoked Quartz Lens](#3-material-1--beer-lambert-optical-amber--smoked-quartz-lens)
4. [Material 2 — Subsurface-Scattered Carved Jade / Celadon Porcelain](#4-material-2--subsurface-scattered-carved-jade--celadon-porcelain)
5. [Material 3 — Machined Brushed Brass & Anodized Aluminum Chassis](#5-material-3--machined-brushed-brass--anodized-aluminum-chassis)
6. [Material 4 — Champagne Dichroic Optical Prism (Restrained Interference)](#6-material-4--champagne-dichroic-optical-prism-restrained-interference)
7. [Material 5 — Dual-Shadow Grounding & Recessed Well Lighting](#7-material-5--dual-shadow-grounding--recessed-well-lighting)
8. [Material 6 — Ultra-Fine Ceramic / Studio Micro-Grain](#8-material-6--ultra-fine-ceramic--studio-micro-grain)

---

## 1. Fullscreen Triangle Vertex Shader & WebGL2 Bootstrap

Zero VBOs or vertex buffers — emit one fullscreen triangle from `gl_VertexID` (`gl.drawArrays(gl.TRIANGLES, 0, 3)`):

```glsl
#version 300 es
const vec2 POS[3] = vec2[3](
  vec2(-1.0, -1.0),
  vec2( 3.0, -1.0),
  vec2(-1.0,  3.0)
);
out vec2 v_uv;
void main() {
  vec2 p = POS[gl_VertexID];
  v_uv = p * 0.5 + 0.5;
  gl_Position = vec4(p, 0.0, 1.0);
}
```

Texture rules:
- Always call `gl.pixelStorei(gl.UNPACK_FLIP_Y_WEBGL, true)` before uploading Canvas 2D sources.
- Static artwork (`Pipeline A`): bake on `ResizeObserver` and `document.fonts.ready` via `texImage2D`, deleting the prior texture.
- Dynamic artwork (`Pipeline B`): allocate storage once on resize with `texImage2D(..., null)`, then update per frame with `texSubImage2D`.
- Always keep `preserveDrawingBuffer: true` for clean screenshot verification and frame export.

---

## 2. Core 2D Analytical SDF & Smooth Fusion Primitives

```glsl
// Portrait-safe rounded box / capsule (always pass r = min(b.x, b.y) for capsules)
float sdRoundedBox(vec2 p, vec2 b, float r) {
  vec2 q = abs(p) - b + vec2(r);
  return min(max(q.x, q.y), 0.0) + length(max(q, 0.0)) - r;
}

// Analytical outward normal of a horizontal capsule
vec2 gradCapsule(vec2 p, float halfLen) {
  vec2 q = p;
  q.x -= clamp(q.x, -halfLen, halfLen);
  float len = length(q);
  return len > 1e-4 ? (q / len) : vec2(0.0, 1.0);
}

// Precision octagon / chamfered watch bezel
float sdOctagon(vec2 p, float r) {
  const vec3 k = vec3(-0.9238795325, 0.3826834323, 0.4142135623);
  p = abs(p);
  p -= 2.0 * min(dot(vec2( k.x, k.y), p), 0.0) * vec2( k.x, k.y);
  p -= 2.0 * min(dot(vec2(-k.x, k.y), p), 0.0) * vec2(-k.x, k.y);
  p -= vec2(clamp(p.x, -k.z * r, k.z * r), r);
  return length(p) * sign(p.y);
}

// Polynomial smooth minimum for organic liquid / jewel transitions
float smin(float a, float b, float k) {
  float h = max(k - abs(a - b), 0.0) / max(k, 1e-4);
  return min(a, b) - h * h * k * 0.25;
}

// Sub-pixel resolution-independent AA mask
float sdfMask(float d, float sc) {
  float aa = 1.15 * sc;
  return 1.0 - smoothstep(-aa, aa, d);
}
```

---

## 3. Material 1 — Beer-Lambert Optical Amber / Smoked Quartz Lens

Produces warm, museum-grade honey-amber, cognac crystal, or smoked quartz optics over crisp editorial typography/scales — matching glass clarity with zero cold-blue cliché:

```glsl
// p = pixel offset from lens center, d = SDF (<0 inside), grad = outward unit normal
float r = min(u_halfSize.x, u_halfSize.y);
float bezelW = r * 0.72;
float edgeT = clamp(1.0 + d / bezelW, 0.0, 1.0);
float thickness = sqrt(max(0.0, 1.0 - edgeT * edgeT)); // Hemispherical dome depth [0..1]

// Convex bezel refraction (monotonically bounded to prevent UV foldback over high-contrast typography)
float rimProfile = pow(edgeT, 2.35);
// Attenuate core magnification smoothly inside the bevel so rim + core never fold back across dark ink
vec2 coreMag = -p * 0.085 * (1.0 - edgeT * edgeT) / u_res;
float maxSafeDisp = min(13.0 * u_scale, abs(d) * 0.45 + 6.5 * u_scale);
vec2 rimRefract = -grad * rimProfile * maxSafeDisp / u_res;
vec2 baseDisp = rimRefract + coreMag;

// Ultra-restrained rim-only optical dispersion (<= +-1.5%, strictly at edgeT > 0.72 -> zero rainbow smear)
float dispWeight = smoothstep(0.72, 1.0, edgeT);
vec2 dispDelta = rimRefract * 0.015 * dispWeight;
vec3 refracted = vec3(
  texture(u_tex, clamp(v_uv + baseDisp + dispDelta, 0.001, 0.999)).r,
  texture(u_tex, clamp(v_uv + baseDisp, 0.001, 0.999)).g,
  texture(u_tex, clamp(v_uv + baseDisp - dispDelta, 0.001, 0.999)).b
);

// Beer-Lambert volumetric absorption: crystal-clear warm honey core, rich deep cognac along grazing bevel
vec3 coreAbsorb = exp(-vec3(0.03, 0.16, 0.56) * (0.45 + 0.55 * thickness));
vec3 rimAbsorb  = exp(-vec3(0.14, 0.52, 1.45) * pow(edgeT, 2.1));
vec3 glass = refracted * coreAbsorb * mix(vec3(1.0), rimAbsorb, 0.65);

// Warm internal caustic bloom along lower-right rim (light exiting curved edge)
vec2 dirKey = normalize(vec2(-0.58, 0.81));
vec2 dirBounce = -dirKey;
float caustic = pow(edgeT, 2.2) * max(0.0, dot(grad, dirBounce));
glass += vec3(0.98, 0.72, 0.28) * caustic * 0.34;

// Studio overhead softbox dome sheen + Dual Fresnel 1px bevel catchlights
vec2 normP = p / max(u_halfSize, vec2(1.0));
float domeSheen = smoothstep(0.80, -0.52, normP.x * 0.42 - normP.y * 0.92) * (1.0 - edgeT * 0.40);
glass = mix(glass, vec3(1.0, 0.98, 0.93), domeSheen * 0.18);

float rimBand = pow(edgeT, 3.4);
float fKey = pow(max(0.0, dot(grad, dirKey)), 1.55) * rimBand;
float fBounce = pow(max(0.0, dot(grad, dirBounce)), 1.9) * rimBand;
glass = mix(glass, vec3(1.0, 0.99, 0.96), clamp(fKey * 0.92, 0.0, 1.0));
glass += vec3(0.95, 0.68, 0.26) * fBounce * 0.48;

// 1px razor chamfered contour
float contour = smoothstep(0.91, 0.992, edgeT);
float lightBias = clamp(dot(grad, dirKey) * 0.5 + 0.5, 0.0, 1.0);
glass = mix(glass, mix(vec3(0.55, 0.36, 0.16), vec3(1.0, 0.97, 0.90), lightBias), contour * 0.58);
```

---

## 4. Material 2 — Subsurface-Scattered Carved Jade / Celadon Porcelain

Translucent imperial jadeite, mutton-fat white jade, or misty celadon with waxy subsurface glow near thin chamfered edges:

```glsl
// Flat-tabled lapidary cabochon: crisp outer bevel strictly 28% of radius (avoids pillowy silicone/jelly look)
float bevelW = r * 0.28;
float edgeT = clamp(1.0 + d / bevelW, 0.0, 1.0);
float bevelSlope = smoothstep(0.0, 1.0, edgeT);
// Flat gently curved table across inner 72%, crisp lapidary chamfer along outer 28%
vec2 tableTilt = (p / max(r, 1.0)) * 0.12;
vec3 N = normalize(vec3(mix(tableTilt, grad * 0.88, pow(bevelSlope, 1.6)), sqrt(max(0.06, 1.0 - pow(bevelSlope, 2.2) * 0.85))));

vec3 L = normalize(vec3(-0.48, 0.65, 0.59));
vec3 V = vec3(0.0, 0.0, 1.0);
vec3 H = normalize(L + V);

// Deep imperial jadeite core + tight translucent celadon SSS strictly along thin chamfer edge
float ndlWrap = clamp((dot(N, L) + 0.32) / 1.32, 0.0, 1.0);
float thinRim = pow(edgeT, 3.6);
vec3 deepJade = vec3(0.028, 0.145, 0.115);
vec3 midJade  = vec3(0.075, 0.310, 0.245);
vec3 rimSSS   = vec3(0.360, 0.785, 0.640);

float sss = pow(clamp(dot(grad, -L.xy) * 0.5 + 0.5, 0.0, 1.0), 1.6) * thinRim;
vec3 stone = mix(deepJade, midJade, ndlWrap * 0.78);
stone += rimSSS * sss * 0.46;

// Crisp studio softbox specular + exact pixel-width 1px lapidary chamfer catchlight directly from SDF d
float spec = pow(max(dot(N, H), 0.0), 96.0);
stone += vec3(0.95, 0.99, 0.96) * spec * 0.55;
float rim1px = smoothstep(-2.1 * u_scale, -0.45 * u_scale, d) * (1.0 - smoothstep(-0.45 * u_scale, 0.6 * u_scale, d));
stone = mix(stone, vec3(0.84, 0.96, 0.91), rim1px * (0.28 + 0.52 * max(0.0, dot(grad, L.xy))));
```

---

## 5. Material 3 — Machined Brushed Brass & Anodized Aluminum Chassis

Produces authentic Leica brass, Braun anodized aluminum, or titanium hardware surfaces with radial/linear micro-brushing and chamfered edges:

```glsl
// Radial lathe-turned brush grain around dial center (center damped to avoid r=0 atan singularity)
float radialBrush(vec2 p, float sc) {
  float r = length(p) / max(sc, 0.5);
  float centerDamp = smoothstep(0.0, 5.0, r);
  float ang = atan(p.y, p.x);
  // Subtle concentric lathe grooves + fine anisotropic angular sparkle
  float rings = sin(r * 2.4) * 0.5 + 0.5;
  float streak = (sin(ang * 18.0 + r * 0.15) * 0.5 + 0.5) * centerDamp;
  return (rings * 0.65 + streak * 0.35 - 0.5) * 0.045;
}

// Conical brushed-metal anisotropic reflection lobe (authentic watch dial sunburst)
float radialAnisoHighlight(vec2 p, vec2 lightDir2D) {
  float len = length(p);
  if (len < 1e-3) return 0.0;
  vec2 rad = p / len;
  vec2 tang = vec2(-rad.y, rad.x);
  // Two opposing conical sunburst lobes typical of lathe-turned brass/steel
  float lobe = pow(abs(dot(tang, lightDir2D)), 5.0);
  float secondary = pow(abs(dot(rad, lightDir2D)), 9.0) * 0.35;
  return lobe + secondary;
}
```

Champagne Brass base: `vec3(0.76, 0.63, 0.39)` shaded with dark bronze troughs `vec3(0.24, 0.18, 0.10)` and warm ivory-gold catchlights `vec3(0.99, 0.95, 0.84)`.
Anodized Aluminum base: `vec3(0.88, 0.87, 0.84)` shaded with cool graphite bevels `vec3(0.54, 0.53, 0.50)` and pure white `1px` specular edges.

---

## 6. Material 4 — Champagne Dichroic Optical Prism (Restrained Interference)

Instead of noisy full-screen magenta-green oil slicks, restrict physical thin-film interference (`2 * n * d * cosTheta`) to a **clean, faceted crystal bevel or optical slit** so iridescence feels like a Cartier/Leica anti-reflective lens coating:

```glsl
vec3 coatedLensSheen(float thicknessNm, float cosTheta, float ior) {
  float sinT2 = (1.0 - cosTheta * cosTheta) / (ior * ior);
  float cosT = sqrt(max(0.001, 1.0 - sinT2));
  float opd = 2.0 * ior * thicknessNm * cosT;
  vec3 phase = 6.2831853 * opd / vec3(650.0, 532.0, 460.0) + 3.14159265;
  vec3 raw = 0.5 + 0.5 * cos(phase);
  // Desaturate by 38% toward champagne-pearl so it reads as luxury AR optical coating, never neon
  float luma = dot(raw, vec3(0.299, 0.587, 0.114));
  return mix(vec3(luma), raw, 0.62);
}
```

---

## 7. Material 5 — Dual-Shadow Grounding & Recessed Well Lighting

```glsl
// Floating object dual shadow (tight contact + wide ambient penumbra)
vec2 shadowShift = vec2(2.5, -11.0 - u_lift * 6.0) * u_scale;
float dShadow = sdShape(p - shadowShift);
float ambientShadow = 1.0 - smoothstep(-6.0 * u_scale, (28.0 + u_lift * 12.0) * u_scale, dShadow);
float contactShadow = 1.0 - smoothstep(-1.5 * u_scale, 7.5 * u_scale, sdShape(p - vec2(1.0, -3.5) * u_scale));
// Warm-tinted shadow for warm studio surfaces; cool charcoal for dark surfaces
vec3 shadowTint = vec3(0.76, 0.73, 0.68);
vec3 groundedBg = mix(bg, bg * shadowTint, ambientShadow * 0.34 + contactShadow * 0.24);
```

---

## 8. Material 6 — Ultra-Fine Ceramic / Studio Micro-Grain

Keep background texture **barely perceptible** (`<= 1.8%` amplitude) so studio surfaces feel tactile without introducing digital noise:

```glsl
float hash21(vec2 p) {
  p = fract(p * vec2(123.34, 456.21));
  p += dot(p, p + 45.32);
  return fract(p.x * p.y);
}
float studioGrain(vec2 px) {
  return (hash21(floor(px)) - 0.5) * 0.016;
}
```
