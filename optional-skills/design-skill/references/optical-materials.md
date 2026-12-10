# Optical Materials, Tactile Shaders & Print/Media Recipes (Lanes A & B)

## 1. WebGL2 Fullscreen Triangle & Parallel Warm-Up
```glsl
#version 300 es
const vec2 POS[3] = vec2[3](vec2(-1.,-1.), vec2(3.,-1.), vec2(-1.,3.));
out vec2 v_uv;
void main(){ vec2 p=POS[gl_VertexID]; v_uv=p*.5+.5; gl_Position=vec4(p,0.,1.); }
```
- Attach & `linkProgram` ALL programs before querying `COMPILE_STATUS`/`LINK_STATUS`; run a 1×1 warm-up draw + 1px `readPixels` before starting RAF.
- Set `UNPACK_FLIP_Y_WEBGL = true` for Canvas 2D uploads. Static text (`Pipeline A`): re-bake on resize + `fonts.ready`. Live underlay (`Pipeline B`): allocate once via `texImage2D(..., null)`, update via `texSubImage2D`. Never read a framebuffer while writing to it.

## 2. Analytical 2D SDF (Portrait-Safe)
Always clamp corner radius `rc = min(r, min(b.x, b.y))` and use `aa = 1.15 * sc` (ban low-res FBO edge blurs & stacked `shadowBlur`):
```glsl
float sdRoundedBox(vec2 p, vec2 b, float r){ float rc=min(r,min(b.x,b.y)); vec2 q=abs(p)-b+rc; return min(max(q.x,q.y),0.)+length(max(q,0.))-rc; }
vec2 gradCapsule(vec2 p, float h){ vec2 q=vec2(p.x-clamp(p.x,-h,h),p.y); float l=length(q); return l>1e-4?q/l:vec2(0.,1.); }
float smin(float a, float b, float k){ float h=max(k-abs(a-b),0.)/max(k,1e-4); return min(a,b)-h*h*k*.25; }
float sdfMask(float d, float sc){ return 1.-smoothstep(-1.15*sc, 1.15*sc, d); }
```

## 3. Unified Optical Refraction (Snell Liquid Glass & Beer-Lambert Amber)
Reserve high curvature for the shoulder lip (`edgeT = clamp(1. + d/bezelW, 0., 1.)`); keep center nearly flat so text remains sharp. Bound displacement by `maxSafeDisp` to prevent UV foldback over high-contrast typography:
```glsl
// Snell refraction (IOR 1.46) with Lipschitz-safe displacement clamp
vec3 ray = refract(vec3(0.,0.,-1.), normal, 1./1.46);
vec2 rawOff = thicknessPx * ray.xy / max(-ray.z, 0.15);
float maxDisp = min(13. * u_scale, abs(d) * 0.45 + 6.5 * u_scale);
vec2 offPx = rawOff * min(1., maxDisp / max(length(rawOff), 1e-4));
vec2 q = clamp((fragPx + offPx) / viewportPx, 0.001, 0.999);
// Rim-only chromatic dispersion (suppressed on flat face)
vec2 dd = (q - uv) * dispScale * smoothstep(0.70, 1.0, edgeT); // 0.015 amber, 0.045 wet glass
vec3 rgb = vec3(texture(u_tex, clamp(q+dd,0.001,0.999)).r, texture(u_tex, q).g, texture(u_tex, clamp(q-dd,0.001,0.999)).b);
// Optional Beer-Lambert honey-amber absorption + exit caustic + dual Fresnel 1px chamfer
float thick = sqrt(max(0., 1. - edgeT*edgeT));
rgb *= exp(-vec3(0.03,0.16,0.56)*(0.45+0.55*thick)) * mix(vec3(1.), exp(-vec3(0.14,0.52,1.45)*pow(edgeT,2.1)), 0.65);
vec2 dirKey = normalize(vec2(-0.58, 0.81));
rgb += vec3(0.98,0.72,0.28) * pow(edgeT,2.2) * max(0., dot(grad,-dirKey)) * 0.34;
float rim = pow(edgeT,3.4);
rgb = mix(rgb, vec3(1.,.99,.96), clamp(pow(max(0.,dot(grad,dirKey)),1.55)*rim*0.92, 0., 1.));
```
- **Press Wave (CSS-px space)**: Hold applies Gaussian indent around `contactUV`; release (`t in [0,1]` over `700–1000ms`) propagates `travel = (1 - pow(1-t, 1.7)) * (reach + bandW)`, `d = (length(delta)-travel)/bandW`, `wave = exp(-d*d) - 0.55*exp(-pow((d+1.1)/1.6, 2.))` with brief crest RGB split and rim catchlight.
- **Rain on Glass**: Run droplet pass (`glassShower`) in original screen coordinates so moving rim highlights never drag drops; apply tone mapping once; keep translucent CSS fallback.

## 4. Carved Jade SSS, Lathe Brass, AR Prism & Grounding
- **Jade Cabochon**: Keep outer lapidary bevel strictly `28%` of radius (`72%` gently curved table — never jelly-like). Wrap diffuse `clamp((dot(N,L)+0.32)/1.32, 0., 1.)` + edge SSS `pow(edgeT,3.6) * pow(dot(grad,-L.xy)*0.5+0.5, 1.6)` + Blinn `pow(max(dot(N,H),0.), 96.)` + exact `1px` SDF rim catchlight.
- **Anisotropic Brushed Metal** (damp `r < 5px` to prevent `atan` singularity):
  ```glsl
  float radialBrush(vec2 p, float sc){ float r=length(p)/max(sc,.5), a=atan(p.y,p.x);
    return ((sin(r*2.4)*.5+.5)*.65 + (sin(a*18.+r*.15)*.5+.5)*smoothstep(0.,5.,r)*.35 - .5)*.045; }
  float radialAniso(vec2 p, vec2 L){ float l=length(p); if(l<1e-3)return 0.; vec2 r=p/l, t=vec2(-r.y,r.x);
    return pow(abs(dot(t,L)),5.) + pow(abs(dot(r,L)),9.)*.35; }
  ```
  - Champagne Brass: base `(.76,.63,.39)`, bronze `(.24,.18,.10)`, catchlight `(.99,.95,.84)`.
  - Anodized Aluminum: base `(.88,.87,.84)`, graphite `(.54,.53,.50)`, pure-white 1px chamfer.
- **AR Champagne Prism**: Restrict thin-film `0.5 + 0.5*cos(2π*(2*ior*nm*cosT)/vec3(650,532,460) + π)` to a faceted bezel/slit and desaturate `38%` toward luma (luxury AR coating, never neon).
- **Dual Shadows & Grain**: Floating = tight contact (`blur 6–10*sc`, off `2–4*sc`) + wide penumbra (`blur 24–42*sc`, off `10–18*sc`, expanding with `u_lift`). Recessed well = dark top lip (`1.5–2.5*sc`) + bright `1px` bottom catchlight. Studio micro-grain `<= 1.6%` (`(hash21(floor(px))-0.5)*0.016`).

## 5. Ink-Brush Reveal, Dither/ASCII Hover & Liquid-Metal Rings
- **Ink-Brush Scroll Reveal**: Align ink proof & watercolor wash plates identically with reserved sky/paper space for live type. Drive reveal via a fixed pixel **arrival map** — reveal crisp ink contours first, wash trailing slightly behind; discard masks once settled.
- **Dither/ASCII Print Hover (Zero-WebGL)**: Layer 1 = fixed repeating clustered-dither/ASCII tile (`. : + / =`); Layer 2 = pointer-centered radial gradient (`~164×107px`) with `mask-composite: intersect`. **Never shift tile offset with pointer** (prevents texture crawling); run one `1.3–1.55s` entry scan, expose a keyboard/touch toggle.
- **Liquid-Metal Border**: Reserve for active/selected/primary CTA only (never grids); share 1 WebGL context, pause offscreen via `IntersectionObserver` and on idle/reduced-motion; preserve static CSS border & `:focus-visible`.

## 6. Seven Curated Non-Blue Material Worlds

| World | Ground | Hero Medium | Restrained Accent | Signature Verb |
| :--- | :--- | :--- | :--- | :--- |
| **Kyoto Amber** | `#F7F4EE` | Beer-Lambert Amber | Cognac `#D97706`, Ink `#181715` | Sliding optical loupe over serif |
| **Imperial Jade** | `#0A100E` | Carved Jade `#0F5C4A` | Celadon `#5EEAD4`, Gold `#D9C084` | Lapidary SSS tactile capsule |
| **Braun Aluminum** | `#ECEAE3` | Brushed Alu `#DFDDD5` | Signal Orange `#E84C22` | Weighted magnetic detent fader |
| **Leica Brass** | `#11100F` | Lathe Brass `#C8A86B` | Ivory `#F3EFE6`, Ruby `#C93B2B` | Conical sunburst click-stop dial |
| **Smoked Prism** | `#141210` | Octagonal Quartz | Champagne AR (`62%` sat) | Faceted prism dispersion |
| **Kintsugi Basalt** | `#121110` | Honed Basalt `#1C1B19` | Molten 24k Gold `#E2B857` | Raking-light stone & gold seam |
| **Sylva Wet Glass** | `#0F1612` | Snell Glass (`IOR 1.46`) | Ivory `#F2EFE6`, Rain Rim | Backdrop refraction + press wave |
