// pixel.hlsl — C++ blackhole.hlsl physics port with Rust desktop adapter.
Texture2D iChannel0 : register(t0);
Texture2D maskTex : register(t1);
SamplerState iChannel0Sampler : register(s0);

cbuffer Params : register(b0) {
    float2 resolution;
    float time;
    float radius_px;
    float2 center;
    float2 mon;
    float2 pad_xy;
    float2 _align;
    float4 look0;
    float4 look1;
    float4 look2;
    float4 look3;
    float4 misc;
};

#define LENS_DEPTH 13.0
#define B_CRIT 2.5980762
#define N_STEPS 48
#define EXPO look3.x
#define STARG look3.y
#define HRAD look3.z
#define TTIME look3.w

float hash21(float2 p) {
    p = frac(p * float2(234.34, 435.345));
    p += dot(p, p + 34.23);
    return frac(p.x * p.y);
}
float mod_glsl(float x, float y) { return x - y * floor(x / y); }
float2 mirrorUV(float2 u) {
    return 1.0 - abs(1.0 - (u - 2.0 * floor(u / 2.0)));
}
float vnoiseWrapY(float2 p, float perY) {
    float2 i = floor(p), f = frac(p);
    f = f * f * (3.0 - 2.0 * f);
    float y0 = mod_glsl(i.y, perY), y1 = mod_glsl(i.y + 1.0, perY);
    return lerp(lerp(hash21(float2(i.x, y0)), hash21(float2(i.x + 1.0, y0)), f.x),
                lerp(hash21(float2(i.x, y1)), hash21(float2(i.x + 1.0, y1)), f.x), f.y);
}
float2 rot2(float2 v, float a) {
    float c = cos(a), s = sin(a);
    return float2(c * v.x - s * v.y, s * v.x + c * v.y);
}
float3 blackbody(float T) {
    float t = clamp(T, 1500.0, 40000.0) / 100.0;
    float r = t <= 66.0 ? 1.0 : clamp(1.292936 * pow(t - 60.0, -0.1332047), 0.0, 1.0);
    float g = t <= 66.0 ? clamp(0.3900816 * log(t) - 0.6318414, 0.0, 1.0)
                        : clamp(1.1298909 * pow(t - 60.0, -0.0755148), 0.0, 1.0);
    float b = t >= 66.0 ? 1.0 : (t <= 19.0 ? 0.0 : clamp(0.5432068 * log(t - 10.0) - 1.1962540, 0.0, 1.0));
    return float3(r, g, b);
}
float3 stars(float3 d) {
    float2 sph = float2(atan2(d.x, -d.z), asin(clamp(d.y, -1.0, 1.0)));
    float2 g = sph * 40.0, id = floor(g);
    float h = hash21(id);
    if (h < 0.92) return float3(0.0, 0.0, 0.0);
    float2 f = frac(g) - 0.5;
    float2 off = (float2(hash21(id + 17.3), hash21(id + 31.7)) - 0.5) * 0.7;
    float spark = smoothstep(0.10, 0.0, length(f - off));
    float tw = 0.7 + 0.3 * sin(time * (0.5 + 2.0 * hash21(id + 5.1)) + 40.0 * h);
    float3 tint = lerp(float3(1.0, 0.82, 0.60), float3(0.75, 0.85, 1.0), hash21(id + 2.9));
    return tint * spark * tw * ((h - 0.92) / 0.08);
}
float3 desk(float2 uv, float2 monPx) {
    float3 live = iChannel0.Sample(iChannel0Sampler, mirrorUV(uv)).rgb;
    if (misc.x < 0.5) return live;
    float outside = smoothstep(misc.y, misc.y * 2.2, length(monPx - center));
    return lerp(maskTex.Sample(iChannel0Sampler, mirrorUV(uv)).rgb, live, outside);
}

float4 main(float4 pos : SV_POSITION) : SV_TARGET {
    float2 uv = (pad_xy + pos.xy) / mon;
    float aspect = mon.x / mon.y;
    float yUp = 1.0 - uv.y;
    float2 cuv = center / mon;
    float2 p = (uv - cuv) * float2(aspect, 1.0);
    float plen = length(p);
    float2 pr = rot2(float2(p.x, p.y), look0.z) * (B_CRIT / max(HRAD, 1e-4));
    float b = length(pr);
    float rin = max(look0.w, 1.6), rout = max(look1.x, rin + 0.5);
    float W = B_CRIT / max(HRAD, 1e-4);
    float window = exp(-pow(plen / (7.0 * HRAD), 2.0));
    float shield = 1.0;
    float bmax = rout + 3.0, Z0 = max(14.0, rout + 5.0);
    if (b >= bmax && window < 0.003) return float4(iChannel0.Sample(iChannel0Sampler, mirrorUV(uv)).rgb, 1.0);
    if (b >= bmax) {
        float u = Z0 * rsqrt(Z0 * Z0 + b * b);
        float defl = (2.0 / (W * W)) / max(plen, 1e-4) * (1.29 * u + 0.07) * max(LENS_DEPTH - 2.14 * u + 0.75, 0.0) * window * shield;
        float2 dir = p / max(plen, 1e-5); float3 term; float ab = 0.035 * smoothstep(1.0, 2.0, b / bmax) * window;
        [unroll] for (int i = 0; i < 3; i++) {
            float k = 1.0 + (float(i) - 1.0) * ab;
            float2 sp = p - dir * defl * k;
            term[i] = desk(mirrorUV(cuv + sp / float2(aspect, 1.0)), cuv * mon + sp / float2(aspect, 1.0) * mon)[i];
        }
        float3 d = normalize(float3(-(pr / b) * (2.0 / b), -1.0));
        return float4(term + stars(d) * STARG * window * shield, 1.0);
    }
    float3 x = float3(pr, Z0), v = float3(0.0, 0.0, -1.0); float h2 = dot(pr, pr);
    float ci = cos(look0.y), si = sin(look0.y); float3 n = float3(0.0, si, ci), e2 = float3(0.0, ci, -si);
    float sdir = look2.w < 0.0 ? -1.0 : 1.0, spd = abs(look2.w); float3 emitc = 0.0; float trans = 1.0; bool captured = false;
    float sPrev = dot(x, n); float3 xPrev = x;
    [loop] for (int i = 0; i < N_STEPS; i++) {
        float r2 = dot(x, x); if (r2 < 1.0) { captured = true; break; } if (x.z < -Z0 && v.z < 0.0) break; if (r2 > 4.0 * Z0 * Z0) break;
        float r = sqrt(r2), dt = clamp(0.16 * r, 0.03, 1.5); float3 a = -1.5 * h2 * x / (r2 * r2 * r); v += a * (0.5 * dt); x += v * dt;
        r2 = dot(x, x); r = sqrt(r2); a = -1.5 * h2 * x / (r2 * r2 * r); v += a * (0.5 * dt);
        float s = dot(x, n);
        if (s * sPrev < 0.0 && trans > 0.02) {
            float tc = sPrev / (sPrev - s); float3 xc = lerp(xPrev, x, tc); float rc = length(xc);
            if (rc > rin && rc < rout) {
                float band = smoothstep(rin, rin * 1.25, rc) * (1.0 - smoothstep(rout * 0.70, rout, rc));
                float turns = atan2(dot(xc, e2), xc.x) / 6.2831853; float kep = pow(rin / rc, 1.5); float gloc = sqrt(max(1.0 - 1.5 / rc, 0.02));
                float swirl = rc * look2.z * 0.12 - TTIME * kep * spd * gloc * 0.2 * sdir;
                float streaks = vnoiseWrapY(float2(rc * 2.8, turns * 19.0 + swirl * 3.0), 19.0) * 0.65 + vnoiseWrapY(float2(rc, turns * 9.0 + swirl * 1.5 + 7.0), 9.0) * 0.35;
                streaks = 0.35 + look2.y * streaks * streaks; float3 gasdir = normalize(cross(n, xc)) * sdir; float beta = clamp(rsqrt(max(2.0 * (rc - 1.0), 0.2)), 0.0, 0.99);
                float g = lerp(1.0, gloc / max(1.0 + beta * dot(gasdir, normalize(v)), 0.05), look1.z); float tprof = pow(rin / rc, 0.75) * pow(max(1.0 - sqrt(rin / rc), 0.0), 0.25) / 0.488;
                float density = band * streaks; emitc += trans * blackbody(look0.x * tprof * g) * (look2.x * 2.2 * density * tprof * tprof * pow(g, look1.w)); trans *= 1.0 - clamp(look1.y * density, 0.0, 1.0);
            }
        }
        sPrev = s; xPrev = x;
    }
    if (!captured && dot(x, x) < 4.0) captured = true;
    float3 bg = 0.0;
    if (!captured) { float3 d = normalize(v); bg += stars(d) * STARG * window * shield; if (d.z < -0.05) { float tpl = (-LENS_DEPTH - x.z) / d.z; float3 hp = x + d * tpl; float2 q = rot2(hp.xy, -look0.z) / W; float2 sp = float2(q.x, -q.y); float2 suv = mirrorUV(cuv + (p + (sp - p) * window * shield) / float2(aspect, 1.0)); bg += desk(suv, cuv * mon + (p + (sp - p) * window * shield) / float2(aspect, 1.0) * mon) * smoothstep(0.05, 0.35, -d.z); } }
    return float4(bg * trans + (1.0 - exp(-emitc * EXPO)), 1.0);
}
