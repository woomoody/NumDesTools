// pixel.hlsl — 逐行移植 XboxNahida/ghostty-blackhole-main 的 blackhole.glsl
// （Eric Bruneton "Real-time High-Quality Rendering of Non-Rotating Black Holes"
//   的单 pass 数值积分版：a = -(3/2) h² x / r⁵，Binet 形式史瓦西光子弯曲）
//
// 与原 GLSL 的差异（仅平台适配，算法零改动）：
//   - iChannel0（终端画面）→ snapshot 纹理（DXGI 桌面实时捕获，显示器全尺寸）
//   - iResolution → cbuffer resolution（窗口 backbuffer 尺寸）
//   - fragCoord y 向下 → 我们直接用 y 向上约定，center 传入前已转换
//   - token/pomodoro 尺寸模式 → 固定 rh（HOLE_RADIUS * 屏高）+ Lissajous 漂移
//   - DiskLook 预设 → cbuffer 传入（Rust 侧 16 预设配置）

// ---- tunables（原值照抄；运行时被 cbuffer 的 look 覆盖）----
static const float HOLE_RADIUS   = 0.0200;
static const float LENS_DEPTH    = 13.0000;
static const float STAR_GAIN     = 0.0000;
static const float B_CRIT        = 2.5980762;
#define N_STEPS 48

// ---- 纹理 ----
Texture2D    snapshot : register(t0);   // 桌面实时捕获（显示器全尺寸）
Texture2D    maskTex  : register(t1);   // --visible 启动快照（防自反馈）
SamplerState samp     : register(s0);

// ---- cbuffer ----
cbuffer U : register(b0) {
    float2 resolution;    // backbuffer 像素
    float  time;
    float  radius;        // 未用（保留对齐）
    float2 center;        // 黑洞中心，显示器像素坐标
    float2 _mon;          // 显示器物理尺寸 (w, h)
    float  _padX;         // 窗口左上角 x（显示器坐标）
    float  _padY;         // 窗口左上角 y
    float4 look0;         // temp, incl, roll, inner
    float4 look1;         // outer, opac, dopp, beam
    float4 look2;         // gain, contr, wind, speed
    float4 look3;         // expo, star, holeRadius, driftT
    float4 misc;          // maskEnabled, maskRadius(px), winR(px), unused
};

#define EXPO   look3.x
#define STARG  look3.y
#define HRAD   look3.z
#define TTIME  look3.w

// ------------------------------------------------------------------- noise --
float hash21(float2 p) {
    p = frac(p * float2(234.34, 435.345));
    p += dot(p, p + 34.23);
    return frac(p.x * p.y);
}

float vnoiseWrapY(float2 p, float perY) {
    float2 i = floor(p), f = frac(p);
    f = f * f * (3.0 - 2.0 * f);
    float y0 = fmod(i.y, perY), y1 = fmod(i.y + 1.0, perY);
    return lerp(lerp(hash21(float2(i.x, y0)),     hash21(float2(i.x + 1.0, y0)), f.x),
                lerp(hash21(float2(i.x, y1)),     hash21(float2(i.x + 1.0, y1)), f.x),
                f.y);
}

float2 mirrorUV(float2 u) { return 1.0 - abs(1.0 - fmod(u, 2.0)); }

float2 rot(float2 v, float a) {
    float c = cos(a), s = sin(a);
    return float2(c * v.x - s * v.y, s * v.x + c * v.y);
}

float2 lissa(float t) {
    return float2(0.75 * sin(t * 0.37) + 0.25 * sin(t * 0.83 + 1.0),
                  0.70 * sin(t * 0.54 + 2.1) + 0.30 * sin(t * 1.07));
}

float3 blackbody(float T) {
    float t = clamp(T, 1500.0, 40000.0) / 100.0;
    float r = t <= 66.0 ? 1.0
                        : clamp(1.292936 * pow(t - 60.0, -0.1332047), 0.0, 1.0);
    float g = t <= 66.0 ? clamp(0.3900816 * log(t) - 0.6318414, 0.0, 1.0)
                        : clamp(1.1298909 * pow(t - 60.0, -0.0755148), 0.0, 1.0);
    float b = t >= 66.0 ? 1.0
                        : (t <= 19.0 ? 0.0
                                     : clamp(0.5432068 * log(t - 10.0) - 1.1962540, 0.0, 1.0));
    return float3(r, g, b);
}

// 桌面采样（自反馈防护）：掩码圆内用启动快照 t1，圆外用实时帧 t0
// （参考 GLSL 无此逻辑——终端环境无自反馈；窗口覆盖层特有适配）
float3 desk(float2 suv, float2 monPx) {
    float3 live = snapshot.Sample(samp, suv).rgb;
    if (misc.x < 0.5) return live;
    float md = length(monPx - center);
    float outside = smoothstep(misc.y, misc.y * 2.2, md);
    float3 snap = maskTex.Sample(samp, suv).rgb;
    return lerp(snap, live, outside);
}

float3 stars(float3 d) {
    float2 sph = float2(atan2(d.x, -d.z), asin(clamp(d.y, -1.0, 1.0)));
    float2 g2  = sph * 40.0;
    float2 id  = floor(g2);
    float h  = hash21(id);
    if (h < 0.92) return float3(0.0, 0.0, 0.0);
    float2 f   = frac(g2) - 0.5;
    float2 off = (float2(hash21(id + 17.3), hash21(id + 31.7)) - 0.5) * 0.7;
    float spark = smoothstep(0.10, 0.0, length(f - off));
    float tw    = 0.7 + 0.3 * sin(time * (0.5 + 2.0 * hash21(id + 5.1)) + 40.0 * h);
    float3 tint = lerp(float3(1.0, 0.82, 0.60), float3(0.75, 0.85, 1.0), hash21(id + 2.9));
    return tint * spark * tw * ((h - 0.92) / 0.08);
}

float4 main(float4 pos : SV_POSITION) : SV_TARGET {
    float2 res    = resolution;                    // backbuffer 尺寸
    float2 frag   = pos.xy;                        // backbuffer 像素
    float2 monWH  = _mon;                          // 显示器物理尺寸
    // backbuffer 像素 → 显示器像素：backbuffer 覆盖窗口区域，
    // 窗口尺寸 = res / ss（ss = 超采样倍数，misc.z），左上角 = (_padX, _padY)
    float2 ss     = misc.zz;
    float2 monPx  = float2(_padX, _padY) + frag * ss; // ss = 显示尺寸/渲染尺寸（>1 半分辨率）
    float2 uv     = monPx / monWH;                 // 显示器 UV (y 向下)

    float aspect = monWH.x / monWH.y;
    float yUp = 1.0 - uv.y;

    float t = TTIME;

    // ---- DiskLook（cbuffer 展开）----
    float dTemp = look0.x, dIncl = look0.y, dRoll = look0.z, dInner = look0.w;
    float dOuter = look1.x, dOpac = look1.y, dDopp = look1.z, dBeam = look1.w;
    float dGain = look2.x, dContr = look2.y, dWind = look2.z, dSpeed = look2.w;
    float dExpo = EXPO, dStar = STARG;

    float rin  = max(dInner, 1.6);
    float rout = max(dOuter, rin + 0.5);

    // 固定大小模式：I = 1（无 token/pomodoro 包络）
    float I = 1.0;
    float sz = 1.0;

    float vis = smoothstep(0.0, 0.10, I);
    if (vis <= 0.0) {
        return float4(snapshot.Sample(samp, uv).rgb, 1.0);
    }
    float rh = HRAD * sz;                  // shadow 半径（屏高单位）

    float dil = 1.0;                       // 固定大小无 dilation

    // shield：我们的窗口是圆形 RGN，没有"底部工作区"概念 → shield = vis
    float shield = vis;

    // aspect-corrected frame centered on the hole（显示器 UV 空间）
    float2 cuv = center / monWH;           // center 是显示器像素
    float2 p   = (uv - cuv) * float2(aspect, 1.0);
    // GLSL uv y 向下且 fragCoord y 向下 → 它的 p.y 向上为正。
    // 我们的 uv 也 y 向下，同约定，无需翻转。
    float plen = length(p);

    float W  = B_CRIT / max(rh, 1e-4);
    float2 pr = rot(float2(p.x, -p.y), dRoll) * W;
    float b  = length(pr);

    float window = exp(-pow(plen / (2.5 * rh), 2.0)); // 局部窗口版：衰减窗收紧（参考全屏用 7rh）

    float bmax = rout + 3.0;
    float Z0   = max(14.0, rout + 5.0);

    // far-field early-out：远离弯曲窗的像素直接透传桌面（性能：全屏大部分像素）
    if (b >= bmax && window < 0.003) {
        return float4(snapshot.Sample(samp, uv).rgb, 1.0);
    }

    // ================= far field: analytic weak deflection ==================
    if (b >= bmax) {
        float u    = Z0 * rsqrt(Z0 * Z0 + b * b);
        float defl = (2.0 / (W * W)) / max(plen, 1e-4)
                   * (1.29 * u + 0.07) * max(LENS_DEPTH - 2.14 * u + 0.75, 0.0)
                   * window * shield;
        float2 dir  = p / max(plen, 1e-5);
        float3 term;
        float ab = 0.035 * smoothstep(1.0, 2.0, b / bmax) * window; // ×window：色差随衰减窗收敛（防 early-out 圆处彩边跳变）
        [unroll]
        for (int i = 0; i < 3; i++) {
            float k   = 1.0 + (float(i) - 1.0) * ab;
            float2 sp  = p - dir * defl * k;
            float2 suv = mirrorUV(cuv + sp / float2(aspect, 1.0));
            term[i]   = desk(suv, cuv * _mon + sp / float2(aspect, 1.0) * _mon)[i];
        }
        float3 d = normalize(float3(-(pr / b) * (2.0 / b), -1.0));
        return float4(term + stars(d) * dStar * window * shield, 1.0);
    }

    // ====================== near field: trace the geodesic ==================
    float3 x  = float3(pr, Z0);
    float3 v  = float3(0.0, 0.0, -1.0);
    float h2 = dot(pr, pr);

    float ci = cos(dIncl), si = sin(dIncl);
    float3 n  = float3(0.0, si, ci);
    float3 e2 = float3(0.0, ci, -si);
    float sdir = dSpeed < 0.0 ? -1.0 : 1.0;
    float spd  = abs(dSpeed);

    float3 emitc = float3(0.0, 0.0, 0.0);
    float trans = 1.0;
    bool  captured = false;
    float sPrev = dot(x, n);
    float3 xPrev = x;

    [loop]
    for (int i = 0; i < N_STEPS; i++) {
        float r2 = dot(x, x);
        if (r2 < 1.0) { captured = true; break; }
        if (x.z < -Z0 && v.z < 0.0) break;
        if (r2 > 4.0 * Z0 * Z0) break;
        float r  = sqrt(r2);
        float dt = clamp(0.16 * r, 0.03, 1.5);
        float3 a = -1.5 * h2 * x / (r2 * r2 * r);
        v += a * (0.5 * dt);
        x += v * dt;
        r2 = dot(x, x);
        r  = sqrt(r2);
        a  = -1.5 * h2 * x / (r2 * r2 * r);
        v += a * (0.5 * dt);

        float s = dot(x, n);
        if (s * sPrev < 0.0 && trans > 0.02) {
            float tc = sPrev / (sPrev - s);
            float3 xc = lerp(xPrev, x, tc);
            float rc = length(xc);
            if (rc > rin && rc < rout) {
                float band = smoothstep(rin, rin * 1.25, rc)
                           * (1.0 - smoothstep(rout * 0.70, rout, rc));

                float phi   = atan2(dot(xc, e2), xc.x);
                float turns = phi / 6.2831853;
                float kep   = pow(rin / rc, 1.5);
                float gloc  = sqrt(max(1.0 - 1.5 / rc, 0.02));
                float swirl = rc * dWind * 0.12 - t * kep * spd * gloc * dil * sdir;
                float streaks = vnoiseWrapY(float2(rc * 2.8, turns * 19.0 + swirl * 3.0), 19.0) * 0.65 +
                                vnoiseWrapY(float2(rc * 1.0, turns * 9.0  + swirl * 1.5 + 7.0), 9.0) * 0.35;
                streaks = 0.35 + dContr * streaks * streaks;

                float3 gasdir = normalize(cross(n, xc)) * sdir;
                float beta   = clamp(rsqrt(max(2.0 * (rc - 1.0), 0.2)), 0.0, 0.99);
                float g      = gloc / max(1.0 + beta * dot(gasdir, normalize(v)), 0.05);
                g = lerp(1.0, g, dDopp);

                float xpr   = max(1.0 - sqrt(rin / rc), 0.0);
                float tprof = pow(rin / rc, 0.75) * pow(xpr, 0.25) / 0.488;
                float3 cbb   = blackbody(dTemp * tprof * g);
                float boost = pow(g, dBeam);

                float density = band * streaks;
                emitc += trans * cbb * (dGain * 2.2 * density * tprof * tprof * boost);
                trans *= 1.0 - clamp(dOpac * density, 0.0, 1.0);
            }
        }
        sPrev = s;
        xPrev = x;
    }
    if (!captured && dot(x, x) < 4.0) captured = true;

    // ---- background ----
    float3 bg = float3(0.0, 0.0, 0.0);
    if (!captured) {
        float3 d = normalize(v);
        bg += stars(d) * dStar * window * shield;
        if (d.z < -0.05) {
            float tpl = (-LENS_DEPTH - x.z) / d.z;
            float3 hp  = x + d * tpl;
            float2 q   = rot(hp.xy, -dRoll) / W;
            float2 sp  = float2(q.x, -q.y);
            float2 suv = mirrorUV(cuv + (p + (sp - p) * window * shield) / float2(aspect, 1.0));
            float toward = smoothstep(0.05, 0.35, -d.z);
            bg += desk(suv, cuv * _mon + (p + (sp - p) * window * shield) / float2(aspect, 1.0) * _mon) * toward;
        }
    }

    float3 col = bg * trans + (float3(1.0, 1.0, 1.0) - exp(-emitc * dExpo));
    return float4(bg * trans + (float3(1.0, 1.0, 1.0) - exp(-emitc * dExpo)), 1.0);
}
