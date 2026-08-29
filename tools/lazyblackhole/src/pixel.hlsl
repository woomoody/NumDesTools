// lazyblackhole 像素着色器（HLSL, ps_5_0）
// 移植自 XboxNahida/ghostty-blackhole-main 的 blackhole.glsl（真实史瓦西测地线积分），
// 该项目基于 Eric Bruneton "Real-time High-Quality Rendering of Non-Rotating Black
// Holes" 的方法：每像素数值积分光子测地线方程 a = -(3/2) h² x / r⁵，
// 阴影/光子环/吸积盘（正反两面）/引力透镜全部从积分中自然产生，不是画上去的。
//
// 与 CPU/幂律近似版的区别：
//   - 真实弯曲：远场解析近似 + 近场 leapfrog 数值积分，取代拍脑袋的 k*rs/d 幂律
//   - 盘正反两面都可见（近端遮挡阴影，远端绕到阴影上下方——这才是"立体感"来源）
//   - 多普勒/引力红移用 g = sqrt(1-1.5/r)/(1-β·k̂) 真实公式，非线性色偏
//   - 黑体辐射色（Tanner Helland 拟合）随温度剖面变化，非固定三色带
//   - 星场用射线方向索引采样，天然随透镜弯曲成弧

cbuffer U : register(b0) {
    float2 resolution;   // 窗口像素
    float  time;
    float  radius;       // 阴影视半径（像素）＝ B_CRIT * r_s 对应的屏幕像素数
    float2 center;       // 渲染中心（窗口像素）
    float  deflection_k; // 透镜强度旋钮：默认 5.0 ≈ LENS_DEPTH 13
    float  disk_brightness;
    float2 _pad;         // 窗口左上角（显示器像素）
    float4 maskParams;   // x=窗口半径px y=visible掩码开关(1=启用) zw=保留
};

Texture2D    maskTex    : register(t1);

Texture2D    snapshot : register(t0);
SamplerState samp      : register(s0);

static const float PI = 3.14159265;
static const float B_CRIT = 2.5980762; // 史瓦西临界碰撞参数（r_s 单位）

// ---- 盘几何与外观（r_s 单位）----
static const float DISK_INNER = 1.8;
static const float DISK_OUTER = 8.0;
static const float DISK_INCL  = 1.52;   // 倾角：0=正对，1.57=侧视
static const float DISK_ROLL  = 0.10;
static const float DISK_OPACITY = 0.85;
static const float DOPPLER_MIX  = 0.65;
static const float DISK_BEAM    = 2.0;
static const float DISK_CONTRAST = 0.5;
static const float DISK_WIND    = 7.0;
static const float DISK_SPEED   = 9.0;
static const float DISK_TEMP    = 4500.0;
static const float STAR_GAIN    = 0.0;
static const float SHEAR_STRENGTH = 1.1; // 旋转剪切强度：内容旋入黑洞

#define N_STEPS 48

// GLSL 风格 mod（结果与除数同号），HLSL fmod 对负数行为不同，需手写
float gmod(float x, float y) { return x - y * floor(x / y); }

float hash21(float2 p) {
    p = frac(p * float2(234.34, 435.345));
    p += dot(p, p + 34.23);
    return frac(p.x * p.y);
}

// 值噪声，y 方向按 perY 周期环绕（角度维度接缝无缝）
float vnoiseWrapY(float2 p, float perY) {
    float2 i = floor(p);
    float2 f = frac(p);
    f = f * f * (3.0 - 2.0 * f);
    float y0 = gmod(i.y, perY);
    float y1 = gmod(i.y + 1.0, perY);
    return lerp(lerp(hash21(float2(i.x, y0)),       hash21(float2(i.x + 1.0, y0)), f.x),
                lerp(hash21(float2(i.x, y1)),       hash21(float2(i.x + 1.0, y1)), f.x),
                f.y);
}

// 镜像重复采样：透镜弯曲拉出画面边缘时不错位糊边（参考项目同款）
float2 mirrorUV(float2 u) { return 1.0 - abs(1.0 - gmod(u, 2.0)); }

float2 rot(float2 v, float a) {
    float c = cos(a), s = sin(a);
    return float2(c * v.x - s * v.y, s * v.x + c * v.y);
}

// 黑体辐射颜色（Tanner Helland 拟合，归一化）
float3 blackbody(float T) {
    float t = clamp(T, 1500.0, 40000.0) / 100.0;
    float r = t <= 66.0 ? 1.0 : clamp(1.292936 * pow(t - 60.0, -0.1332047), 0.0, 1.0);
    float g = t <= 66.0 ? clamp(0.3900816 * log(t) - 0.6318414, 0.0, 1.0)
                        : clamp(1.1298909 * pow(t - 60.0, -0.0755148), 0.0, 1.0);
    float b = t >= 66.0 ? 1.0
                        : (t <= 19.0 ? 0.0 : clamp(0.5432068 * log(t - 10.0) - 1.1962540, 0.0, 1.0));
    return float3(r, g, b);
}

// 稀疏程序化星场：按射线方向索引，弯曲射线天然让星点绕成弧
float3 stars(float3 d) {
    float2 sph = float2(atan2(d.x, -d.z), asin(clamp(d.y, -1.0, 1.0)));
    float2 g = sph * 40.0;
    float2 id = floor(g);
    float h = hash21(id);
    if (h < 0.92) return float3(0, 0, 0);
    float2 f = frac(g) - 0.5;
    float2 off = (float2(hash21(id + 17.3), hash21(id + 31.7)) - 0.5) * 0.7;
    float spark = smoothstep(0.10, 0.0, length(f - off));
    float tw = 0.7 + 0.3 * sin(time * (0.5 + 2.0 * hash21(id + 5.1)) + 40.0 * h);
    float3 tint = lerp(float3(1.0, 0.82, 0.60), float3(0.75, 0.85, 1.0), hash21(id + 2.9));
    return tint * spark * tw * ((h - 0.92) / 0.08);
}

// 采样桌面：visible 模式下窗口圆内改用启动快照（捕获帧里是黑洞自己，不能用）
float3 sampleDesk(float2 samplePx) {
    float2 suv = mirrorUV(samplePx / resolution);
    // capture 帧是显示器合成域（比 GDI sRGB 截屏亮，实测 gamma2.2 关系），
    // 编码回 sRGB 显示域 → 窗口内外亮度一致（无缝）
    float3 live = pow(saturate(snapshot.Sample(samp, suv).rgb), 2.2);
    if (maskParams.y < 0.5) return live;
    float md = distance(samplePx, center);
    float outside = smoothstep(maskParams.x, maskParams.x * 1.5, md);
    float3 snap = pow(saturate(maskTex.Sample(samp, suv).rgb), 2.2);
    return lerp(snap, live, outside);
}

float4 main(float4 pos : SV_POSITION) : SV_TARGET {
    // 采样空间 = 整个显示器（live_tex 是显示器全尺寸捕获帧）
    // 窗口内像素 → 显示器坐标：加窗口左上角偏移（_pad = win_x, win_y）
    // 单位体系（与参考项目一致）：屏幕高度 = 1.0，p/rh/plen/defl 全是屏幕高单位
    float2 screenPx = pos.xy + _pad;
    float2 p = (screenPx - center) / resolution.y;
    float plen = length(p);
    float rh = max(radius, 1.0) / resolution.y;
    float LENS_DEPTH = max(deflection_k, 0.1) * 2.6; // 默认 k=5 -> 13，匹配参考项目默认值
    float rin = max(DISK_INNER, 1.6);
    float rout = max(DISK_OUTER, rin + 0.5);

    // 扭曲强度：中心=1，随距离衰减，到窗口边缘精确=0（与圆外桌面无缝融入）
    float winR = rh * 4.75;
    float window = pow(saturate(1.0 - plen / winR), 1.6);
    if (plen >= winR) discard;

    // 世界坐标映射：1 屏幕高度 = W 个 r_s
    float W = B_CRIT / rh;
    float2 pr = rot(float2(p.x, -p.y), DISK_ROLL) * W;
    float b = length(pr);

    float bmax = rout + 3.0;
    float Z0 = max(14.0, rout + 5.0);

    // ============== 远场：就地弱扭曲（内容在原位附近弯曲，不搬运远处像素）==============
    if (b >= bmax) {
        float u = Z0 * rsqrt(Z0 * Z0 + b * b);
        float defl = (2.0 / (W * W)) / max(plen, 1e-4)
                   * (1.29 * u + 0.07) * max(LENS_DEPTH - 2.14 * u + 0.75, 0.0)
                   * window;
        float2 dir = p / max(plen, 1e-5);
        // 弱场色差
        float ab = 0.035 * smoothstep(1.0, 2.0, b / bmax);
        float3 term;
        [unroll]
        for (int ch = 0; ch < 3; ch++) {
            float k = 1.0 + (float(ch) - 1.0) * ab;
            float2 sp = p - dir * defl * k;
            float2 samplePx = center + sp * resolution.y;
            term[ch] = sampleDesk(samplePx)[ch];
        }
        float3 d = normalize(float3(-(pr / max(b, 1e-4)) * (2.0 / max(b, 1e-4)), -1.0));
        return float4(term + stars(d) * STAR_GAIN * window, 1.0);
    }

    // ============== 近场：数值积分测地线（史瓦西精确弯曲）==============
    float3 x = float3(pr, Z0);
    float3 v = float3(0.0, 0.0, -1.0);
    float h2 = dot(pr, pr);

    float ci = cos(DISK_INCL), si = sin(DISK_INCL);
    float3 n = float3(0.0, si, ci);
    float3 e2 = float3(0.0, ci, -si);
    float sdir = 1.0;
    float spd = DISK_SPEED;

    float3 emitc = float3(0, 0, 0);
    float trans = 1.0;
    bool captured = false;
    float sPrev = dot(x, n);
    float3 xPrev = x;

    [loop]
    for (int i = 0; i < N_STEPS; i++) {
        float r2 = dot(x, x);
        if (r2 < 1.0) { captured = true; break; }
        if (x.z < -3.0 * Z0 && v.z < 0.0) break;
        if (r2 > 9.0 * Z0 * Z0) break;
        float r = sqrt(r2);
        float dt = clamp(0.16 * r, 0.03, 1.5);
        float3 a = -1.5 * h2 * x / (r2 * r2 * r);
        v += a * (0.5 * dt);
        x += v * dt;
        r2 = dot(x, x);
        r = sqrt(r2);
        a = -1.5 * h2 * x / (r2 * r2 * r);
        v += a * (0.5 * dt);

        float s = dot(x, n);
        if (s * sPrev < 0.0 && trans > 0.02) {
            float tc = sPrev / (sPrev - s);
            float3 xc = lerp(xPrev, x, tc);
            float rc = length(xc);
            if (rc > rin && rc < rout) {
                float band = smoothstep(rin, rin * 1.25, rc)
                           * (1.0 - smoothstep(rout * 0.70, rout, rc));
                float phi = atan2(dot(xc, e2), xc.x);
                float turns = phi / (2.0 * PI);
                float kep = pow(rin / rc, 1.5);
                float gloc = sqrt(max(1.0 - 1.5 / rc, 0.02));
                float swirl = rc * DISK_WIND * 0.12 - time * kep * spd * gloc * sdir;
                float streaks = vnoiseWrapY(float2(rc * 2.8, turns * 19.0 + swirl * 3.0), 19.0) * 0.65 +
                                vnoiseWrapY(float2(rc * 1.0, turns * 9.0 + swirl * 1.5 + 7.0), 9.0) * 0.35;
                streaks = 0.35 + DISK_CONTRAST * streaks * streaks;

                float3 gasdir = normalize(cross(n, xc)) * sdir;
                float beta = clamp(rsqrt(max(2.0 * (rc - 1.0), 0.2)), 0.0, 0.99);
                float g = gloc / max(1.0 + beta * dot(gasdir, normalize(v)), 0.05);
                g = lerp(1.0, g, DOPPLER_MIX);

                float xpr = max(1.0 - sqrt(rin / rc), 0.0);
                float tprof = pow(rin / rc, 0.75) * pow(xpr, 0.25) / 0.488;
                float3 cbb = blackbody(DISK_TEMP * tprof * g);
                float boost = pow(g, DISK_BEAM);

                float density = band * streaks;
                emitc += trans * cbb * (disk_brightness * 2.2 * density * tprof * tprof * boost);
                trans *= 1.0 - clamp(DISK_OPACITY * density, 0.0, 1.0);
            }
        }
        sPrev = s;
        xPrev = x;
    }
    if (!captured && dot(x, x) < 4.0) captured = true;

    float3 bg = float3(0, 0, 0);
    if (!captured) {
        // 恢复参考项目核心：测地线出口光线重投影到"天空平面"（z=-LENS_DEPTH）
        // → 弯曲最强的光线从屏幕远处取内容 → 黑洞周围呈现大范围旋涡扭曲，
        //   盘丝与背景丝融为一体（radius=90 时采样半径≈窗口半径，不会全屏搬运）
        float3 d = normalize(v);
        bg += stars(d) * STAR_GAIN * window;
        if (d.z < -0.05) {
            float tpl = (-LENS_DEPTH - x.z) / d.z;
            float3 hp = x + d * tpl;
            float2 q = rot(hp.xy, -DISK_ROLL) / W;
            float2 sp = float2(q.x, -q.y);
            // 位移随 window 衰减（窗口边缘无缝），方向不衰减（保持弯曲连续性）
            float2 pLensed = p + (sp - p) * window;
            float2 samplePx = center + pLensed * resolution.y;
            // 色差：出口光线按通道轻微分离（参考图2 彩虹描边）
            float ab = 0.05 * window;
            float3 term;
            [unroll]
            for (int ch = 0; ch < 3; ch++) {
                float k = 1.0 + (float(ch) - 1.0) * ab;
                float2 pL = p + (sp - p) * window * k;
                term[ch] = sampleDesk(center + pL * resolution.y)[ch];
            }
            // 白热提亮去饱和：弯曲内容在光子环附近被拉成光丝
            float ringGlow = exp(-pow((plen - 2.3 * rh) / (0.85 * rh), 2.0))
                           * window * smoothstep(winR, winR * 0.70, plen);
            float luma = dot(term, float3(0.2126, 0.7152, 0.0722));
            term = lerp(term, luma.xxx + float3(0.15, 0.12, 0.05), ringGlow * 0.8);
            term += ringGlow * float3(0.55, 0.50, 0.38);
            bg += term * smoothstep(0.05, 0.35, -d.z);
        }
    }

    float3 col = bg * trans + (float3(1, 1, 1) - exp(-emitc * window * 1.2));
    return float4(col, 1.0);
}
