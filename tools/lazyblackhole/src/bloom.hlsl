// lazyblackhole bloom 后期（合成公式对齐参考 bloom_renderer.cpp）
Texture2D    srcTex   : register(t0);
Texture2D    bloomTex : register(t1);
SamplerState samp     : register(s0);

cbuffer B : register(b0) {
    float2 texel;    // 1/RT 尺寸
    float  dir;      // 0=水平 1=垂直（模糊方向）
    float2 pad0;
};

// blur（亮部提取已在提取 pass 做过；此 pass 对 bloom 纹理做方向模糊）
float4 blurPS(float4 pos : SV_POSITION) : SV_TARGET {
    float2 uv = pos.xy * texel;
    float3 sum = srcTex.Sample(samp, uv).rgb * 0.227027;
    [unroll]
    for (int i = 1; i <= 4; i++) {
        float o = float(i) * 1.3846;
        float2 off = (dir < 0.5) ? float2(o * texel.x, 0.0) : float2(0.0, o * texel.y);
        sum += srcTex.Sample(samp, uv + off).rgb * 0.3162162;
        sum += srcTex.Sample(samp, uv - off).rgb * 0.3162162;
    }
    return float4(sum, 1.0);
}

// 亮部提取：HDR 超阈部分
float4 extractPS(float4 pos : SV_POSITION) : SV_TARGET {
    float3 c = srcTex.Sample(samp, pos.xy * texel).rgb;
    float3 over = max(c - float3(0.85, 0.85, 0.85), float3(0, 0, 0));
    return float4(over, 1.0);
}

// 合成（参考公式）
float4 compositePS(float4 pos : SV_POSITION) : SV_TARGET {
    float3 scene = srcTex.Sample(samp, pos.xy * texel).rgb;
    float3 bloom = bloomTex.Sample(samp, pos.xy * texel).rgb;
    float3 preserved = saturate(scene);
    float3 hdrGlow = max(scene - float3(1, 1, 1), float3(0, 0, 0)) + bloom * 0.38;
    float3 glowResponse = float3(1, 1, 1) - exp(-hdrGlow * 1.05);
    return float4(saturate(scene * 8.0), 1.0); // DEBUG x8
}
