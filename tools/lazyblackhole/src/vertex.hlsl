// 全屏三角形（SV_VertexID，无缓冲）
struct VSOut { float4 pos : SV_POSITION; };
VSOut main(uint id : SV_VertexID) {
    VSOut o;
    float2 p = float2((id == 1) ? 3.0 : -1.0, (id == 2) ? 3.0 : -1.0);
    o.pos = float4(p, 0, 1);
    return o;
}
