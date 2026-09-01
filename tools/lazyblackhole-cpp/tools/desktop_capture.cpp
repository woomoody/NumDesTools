#include <windows.h>
#include <cstdio>
#include <vector>
#include <string>

static bool savePpm(const char* path, int w, int h, const std::vector<unsigned char>& bgr) {
    FILE* f = fopen(path, "wb");
    if (!f) return false;
    fprintf(f, "P6\n%d %d\n255\n", w, h);
    for (int y = h - 1; y >= 0; --y) {
        for (int x = 0; x < w; ++x) {
            const unsigned char* p = &bgr[(y * w + x) * 4];
            unsigned char rgb[3] = {p[2], p[1], p[0]};
            fwrite(rgb, 1, 3, f);
        }
    }
    fclose(f);
    return true;
}

int main(int argc, char** argv) {
    const char* out = argc > 1 ? argv[1] : "lazyblackhole_visual.ppm";
    HDC dc = GetDC(nullptr);
    const int w = GetSystemMetrics(SM_CXVIRTUALSCREEN);
    const int h = GetSystemMetrics(SM_CYVIRTUALSCREEN);
    const int ox = GetSystemMetrics(SM_XVIRTUALSCREEN);
    const int oy = GetSystemMetrics(SM_YVIRTUALSCREEN);
    HDC mem = CreateCompatibleDC(dc);
    HBITMAP bmp = CreateCompatibleBitmap(dc, w, h);
    HGDIOBJ old = SelectObject(mem, bmp);
    BitBlt(mem, 0, 0, w, h, dc, ox, oy, SRCCOPY | CAPTUREBLT);
    BITMAPINFO bi = {};
    bi.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    bi.bmiHeader.biWidth = w;
    bi.bmiHeader.biHeight = h;
    bi.bmiHeader.biPlanes = 1;
    bi.bmiHeader.biBitCount = 32;
    bi.bmiHeader.biCompression = BI_RGB;
    std::vector<unsigned char> pixels((size_t)w * h * 4);
    GetDIBits(mem, bmp, 0, h, pixels.data(), &bi, DIB_RGB_COLORS);
    const bool ok = savePpm(out, w, h, pixels);
    SelectObject(mem, old);
    DeleteObject(bmp);
    DeleteDC(mem);
    ReleaseDC(nullptr, dc);
    printf("%s %dx%d origin=(%d,%d)\n", ok ? "saved" : "failed", w, h, ox, oy);
    return ok ? 0 : 1;
}
