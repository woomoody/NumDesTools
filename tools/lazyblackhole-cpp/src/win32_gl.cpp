// win32_gl.cpp  Win32 原生窗口 + WGL OpenGL 上下文实现
// 替代 GLFW 渲染器窗口，直接控制所有桌面特效属性
#include "win32_gl.h"
#include <cstdio>
#include <cstring>
#include <algorithm>
#include <dwmapi.h>
#include <wtsapi32.h>

#ifndef DWMWA_BORDER_COLOR
#define DWMWA_BORDER_COLOR 34
#endif
#ifndef DWMNCRP_DISABLED
#define DWMNCRP_DISABLED 1
#endif
#ifndef WDA_EXCLUDEFROMCAPTURE
#define WDA_EXCLUDEFROMCAPTURE 0x00000011
#endif
#ifndef WDA_NONE
#define WDA_NONE 0x00000000
#endif

// ---- WGL 扩展常量 ----
#ifndef WGL_CONTEXT_MAJOR_VERSION_ARB
#define WGL_CONTEXT_MAJOR_VERSION_ARB      0x2091
#endif
#ifndef WGL_CONTEXT_MINOR_VERSION_ARB
#define WGL_CONTEXT_MINOR_VERSION_ARB      0x2092
#endif
#ifndef WGL_CONTEXT_PROFILE_MASK_ARB
#define WGL_CONTEXT_PROFILE_MASK_ARB       0x9126
#endif
#ifndef WGL_CONTEXT_COMPATIBILITY_PROFILE_BIT_ARB
#define WGL_CONTEXT_COMPATIBILITY_PROFILE_BIT_ARB 0x00000002
#endif
#ifndef WGL_CONTEXT_FLAGS_ARB
#define WGL_CONTEXT_FLAGS_ARB              0x2094
#endif

typedef HGLRC (WINAPI *PFN_wglCreateContextAttribsARB)(HDC, HGLRC, const int*);
typedef BOOL (WINAPI *PFN_wglSwapIntervalEXT)(int);

// ---- 窗口状态 ----
struct Win32GLState {
    bool shouldClose;
    bool recordingHotkeyPressed;
    bool windowDragging;
    POINT dragStartCursor;
    POINT dragStartWindow;
    int  newWidth;
    int  newHeight;
};

constexpr UINT WIN32GL_TRAY_MESSAGE = WM_USER + 1;
constexpr UINT WIN32GL_TRAY_PAUSE = 1001;
constexpr UINT WIN32GL_TRAY_EXIT = 1002;
constexpr UINT WIN32GL_TRAY_SETTINGS = 1003;
constexpr UINT WIN32GL_TRAY_PRESET_BASE = 1100;
constexpr UINT WIN32GL_TRAY_PLAYMODE_BASE = 1200;
constexpr UINT WIN32GL_TRAY_PLAYMODE_COUNT = 3;
static const wchar_t* const kTrayPresetNames[] = {
    L"Inferno", L"Gargantua", L"M87* Donut", L"Face-on Ember",
    L"Quasar", L"Blazar", L"Pure Lens", L"Inferno 2",
    L"Crimson Vortex", L"Azure Spiral", L"Ruby Ring", L"Ghost Halo",
    L"Top-down Galaxy", L"White Dwarf Beam", L"Solar Forge", L"Obsidian Eye"
};
static HWND g_trayHwnd = nullptr;
static Win32GLState* g_trayState = nullptr;
static volatile LONG g_trayPaused = 0;
static volatile LONG g_trayPreset = -1;
static volatile LONG g_trayPlayMode = -1;
static volatile LONG g_trayMenuOpen = 0;
static HANDLE g_trayThread = nullptr;
static DWORD g_trayThreadId = 0;
static HANDLE g_trayReadyEvent = nullptr;
static volatile LONG g_trayCreateOk = 0;
static volatile LONG g_rendererExitRequested = 0;
static HANDLE g_rendererStopEvent = nullptr;
static constexpr wchar_t kRendererStopEventName[] = L"Local\\BlackholeStopAll";

static LRESULT CALLBACK TrayWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    if (msg == WIN32GL_TRAY_MESSAGE && lp == WM_RBUTTONUP) {
        HMENU menu = CreatePopupMenu();
        if (!menu) return 0;
        AppendMenuW(menu, MF_STRING, WIN32GL_TRAY_PAUSE,
                    InterlockedCompareExchange(&g_trayPaused, 0, 0) ? L"继续" : L"暂停");
        HMENU presets = CreatePopupMenu();
        for (UINT i = 0; i < _countof(kTrayPresetNames); ++i) {
            AppendMenuW(presets, MF_STRING, WIN32GL_TRAY_PRESET_BASE + i,
                        kTrayPresetNames[i]);
        }
        AppendMenuW(menu, MF_POPUP, (UINT_PTR)presets, L"预设");
        HMENU playModes = CreatePopupMenu();
        AppendMenuW(playModes, MF_STRING, WIN32GL_TRAY_PLAYMODE_BASE + 0, L"湮灭后正序");
        AppendMenuW(playModes, MF_STRING, WIN32GL_TRAY_PLAYMODE_BASE + 1, L"湮灭后倒序");
        AppendMenuW(playModes, MF_STRING, WIN32GL_TRAY_PLAYMODE_BASE + 2, L"湮灭后随机");
        AppendMenuW(menu, MF_POPUP, (UINT_PTR)playModes, L"切换顺序");
        AppendMenuW(menu, MF_STRING, WIN32GL_TRAY_SETTINGS, L"参数设置...");
        AppendMenuW(menu, MF_STRING, WIN32GL_TRAY_EXIT, L"退出黑洞");
        POINT pt; GetCursorPos(&pt);
        SetForegroundWindow(hwnd);
        UINT command = TrackPopupMenu(menu, TPM_RETURNCMD | TPM_RIGHTBUTTON | TPM_BOTTOMALIGN,
                                      pt.x, pt.y, 0, hwnd, nullptr);
        if (command == WIN32GL_TRAY_PAUSE) {
            InterlockedXor(&g_trayPaused, 1);
        } else if (command >= WIN32GL_TRAY_PRESET_BASE &&
                   command < WIN32GL_TRAY_PRESET_BASE + _countof(kTrayPresetNames)) {
            InterlockedExchange(&g_trayPreset, (LONG)(command - WIN32GL_TRAY_PRESET_BASE));
        } else if (command >= WIN32GL_TRAY_PLAYMODE_BASE &&
                   command < WIN32GL_TRAY_PLAYMODE_BASE + WIN32GL_TRAY_PLAYMODE_COUNT) {
            InterlockedExchange(&g_trayPlayMode, (LONG)(command - WIN32GL_TRAY_PLAYMODE_BASE));
        } else if (command == WIN32GL_TRAY_SETTINGS) {
            wchar_t exe[MAX_PATH] = {};
            GetModuleFileNameW(nullptr, exe, MAX_PATH);
            wchar_t cmd[MAX_PATH + 16] = {};
            swprintf_s(cmd, L"\"%s\" --config", exe);
            STARTUPINFOW si = {sizeof(si)};
            PROCESS_INFORMATION pi = {};
            if (CreateProcessW(nullptr, cmd, nullptr, nullptr, FALSE, 0, nullptr, nullptr,
                               &si, &pi)) {
                CloseHandle(pi.hThread);
                CloseHandle(pi.hProcess);
            }
        } else if (command == WIN32GL_TRAY_EXIT && g_trayState) {
            InterlockedExchange(&g_rendererExitRequested, 1);
            g_trayState->shouldClose = true;
        }
        DestroyMenu(menu);
        PostMessageW(hwnd, WM_NULL, 0, 0);
        return 0;
    }
    if (msg == WIN32GL_TRAY_MESSAGE && lp == WM_CONTEXTMENU) {
        PostMessageW(hwnd, WIN32GL_TRAY_MESSAGE, 0, WM_RBUTTONUP);
        return 0;
    }
    if (msg == WM_COMMAND) {
        if (LOWORD(wp) == WIN32GL_TRAY_PAUSE) {
            InterlockedXor(&g_trayPaused, 1);
            return 0;
        }
        if (LOWORD(wp) == WIN32GL_TRAY_EXIT) {
            InterlockedExchange(&g_rendererExitRequested, 1);
            if (g_trayState) g_trayState->shouldClose = true;
            return 0;
        }
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

static DWORD WINAPI TrayThreadProc(LPVOID) {
    WNDCLASSW wc = {};
    wc.lpfnWndProc = TrayWndProc;
    wc.hInstance = GetModuleHandleW(nullptr);
    wc.lpszClassName = L"LazyBlackholeTray";
    static bool registered = false;
    if (!registered) {
        if (!RegisterClassW(&wc) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS) {
            SetEvent(g_trayReadyEvent);
            return 0;
        }
        registered = true;
    }
    g_trayHwnd = CreateWindowW(wc.lpszClassName, L"", 0, 0, 0, 0, 0,
                               HWND_MESSAGE, nullptr, wc.hInstance, nullptr);
    if (!g_trayHwnd) {
        SetEvent(g_trayReadyEvent);
        return 0;
    }
    NOTIFYICONDATAW nid = {};
    nid.cbSize = sizeof(nid);
    nid.hWnd = g_trayHwnd;
    nid.uID = 1;
    nid.uFlags = NIF_ICON | NIF_MESSAGE | NIF_TIP;
    nid.uCallbackMessage = WIN32GL_TRAY_MESSAGE;
    nid.hIcon = LoadIconW(wc.hInstance, MAKEINTRESOURCEW(100));
    wcscpy_s(nid.szTip, L"Lazy Black Hole");
    if (!Shell_NotifyIconW(NIM_ADD, &nid)) {
        DestroyWindow(g_trayHwnd);
        g_trayHwnd = nullptr;
        SetEvent(g_trayReadyEvent);
        return 0;
    }
    InterlockedExchange(&g_trayCreateOk, 1);
    SetEvent(g_trayReadyEvent);
    MSG msg;
    while (GetMessageW(&msg, nullptr, 0, 0) > 0) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    Shell_NotifyIconW(NIM_DELETE, &nid);
    DestroyWindow(g_trayHwnd);
    g_trayHwnd = nullptr;
    return 0;
}

static bool CreateRendererTray(Win32GLState* state) {
    g_rendererStopEvent = CreateEventW(nullptr, TRUE, FALSE, kRendererStopEventName);
    if (g_rendererStopEvent) ResetEvent(g_rendererStopEvent);
    g_trayState = state;
    g_trayCreateOk = 0;
    g_trayReadyEvent = CreateEventW(nullptr, TRUE, FALSE, nullptr);
    if (!g_trayReadyEvent) return false;
    g_trayThread = CreateThread(nullptr, 0, TrayThreadProc, nullptr, 0,
                                &g_trayThreadId);
    if (!g_trayThread) {
        CloseHandle(g_trayReadyEvent);
        g_trayReadyEvent = nullptr;
        return false;
    }
    WaitForSingleObject(g_trayReadyEvent, 5000);
    CloseHandle(g_trayReadyEvent);
    g_trayReadyEvent = nullptr;
    return InterlockedCompareExchange(&g_trayCreateOk, 0, 0) != 0;
}

static void DestroyRendererTray() {
    if (g_trayThread) {
        PostThreadMessageW(g_trayThreadId, WM_QUIT, 0, 0);
        WaitForSingleObject(g_trayThread, 5000);
        CloseHandle(g_trayThread);
        g_trayThread = nullptr;
        g_trayThreadId = 0;
    }
    if (g_rendererStopEvent) {
        SetEvent(g_rendererStopEvent);
        CloseHandle(g_rendererStopEvent);
        g_rendererStopEvent = nullptr;
    }
    InterlockedExchange(&g_trayCreateOk, 0);
    InterlockedExchange(&g_rendererExitRequested, 0);
    InterlockedExchange(&g_trayPaused, 0);
    InterlockedExchange(&g_trayMenuOpen, 0);
}

static LRESULT CALLBACK WGLWndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    Win32GLState* state = (Win32GLState*)GetWindowLongPtrW(hwnd, GWLP_USERDATA);
    switch (msg) {
    case WM_CREATE: {
        CREATESTRUCT* cs = (CREATESTRUCT*)lp;
        state = (Win32GLState*)cs->lpCreateParams;
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, (LONG_PTR)state);
        return 0;
    }
    case WM_CLOSE:        if (state) state->shouldClose = true; return 0;
    case WM_KEYDOWN:      if (wp == VK_ESCAPE && state) state->shouldClose = true; return 0;
    case WM_HOTKEY:
        if (wp == WIN32GL_RECORDING_HOTKEY_ID && state) {
            state->recordingHotkeyPressed = true;
            return 0;
        }
        break;
    case WM_SIZE:         if (state) { state->newWidth = LOWORD(lp); state->newHeight = HIWORD(lp); } return 0;

    case WM_NCHITTEST:    return HTTRANSPARENT;
    case WM_NCACTIVATE:   return FALSE;
    case WM_MOUSEACTIVATE:return MA_NOACTIVATEANDEAT;
    case WM_NCCALCSIZE:   return 0;
    case WM_ERASEBKGND:   return 1;
    // 锁屏时主动退出：让 monitor 重新拉起干净的 renderer，
    // 避免 DXGI/WGC 捕获器在锁屏后失效返回黑帧、窗口遮住桌面
    case WM_WTSSESSION_CHANGE:
        fprintf(stderr, "[Win32GL] WM_WTSSESSION_CHANGE w=%llu\n", (unsigned long long)wp);
        if (wp == WTS_SESSION_LOCK && state) state->shouldClose = true;
        return 0;
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

// ---- 公开 API ----

bool Win32GL_Init(Win32GL& wgl, const char* title, int x, int y, int width, int height,
                  bool enableTray) {
    wgl.active = false;
    wgl.targetX = x;
    wgl.targetY = y;

    // 获取主显示器真实分辨率（保留 capFullW/H 作为参考）
    HMONITOR hMon = MonitorFromWindow(nullptr, MONITOR_DEFAULTTOPRIMARY);
    MONITORINFO mi = { sizeof(mi) };
    GetMonitorInfoW(hMon, &mi);
    wgl.capFullW = mi.rcMonitor.right - mi.rcMonitor.left;
    wgl.capFullH = mi.rcMonitor.bottom - mi.rcMonitor.top;

    // width/height <= 0 时 fallback 到主屏尺寸
    if (width <= 0 || height <= 0) {
        width  = wgl.capFullW;
        height = wgl.capFullH;
    }
    wgl.capOffX = 0;
    wgl.capOffY = 0;
    wgl.width   = width;
    wgl.height  = height;

    // 1. 注册窗口类
    WNDCLASSEXW wc = {};
    wc.cbSize        = sizeof(wc);
    wc.style         = CS_OWNDC;
    wc.lpfnWndProc   = WGLWndProc;
    wc.hInstance     = GetModuleHandleW(nullptr);
    wc.hCursor       = LoadCursorA(NULL, IDC_ARROW);
    wc.lpszClassName = L"BlackHoleWGL";
    wc.hIcon         = LoadIconW(GetModuleHandleW(nullptr), MAKEINTRESOURCEW(100));

    static bool registered = false;
    if (!registered) { RegisterClassExW(&wc); registered = true; }

    // 2. 创建窗口（全屏无边框桌面特效窗口）
    // 注意：不使用 WS_EX_LAYERED，因为 SetLayeredWindowAttributes 会自动显示窗口
    // 分层属性将在渲染完成后添加
    DWORD exStyle = WS_EX_NOACTIVATE | WS_EX_TOPMOST | WS_EX_TOOLWINDOW | WS_EX_TRANSPARENT;
    DWORD style   = WS_POPUP;

    WCHAR wTitle[128];
    MultiByteToWideChar(CP_UTF8, 0, title, -1, wTitle, 128);

    // 关键：将窗口创建在屏幕外，GDI/wglMakeCurrent 的刷新不会影响可见屏幕
    wgl.hwnd = CreateWindowExW(
        exStyle, L"BlackHoleWGL", wTitle, style,
        -32000, -32000, width, height,
        nullptr, nullptr, wc.hInstance, nullptr);

    if (!wgl.hwnd) {
        fprintf(stderr, "[Win32GL] CreateWindowEx failed: %lu\n", GetLastError());
        return false;
    }

    // 3. 获取 DC
    wgl.hdc = GetDC(wgl.hwnd);
    if (!wgl.hdc) {
        DestroyWindow(wgl.hwnd); wgl.hwnd = nullptr;
        return false;
    }

    // 4. 像素格式
    PIXELFORMATDESCRIPTOR pfd = {};
    pfd.nSize      = sizeof(pfd);
    pfd.nVersion   = 1;
    pfd.dwFlags    = PFD_DRAW_TO_WINDOW | PFD_SUPPORT_OPENGL | PFD_DOUBLEBUFFER;
    pfd.iPixelType = PFD_TYPE_RGBA;
    pfd.cColorBits = 32;
    pfd.cDepthBits = 24;
    pfd.cStencilBits = 8;

    int pf = ChoosePixelFormat(wgl.hdc, &pfd);
    if (!pf || !SetPixelFormat(wgl.hdc, pf, &pfd)) {
        fprintf(stderr, "[Win32GL] SetPixelFormat failed\n");
        ReleaseDC(wgl.hwnd, wgl.hdc); DestroyWindow(wgl.hwnd);
        wgl.hwnd = nullptr;
        return false;
    }

    // 5. 临时上下文（加载 WGL 扩展用）
    HGLRC dummyRC = wglCreateContext(wgl.hdc);
    if (!dummyRC) {
        ReleaseDC(wgl.hwnd, wgl.hdc); DestroyWindow(wgl.hwnd);
        wgl.hwnd = nullptr;
        return false;
    }
    wglMakeCurrent(wgl.hdc, dummyRC);

    // 6. 加载 wglCreateContextAttribsARB
    PFN_wglCreateContextAttribsARB wglCreateContextAttribsARB =
        (PFN_wglCreateContextAttribsARB)wglGetProcAddress("wglCreateContextAttribsARB");

    // 7. 创建 OpenGL 3.3 兼容上下文
    if (wglCreateContextAttribsARB) {
        int attribs[] = {
            WGL_CONTEXT_MAJOR_VERSION_ARB, 3,
            WGL_CONTEXT_MINOR_VERSION_ARB, 3,
            WGL_CONTEXT_PROFILE_MASK_ARB,  WGL_CONTEXT_COMPATIBILITY_PROFILE_BIT_ARB,
            WGL_CONTEXT_FLAGS_ARB,         0,
            0
        };
        wgl.hglrc = wglCreateContextAttribsARB(wgl.hdc, nullptr, attribs);
    }
    if (!wgl.hglrc) {
        fprintf(stderr, "[Win32GL] wglCreateContextAttribsARB failed, fallback\n");
        wgl.hglrc = wglCreateContext(wgl.hdc);
    }

    wglMakeCurrent(nullptr, nullptr);
    wglDeleteContext(dummyRC);

    if (!wgl.hglrc) {
        ReleaseDC(wgl.hwnd, wgl.hdc); DestroyWindow(wgl.hwnd);
        wgl.hwnd = nullptr;
        return false;
    }
    wglMakeCurrent(wgl.hdc, wgl.hglrc);

    // 8. DWM 属性（关键：防止 Win11 黄边框、焦点抢占）
    DWM_BLURBEHIND bb = {};
    bb.dwFlags = DWM_BB_ENABLE;
    bb.fEnable = FALSE;
    DwmEnableBlurBehindWindow(wgl.hwnd, &bb);

    COLORREF bc = 0;
    DwmSetWindowAttribute(wgl.hwnd, DWMWA_BORDER_COLOR, &bc, sizeof(bc));

    DWMNCRENDERINGPOLICY ncrp = (DWMNCRENDERINGPOLICY)DWMNCRP_DISABLED;
    DwmSetWindowAttribute(wgl.hwnd, DWMWA_NCRENDERING_POLICY, &ncrp, sizeof(ncrp));

    Win32GL_SetCaptureExcluded(wgl, true);

    // 10. 窗口置顶但不显示（等待所有初始化完成后再显示）
    SetWindowPos(wgl.hwnd, HWND_TOPMOST, 0, 0, 0, 0,
                 SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE | SWP_HIDEWINDOW);
    // 确保窗口隐藏
    ShowWindow(wgl.hwnd, SW_HIDE);

    // 11. 窗口状态结构
    Win32GLState* state = new Win32GLState();
    state->shouldClose = false;
    state->recordingHotkeyPressed = false;
    state->windowDragging = false;
    state->dragStartCursor = {0, 0};
    state->dragStartWindow = {x, y};
    state->newWidth    = width;
    state->newHeight   = height;
    SetWindowLongPtrW(wgl.hwnd, GWLP_USERDATA, (LONG_PTR)state);
    if (enableTray) {
        if (!CreateRendererTray(state)) {
            fprintf(stderr, "[Win32GL] renderer tray creation failed: %lu\n", GetLastError());
        }
    }

    // 12. 注册会话通知（用于锁屏时主动退出）
    BOOL wtsOk = WTSRegisterSessionNotification(wgl.hwnd, NOTIFY_FOR_THIS_SESSION);
    fprintf(stderr, "[Win32GL] WTSRegisterSessionNotification: %s (err=%lu)\n",
            wtsOk ? "OK" : "FAILED", wtsOk ? 0 : GetLastError());

    DwmFlush();

    wgl.active = true;
    fprintf(stderr, "[Win32GL] Window ready: %dx%d\n", width, height);
    return true;
}

void Win32GL_SwapBuffers(Win32GL& wgl) {
    if (wgl.active && wgl.hdc) ::SwapBuffers(wgl.hdc);
}

void Win32GL_GetFramebufferSize(Win32GL& wgl, int* w, int* h) {
    if (wgl.active) {
        Win32GLState* state = (Win32GLState*)GetWindowLongPtrW(wgl.hwnd, GWLP_USERDATA);
        if (state && state->newWidth > 0 && state->newHeight > 0) {
            *w = state->newWidth;
            *h = state->newHeight;
            return;
        }
    }
    // Fallback: 使用屏幕尺寸
    *w = GetSystemMetrics(SM_CXSCREEN);
    *h = GetSystemMetrics(SM_CYSCREEN);
}

void* Win32GL_GetProcAddress(const char* name) {
    void* proc = (void*)wglGetProcAddress(name);
    if (!proc) {
        HMODULE gl = GetModuleHandleA("opengl32.dll");
        if (gl) proc = (void*)GetProcAddress(gl, name);
    }
    return proc;
}

double Win32GL_GetTime() {
    static LARGE_INTEGER freq = {};
    static bool init = false;
    if (!init) {
        QueryPerformanceFrequency(&freq);
        init = true;
    }
    LARGE_INTEGER now;
    QueryPerformanceCounter(&now);
    return (double)now.QuadPart / (double)freq.QuadPart;
}

void Win32GL_SetWindowTitle(Win32GL& wgl, const char* title) {
    if (wgl.active && wgl.hwnd) {
        WCHAR wTitle[256];
        MultiByteToWideChar(CP_UTF8, 0, title, -1, wTitle, 256);
        SetWindowTextW(wgl.hwnd, wTitle);
    }
}

bool Win32GL_SetSwapInterval(int interval) {
    PFN_wglSwapIntervalEXT fn =
        (PFN_wglSwapIntervalEXT)wglGetProcAddress("wglSwapIntervalEXT");
    if (fn) return fn(interval) != FALSE;
    return false;
}

bool Win32GL_PollEvents(Win32GL& wgl) {
    if (!wgl.active) return false;

    HANDLE stopEvent = OpenEventW(SYNCHRONIZE, FALSE, L"Local\\BlackholeStopAll");
    if (stopEvent) {
        if (WaitForSingleObject(stopEvent, 0) == WAIT_OBJECT_0) {
            CloseHandle(stopEvent);
            return false;
        }
        CloseHandle(stopEvent);
    }

    MSG msg;
    while (PeekMessageW(&msg, wgl.hwnd, 0, 0, PM_REMOVE)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    while (PeekMessageW(&msg, nullptr, 0, 0, PM_REMOVE)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
        if (msg.message == WM_QUIT) {
            wgl.active = false;
            return false;
        }
    }

    Win32GLState* state = (Win32GLState*)GetWindowLongPtrW(wgl.hwnd, GWLP_USERDATA);
    if (state && state->shouldClose) {
        wgl.active = false;
        return false;
    }
    return wgl.active;
}

void Win32GL_DrainMessages(Win32GL& wgl) {
    MSG msg;
    while (PeekMessageW(&msg, wgl.hwnd, 0, 0, PM_REMOVE)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    while (PeekMessageW(&msg, nullptr, 0, 0, PM_REMOVE)) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
}

bool Win32GL_TakeRecordingHotkey(Win32GL& wgl) {
    Win32GLState* state = (Win32GLState*)GetWindowLongPtrW(wgl.hwnd, GWLP_USERDATA);
    if (!state || !state->recordingHotkeyPressed) return false;
    state->recordingHotkeyPressed = false;
    return true;
}

bool Win32GL_UpdateCtrlDrag(Win32GL& wgl, int* outX, int* outY) {
    if (!wgl.active || !outX || !outY) return false;
    auto* state = (Win32GLState*)GetWindowLongPtrW(wgl.hwnd, GWLP_USERDATA);
    if (!state) return false;

    POINT cursor;
    if (!GetCursorPos(&cursor)) return false;
    const bool ctrlDown = (GetAsyncKeyState(VK_CONTROL) & 0x8000) != 0;
    RECT rect;
    GetWindowRect(wgl.hwnd, &rect);

    if (!state->windowDragging) {
        if (!ctrlDown || !(GetAsyncKeyState(VK_LBUTTON) & 0x8000) ||
            !PtInRect(&rect, cursor)) return false;
        state->windowDragging = true;
        state->dragStartCursor = cursor;
        state->dragStartWindow = {rect.left, rect.top};
    }

    if (!ctrlDown || !(GetAsyncKeyState(VK_LBUTTON) & 0x8000)) {
        state->windowDragging = false;
        return false;
    }

    *outX = state->dragStartWindow.x + cursor.x - state->dragStartCursor.x;
    *outY = state->dragStartWindow.y + cursor.y - state->dragStartCursor.y;
    SetWindowPos(wgl.hwnd, HWND_TOPMOST, *outX, *outY, 0, 0,
                 SWP_NOSIZE | SWP_NOACTIVATE | SWP_NOSENDCHANGING | SWP_SHOWWINDOW);
    return true;
}

bool Win32GL_UpdateCtrlDragCenter(Win32GL& wgl, float homeX, float homeY,
                                  float hitRadiusPx, float* outX, float* outY) {
    if (!wgl.active || !outX || !outY) return false;
    auto* state = (Win32GLState*)GetWindowLongPtrW(wgl.hwnd, GWLP_USERDATA);
    if (!state) return false;

    POINT cursor;
    if (!GetCursorPos(&cursor)) return false;
    const bool ctrlDown = (GetAsyncKeyState(VK_CONTROL) & 0x8000) != 0;
    const bool leftDown = (GetAsyncKeyState(VK_LBUTTON) & 0x8000) != 0;
    RECT rect;
    GetWindowRect(wgl.hwnd, &rect);
    const float width = (float)((rect.right - rect.left) > 1 ? rect.right - rect.left : 1);
    const float height = (float)((rect.bottom - rect.top) > 1 ? rect.bottom - rect.top : 1);
    const float cursorX = ((float)cursor.x - (float)rect.left) / width;
    const float cursorY = ((float)cursor.y - (float)rect.top) / height;

    if (!state->windowDragging) {
        if (!ctrlDown || !leftDown || !PtInRect(&rect, cursor)) return false;
        const float dx = (cursorX - homeX) * height;
        const float dy = (cursorY - homeY) * height;
        if (dx * dx + dy * dy > hitRadiusPx * hitRadiusPx) return false;
        state->windowDragging = true;
        state->dragStartCursor = cursor;
        state->dragStartWindow = {0, 0};
    }
    if (!ctrlDown || !leftDown) {
        state->windowDragging = false;
        return false;
    }
    *outX = ((float)cursor.x - (float)rect.left) / width;
    *outY = ((float)cursor.y - (float)rect.top) / height;
    if (*outX < 0.0f) *outX = 0.0f;
    if (*outX > 1.0f) *outX = 1.0f;
    if (*outY < 0.0f) *outY = 0.0f;
    if (*outY > 1.0f) *outY = 1.0f;
    return true;
}

bool Win32GL_IsTrayPaused() {
    return InterlockedCompareExchange(&g_trayPaused, 0, 0) != 0;
}

bool Win32GL_TakeTrayExit() {
    return InterlockedExchange(&g_rendererExitRequested, 0) != 0;
}

int Win32GL_TakeTrayPreset() {
    return (int)InterlockedExchange(&g_trayPreset, -1);
}

int Win32GL_TakeTrayPlayMode() {
    return (int)InterlockedExchange(&g_trayPlayMode, -1);
}

void Win32GL_Show(Win32GL& wgl) {
    if (!wgl.active || !wgl.hwnd) return;

    // 将窗口从屏幕外移回目标位置，显式设置全屏大小
    SetWindowPos(wgl.hwnd, HWND_TOPMOST, wgl.targetX, wgl.targetY, wgl.width, wgl.height,
                 SWP_NOACTIVATE | SWP_NOSENDCHANGING);

    // 显示窗口
    ShowWindow(wgl.hwnd, SW_SHOWNOACTIVATE);

    // 再次确保位置、大小和置顶
    SetWindowPos(wgl.hwnd, HWND_TOPMOST, wgl.targetX, wgl.targetY, wgl.width, wgl.height,
                 SWP_NOACTIVATE | SWP_SHOWWINDOW);

    fprintf(stderr, "[Win32GL] Window moved to screen and shown at (%d,%d)\n", wgl.targetX, wgl.targetY);
}

void Win32GL_EnableLayered(Win32GL& wgl) {
    if (!wgl.active || !wgl.hwnd) return;
    
    // 添加 WS_EX_LAYERED 样式
    LONG_PTR exStyle = GetWindowLongPtrW(wgl.hwnd, GWL_EXSTYLE);
    exStyle |= WS_EX_LAYERED;
    SetWindowLongPtrW(wgl.hwnd, GWL_EXSTYLE, exStyle);
    
    // 设置分层窗口 alpha 属性
    SetLayeredWindowAttributes(wgl.hwnd, 0, 255, LWA_ALPHA);
    
    // 强制刷新窗口，让 DWM 立即合成
    RedrawWindow(wgl.hwnd, nullptr, nullptr, RDW_INVALIDATE | RDW_UPDATENOW);
    
    fprintf(stderr, "[Win32GL] Layered mode enabled\n");
}

void Win32GL_SetCaptureExcluded(Win32GL& wgl, bool excluded) {
    if (!wgl.hwnd) return;
    DWORD affinity = excluded ? WDA_EXCLUDEFROMCAPTURE : WDA_NONE;
    if (!SetWindowDisplayAffinity(wgl.hwnd, affinity)) {
        fprintf(stderr, "[Win32GL] SetWindowDisplayAffinity(%s) failed: %lu\n",
                excluded ? "exclude" : "none", GetLastError());
    }
}

void Win32GL_Hide(Win32GL& wgl) {
    if (!wgl.hwnd) return;
    // 立即移出屏幕并隐藏，让用户感知瞬间结束
    SetWindowPos(wgl.hwnd, nullptr, -32000, -32000, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOSENDCHANGING);
    ShowWindow(wgl.hwnd, SW_HIDE);
    // 恢复系统光标
    Win32GL_RestoreSystemCursor();
}

// 隐藏系统光标：用空光标替换OCR_NORMAL
static HCURSOR g_savedCursor = nullptr;
static bool g_cursorHidden = false;

#ifndef OCR_NORMAL
#define OCR_NORMAL 32512
#endif

void Win32GL_HideSystemCursor() {
    if (g_cursorHidden) return;
    // 创建一个1x1透明光标
    int w = GetSystemMetrics(SM_CXCURSOR);
    int h = GetSystemMetrics(SM_CYCURSOR);
    if (w <= 0) w = 32;
    if (h <= 0) h = 32;
    unsigned char* andMask = (unsigned char*)calloc((w * h + 7) / 8, 1);
    unsigned char* xorMask = (unsigned char*)calloc((w * h + 7) / 8, 1);
    // andMask全1 = 透明
    memset(andMask, 0xFF, (w * h + 7) / 8);
    HCURSOR hEmpty = CreateCursor(nullptr, 0, 0, w, h, andMask, xorMask);
    free(andMask);
    free(xorMask);
    if (hEmpty) {
        g_savedCursor = CopyCursor(LoadCursorW(nullptr, L"IDC_ARROW"));
        SetSystemCursor(hEmpty, OCR_NORMAL);
        g_cursorHidden = true;
    }
    fprintf(stderr, "[Win32GL] System cursor hidden\n");
}

void Win32GL_RestoreSystemCursor() {
    if (!g_cursorHidden) return;
    // SPI_SETCURSORS reloads all system cursors from the registry — the
    // most reliable way to undo SetSystemCursor changes
    SystemParametersInfo(SPI_SETCURSORS, 0, nullptr, SPIF_UPDATEINIFILE);
    g_cursorHidden = false;
    fprintf(stderr, "[Win32GL] System cursor restored\n");
}

void Win32GL_Shutdown(Win32GL& wgl) {
    if (!wgl.active) return;

    // 先移出屏幕并隐藏，避免销毁时闪烁
    if (wgl.hwnd) {
        SetWindowPos(wgl.hwnd, nullptr, -32000, -32000, 0, 0, SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_NOSENDCHANGING);
        ShowWindow(wgl.hwnd, SW_HIDE);
        // 注销会话通知（与 Init 中的 WTSRegisterSessionNotification 配对）
        WTSUnRegisterSessionNotification(wgl.hwnd);
    }

    // 安全措施：确保系统光标已恢复（正常流程不会隐藏光标，
    // 但以防异常退出时光标仍处于隐藏状态）
    Win32GL_RestoreSystemCursor();
    DestroyRendererTray();

    Win32GLState* state = (Win32GLState*)GetWindowLongPtrW(wgl.hwnd, GWLP_USERDATA);
    if (state) delete state;

    if (wgl.hglrc) {
        wglMakeCurrent(nullptr, nullptr);
        wglDeleteContext(wgl.hglrc);
        wgl.hglrc = nullptr;
    }
    if (wgl.hdc) {
        ReleaseDC(wgl.hwnd, wgl.hdc);
        wgl.hdc = nullptr;
    }
    if (wgl.hwnd) {
        DestroyWindow(wgl.hwnd);
        wgl.hwnd = nullptr;
    }
    wgl.active = false;
    fprintf(stderr, "[Win32GL] Shutdown complete\n");
}
