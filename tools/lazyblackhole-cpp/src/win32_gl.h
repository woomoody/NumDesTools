// win32_gl.h  Win32 原生窗口 + WGL OpenGL 上下文
// 替代 GLFW，直接控制桌面特效窗口属性（NOACTIVATE / TOOLWINDOW / TRANSPARENT）
#pragma once
#include <windows.h>
#include <GL/gl.h>

struct Win32GL {
    HWND   hwnd   = nullptr;
    HDC    hdc    = nullptr;
    HGLRC  hglrc  = nullptr;
    int    width  = 0;
    int    height = 0;
    int    capOffX = 0;   // 捕获裁剪偏移（工作区左上角相对于全屏）
    int    capOffY = 0;
    int    capFullW = 0;  // 全屏分辨率
    int    capFullH = 0;
    int    targetX  = 0;  // 窗口目标位置（Show 时用）
    int    targetY  = 0;  // 窗口目标位置（Show 时用）
    bool   active = false;
};

constexpr int WIN32GL_RECORDING_HOTKEY_ID = 0x4248;

// 初始化：创建全屏无边框窗口 + WGL OpenGL 3.3 兼容上下文
// x,y = 窗口目标位置（Show 时移到该坐标），width/height = 0 表示用主显示器分辨率
bool Win32GL_Init(Win32GL& wgl, const char* title, int x, int y, int width, int height,
                  bool enableTray = true);

// 交换帧缓冲
void Win32GL_SwapBuffers(Win32GL& wgl);

// 获取帧缓冲区大小
void Win32GL_GetFramebufferSize(Win32GL& wgl, int* w, int* h);

// 加载 OpenGL 函数指针
void* Win32GL_GetProcAddress(const char* name);

// 高精度计时器（秒，替代 glfwGetTime）
double Win32GL_GetTime();

// 设置窗口标题
void Win32GL_SetWindowTitle(Win32GL& wgl, const char* title);

// 设置 VSync 间隔 (0=关, 1=开)
bool Win32GL_SetSwapInterval(int interval);

// 销毁窗口和 OpenGL 上下文
void Win32GL_Shutdown(Win32GL& wgl);

// 窗口消息处理（返回 false 表示窗口应关闭）
bool Win32GL_PollEvents(Win32GL& wgl);

// 仅处理消息队列，不做关闭检测（用于退出动画期间）
void Win32GL_DrainMessages(Win32GL& wgl);

// 返回并清除由窗口过程记录的 Ctrl+Alt+R 热键事件。
bool Win32GL_TakeRecordingHotkey(Win32GL& wgl);

// 在不安装全局鼠标钩子的前提下轮询 Ctrl+左键，移动整个小窗口。
bool Win32GL_UpdateCtrlDrag(Win32GL& wgl, int* outX, int* outY);

// 全屏渲染模式：Ctrl+左键拖动 shader 中的黑洞中心。
bool Win32GL_UpdateCtrlDragCenter(Win32GL& wgl, float homeX, float homeY,
                                  float hitRadiusPx, float* outX, float* outY);

// 可见模式的单帧叠加预览：把当前渲染窗口矩形区域写入 PNG/PPM。
bool Win32GL_DumpPreview(Win32GL& wgl, const char* path);

// 当前 renderer 的托盘菜单状态。
bool Win32GL_IsTrayPaused();

// 返回并清除托盘“退出黑洞”请求。
bool Win32GL_TakeTrayExit();

// 返回并清除托盘预设选择；-1 表示没有新选择。
int Win32GL_TakeTrayPreset();

// 返回并清除托盘“湮灭后预设顺序”选择；-1 表示无新选择。
int Win32GL_TakeTrayPlayMode();

// 显示窗口
void Win32GL_Show(Win32GL& wgl);

// 启用分层模式
void Win32GL_EnableLayered(Win32GL& wgl);

// 控制黑洞窗口是否从系统截图/录屏捕获中排除
void Win32GL_SetCaptureExcluded(Win32GL& wgl, bool excluded);

// 立即隐藏窗口（用于退出动画结束时）
void Win32GL_Hide(Win32GL& wgl);

// 隐藏/恢复系统光标（全局）
void Win32GL_HideSystemCursor();
void Win32GL_RestoreSystemCursor();
