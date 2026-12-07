# lazycreat

`lazycreat-tui` is a Rust `ratatui 0.26` / `crossterm 0.27` frontend. It does
not access browser storage, cookies, tokens, or authenticated HTTP. The Python
package remains the browser backend and is invoked only after the user confirms
the request in the TUI.

## 调用方式

可执行文件路径：

```text
C:\Users\cent\.local\bin\lazycreat.exe
```

PowerShell 直接运行：

```powershell
lazycreat
```

启动策略：

```text
已有独立 lazycreat Chrome/CDP → 复用，不重启
没有 → 自动启动专用 Chrome，再连接 CDP
```

专用浏览器配置：

```text
端口：9222（可用 `LAZYCREAT_CDP_PORT` 或 `LAZYCREAT_CDP_ENDPOINT` 覆盖）
Profile：`%LOCALAPPDATA%\lazycreat\browser-profile`（可用 `CHROME_PROFILE` 覆盖）
```

首次自动启动后，需要在该专用窗口中手动登录一次。以后 `lazycreat` 会复用这个 profile，不会读取或导出登录凭据，也不会关闭普通 Chrome。

如需覆盖路径：

```powershell
$env:CHROME_PATH = 'C:\Program Files\Google\Chrome\Application\chrome.exe'
$env:CHROME_PROFILE = "$env:LOCALAPPDATA\lazycreat\browser-profile"
$env:LAZYCREAT_CDP_PORT = '9333'
$env:LAZYCREAT_CDP_ENDPOINT = 'http://127.0.0.1:9333'
```

### 直接启动 TUI

```powershell
lazycreat
```

也可以直接从源码运行：

```powershell
cargo build --manifest-path tools/lazycreat/Cargo.toml
cargo run --manifest-path tools/lazycreat/Cargo.toml
```

TUI 表单支持图片、视频、语音、Prompt、模型、参数、生成数量、下载目录和多个附件。

键盘操作：

```text
Tab / ↑↓       切换字段
Enter           类型切换或进入确认
D               检查独立浏览器 CDP
R               进入生成确认
Y               确认提交
N / Esc         取消
Q / Ctrl+C      退出
```

### 在 TUI 中指定下载目录

移动到 `Output dir` 字段，直接输入目录，例如：

```text
C:\Users\cent\Documents\NumDesOutput\my-assets
```

生成结果会保存到：

```text
<Output dir>\image\<日期>\<时间>\文件名
<Output dir>\video\<日期>\<时间>\文件名
<Output dir>\voice\<日期>\<时间>\文件名
```

默认目录是：

```text
C:\Users\cent\Documents\NumDesOutput\lazycreat
```

### 通过环境变量指定默认目录

适合固定某个项目的资源目录：

```powershell
$env:LAZYCREAT_OUTPUT_DIR = 'C:\Users\cent\Documents\NumDesOutput\CCGame-assets'
lazycreat
```

只对当前 PowerShell 窗口生效。也可以永久设置用户级环境变量：

```powershell
[Environment]::SetEnvironmentVariable(
  'LAZYCREAT_OUTPUT_DIR',
  'C:\Users\cent\Documents\NumDesOutput\CCGame-assets',
  'User'
)
```

设置后需要重新打开 PowerShell 或 Windows Terminal。

## JSON request contract

After explicit confirmation, the TUI writes one request file to
`<output_dir>/requests/request-<pid>.json`:

```json
{
  "version": 1,
  "kind": "image",
  "prompt": "a cat on a windowsill",
  "reference_images": ["C:\\refs\\style.png", "C:\\refs\\pose.webp"],
  "model": "model-name",
  "parameters": {"width": "1024", "steps": "30"},
  "count": 1,
  "output_dir": "C:\\Users\\cent\\Documents\\NumDesOutput\\lazycreat"
}
```

`LAZYCREAT_BACKEND_COMMAND` may override the command used for the confirmed
request. The TUI appends `--request <path>`. The backend owns request parsing,
browser/CDP work, authentication state, and result writing. Tests should only
serialize/parse request JSON or use a harmless command override; they must not
run the backend generation command.

生成严格串行执行：前一个资源生成并下载成功后，才会提交下一个任务，不并行占用模型额度。

当前页面适配控件：

```text
图片生成：[data-testid="image-generate"]
视频生成：[data-testid="video-generate"]
语音生成：[data-testid="voice-generate"]
图片原图：从生成卡片 `img[src]` 提取并移除 preview query，通过 Playwright request 下载
视频状态：`/api/content/status/{id}` 轮询完成后使用返回的原始 URL 下载
语音结果：audio[src]

## 实测结果

2026-08-24 已通过已登录的独立 CDP Chrome 串行实测三类资源：

```text
图片：image-01.png  905,739 bytes
视频：video-01.mp4  1,553,758 bytes
语音：voice-01.mp3 52,992 bytes
```

测试输出目录：

```text
C:\Users\cent\Documents\NumDesOutput\lazycreat\image\2026-08-24\20260824-105544\image-01.png
C:\Users\cent\Documents\NumDesOutput\lazycreat\video\2026-08-24\20260824-105000\video-01.mp4
C:\Users\cent\Documents\NumDesOutput\lazycreat\voice\2026-08-24\20260824-105603\voice-01.mp3
```

下载不是预览图：图片去掉缩略图 query，视频使用状态接口返回的原始 MP4 URL，语音使用 `audio[src]` 的原始 MP3 URL。每个任务都是生成完成并下载后才开始下一个。

曾经的图片后端错误 `no image in Gemini response` 已记录为站点偶发失败；当前最新串行链路图片、视频、语音均已成功。
```

图片模型和参数已确认：GPT Image 2、Nano Banana 2 Lite、Nano Banana 2、Nano Banana Pro、Wan2.7、Seedream5.0 Pro、Seedream5.0 Lite；支持生成数量、Temperature、Top P、风格、比例、1K/2K/4K、PNG/JPEG。视频支持 Seedance、Wan2.7、HappyHorse，以及图生视频、多模态、比例、480P/720P、4-15 秒、随机种子和有声开关。语音支持 GPT-4o Mini TTS、MiniMax Speech 系列、音色、语气指令和 MP3/Opus/AAC/FLAC/WAV。

## 浏览器准备

工具不负责登录。首次缺少 CDP 时会使用独立 profile 自动启动专用 Chromium，并由用户手动登录：

```powershell
chrome.exe `
  --remote-debugging-port=9222 `
  --user-data-dir="$env:LOCALAPPDATA\lazycreat\browser-profile" `
  --start-minimized `
  https://ai.solotopiax.com/image
```

登录完成后检查连接：

```powershell
uv run --project tools/lazycreat python -m lazycreat.cli doctor
```

如果 CDP 端口不是 `9222`：

```powershell
$env:LAZYCREAT_CDP_ENDPOINT = 'http://127.0.0.1:9333'
lazycreat
```

## 非交互调用

TUI 确认后会生成请求文件。也可以手写一个请求文件后调用 Python backend：

```json
{
  "version": 1,
  "kind": "image",
  "prompt": "a small red fox in a rainy forest",
  "reference_images": [
    "C:\\refs\\style.png",
    "C:\\refs\\pose.webp"
  ],
  "model": "模型名称",
  "parameters": {
    "size": "1024x1024"
  },
  "count": 1,
  "output_dir": "C:\\Users\\cent\\Documents\\NumDesOutput\\my-assets"
}
```

然后执行：

```powershell
uv run --project tools/lazycreat python -m lazycreat.cli backend `
  --request 'C:\path\request.json'
```

非交互 `backend` 模式同样只连接独立 CDP 浏览器，不读取浏览器登录凭据。

## 平台图像 API（wt-bg 回退）

LiteLLM 图像生成失败时，`wt-bg` 会调用 lazycreat 的平台图像模块（也提供 `platform-image` 子命令），直接请求 `https://ai.solotopiax.com/api/image/generate`，不经过网页生成 UI，也不增加 GPT/ChatGPT 登录回退。默认模型为 Nano Banana Pro（`gemini-3-pro-image`）；WT 背景写入专辑 `6202`。

请求 JSON 示例：

```json
{
  "prompt": "dark monochrome starfield wallpaper",
  "output_dir": "C:\\Users\\cent\\Pictures\\WT\\lib",
  "size": "2304x1728",
  "album_id": 6202
}
```

调用方式：

```powershell
uv run --project tools/lazycreat python -m lazycreat.cli platform-image `
  --request 'C:\path\platform-image-request.json'
```

此 API 模式只读取 `~/.solotopia_token`；可用 `LAZYCREAT_PLATFORM_TOKEN_FILE` 指定其他 token 文件。token 过期时需在平台重新登录，并按错误提示更新该文件。token 不会写入日志或命令行参数。

### 状态查询间隔

`platform-image` 的状态 GET 和浏览器 backend 自己发出的视频状态 GET 默认间隔
60 秒，可用环境变量 `LAZYCREAT_STATUS_INTERVAL_SECONDS` 设置为 60–86400 的整数：

```powershell
$env:LAZYCREAT_STATUS_INTERVAL_SECONDS = '90'
```

60 秒是本工具的保守默认值，**不是平台公布的限额**。首次状态查询可立即发出；后续
查询在前次查询返回后等待该间隔，图片 API 的多个 content ID 也共用此间隔。配置错误在
图片 API 或视频提交之前报错。图片 API 原有查询截止时间为 15 分钟；间隔过大可能使其
来不及进行第二次查询。遇到 HTTP 429 时停止并显示 Retry-After，不自动重提生成请求。

这是单次调用内部的节流，不是跨进程共享锁或持久冷却，也不控制其他程序或网页自身
的网络行为。图片的 DOM 元素读取不是业务 GET，本工具未对纯 DOM 读取额外等待；网页
自己的轮询仍由网页实现决定，不应假定已受本设置控制。

## 限制

- 浏览器 `backend` 只连接由本工具 profile 和 CDP 端口标识的 Chromium，不连接普通 Chrome 用户 profile。
- 浏览器 `backend` 的登录必须由用户在专用窗口完成；它不读取 cookie、localStorage、token 或认证 header。独立的 `platform-image` API 模式只从指定 token 文件读取平台 token。
- Chromium 对 `--start-minimized` 的支持依版本而异；Windows 下若仍显示窗口，使用 PowerShell 的 `Start-Process -WindowStyle Minimized` 启动同一组参数。
- 下载只接受允许的媒体 content type，且默认限制 512 MiB；不会触发浏览器下载事件或原生保存对话框。
- 生成请求严格串行，`count` 范围为 1-4；视频生成依赖页面请求返回的任务 id 和状态 API，不能离线伪造结果。
