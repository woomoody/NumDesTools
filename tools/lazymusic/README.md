# lazymusic

终端里的 QQ 音乐播放器（TUI）。用**你自己的登录态做流式播放**，不下载、不落盘、不碰加密格式。

- **TUI**：Rust + ratatui/crossterm（`src/`）
- **后端**：Python 薄 HTTP 服务，包 `luren-dc/QQMusicApi`（`backend/server.py`，只监听 127.0.0.1）
- **播放**：mpv（JSON IPC，Windows 命名管道 `\\.\pipe\lazymusic-mpv`）

## 安装与运行

```bash
# 1) 后端依赖（PyPI 上没有这个包名，必须从 git 装；提交已固定）
cd tools/lazymusic
uv venv .venv --python 3.14
uv pip install -r backend/requirements.txt

# 2) 播放器 mpv（scoop）
scoop bucket add extras && scoop install mpv

# 3) 编译并注册 CLI（会装到 ~/.cargo/bin/lazymusic.exe）
cargo install --path . --force --locked

# 4) 跑
lazymusic                 # 首次按 L 扫码登录
lazymusic -q sq           # 只要 SQ 无损；auto（默认）＝SQ 优先，取不到退 320/128
lazymusic --port 14647    # 复用已开着的后端（调试）
```

## 按键

| 键 | 作用 |
|---|---|
| `↑↓` / `jk` | 在当前面板选择 |
| `Tab` / `→←` | 切换 来源 ↔ 歌曲 |
| `Enter` | 播放选中歌曲 |
| `Space` / `s` | 暂停·继续 / 停止 |
| `/` | 搜索（Enter 执行，Esc 取消） |
| `L` | 扫码登录（二维码见下方运行目录） |
| `r` | 重新拉取当前来源 |
| `?` | 帮助 · `q` 退出 |

## 运行产物在哪

**不进仓库**（见 `.gitignore`），一律在 `%LOCALAPPDATA%\lazymusic\`：

- `credential.json` —— 登录态（含 token，**别外传**）
- `device.json` / `device.cache.json` —— 设备指纹
- `qrcode\` —— 扫码登录的二维码 PNG

可用环境变量 `LAZYMUSIC_HOME` 改到别处。

## 后端接口（TUI 用的）

```
GET /state                      登录态 + VIP
GET /login/qr?type=mobile       取二维码（start 会话）
GET /login/status               扫码进度
GET /lists                      来源清单（猜你喜欢/红心/每日30首）
GET /list/<id>?limit=N          某个来源的歌曲
GET /search?q=..&limit=N        搜索
GET /play?mid=..&quality=auto   播放地址（**每次实时取，后端不缓存**）
GET /lyric?mid=..               歌词
```

## 设计取向（有意为之）

- **播放地址每次实时取**：vkey 有有效期，也避免"批量攒地址"这种机器特征
- **请求串行 + 冷却**（后端 `COOLDOWN`）：不做并发批量
- **只流式播放**：不实现下载、不实现加密格式解密
- **登录态只在本机用户目录**：源码可版本管理，凭据不进 git

## 已知待办

- 「每日30首」走的是 `recommend.get_home_feed`，目前返回空（结构没吃透），需要再挖
- 二维码目前用文件路径提示，可改成在终端里直接画（需要在 TUI 侧引入二维码渲染）
- 歌单详情（自己的任意歌单）还没接
