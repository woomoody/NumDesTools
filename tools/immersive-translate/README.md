# 双语网页翻译（个人 Chrome 扩展）

**位置：** NumDesTools 仓库的 `tools/immersive-translate/`。这是独立工具，不修改 Excel 加载项。网页原文保留，在段落下插入简体中文；通过本人在官方网页完成的 ChatGPT 订阅授权使用模型，不填写单独计费的 API Key，不读取浏览器 Cookie 或现有 Hermes 凭据。

## 使用

1. 环境已准备好时双击本目录的 **`start-hidden.vbs`**：以 `pythonw` 在后台启动本地服务，**不弹终端窗口**；重复点击不会再启动第二个服务。首次安装依赖时运行一次 `start.cmd`（期间会短暂显示安装进度，然后也启动无窗口服务并自动退出），之后日常使用 `start-hidden.vbs`。服务只监听 `127.0.0.1:8765`；若端口被其他程序占用，不会抢占，检查 `/health` 或服务状态。
2. 本人在 Chrome 打开 `chrome://extensions`，开启「开发者模式」→「加载已解压的扩展程序」→选择本目录的 **`extension`** 文件夹。**已安装旧版时，点该扩展卡片的刷新按钮并允许新版网页访问权限**；新版会向已经打开的当前普通网页补充悬浮按钮、切到其他已打开的网页也会补充，通常无需手动刷新网页。若仍未出现，刷新该网页并检查扩展的网站访问权限；Chrome 内部页和应用商店页不能注入。无需重新授权。建议固定图标。
3. 打开普通 HTTP(S) 网页，页面右侧会显示「译」悬浮按钮；单击开始双语翻译，再单击「原」恢复纯原文。开关按网站的完整 origin（协议、域名和端口）记忆：同 origin 的新页面和新标签会自动翻译；关闭后同 origin 已打开的标签也会关闭，其他 origin 默认关闭。已开启的网站再次打开时会自动发送可见文字，请勿在保密网站启用。也可点扩展 popup「翻译当前页 / 显示原文」。默认 `Ctrl+A`、`Alt+A` 在普通网页中切换；`Ctrl+A` 与浏览器「全选」冲突，可在 popup 取消勾选它（输入框与可编辑文本始终保留原快捷键）。可先点「登录 ChatGPT」在 **`auth.openai.com`** 亲自登录并授权；也可直接开启翻译，未授权时自动打开官方授权页，完成后仍在原页则自动继续。
4. 登录后可以在插件内选择账号可用的 GPT 模型。若账号提供 `gpt-6.1-terra`，默认优先选择它作为快速模式（已保存但未标记为本人明确选择的旧版 `gpt-6.1-sol` 也按此默认处理）；本人在下拉框明确选定其他模型后会保留选择。点击「退出授权」清除本机的访问/刷新令牌，并请求远端撤销。若提示远端撤销未确认，请到 ChatGPT 设置检查连接。
5. 可选：在 PowerShell 运行 `./install-startup.ps1` 将本地服务注册为当前 Windows 用户的登录自启（同样无窗口）；`./uninstall-startup.ps1` 只移除该自启项，不停止正在运行的服务。默认**不**添加开机自启；这两个脚本不会安装 Chrome 扩展。
6. 在扩展面板选择「智能」或「全区域」，也可按 `Alt+W` 在两者之间切换；该选择同样按 origin 记忆。智能范围包含正文、侧栏和独立链接，通常避开导航、用户/作者和日期；全区域尝试更多导航、按钮与短文本，但并非保证识别页面所有文字。两种范围都跳过输入表单、代码和可编辑内容。正文中的链接尽可能保留在译文中；模型损坏标记时以安全备用链接显示。
7. **图片翻译（Windows）**：开启网站双语后，默认尝试自动识别可见的大图，在图片上空白区域显示中文并保留点击；无法安全避开已识别文字时，在图片后方显示译文。面板可取消「自动翻译可见的大图」。每次开启最多处理四张、串行识别，只处理已加载且尺寸至少 240×70 的 `img`，其原图地址须无查询参数，且同网页 origin；Path of Exile 网站额外允许其 `web.poecdn.com`。不同 CDN、CSS 背景、图片裁切/变换、已登录、防盗链、blob/data、画布和视频等可能不支持。可在普通网页图片上右键「翻译这张图片」，以页面右上角独立面板显示原文和译文作为备选。OCR 在本机执行，识别出的文字发送给本人授权的 GPT，识别可能出错或漏字；自动叠字并非擦除原字或逐字原位替换，无法保证避开 OCR 漏识别的文字，图片本身不被改写。

**范围：** 扩展的悬浮按钮会出现在普通 HTTP(S) 网页；仅在该 origin 已开启双语时发送网页文本。主内容按页面实际布局自上而下处理（标题、正文段落、更新条目保持同一主内容优先级），再处理侧栏和独立链接；同一优先级内先处理视口文字，再预取附近段落。每段等待时各自显示 loading 圈。自动图片 OCR 会等当前视口文字批次完成后才开始，不抢正文的翻译请求；滚动时自动处理后续段落，动态追加或改动的正文也能续译。论坛类混合容器中的正文、链接和日期条目会拆成可定位的文本段，避免只翻译标题而漏掉正文。正文 `div` 内的链接不会重复翻译；绝对定位卡片内的译文放在卡片后方以减少重叠。正文每批最多 2 段 / 3000 字，每个页面同时最多两个批次；本页去重缓存，图片 OCR 请求另外处理。关闭时隐藏译文并阻止旧结果回填，已发出的请求无法撤回。暂不支持 PDF、视频字幕、站点规则、仅译文模式。DeepSeek 已按当前要求搁置，界面禁用，不会偷偷改用单独计费的 DeepSeek API。

## 安全与运行态

- OAuth PKCE、一次性 state/nonce、JWT 签名/issuer/audience/nonce/时间以及订阅授权 scope 均在本地服务端校验。Access/refresh token 仅由服务进程使用，以 Windows 当前用户 DPAPI 加密存放 `%LOCALAPPDATA%/ImmersiveTranslateLocal/auth.dpapi`，**不**写到扩展存储、仓库或日志。`host-id.txt` 是非凭据的主机标识。登录恢复会复用账号的 issued client ID；登录失效后需要本人重新授权。
- 扩展固定为公开密钥生成的 ID；服务仅允许该 `chrome-extension://` Origin、`127.0.0.1` Host，其他网页 Origin 无法请求翻译端点。此边界**不**抵御已在本机运行且能伪造 HTTP Origin 的恶意进程。
- 模型请求直达 OpenAI 官方 `/v1/models` 和流式 `/v1/responses`，每次 `store:false`、`stream:true`，等到 `response.completed` 才视为成功；模型目录在本地短时复用，避免每个段落重复查询。不向模型开放文件、命令或浏览器工具。译文以 DOM 文本写入，链接仅使用源页面的安全 HTTP(S)/mailto 地址，不执行模型输出。请求文本会发送给用户授权的模型服务，请勿对保密网页开启翻译。HTTP(S) 页面的内容脚本也用于显示悬浮钮；仅对已开启 origin 自动翻译。
- 图片功能读取符合条件的图片到本机内存，通过本地 OCR 提取文字，只将 OCR 文字交给模型；不将整张图片交给模型。自动下载要求已启用的 origin 及前述地址限制，不带 Cookie、referrer，不跟随重定向；显式右键可尝试其他公开 HTTP(S) 图片。单次图片文件不超过 8 MiB，图像像素和 OCR 文字量另有限制；已发出的请求无法撤回。
- Chrome 扩展目录不包含令牌。卸载扩展前，先点「退出授权」；关闭本地服务后扩展会提示服务未启动。本机运行态不属于仓库，别把 `%LOCALAPPDATA%/ImmersiveTranslateLocal` 复制进 Git。

## 验证状态

运行 `uv sync --python 3.11` 后：`uv run python -m unittest discover -s tests -v`。当前完整回归 **59 项通过，3 项默认跳过**。隔离 Chrome 覆盖同 origin 状态、链接安全、两批并行、主文优先、每段 loading 圈、图片自动叠字与右键菜单、Windows OCR。额外启用 `IMMERSIVE_LIVE_POE=1` 可在隔离 Chrome 打开实际 PoE 网页验证正文优先、行末 loading 圈与版式，provider 使用阻塞模拟数据来观察 loading；不操作日常 Chrome。`IMMERSIVE_REAL_BANNER=1` 单独测试真实公开横幅、本机 OCR 和本人授权 GPT，图片通过本地夹具送入隔离 Chrome，并非实际官网页面。

**真实账号小样本计时：** 同一服务翻译两句英文，`gpt-6.1-sol` 用 9.47 秒，`gpt-6.1-terra` 用 3.26 秒；另一组四句分别用 5.95 秒、4.64～5.07 秒。仅为本机这几次请求的壁钟耗时，不能据此断言所有网页均有固定加速，更不能当作与竞品的同条件速度对比。切换默认模型需要重新启动已运行的本地服务；仅刷新扩展不会替换服务端 Python 代码。

**页面优先级计时（2026-11-16）：** 在实际 Path of Exile 公共主页、隔离 Chrome、本人授权 GPT 的单次样本中，主新闻摘要首次出现约 **4.3 秒**；将每批从 4 段改为 2 段前的同页单次样本约 **6.2 秒**。网络和模型输出会造成波动；这不是竞品同条件测试，不能据此声称快于竞品。实际新闻正文被纳入第一批，侧栏在后续批次。

竞品报告与截图证据见 `C:\Users\cent\Documents\NumDesOutput\analysis\immersive-translate-competitor.md`。核对的是商店 ID `bpoadfkcbjbfhfodiogcnhhhpibjhbnh` 的官方 v1.34.4；对比其右侧悬浮球、双语切换、逐段加载及滚动体验，而非复制竞品源代码。官方默认快捷键是 **Alt+A**，本项目额外提供用户要求的 `Ctrl+A`。

官方依据：[Sign in with ChatGPT](https://developers.openai.com/siwc/token-sharing-open-source/sign-in)、[Models and inference](https://developers.openai.com/siwc/token-sharing-open-source/models-and-inference)、[Accounts and sessions](https://developers.openai.com/siwc/token-sharing-open-source/profiles-and-sessions)。
