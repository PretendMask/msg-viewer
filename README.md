# MSGViewer – Read .msg, .eml and .mai files without Outlook

A small Windows desktop viewer for Outlook `.msg`, `.eml` and `.mai` email files. Open emails and export attachments without installing Outlook.

Outlook 邮件查看小工具：不用装 Outlook，直接打开 `.msg`、`.eml`、`.mai`，看正文、导出附件。

[English](#english) | [中文](#中文)

![Platform](https://img.shields.io/badge/platform-Windows%2010%20%2F%2011-blue) ![Python](https://img.shields.io/badge/Python-3.8%2B-blue) ![GUI](https://img.shields.io/badge/GUI-tkinter-lightgrey)

<table>
  <tr>
    <td width="50%"><img src="docs/screenshots/main_en.png" alt="MSGViewer English UI"></td>
    <td width="50%"><img src="docs/screenshots/main_zh.png" alt="MSGViewer 中文界面"></td>
  </tr>
  <tr>
    <td align="center">English interface (default)</td>
    <td align="center">中文界面（左下角一键切换）</td>
  </tr>
</table>

---

## English

Sometimes you get an `.msg` file from a coworker and all you want is to read what's inside or grab one attachment. If you don't have Outlook installed (or just can't be bothered to wait for it to start up), opening that file is annoying. MSGViewer is for that exact moment.

It is written in plain Python and tkinter, with a small footprint and zero network calls — everything is parsed locally on your machine.

### What it can do

- **Three formats in one place**: `.msg` (Outlook OLE, via `extract_msg`), `.eml` (RFC 5322, standard library `email`), and `.mai` binary exports with the `ANLUOMAI` header (built-in parser).
- **No Outlook required**: no COM automation, no Office install, works offline. A corrupt or weirdly encoded email won't crash the whole app.
- **Read the whole thing**: read-only body view with a scrollbar; long subjects, long recipient lists and dozens of attachments wrap instead of getting cut off. HTML-only emails are converted to clean plain text automatically.
- **Safe attachment export**: strips dangerous paths and invalid Windows filename characters, renames duplicates with `(1)`, `(2)` instead of overwriting files, and saves embedded `.msg` message attachments as ready-to-open `.eml` files.
- **English & 中文 UI**: switch anytime from the bottom-left dropdown (defaults to English and remembers your choice). Text emails themselves keep their original encoding.
- **Small single-file exe**: around 18 MB, no installer, drop it anywhere and run it.

### Quick start (no Python needed)

Download **[MSGViewer.exe](https://github.com/PretendMask/msg-viewer/releases/latest/download/MSGViewer.exe)** (or browse the [Releases page](https://github.com/PretendMask/msg-viewer/releases/latest)). You can also run `build.bat` to build it yourself.

- **Double-click it** — the main window opens right away. If there are `.msg` / `.eml` / `.mai` files in the exe's folder (or subfolders), they show up in the left list automatically. If the folder is empty, no problem, the app still opens normally.
- **Load files inside the app**:
  - `Open Files…` – pick one or more email files (you can keep adding to the list).
  - `Open Folder…` – load every email inside a folder and its subfolders.
- **From the command line**:
  ```bash
  MSGViewer.exe D:\mails\invoice.msg      # open one file + list its neighbors on the left
  MSGViewer.exe D:\mails                  # open a whole folder
  ```
- **Open with Windows double-click (optional)**: in Windows, right-click a `.msg` file → *Open with* → *Choose another app* → pick `MSGViewer.exe`. After that, double-clicking any `.msg` opens it here and also lists other emails in the same folder. (The exe does not touch your registry by itself.)

### Run from source

You need Windows with Python 3.8+ (standard Python installer from python.org already includes tkinter).

```bash
pip install extract-msg
python msg_viewer_gui.py                # scan current folder
python msg_viewer_gui.py D:\mails       # scan a specific folder
python msg_viewer_gui.py test.eml       # open one file and its siblings
```

Only `.msg` parsing needs `extract_msg`. `.eml` and `.mai` parsing uses pure Python stdlib code.

### Sample emails included in the repo

No `.msg` handy? This repo ships sample mail folders you can open right away:

- `mai_test_files/` – 30 synthetic `.mai` emails (multilingual subjects/senders, attachments, flag-only edge cases; all fictional `@example.com` data).
- `msg_test_files/` – 6 small `.msg` samples (multiple recipients, encoded/weird headers, RTF, S/MIME attachment).
- `eml_test_files/` – 54 `.eml` files across 9 languages, anonymized from public mailing-list archives (synthetic `@example.com` headers, scrubbed emails/IPs, cycled `8bit`/`base64`/`quoted-printable` encodings).

```bash
MSGViewer.exe mai_test_files
MSGViewer.exe eml_test_files
```

See the `README.md` inside each folder for details and privacy notes.

### Build the exe yourself

Double-click `build.bat` on Windows 10/11. It installs PyInstaller + `extract-msg` and builds `dist\MSGViewer.exe`.

Or run PyInstaller directly using the included spec file (it already excludes heavy unused packages like `numpy` and `cryptography` to keep the exe small):

```bash
pip install pyinstaller extract-msg
pyinstaller MSGViewer.spec --noconfirm --clean
```

> If Explorer still shows the old icon after rebuilding, that's just Windows' icon cache. Run `ie4uinit.exe -ClearIconCache` and press `F5` in Explorer — no reboot needed.

### A few honest limitations

- **Body is plain text, not rendered HTML.** It shows the plain-text part when one exists, and strips HTML tags to plain text otherwise. Layout styles and remote images are not rendered — which also means opening suspicious emails here won't load tracking pixels or external resources.
- **`.mai` support targets the `ANLUOMAI` binary format** (`ANLUOMAI` magic bytes). Other unrelated files that happen to use the `.mai` extension won't parse.
- **Embedded `.msg` attachments export as `.eml`.** Standard Outlook can open `.eml` files directly too.
- **Settings file**: your chosen UI language is stored in `~/.msg_viewer_config.json`.

### Tech stack / Dependencies

| Part | How it works |
| --- | --- |
| GUI | Python stdlib `tkinter` / `ttk` (flat style, native font fallback) |
| `.msg` | [`extract_msg`](https://pypi.org/project/extract-msg/) |
| `.eml` | stdlib `email` (`policy.default`) |
| `.mai` (`ANLUOMAI`) | Built-in binary parser (`struct`, `re`, `html`) |
| Packaging | PyInstaller (`MSGViewer.spec` / `build.bat`) |

Keywords: msg viewer, outlook msg reader without outlook, eml viewer windows, mai viewer, open msg files without office, extract attachments from msg, python tkinter email viewer.

---

## 中文

有时候手里拿到一个 `.msg` 文件，你只是想看一眼里面写了什么、把附件扒出来。结果电脑没装 Outlook，或者嫌开 Outlook 太慢、登录太麻烦。写这个小工具就是为了解决这种时刻。

纯 Python + tkinter 写的 Windows 桌面小工具，不联网、不上传文件，所有邮件都在本地解析。

### 主要功能

- **三种格式通吃**：`.msg`（Outlook 导出的 OLE 格式，用 `extract_msg` 解析）、`.eml`（标准 RFC 5322，用 Python 自带 `email` 解析）、`.mai`（带 `ANLUOMAI` 文件头的二进制导出格式，内置解析器）。
- **不依赖 Outlook**：不调 COM、不需要装 Office，断网也能用。个别邮件损坏或编码乱掉，只会标出解析失败，不会把整个软件带崩。
- **正文看得全**：正文只读防误改、带滚动条；超长主题、一长串收件人、几十个附件都会自动换行，不会在右边被切断。只有 HTML 没有纯文本的邮件也会自动转成干净的纯文本显示。
- **附件导出省心**：
  - 自动去掉文件名里的路径穿越（`../`）、非法字符和 `CON` 这类 Windows 保留名；
  - 同名文件自动加 `(1)`、`(2)` 序号，不会悄悄覆盖已有文件；
  - 嵌在邮件里的另一封 `.msg` 邮件会自动导出为标准 `.eml`；
  - 当前邮件没有附件时，导出按钮直接置灰，不让你白点。
- **中英文界面切换**：左下角下拉框随时切（默认英文，切换后会记住）。邮件内容本身按原始编码显示，不受界面语言影响。
- **单文件 exe 免安装**：体积约 18MB，拷到 U 盘或任何目录双击就能跑。

### 快速上手（不用装 Python）

直接下载 **[MSGViewer.exe](https://github.com/PretendMask/msg-viewer/releases/latest/download/MSGViewer.exe)**（或去 [Releases 页面](https://github.com/PretendMask/msg-viewer/releases/latest) 看看），也可以自己跑下面的 `build.bat` 生成。

- **直接双击 `MSGViewer.exe`** 就能进主界面：如果 exe 所在目录（含子文件夹）里有邮件，会自动列在左侧；目录里一个邮件都没有，也会正常打开主界面，点按钮再选文件就行。
- **在界面里打开邮件**（左上角两个按钮）：
  - `打开文件…`：自己挑邮件，可多选，可以一批批往里加。
  - `打开目录…`：选一个文件夹，把它和子文件夹里的邮件一次性全载进来。
- **命令行启动**：
  ```bash
  MSGViewer.exe D:\邮件\请假单.msg      # 打开这一封，同时把同目录其他邮件列在左边
  MSGViewer.exe D:\邮件                # 打开整个目录
  ```
- **想双击 `.msg` 就直接用它打开（可选）**：在 Windows 里右键一个 `.msg` 文件 →「打开方式」→「选择其他应用」→ 选中 `MSGViewer.exe` 并勾选「始终」。以后双击 `.msg` 就会用它打开，还会顺带把同文件夹的其他邮件放进左侧列表。软件本身不会乱改注册表。

### 从源码运行

需要 Windows + Python 3.8 以上（python.org 官方安装包自带 tkinter）。

```bash
pip install extract-msg
python msg_viewer_gui.py                # 扫描当前目录
python msg_viewer_gui.py D:\邮件        # 扫描指定文件夹
python msg_viewer_gui.py test.eml       # 打开单个文件并列出同目录邮件
```

只有 `.msg` 需要装 `extract_msg` 依赖；`.eml` 和 `.mai` 解析都是纯标准库写的。

### 仓库自带测试邮件样本

手头没有 `.msg` 也没关系，仓库里直接带了三组样本，clone 下来就能试：

- `mai_test_files/`：30 封虚构的 `.mai` 样本（覆盖多语种主题/发件人、附件、纯标志位无附件等边界情况，收发件人全是 `@example.com` 虚构数据）。
- `msg_test_files/`：6 个小型 `.msg` 样本（多收件人、特殊编码头部、RTF 正文、S/MIME 签名附件等）。含个人桌面截图和真实邮箱的两个大样本没有上传。
- `eml_test_files/`：9 种语言共 54 封 `.eml`，来自公开邮件列表存档但已做脱敏（收发件人统一改成虚构 `@example.com`，删掉邮件链路头和 `Message-ID` 里的真实信息，正文里的邮箱/IP 已替换，文件名统一为 `01.eml`～`06.eml`，编码轮换 `8bit` / `base64` / `quoted-printable`）。

```bash
MSGViewer.exe mai_test_files
MSGViewer.exe eml_test_files
```

每个样本目录里都有自己的 `README.md`，写了具体覆盖点和来源说明。

### 自己打包 exe

Windows 10/11 下直接双击 `build.bat`，它会自动装 PyInstaller 和 `extract-msg`，打完放在 `dist\MSGViewer.exe`。

也可以用仓库里现成的 `MSGViewer.spec`（里面已经排除了 `numpy`、`cryptography` 等用不上的大依赖）：

```bash
pip install pyinstaller extract-msg
pyinstaller MSGViewer.spec --noconfirm --clean
```

> 如果重新打包后在资源管理器里看图标还是旧的，那是 Windows 图标缓存没刷新（exe 本身已经是新图标了）。命令行跑一下 `ie4uinit.exe -ClearIconCache` 再到文件夹按 `F5` 就行。

### 使用前要知道的几点限制

- **正文按纯文本显示，不渲染 HTML 排版。** 有纯文本部分就优先显示纯文本，没有的话去掉 HTML 标签显示纯文字；排版样式和外部图片不会加载——好处是打开陌生邮件时不用担心加载追踪图片或外部资源。
- **`.mai` 只支持 `ANLUOMAI` 开头的这种二进制格式**。碰巧也叫 `.mai` 后缀的其他文件解析不了。
- **内嵌的 `.msg` 附件会导出为 `.eml`**，用 Outlook 或其他邮件客户端都能正常打开。
- **界面语言配置**保存在 `~/.msg_viewer_config.json`。

### 依赖和实现

| 模块 | 实现方式 |
| --- | --- |
| 界面 | Python 标准库 `tkinter` / `ttk`（扁平风格，自动挑选系统字体） |
| `.msg` 解析 | [`extract_msg`](https://pypi.org/project/extract-msg/) |
| `.eml` 解析 | 标准库 `email`（`policy.default`） |
| `.mai`（`ANLUOMAI`）解析 | 内置二进制解析（只用 `struct`、`re`、`html`） |
| 打包 | PyInstaller（`MSGViewer.spec` / `build.bat`） |

---

## License

MIT — see [LICENSE](LICENSE).

欢迎提 Issue 或 PR。如果这个小工具刚好帮你少开了一次 Outlook，那就值了。
