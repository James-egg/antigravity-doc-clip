# Doc Clip — Antigravity Document Delivery & Clipboard Plugin

<p align="center">
  <img src="assets/hero-preview.svg" alt="Doc Clip Interactive Delivery Card Preview" width="820" />
</p>

> **Preview layout, rename inline, bundle as ZIP, and one-click copy AI-generated Word (`.docx`), PowerPoint (`.pptx`), PDF (`.pdf`), and Excel (`.xlsx`) files directly to your OS clipboard (`Ctrl+V` / `Cmd+V`).**

[English](#english) | [中文说明](#中文说明)

---

<a id="english"></a>
## English

When an AI agent generates `.docx`, `.pptx`, `.pdf`, or `.xlsx` deliverables, getting them out of the workspace and into a chat app or email attachment usually takes five manual steps: inspect path → open folder → launch heavy Office apps to verify layout → rename draft → copy file → paste.

**Doc Clip** turns that workflow into a single interactive **Antigravity MCP App card** rendered inline in the conversation, backed by SQLite WAL state and lifecycle hooks.

### Key Features (`v0.3.2`)

- **Native OS File Clipboard (`Ctrl+V` / `Cmd+V`)**: Places real file objects onto the system clipboard (`CF_HDROP` via Win32 `ctypes` on Windows, `NSPasteboard` / `POSIX file` on macOS, `x-special/gnome-copied-files` & `text/uri-list` via `wl-copy`/`xclip` on Linux).
- **Two-Tier Bounded Visual Preview**:
  - **Tier 1 (Cross-platform, no Office required)**: Thread-safe `pypdfium2` page thumbnails for PDFs, proportional 16:9 slide layout cards for `.pptx`, ordered A4 sheet blocks (headings, lists, tables, downscaled WebP images) for `.docx`, and multi-sheet grids for `.xlsx` — strictly bounded to a `750 KiB` total UTF-8 JSON payload budget across images, text, and tables.
  - **Tier 2 (Optional HD Office Render)**: When Microsoft Office (Windows COM) or LibreOffice (`soffice`) is installed locally, upgrade `.docx` / `.pptx` (and legacy `.doc` / `.ppt`) previews to pixel-accurate page bitmaps in an isolated child process with a watchdog timeout and `(path, mtime)` disk caching.
- **Inline Rename & One-Click "ZIP & Copy"**: Rename draft files in place (preserving extensions and preventing overwrites) or bundle multiple deliverables into an atomic `.zip` copied straight to your clipboard.
- **Read-Only Plugin Root & Transactional SQLite Store**: Launches via `uv run --no-project --python 3.12 --with-requirements` (`python -B -X utf8`) with exact locked dependencies exported from `uv.lock`, writing zero files to `${PLUGIN_ROOT}` and storing all settings/history in `${PLUGIN_DATA}/doc_clip.db` (`WAL` mode).
- **Lifecycle Hook Fallback**: `PostToolUse` (`run_command`, `write_file`, `edit_file`) and `Stop` hooks run a stdlib-only Python script with explicit UTF-8 binary I/O so newly created local deliverables are recorded and surfaced even if the model forgets to call `present_documents` (note: each matched write/command step spawns one short-lived Python subprocess; third-party MCP servers that generate files without shell/file tools rely on `rules/AGENTS.md`).
- **Bilingual (`en` / `zh-CN`) & Theme Adaptive**: Follows Antigravity's `hostContext.locale` and light/dark CSS variables automatically, with an instant `EN / 中文` toggle.

### Host & Platform Support Matrix

| Environment | Status & Notes |
| :--- | :--- |
| **Antigravity Desktop App** | **Full support** — inline interactive cards, side-pane `+` menu & global sidebar **Doc Dock**, and lifecycle hooks (MCP server namespaced as `doc-clip_doc-clip`). |
| **Antigravity CLI / Headless** | **Text & tool fallback** — CLI hosts do not render MCP App iframes and expose all tools directly; `open_doc_dock` returns formatted plain-text file listings, and `copy_documents_now` copies files directly. |
| **Windows 10 / 11** | Verified end-to-end (including Chinese `CP936`/`GBK` default console locale, `CF_HDROP` multi-file & Unicode filenames, and Word/PowerPoint COM HD preview). |
| **macOS** | Supported via `osascript` (`POSIX file` / `NSPasteboard`) and `pbcopy`; optional HD Office preview via LibreOffice (`soffice`). |
| **Linux (Wayland / X11)** | Requires `wl-copy` (Wayland) or `xclip` (X11) installed; optional HD Office preview via LibreOffice (`soffice`). |

### Installation

**Prerequisite**: [uv](https://docs.astral.sh/uv/). All launch commands pin `--python 3.12` and exact package versions in `requirements.txt` (on first launch with a cold cache, `uv` downloads Python 3.12 and wheels into `uv`'s user cache without modifying the plugin directory; no Node.js runtime is required).

#### Option A: Via Antigravity CLI (`agy`)

```bash
git clone https://github.com/James-egg/antigravity-doc-clip.git
cd antigravity-doc-clip
agy plugin validate --strict .
agy plugin install .
```

#### Option B: Direct Global Plugin Directory

```bash
# macOS / Linux
git clone https://github.com/James-egg/antigravity-doc-clip.git ~/.gemini/config/plugins/doc-clip

# Windows (PowerShell)
git clone https://github.com/James-egg/antigravity-doc-clip.git "$env:USERPROFILE\.gemini\config\plugins\doc-clip"
```

Open **Customizations → Plugins → Doc Clip** in Antigravity to verify it is enabled.

### Development & Testing

```bash
# Validate plugin manifest, hooks, UI bundle, and locked requirements
uv run --no-project --python 3.12 python -B -X utf8 scripts/validate_plugin.py

# Rebuild single-file UI after editing ui/src/template.html
uv run --no-project --python 3.12 python -B -X utf8 ui/build.py

# Refresh uv.lock and export exact pinned requirements.txt after editing pyproject.toml
uv lock
uv export --frozen --no-dev --no-hashes --no-emit-project -o requirements.txt

# Run full 14-test pytest suite
uv run --no-project --python 3.12 --with-requirements requirements.txt --with "pytest>=8.0,<9" python -B -m pytest -v
```

### Security & Trust Boundary

Once dependencies are cached by `uv`, Doc Clip processes all documents locally with zero outbound network requests. Auto-copy is **disabled by default** so your clipboard is never overwritten without explicit action. See [SECURITY.md](SECURITY.md) for full details on filesystem scope, Office subprocess isolation, and cache retention, and [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md) for bundled SDK attribution.

---

<a id="中文说明"></a>
## 中文说明

**Doc Clip** 是一个原生的 **Antigravity MCP App 插件**（MCP 服务在宿主内命名空间为 `doc-clip_doc-clip`）。每次让 AI 生成或更新 Word (`.docx`)、PowerPoint (`.pptx`)、PDF (`.pdf`) 或 Excel (`.xlsx`) 后，对话流中会自动渲染一张交互式交付卡片，把“检查版式 → 原地改名 → 打包 ZIP / 复制文件 → 切到微信/飞书/邮件 `Ctrl+V` 发送”压缩到卡片内一键完成。

### 核心特性（`v0.3.2`）

- **原生系统文件剪贴板（`Ctrl+V` / `Cmd+V`）**：Windows 采用零子进程 Win32 `CF_HDROP`（支持中文路径与多文件批量复制，无句柄泄漏），macOS 支持 `NSPasteboard`，Linux 支持 `wl-copy` / `xclip` 自动回退及 GNOME 文件剪贴板格式。
- **双层有界版式预览 + 纯文本提取**：
  - **第一层（跨平台零 Office 依赖）**：`pypdfium2` 线程安全渲染 PDF 页图、PPT 16:9 坐标画布、Word A4 纸张结构视图、Excel 多工作表网格——对图片、长文本与大表格统一执行 **750 KiB UTF-8 JSON 总体积硬预算**。
  - **第二层（可选本机 Office / LibreOffice 高清页图）**：在独立子进程中带超时保护导出 100% 像素级页面缩略图并按修改时间自动缓存。
- **原地安全重命名 + 一键「打包 ZIP 并复制」**：自动保护原扩展名（如 `report.v2` 自动保留 `.docx`）、拦截系统保留字与同名覆盖；多文件原子打包为 `.zip` 并直接写入剪贴板。
- **只读插件目录兼容 & SQLite WAL 跨进程事务存储**：统一固定 `--python 3.12` 与 `-B -X utf8`（彻底兼容中文 Windows 默认 GBK 控制台编码），运行时使用由 `uv.lock` 导出的精确锁定版本 `requirements.txt`，绝不向只读 `${PLUGIN_ROOT}` 写入任何文件；所有状态统一存入 `${PLUGIN_DATA}/doc_clip.db`（SQLite WAL 模式，多进程并发零丢单）。
- **精准生命周期 Hook 兜底**：`PostToolUse` 仅匹配 `run_command|write_file|edit_file`（不干扰其他懒加载 MCP 工具调用），配合 `Stop` 钩子自动检测本轮新建或重写的本地文档（第三方独立 MCP 服务直出文件则由 `rules/AGENTS.md` 规则驱动展示）。

### 安装方式

前置依赖：[uv](https://docs.astral.sh/uv/)（首次启动若本地缓存未命中，会由 `uv` 自动拉取 Python 3.12 与锁定依赖到用户级缓存目录；无需安装 Node.js，也无需手动执行 `uv sync`）。

```powershell
# 方式一：使用 Antigravity CLI 验证并安装
git clone https://github.com/James-egg/antigravity-doc-clip.git
cd antigravity-doc-clip
agy plugin validate --strict .
agy plugin install .

# 方式二：直接克隆到全局插件目录（Windows PowerShell）
git clone https://github.com/James-egg/antigravity-doc-clip.git "$env:USERPROFILE\.gemini\config\plugins\doc-clip"
```

### License

[MIT](LICENSE)
