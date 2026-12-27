# Security Policy & Trust Model

## Local Trust Boundary

**Doc Clip** runs locally on your machine as a stdio MCP server (namespaced by Antigravity as `doc-clip_doc-clip`) and lifecycle hook inside Google Antigravity. Understanding what it accesses helps you evaluate whether it fits your environment:

1. **Filesystem Access**:
   - Reads document metadata, extracts text, and renders page/layout previews for file paths passed to its MCP tools or written during your active conversation turn (`write_file`, `edit_file`, or `run_command`).
   - **Inline Rename (`app_rename_file`)** renames the target file within its existing parent directory and refuses path separators (`/`, `\`), reserved system device names, and overwrites of existing sibling files (verified via `os.path.samefile` across case-insensitive and case-sensitive volumes).
   - **ZIP Bundling (`app_zip_and_copy`)** writes temporary `.zip` archives atomically inside `${PLUGIN_DATA}/bundles/` (retaining at most the 30 most recent bundles) and never modifies source files.
   - **Read-Only Plugin Root**: Neither the MCP server nor the lifecycle hooks write to `${PLUGIN_ROOT}` (`--no-project` + `python -B -X utf8`). All state (`doc_clip.db`), thumbnail caches (`thumb_cache/`), and bundles live under `${PLUGIN_DATA}`.

2. **System Clipboard**:
   - By default, **Auto-copy is OFF**: Doc Clip only writes to your OS clipboard when you explicitly click a copy button in the UI card or explicitly ask the agent to call `copy_documents_now`.
   - Enabling the **Auto-copy** toggle allows newly presented or hook-detected deliverables in your session to be placed onto the system clipboard automatically, overwriting previous clipboard contents.

3. **Local Office / LibreOffice HD Preview (Opt-in)**:
   - Standard Tier-1 previews (PDFium page rendering, `.pptx` slide layout, `.docx` A4 blocks, `.xlsx` sheet grids) parse files in-process with strict file-size, pixel, and total UTF-8 JSON payload caps (`<= 750 KiB`) and zero external applications.
   - Clicking **HD Pages (Office)** invokes Microsoft Word/PowerPoint COM (Windows) or LibreOffice `soffice --headless` in an isolated child process with a 28–30 second watchdog timeout and caches rendered WebP page bitmaps under `${PLUGIN_DATA}/thumb_cache/` (capped at 40 entries). Note that on Windows, killing a hung Python COM wrapper subprocess on timeout may leave a background Office process running if the Office host itself deadlocked on a malformed document; avoid triggering HD Office rendering on untrusted documents from unknown third parties.

4. **Network Behavior**:
   - On first launch (when `uv`'s local cache does not yet have Python 3.12 or the pinned wheels in `requirements.txt`), `uv` downloads the runtime and packages from Astral / PyPI.
   - Once started, Doc Clip's MCP server, hooks, and bundled MCP App iframe make **zero outbound network requests** during document inspection, previewing, renaming, bundling, or clipboard operations, and the iframe runs under Antigravity's strict `default-src 'none'` CSP.

## Reporting a Vulnerability

Please report security issues privately via [GitHub Security Advisories](https://github.com/James-egg/antigravity-doc-clip/security/advisories/new) rather than opening a public issue with exploit details.
