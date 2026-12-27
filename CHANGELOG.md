# Changelog

All notable changes to `antigravity-doc-clip` are documented in this file.

## [0.3.2] - 2026-12-26

### Fixed & Hardened
- **Single-Page 750 KiB Total Payload Budget**: Bounded both width and height plus an adaptive WebP resolution/quality ladder in `_pil_to_webp_data_url`, applied first-page budget enforcement in `render_pdf_pages`, and wrapped the outer `app_get_visual_preview` response (`{"ok": True, "path": ..., **vis}`) inside `enforce_total_json_budget` so ultra-tall screenshots (`920×10000` PNG) and high-entropy single-page PDFs strictly stay `<= 750 KiB` (`768,000` UTF-8 bytes).
- **Lockfile Drift Check & Filesystem Identity Polish**: Added live `uv export --frozen` vs. `requirements.txt` drift verification to `scripts/validate_plugin.py`, switched path deduplication/normalization in `clipboard.py`, `store.py`, and `hooks/lifecycle.py` to real inode/directory case-sensitivity probing (supporting case-sensitive APFS volumes), raised `hooks.json` timeout to `25 s` for cold-cache resilience, and expanded the `pytest` suite to 14 tests.

## [0.3.1] - 2026-12-25

### Fixed & Hardened
- **Non-UTF-8 Windows Console Encoding (`CP936` / `GBK`)**: Switched `hooks/lifecycle.py` stdin/stdout/stderr to explicit UTF-8 binary stream I/O (`sys.stdin.buffer` / `sys.stdout.buffer`) and added `-X utf8` + explicit `--python 3.12` to both `hooks.json` and `mcp_config.json`.
- **Total 750 KiB Preview Payload Budget**: Extended `MAX_VISUAL_PAYLOAD_BYTES` (`750 KiB`) enforcement across text-heavy `.pptx` slides, table-heavy `.docx` documents, and `.xlsx` sheets (in addition to PDF pages and embedded images) with a final serialized UTF-8 JSON budget guard.
- **Slimmer Hook Matcher & Cancel Cleanup**: Narrowed `PostToolUse` matcher strictly to `run_command|write_file|edit_file` (relying on SQLite `history` for `present_documents` detection so unrelated lazy MCP calls never spawn hook processes) and ensured `Stop` cleans up turn state immediately on `USER_CANCELED` / `ERROR` even when `fullyIdle` is false.
- **Locked Runtime Dependencies & CI Manifest Validation**: Exported exact `==` pinned dependencies from `uv.lock` into `requirements.txt`, added `scripts/validate_plugin.py` + `uv lock --check` to GitHub Actions CI, isolated LibreOffice intermediate PDF outputs per conversion, used `os.path.samefile` for filesystem-accurate case-only renames, refreshed saved card snapshots on return from Doc Dock, and expanded the `pytest` suite to 13 tests.

## [0.3.0] - 2026-12-25

### Fixed & Hardened
- **Read-Only Plugin Root Compatibility**: Switched MCP server launch to `uv run --no-project --with-requirements` + `python -B` and refactored `hooks/lifecycle.py` to pure Python standard library, eliminating `.venv`, `uv.lock`, and `__pycache__` writes inside `${PLUGIN_ROOT}`.
- **Cross-Process Transactional State (`SQLite WAL`)**: Replaced `state.json` read-modify-write with `${PLUGIN_DATA}/doc_clip.db` (`WAL` mode + `BEGIN IMMEDIATE` + `busy_timeout`), with automatic legacy JSON migration and `.bak` backup on corruption.
- **PDFium Thread Safety & Image Downscaling**: Serialized all `pypdfium2` native calls behind `_PDFIUM_LOCK` with explicit handle cleanup and downscaled embedded Office images via Pillow to WebP thumbnails.
- **UI Focus, Scroll & CLI Support**: Adopted root event delegation and toolbar-preserving list updates, preserved scroll positions, prevented stale search race overwrites, documented all `app_*` tools for CLI hosts, and added plain-text file listings to `open_doc_dock`.

## [0.2.0] - 2026-12-25

### Added
- Two-tier visual layout & page thumbnail preview, inline file rename, one-click **ZIP & Copy**, automatic bilingual UI (`zh-CN` / `en`), multi-file card collapse, and lifecycle detection hooks.

## [0.1.0] - 2026-12-25

### Added
- Initial Antigravity MCP App plugin with inline delivery card, Doc Dock history panel, native OS file clipboard, plain-text extraction, and opt-in auto-copy toggle.
