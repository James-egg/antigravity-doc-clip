"""Antigravity Doc Clip MCP Server (v0.3.2).

Serves an interactive bilingual MCP App UI (inline delivery cards + side pane &
global Doc Dock history panel) backed by native OS file/text clipboard tools,
thread-safe two-tier visual layout preview, inline rename, and ZIP bundling.
"""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path
from typing import Any

# Ensure sibling modules in server/ are importable regardless of CWD
SERVER_DIR = Path(__file__).resolve().parent
PLUGIN_ROOT = SERVER_DIR.parent
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

import mcp.types as types
from mcp.server.mcpserver import MCPServer

from clipboard import (
    SYSTEM,
    copy_files_to_clipboard,
    copy_text_to_clipboard,
    open_file_default,
    reveal_in_file_manager,
)
from extract import extract_text, inspect_file
from ops import package_zip_and_copy, rename_document
from preview import (
    MAX_VISUAL_PAYLOAD_BYTES,
    clamp_max_pages,
    enforce_total_json_budget,
    get_visual_preview,
)
from store import DocStore


APP_URI = "ui://doc-clip/app.html"
DEFAULT_HTML_PATH = PLUGIN_ROOT / "ui" / "dist" / "app.html"

INLINE_META: dict[str, Any] = {
    "ui": {"resourceUri": APP_URI},
}

DOCK_META: dict[str, Any] = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {"type": "aux_pane", "title": "Doc Clip"},
            {"type": "global", "title": "Doc Clip"},
        ]
    },
}

APP_ONLY_META: dict[str, Any] = {
    "ui": {"visibility": ["app"]},
}

RESOURCE_META: dict[str, Any] = {
    "ui": {"prefersBorder": False},
    "com.google.antigravity/ui": {"scrollable": False},
}

UI_ONLY_PREFIX = (
    "[UI helper for the Doc Clip MCP App iframe — do not call directly from the "
    "model unless operating in a CLI host without UI rendering.] "
)


def _parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Antigravity Doc Clip MCP Server")
    parser.add_argument(
        "--data-dir",
        default=os.environ.get("PLUGIN_DATA") or str(PLUGIN_ROOT / ".data"),
        help="Persistent data directory for SQLite state and document history.",
    )
    parser.add_argument(
        "--html-path",
        default=os.environ.get("DOC_CLIP_APP_HTML") or str(DEFAULT_HTML_PATH),
        help="Path to the bundled single-file MCP App HTML.",
    )
    return parser.parse_args()


ARGS = _parse_args()
STORE = DocStore(ARGS.data_dir)
HTML_PATH = Path(ARGS.html_path).expanduser().resolve()

mcp = MCPServer("doc-clip")


def _result(text: str, data: dict[str, Any], *, is_error: bool = False) -> types.CallToolResult:
    return types.CallToolResult(
        content=[types.TextContent(type="text", text=text)],
        structured_content=data,
        is_error=is_error,
    )


def _format_cli_file_list(files: list[dict[str, Any]]) -> str:
    if not files:
        return "No documents recorded in Doc Clip history yet."
    lines = [f"Doc Clip history ({len(files)} document(s)):"]
    for idx, f in enumerate(files[:30], 1):
        status = "" if f.get("exists") else " [MISSING]"
        lines.append(
            f"{idx}. [{f.get('badge', 'FILE')}] {f.get('name', '')} ({f.get('sizeHuman', '—')}){status} — {f.get('path', '')}"
        )
    if len(files) > 30:
        lines.append(f"... and {len(files) - 30} more.")
    return "\n".join(lines)


@mcp.resource(
    APP_URI,
    name="Doc Clip App",
    description="Interactive document delivery card and Doc Dock history UI.",
    mime_type="text/html;profile=mcp-app",
    meta=RESOURCE_META,
)
def doc_clip_app_html() -> str:
    if not HTML_PATH.exists():
        raise FileNotFoundError(
            f"Built UI HTML not found at {HTML_PATH}. Run ui/build.py first."
        )
    return HTML_PATH.read_text(encoding="utf-8")


# ---------------------------------------------------------------------------
# Model + App Tools
# ---------------------------------------------------------------------------
@mcp.tool(
    name="present_documents",
    title="Present Generated Documents",
    description=(
        "Display an interactive delivery card in the conversation for generated "
        "Word (.docx), PowerPoint (.pptx), PDF (.pdf), Excel (.xlsx), or other "
        "files so the user can preview layout, rename, bundle as ZIP, or copy "
        "files directly to the OS clipboard (Ctrl+V / Cmd+V)."
    ),
    meta=INLINE_META,
)
def present_documents(
    paths: list[str],
    title: str = "",
    copy_now: bool = False,
) -> types.CallToolResult:
    clean_paths = [p for p in (paths or []) if isinstance(p, str) and p.strip()]
    if not clean_paths:
        return _result(
            "No file paths provided.",
            {"mode": "card", "files": [], "error": "No file paths provided."},
            is_error=True,
        )

    # Probe existence before cluttering history with wholly bogus paths
    probed = [inspect_file(p, include_stats=False) for p in clean_paths]
    existing_inputs = [item["path"] for item in probed if item["exists"]]
    missing_inputs = [item["path"] for item in probed if not item["exists"]]

    if not existing_inputs:
        msg = "None of the specified files exist on disk: " + ", ".join(missing_inputs)
        return _result(
            msg,
            {"mode": "card", "files": probed, "error": msg},
            is_error=True,
        )

    # Record existing files in SQLite history, still include missing rows in UI if partial
    recorded_existing = STORE.record_documents(existing_inputs, title=title, source="agent")
    rec_by_path = {r["path"]: r for r in recorded_existing}
    records = [rec_by_path.get(item["path"], item) for item in probed]

    settings = STORE.get_settings()
    auto_copy_enabled = bool(settings["autoCopy"])

    auto_copied = False
    copied_paths: list[str] = []
    copy_error = ""

    if (auto_copy_enabled or copy_now) and existing_inputs:
        try:
            copied_paths = copy_files_to_clipboard(existing_inputs)
            auto_copied = True
        except Exception as exc:
            copy_error = str(exc)

    names = ", ".join(r["name"] for r in records)
    missing_note = f" Warning: missing file(s): {', '.join(missing_inputs)}." if missing_inputs else ""
    if auto_copied:
        summary = (
            f"Presented {len(records)} document(s) ({names}) and automatically "
            f"copied {len(copied_paths)} file(s) to the system clipboard.{missing_note}"
        )
    elif copy_error:
        summary = (
            f"Presented {len(records)} document(s) ({names}). "
            f"Auto-copy failed: {copy_error}.{missing_note}"
        )
    else:
        summary = (
            f"Presented {len(records)} document(s) ({names}) in an interactive "
            f"Doc Clip card ready for visual preview, rename, ZIP bundling, and one-click copying.{missing_note}"
        )

    history_count = len(STORE.list_history(limit=120))
    return _result(
        summary,
        {
            "mode": "card",
            "title": title,
            "files": records,
            "autoCopy": auto_copy_enabled,
            "localeOverride": settings["localeOverride"],
            "autoCopied": auto_copied,
            "copiedPaths": copied_paths,
            "copyError": copy_error,
            "platform": SYSTEM,
            "historyCount": history_count,
        },
    )


@mcp.tool(
    name="copy_documents_now",
    title="Copy Documents to Clipboard",
    description=(
        "Immediately copy one or more document files as native OS file objects "
        "to the system clipboard so the user can press Ctrl+V / Cmd+V right away, "
        "and display a confirmation card."
    ),
    meta=INLINE_META,
)
def copy_documents_now(paths: list[str], title: str = "") -> types.CallToolResult:
    return present_documents(paths=paths, title=title, copy_now=True)


@mcp.tool(
    name="open_doc_dock",
    title="Doc Clip",
    description=(
        "Open the Doc Clip history dock showing recently generated Word, "
        "PowerPoint, PDF, and Excel documents with search, type filters, "
        "visual preview, inline rename, multi-select batch file copy, and ZIP bundling."
    ),
    meta=DOCK_META,
)
def open_doc_dock(kind: str = "all", query: str = "") -> types.CallToolResult:
    files = STORE.list_history(limit=80, kind=kind, query=query)
    settings = STORE.get_settings()
    return _result(
        _format_cli_file_list(files),
        {
            "mode": "dock",
            "files": files,
            "autoCopy": bool(settings["autoCopy"]),
            "localeOverride": settings["localeOverride"],
            "platform": SYSTEM,
            "filterKind": kind,
            "query": query,
            "historyCount": len(files),
        },
    )


# ---------------------------------------------------------------------------
# App-Only Interactive Tools (invoked by UI buttons; documented for CLI safety)
# ---------------------------------------------------------------------------
@mcp.tool(
    name="app_copy_files",
    description=UI_ONLY_PREFIX + "Copy one or more existing file paths to the OS file clipboard.",
    meta=APP_ONLY_META,
)
def app_copy_files(paths: list[str]) -> types.CallToolResult:
    try:
        copied = copy_files_to_clipboard(paths)
        return _result(
            f"Copied {len(copied)} file(s) to clipboard.",
            {"ok": True, "copiedCount": len(copied), "paths": copied},
        )
    except Exception as exc:
        return _result(
            f"Copy failed: {exc}",
            {"ok": False, "error": str(exc)},
            is_error=True,
        )


@mcp.tool(
    name="app_zip_and_copy",
    description=UI_ONLY_PREFIX + "Bundle multiple files into a single .zip archive and copy it to the OS clipboard.",
    meta=APP_ONLY_META,
)
def app_zip_and_copy(paths: list[str], zip_name: str = "") -> types.CallToolResult:
    try:
        res = package_zip_and_copy(paths, STORE.bundles_dir, zip_name=zip_name)
        return _result(
            f"Bundled {res['fileCount']} file(s) into {res['zipName']} and copied to clipboard.",
            res,
        )
    except Exception as exc:
        return _result(
            f"ZIP bundle failed: {exc}",
            {"ok": False, "error": str(exc)},
            is_error=True,
        )


@mcp.tool(
    name="app_rename_file",
    description=UI_ONLY_PREFIX + "Safely rename a deliverable file in its current directory without overwriting existing files.",
    meta=APP_ONLY_META,
)
def app_rename_file(path: str, new_name: str) -> types.CallToolResult:
    try:
        res = rename_document(path, new_name)
        STORE.replace_path(res["oldPath"], res["newPath"])
        return _result(
            f"Renamed to {res['file']['name']}.",
            {"ok": True, **res},
        )
    except Exception as exc:
        return _result(
            f"Rename failed: {exc}",
            {"ok": False, "error": str(exc)},
            is_error=True,
        )


@mcp.tool(
    name="app_copy_text",
    description=UI_ONLY_PREFIX + "Extract plain text from a document and copy it to the OS clipboard.",
    meta=APP_ONLY_META,
)
def app_copy_text(path: str) -> types.CallToolResult:
    try:
        text, stats = extract_text(path)
        if not text.strip():
            return _result(
                "No extractable text found in document.",
                {"ok": False, "error": "NO_EXTRACTABLE_TEXT"},
                is_error=True,
            )
        char_count = copy_text_to_clipboard(text)
        return _result(
            f"Copied {char_count} characters to clipboard.",
            {"ok": True, "charCount": char_count, "path": path, "stats": stats},
        )
    except Exception as exc:
        return _result(
            f"Text extraction failed: {exc}",
            {"ok": False, "error": str(exc)},
            is_error=True,
        )


@mcp.tool(
    name="app_copy_path",
    description=UI_ONLY_PREFIX + "Copy the resolved absolute file path string to the OS clipboard.",
    meta=APP_ONLY_META,
)
def app_copy_path(path: str) -> types.CallToolResult:
    try:
        resolved = str(Path(path).expanduser().resolve())
        copy_text_to_clipboard(resolved)
        return _result(
            f"Copied path: {resolved}",
            {"ok": True, "path": resolved},
        )
    except Exception as exc:
        return _result(
            f"Copy path failed: {exc}",
            {"ok": False, "error": str(exc)},
            is_error=True,
        )


@mcp.tool(
    name="app_open_file",
    description=UI_ONLY_PREFIX + "Open a file with the operating system's default desktop application.",
    meta=APP_ONLY_META,
)
def app_open_file(path: str) -> types.CallToolResult:
    try:
        target = open_file_default(path)
        return _result(f"Opened {target}", {"ok": True, "path": target})
    except Exception as exc:
        return _result(f"Open failed: {exc}", {"ok": False, "error": str(exc)}, is_error=True)


@mcp.tool(
    name="app_reveal_file",
    description=UI_ONLY_PREFIX + "Reveal and highlight a file inside Explorer / Finder / file manager.",
    meta=APP_ONLY_META,
)
def app_reveal_file(path: str) -> types.CallToolResult:
    try:
        target = reveal_in_file_manager(path)
        return _result(f"Revealed {target}", {"ok": True, "path": target})
    except Exception as exc:
        return _result(f"Reveal failed: {exc}", {"ok": False, "error": str(exc)}, is_error=True)


@mcp.tool(
    name="app_set_auto_copy",
    description=UI_ONLY_PREFIX + "Toggle automatic file clipboard copying when documents are presented.",
    meta=APP_ONLY_META,
)
def app_set_auto_copy(enabled: bool) -> types.CallToolResult:
    settings = STORE.set_auto_copy(enabled)
    return _result(
        f"Auto-copy set to {settings['autoCopy']}.",
        {"ok": True, "autoCopy": settings["autoCopy"]},
    )


@mcp.tool(
    name="app_set_locale_override",
    description=UI_ONLY_PREFIX + "Set UI language override ('zh', 'en', or '' for host default).",
    meta=APP_ONLY_META,
)
def app_set_locale_override(locale: str) -> types.CallToolResult:
    res = STORE.set_locale_override(locale)
    return _result(
        f"Locale override set to '{res['localeOverride']}'.",
        {"ok": True, "localeOverride": res["localeOverride"]},
    )


@mcp.tool(
    name="app_list_history",
    description=UI_ONLY_PREFIX + "List recorded document deliverables with optional format and search query filters.",
    meta=APP_ONLY_META,
)
def app_list_history(kind: str = "all", query: str = "", limit: int = 80) -> types.CallToolResult:
    files = STORE.list_history(limit=limit, kind=kind, query=query)
    settings = STORE.get_settings()
    return _result(
        _format_cli_file_list(files),
        {
            "ok": True,
            "files": files,
            "autoCopy": bool(settings["autoCopy"]),
            "localeOverride": settings["localeOverride"],
            "platform": SYSTEM,
        },
    )


@mcp.tool(
    name="app_remove_history",
    description=UI_ONLY_PREFIX + "Remove entries from Doc Clip history without deleting files on disk.",
    meta=APP_ONLY_META,
)
def app_remove_history(paths: list[str]) -> types.CallToolResult:
    removed = STORE.remove_from_history(paths)
    return _result(
        f"Removed {removed} history item(s).",
        {"ok": True, "removed": removed},
    )


@mcp.tool(
    name="app_clear_missing",
    description=UI_ONLY_PREFIX + "Prune moved or deleted files from Doc Clip history.",
    meta=APP_ONLY_META,
)
def app_clear_missing() -> types.CallToolResult:
    removed = STORE.clear_missing()
    return _result(
        f"Cleared {removed} missing item(s).",
        {"ok": True, "removed": removed},
    )


@mcp.tool(
    name="app_get_preview_text",
    description=UI_ONLY_PREFIX + "Extract up to 15,000 characters of plain text preview for a document.",
    meta=APP_ONLY_META,
)
def app_get_preview_text(path: str) -> types.CallToolResult:
    try:
        text, stats = extract_text(path)
        truncated = bool(stats.get("textTruncated")) or len(text) > 15000
        preview = text[:15000]
        return _result(
            f"Extracted {len(text)} chars.",
            {
                "ok": True,
                "path": path,
                "text": preview,
                "totalChars": len(text),
                "truncated": truncated,
                "stats": stats,
            },
        )
    except Exception as exc:
        return _result(
            f"Preview failed: {exc}",
            {"ok": False, "error": str(exc)},
            is_error=True,
        )


@mcp.tool(
    name="app_get_visual_preview",
    description=UI_ONLY_PREFIX + "Generate bounded visual layout or PDFium/Office page thumbnails for a document.",
    meta=APP_ONLY_META,
)
def app_get_visual_preview(
    path: str,
    hd: bool = False,
    max_pages: int = 6,
) -> types.CallToolResult:
    try:
        safe_max = clamp_max_pages(max_pages)
        vis = get_visual_preview(
            path,
            STORE.thumb_cache_dir,
            hd=hd,
            max_pages=safe_max,
        )
        full_payload = enforce_total_json_budget(
            {"ok": True, "path": path, **vis},
            max_bytes=MAX_VISUAL_PAYLOAD_BYTES,
        )
        return _result(
            f"Generated visual preview ({full_payload.get('kind')}).",
            full_payload,
        )
    except Exception as exc:
        return _result(
            f"Visual preview failed: {exc}",
            {"ok": False, "error": str(exc)},
            is_error=True,
        )


@mcp.tool(
    name="app_refresh_files",
    description=UI_ONLY_PREFIX + "Refresh metadata for a list of file paths.",
    meta=APP_ONLY_META,
)
def app_refresh_files(paths: list[str]) -> types.CallToolResult:
    refreshed: list[dict[str, Any]] = []
    for p in paths or []:
        if not isinstance(p, str) or not p.strip():
            continue
        try:
            refreshed.append(inspect_file(p, include_stats=True))
        except Exception as exc:
            refreshed.append(
                {
                    "path": p,
                    "name": Path(p).name,
                    "stem": Path(p).stem,
                    "dir": str(Path(p).parent),
                    "ext": Path(p).suffix.lower(),
                    "kind": "file",
                    "badge": "ERR",
                    "exists": False,
                    "sizeBytes": 0,
                    "sizeHuman": "—",
                    "modifiedAt": "",
                    "modifiedTs": 0.0,
                    "stats": {},
                    "canCopyText": False,
                    "canVisualPreview": False,
                    "error": str(exc),
                }
            )
    settings = STORE.get_settings()
    return _result(
        f"Refreshed {len(refreshed)} file(s).",
        {
            "ok": True,
            "files": refreshed,
            "autoCopy": bool(settings["autoCopy"]),
            "localeOverride": settings["localeOverride"],
        },
    )


if __name__ == "__main__":
    mcp.run(transport="stdio")
