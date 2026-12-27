"""Document metadata inspection and bounded text extraction for Office/PDF files."""

from __future__ import annotations

import datetime as dt
import os
import platform
import shutil
from pathlib import Path
from typing import Any


DOC_TYPE_MAP: dict[str, tuple[str, str]] = {
    ".docx": ("word", "WORD"),
    ".doc": ("word", "WORD"),
    ".pptx": ("ppt", "PPT"),
    ".ppt": ("ppt", "PPT"),
    ".pdf": ("pdf", "PDF"),
    ".xlsx": ("excel", "EXCEL"),
    ".xlsm": ("excel", "EXCEL"),
    ".csv": ("excel", "CSV"),
    ".md": ("markdown", "MD"),
    ".txt": ("text", "TXT"),
    ".rtf": ("text", "RTF"),
    ".html": ("web", "HTML"),
    ".htm": ("web", "HTML"),
    ".json": ("code", "JSON"),
    ".zip": ("archive", "ZIP"),
    ".png": ("image", "PNG"),
    ".jpg": ("image", "JPG"),
    ".jpeg": ("image", "JPG"),
    ".webp": ("image", "WEBP"),
    ".svg": ("image", "SVG"),
}

TEXT_EXTENSIONS = {
    ".docx", ".pptx", ".pdf", ".xlsx", ".xlsm",
    ".md", ".txt", ".csv", ".json", ".html", ".htm",
}

VISUAL_PREVIEW_EXTENSIONS = {
    ".pdf", ".pptx", ".docx", ".xlsx", ".xlsm",
    ".png", ".jpg", ".jpeg", ".webp", ".svg",
}


def _can_visual_preview_ext(ext: str) -> bool:
    if ext in VISUAL_PREVIEW_EXTENSIONS:
        return True
    if ext in (".doc", ".ppt"):
        if shutil.which("soffice") or shutil.which("libreoffice"):
            return True
        if platform.system() == "Windows":
            try:
                import winreg

                prog = "Word.Application" if ext == ".doc" else "PowerPoint.Application"
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog):
                    return True
            except Exception:
                return False
    return False

MAX_EXTRACT_FILE_BYTES = 30 * 1024 * 1024   # 30 MiB hard cap for text extraction
MAX_INSPECT_STATS_BYTES = 20 * 1024 * 1024  # 20 MiB cap for inline card auto-stats
MAX_PDF_TEXT_PAGES = 40
MAX_XLSX_SHEETS = 10
MAX_XLSX_ROWS_PER_SHEET = 1500
MAX_XLSX_COLS_PER_ROW = 32
MAX_EXTRACTED_CHARS = 200_000


def format_size(num_bytes: int) -> str:
    size = float(max(0, num_bytes))
    for unit in ("B", "KB", "MB", "GB"):
        if size < 1024.0 or unit == "GB":
            return f"{int(size)} {unit}" if unit == "B" else f"{size:.1f} {unit}"
        size /= 1024.0
    return f"{num_bytes} B"


def _cap_text(text: str, stats: dict[str, Any]) -> tuple[str, dict[str, Any]]:
    if len(text) > MAX_EXTRACTED_CHARS:
        stats["textTruncated"] = True
        return text[:MAX_EXTRACTED_CHARS], stats
    return text, stats


def extract_text(path: str) -> tuple[str, dict[str, Any]]:
    """Extract readable plain text and locale-neutral structural stats with strict bounds."""
    p = Path(path).expanduser().resolve()
    if not p.exists() or not p.is_file():
        raise FileNotFoundError(f"File not found: {p}")

    st_size = p.stat().st_size
    if st_size > MAX_EXTRACT_FILE_BYTES:
        raise ValueError(
            f"File size ({format_size(st_size)}) exceeds text extraction limit ({format_size(MAX_EXTRACT_FILE_BYTES)})."
        )

    ext = p.suffix.lower()
    stats: dict[str, Any] = {}

    if ext == ".docx":
        from docx import Document  # type: ignore

        doc = Document(str(p))
        chunks: list[str] = []
        total_len = 0
        para_count = 0
        for para in doc.paragraphs:
            t = para.text.strip()
            if t:
                para_count += 1
                if total_len < MAX_EXTRACTED_CHARS:
                    chunks.append(t)
                    total_len += len(t) + 2
        table_count = len(doc.tables)
        for idx, table in enumerate(doc.tables, 1):
            if total_len >= MAX_EXTRACTED_CHARS:
                stats["textTruncated"] = True
                break
            rows_txt: list[str] = []
            for row in list(table.rows)[:500]:
                cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                if any(cells):
                    rows_txt.append("\t".join(cells))
            if rows_txt:
                block = f"[Table {idx}]\n" + "\n".join(rows_txt)
                chunks.append(block)
                total_len += len(block) + 2
        stats["paragraphs"] = para_count
        stats["tables"] = table_count
        return _cap_text("\n\n".join(chunks), stats)

    if ext == ".pptx":
        from pptx import Presentation  # type: ignore

        prs = Presentation(str(p))
        slide_blocks: list[str] = []
        total_len = 0
        for idx, slide in enumerate(prs.slides, 1):
            if total_len >= MAX_EXTRACTED_CHARS:
                stats["textTruncated"] = True
                break
            lines: list[str] = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    t = shape.text_frame.text.strip()
                    if t:
                        lines.append(t)
                if shape.has_table:
                    for row in list(shape.table.rows)[:200]:
                        cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                        if any(cells):
                            lines.append("\t".join(cells))
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes = slide.notes_slide.notes_text_frame.text.strip()
                if notes:
                    lines.append(f"[Notes] {notes}")
            if lines:
                block = f"--- Slide {idx} ---\n" + "\n".join(lines)
                slide_blocks.append(block)
                total_len += len(block) + 2
        stats["slides"] = len(prs.slides)
        return _cap_text("\n\n".join(slide_blocks), stats)

    if ext == ".pdf":
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(str(p))
        total_pages = len(reader.pages)
        stats["pages"] = total_pages
        pages_txt: list[str] = []
        total_len = 0
        for idx, page in enumerate(reader.pages[:MAX_PDF_TEXT_PAGES], 1):
            if total_len >= MAX_EXTRACTED_CHARS:
                stats["textTruncated"] = True
                break
            t = (page.extract_text() or "").strip()
            if t:
                block = f"--- Page {idx} ---\n{t}"
                pages_txt.append(block)
                total_len += len(block) + 2
        if total_pages > MAX_PDF_TEXT_PAGES:
            stats["textTruncated"] = True
        return _cap_text("\n\n".join(pages_txt), stats)

    if ext in (".xlsx", ".xlsm"):
        import openpyxl  # type: ignore

        wb = openpyxl.load_workbook(str(p), data_only=True, read_only=True)
        try:
            sheet_count = len(wb.sheetnames)
            stats["sheets"] = sheet_count
            sheet_blocks: list[str] = []
            total_len = 0
            for name in wb.sheetnames[:MAX_XLSX_SHEETS]:
                if total_len >= MAX_EXTRACTED_CHARS:
                    stats["textTruncated"] = True
                    break
                ws = wb[name]
                rows_txt: list[str] = []
                for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                    if r_idx >= MAX_XLSX_ROWS_PER_SHEET:
                        stats["textTruncated"] = True
                        break
                    vals = ["" if v is None else str(v) for v in list(row)[:MAX_XLSX_COLS_PER_ROW]]
                    if any(v.strip() for v in vals):
                        rows_txt.append("\t".join(vals))
                if rows_txt:
                    block = f"=== Sheet: {name} ===\n" + "\n".join(rows_txt)
                    sheet_blocks.append(block)
                    total_len += len(block) + 2
            if sheet_count > MAX_XLSX_SHEETS:
                stats["textTruncated"] = True
        finally:
            wb.close()
        return _cap_text("\n\n".join(sheet_blocks), stats)

    if ext in (".md", ".txt", ".csv", ".json", ".html", ".htm", ".xml", ".yaml", ".yml", ".py", ".js", ".ts"):
        with p.open("r", encoding="utf-8", errors="replace") as fh:
            text = fh.read(MAX_EXTRACTED_CHARS + 1)
        truncated = len(text) > MAX_EXTRACTED_CHARS
        if truncated:
            text = text[:MAX_EXTRACTED_CHARS]
            stats["textTruncated"] = True
        line_count = text.count("\n") + (1 if text else 0)
        stats["lines"] = line_count
        return text, stats

    return "", stats


def inspect_file(path: str, *, include_stats: bool = True) -> dict[str, Any]:
    """Return UI-ready metadata dictionary for a file path (locale-neutral stats)."""
    p = Path(path).expanduser().resolve()
    ext = p.suffix.lower()
    kind, badge = DOC_TYPE_MAP.get(ext, ("file", ext.lstrip(".").upper()[:6] or "FILE"))
    exists = p.exists() and p.is_file()

    info: dict[str, Any] = {
        "path": str(p),
        "name": p.name,
        "stem": p.stem,
        "dir": str(p.parent),
        "ext": ext,
        "kind": kind,
        "badge": badge,
        "exists": exists,
        "sizeBytes": 0,
        "sizeHuman": "—",
        "modifiedAt": "",
        "modifiedTs": 0.0,
        "stats": {},
        "canCopyText": ext in TEXT_EXTENSIONS,
        "canVisualPreview": _can_visual_preview_ext(ext),
        "preview": "",
    }

    if not exists:
        return info

    st = os.stat(p)
    info["sizeBytes"] = st.st_size
    info["sizeHuman"] = format_size(st.st_size)
    info["modifiedTs"] = st.st_mtime
    info["modifiedAt"] = dt.datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M")

    if include_stats and info["canCopyText"] and st.st_size <= MAX_INSPECT_STATS_BYTES:
        try:
            text, stats = extract_text(str(p))
            info["stats"] = stats
            snippet = " ".join(text[:2000].split())
            info["preview"] = snippet[:180] + ("…" if len(snippet) > 180 else "")
        except Exception:
            info["stats"] = {}

    return info
