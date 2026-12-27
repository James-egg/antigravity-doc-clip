"""Thread-safe, resource-bounded two-tier visual layout & page preview engine (v0.3.2).

Safety & reliability guarantees:
  - Global `_PDFIUM_LOCK` serializes all PDFium C calls across MCP worker threads
    and explicitly closes bitmap/page/document handles.
  - Strict input file size cap (40 MiB), clamped `max_pages` (1..12), embedded
    and standalone image downscaling (width + height + adaptive quality),
    decompression-bomb protection, and a hard 750 KiB total UTF-8 JSON payload
    budget across all preview types (including single-page tall screenshots,
    high-entropy single-page PDFs, text, tables, and outer tool wrapper fields).
  - Isolated child subprocess with 28 s watchdog timeout for Windows Office COM,
    and isolated temporary profile + output dir for LibreOffice.
  - Atomic cache writes + LRU cache pruning in `thumb_cache`.
"""

from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import platform
import shutil
import subprocess
import sys
import tempfile
import threading
import uuid
from pathlib import Path
from typing import Any

from extract import format_size


SYSTEM = platform.system()
_PDFIUM_LOCK = threading.Lock()

MAX_PREVIEW_FILE_BYTES = 40 * 1024 * 1024    # 40 MiB input file cap
MAX_SVG_BYTES = 256 * 1024                   # 256 KiB SVG raw cap
MAX_EMBEDDED_IMAGE_RAW_BYTES = 12 * 1024 * 1024
MAX_IMAGE_PIXELS = 36_000_000                # ~6000x6000 decompression bomb guard
MAX_VISUAL_PAYLOAD_BYTES = 750 * 1024        # Hard 768,000-byte total UTF-8 JSON cap (including outer tool wrapper)
OUTER_WRAPPER_RESERVE_BYTES = 4096           # Reserve 4 KiB for outer `ok`, `path`, and wrapper metadata
INTERNAL_BUDGET_BYTES = MAX_VISUAL_PAYLOAD_BYTES - OUTER_WRAPPER_RESERVE_BYTES
MAX_PAGES_LIMIT = 12
MAX_CACHE_ENTRIES = 40

OFFICE_COM_SUBPROCESS_SCRIPT = r"""
import sys
import pythoncom
import win32com.client

ext, src, out_pdf = sys.argv[1], sys.argv[2], sys.argv[3]
pythoncom.CoInitialize()
try:
    if ext in (".docx", ".doc"):
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        try:
            doc = word.Documents.Open(
                src,
                ConfirmConversions=False,
                ReadOnly=True,
                AddToRecentFiles=False,
            )
            try:
                doc.ExportAsFixedFormat(out_pdf, 17)
            finally:
                doc.Close(False)
        finally:
            word.Quit()
    elif ext in (".pptx", ".ppt"):
        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            pres = ppt.Presentations.Open(src, True, False, False)
            try:
                pres.SaveAs(out_pdf, 32)
            finally:
                pres.Close()
        finally:
            ppt.Quit()
finally:
    pythoncom.CoUninitialize()
"""


def clamp_max_pages(max_pages: int) -> int:
    try:
        val = int(max_pages)
    except (TypeError, ValueError):
        val = 6
    return max(1, min(val, MAX_PAGES_LIMIT))


def _has_office_hd_converter(ext: str) -> bool:
    if shutil.which("soffice") or shutil.which("libreoffice"):
        return True
    if SYSTEM == "Windows":
        try:
            import winreg

            prog_id = (
                "Word.Application"
                if ext in (".docx", ".doc")
                else "PowerPoint.Application"
                if ext in (".pptx", ".ppt")
                else ""
            )
            if not prog_id:
                return False
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id):
                return True
        except Exception:
            return False
    return False


def _pil_to_webp_data_url(
    img: Any,
    max_width: int = 920,
    max_height: int = 1600,
    quality: int = 82,
    max_url_bytes: int | None = None,
) -> tuple[str, int]:
    """Encode a PIL image to WebP data URL within both dimension and byte budgets."""
    from PIL import Image

    if img.width * img.height > MAX_IMAGE_PIXELS:
        raise ValueError("Image dimensions exceed safe pixel budget.")

    base_img = img if img.mode in ("RGB", "RGBA") else img.convert("RGB")
    target_cap = max_url_bytes or (INTERNAL_BUDGET_BYTES - 2048)

    # Progressive (max_w, max_h, webp_quality) ladder guarantees even high-entropy
    # noise or ultra-tall 920x10000 screenshots fit strictly inside `target_cap`.
    ladder = [
        (max_width, max_height, quality),
        (800, 1350, 72),
        (660, 1100, 60),
        (520, 880, 48),
        (380, 640, 38),
        (260, 440, 30),
        (180, 300, 24),
    ]

    last_url = ""
    for mw, mh, q in ladder:
        scale = min(1.0, mw / float(max(1, base_img.width)), mh / float(max(1, base_img.height)))
        if scale < 1.0:
            nw = max(1, int(base_img.width * scale))
            nh = max(1, int(base_img.height * scale))
            work = base_img.resize((nw, nh), Image.Resampling.LANCZOS)
        else:
            work = base_img

        buf = io.BytesIO()
        work.save(buf, format="WEBP", quality=q)
        b64 = base64.b64encode(buf.getvalue()).decode("ascii")
        last_url = f"data:image/webp;base64,{b64}"
        if len(last_url) <= target_cap:
            return last_url, len(last_url)

    raise ValueError("Single-page image preview exceeds safe 750 KiB payload budget.")


def _blob_to_preview_data_url(
    blob: bytes,
    max_width: int = 720,
    quality: int = 78,
    max_url_bytes: int | None = None,
) -> tuple[str, int] | None:
    """Downscale an embedded Office image blob into a compact WebP data URL."""
    if not blob or len(blob) > MAX_EMBEDDED_IMAGE_RAW_BYTES:
        return None
    from PIL import Image

    old_max = Image.MAX_IMAGE_PIXELS
    Image.MAX_IMAGE_PIXELS = MAX_IMAGE_PIXELS
    try:
        with Image.open(io.BytesIO(blob)) as im:
            return _pil_to_webp_data_url(
                im,
                max_width=max_width,
                max_height=1280,
                quality=quality,
                max_url_bytes=max_url_bytes,
            )
    except Exception:
        return None
    finally:
        Image.MAX_IMAGE_PIXELS = old_max


def render_pdf_pages(
    pdf_path: Path,
    *,
    max_pages: int = 6,
    scale: float = 1.45,
) -> dict[str, Any]:
    """Thread-safe PDFium rendering with explicit handle cleanup and first-page budget."""
    import pypdfium2 as pdfium  # type: ignore

    safe_max = clamp_max_pages(max_pages)
    pages: list[dict[str, Any]] = []
    used_bytes = 512
    page_budget_total = INTERNAL_BUDGET_BYTES - 1024
    budget_truncated = False

    with _PDFIUM_LOCK:
        doc = pdfium.PdfDocument(str(pdf_path))
        try:
            total = len(doc)
            count = min(total, safe_max)
            for idx in range(count):
                remaining = page_budget_total - used_bytes
                # Stop adding subsequent pages once remaining budget is tight
                if pages and remaining < 28_000:
                    budget_truncated = True
                    break

                page = doc[idx]
                bitmap = None
                try:
                    pw, ph = page.get_size()
                    eff_scale = scale
                    if max(pw, ph) * eff_scale > 1800:
                        eff_scale = max(0.3, 1800.0 / max(pw, ph))
                    bitmap = page.render(scale=eff_scale)
                    pil_img = bitmap.to_pil()
                    # For page 1, adaptive ladder guarantees it fits; for page 2+, pass remaining budget
                    per_page_cap = remaining - 256 if not pages else min(remaining - 256, 260_000)
                    if per_page_cap < 16_000 and pages:
                        budget_truncated = True
                        break
                    data_url, url_len = _pil_to_webp_data_url(
                        pil_img,
                        max_width=920,
                        max_height=1500,
                        quality=82,
                        max_url_bytes=max(16_000, per_page_cap),
                    )
                finally:
                    if bitmap is not None and hasattr(bitmap, "close"):
                        try:
                            bitmap.close()
                        except Exception:
                            pass
                    if hasattr(page, "close"):
                        try:
                            page.close()
                        except Exception:
                            pass

                if used_bytes + url_len + 128 > page_budget_total:
                    if pages:
                        budget_truncated = True
                        break
                used_bytes += url_len + 128
                pages.append(
                    {
                        "page": idx + 1,
                        "width": pil_img.width,
                        "height": pil_img.height,
                        "dataUrl": data_url,
                    }
                )
        finally:
            doc.close()

    return {
        "kind": "pages",
        "totalPages": total,
        "renderedPages": len(pages),
        "budgetTruncated": budget_truncated,
        "pages": pages,
        "isHd": True,
    }


def _json_utf8_len(obj: Any) -> int:
    return len(json.dumps(obj, ensure_ascii=False).encode("utf-8"))


def enforce_total_json_budget(
    payload: dict[str, Any],
    max_bytes: int = INTERNAL_BUDGET_BYTES,
) -> dict[str, Any]:
    """Guarantee the serialized preview dict never exceeds `max_bytes` UTF-8 JSON."""
    if _json_utf8_len(payload) <= max_bytes:
        return payload

    payload["budgetTruncated"] = True
    kind = payload.get("kind")

    if kind == "pages" and isinstance(payload.get("pages"), list):
        pages = payload["pages"]
        while len(pages) > 1 and _json_utf8_len(payload) > max_bytes:
            pages.pop()
        # If single remaining page still exceeds max_bytes, re-encode at tighter cap
        if len(pages) == 1 and _json_utf8_len(payload) > max_bytes:
            durl = str(pages[0].get("dataUrl") or "")
            reencoded = False
            if ";base64," in durl and not durl.startswith("data:image/svg"):
                try:
                    from PIL import Image

                    raw_b = base64.b64decode(durl.split(";base64,", 1)[1])
                    overhead = _json_utf8_len({**payload, "pages": [{**pages[0], "dataUrl": ""}]})
                    cap = max(8_000, max_bytes - overhead - 256)
                    with Image.open(io.BytesIO(raw_b)) as im:
                        new_url, _ = _pil_to_webp_data_url(im, max_width=520, max_height=880, quality=52, max_url_bytes=cap)
                    pages[0]["dataUrl"] = new_url
                    reencoded = _json_utf8_len(payload) <= max_bytes
                except Exception:
                    reencoded = False
            if not reencoded and _json_utf8_len(payload) > max_bytes:
                pages.clear()
        payload["renderedPages"] = len(pages)

    elif kind == "slides" and isinstance(payload.get("slides"), list):
        slides = payload["slides"]
        while slides and _json_utf8_len(payload) > max_bytes:
            if len(slides) > 1:
                slides.pop()
            else:
                elems = slides[0].get("elements") or []
                if elems:
                    elems.pop()
                else:
                    break
        payload["renderedSlides"] = len(slides)

    elif kind == "doc_blocks" and isinstance(payload.get("blocks"), list):
        payload["truncated"] = True
        blocks = payload["blocks"]
        while blocks and _json_utf8_len(payload) > max_bytes:
            if len(blocks) > 1:
                blocks.pop()
            else:
                b0 = blocks[0]
                if b0.get("type") == "table" and len(b0.get("rows") or []) > 1:
                    b0["rows"].pop()
                elif isinstance(b0.get("text"), str) and len(b0["text"]) > 200:
                    b0["text"] = b0["text"][: len(b0["text"]) // 2] + "…"
                else:
                    blocks.pop()

    elif kind == "sheets" and isinstance(payload.get("sheets"), list):
        sheets = payload["sheets"]
        while sheets and _json_utf8_len(payload) > max_bytes:
            if len(sheets) > 1:
                sheets.pop()
            else:
                rows = sheets[0].get("rows") or []
                if len(rows) > 1:
                    rows.pop()
                else:
                    break

    return payload


def _convert_office_to_pdf_hd(src: Path, out_pdf: Path) -> None:
    """Convert Office doc to PDF in an isolated subprocess with timeout protection."""
    ext = src.suffix.lower()
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if soffice:
        with tempfile.TemporaryDirectory(prefix="doc_clip_lo_") as lo_root:
            lo_profile = Path(lo_root) / "profile"
            lo_outdir = Path(lo_root) / "out"
            lo_profile.mkdir(parents=True, exist_ok=True)
            lo_outdir.mkdir(parents=True, exist_ok=True)
            profile_uri = lo_profile.resolve().as_uri()
            subprocess.run(
                [
                    soffice,
                    f"-env:UserInstallation={profile_uri}",
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(lo_outdir),
                    str(src),
                ],
                check=True,
                timeout=30,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
            )
            produced = lo_outdir / f"{src.stem}.pdf"
            if not produced.exists():
                pdfs = list(lo_outdir.glob("*.pdf"))
                if pdfs:
                    produced = pdfs[0]
            if not produced.exists():
                raise RuntimeError("LibreOffice conversion did not produce a PDF.")
            os.replace(produced, out_pdf)
        return

    if SYSTEM == "Windows":
        subprocess.run(
            [sys.executable, "-c", OFFICE_COM_SUBPROCESS_SCRIPT, ext, str(src), str(out_pdf)],
            check=True,
            timeout=28,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
        )
        if not out_pdf.exists():
            raise RuntimeError("Office COM conversion did not produce a PDF.")
        return

    raise RuntimeError("No local Microsoft Office or LibreOffice converter available.")


def _prune_thumb_cache(cache_dir: Path) -> None:
    try:
        items = sorted(
            cache_dir.glob("*.json"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for stale in items[MAX_CACHE_ENTRIES:]:
            try:
                stale.unlink()
            except OSError:
                pass
    except OSError:
        pass


def _render_office_hd_cached(
    src: Path,
    cache_dir: Path,
    *,
    max_pages: int = 6,
) -> dict[str, Any]:
    safe_max = clamp_max_pages(max_pages)
    cache_dir.mkdir(parents=True, exist_ok=True)
    st = src.stat()
    digest = hashlib.sha256(
        f"{src}|{st.st_mtime_ns}|{st.st_size}|{safe_max}".encode("utf-8")
    ).hexdigest()[:20]
    cache_json = cache_dir / f"{digest}.json"
    if cache_json.exists():
        try:
            os.utime(cache_json, None)
            return json.loads(cache_json.read_text(encoding="utf-8"))
        except Exception:
            pass

    unique_tag = f"{digest}_{os.getpid()}_{uuid.uuid4().hex[:6]}"
    tmp_pdf = cache_dir / f".__tmp_{unique_tag}.pdf"
    tmp_json = cache_dir / f".__tmp_{unique_tag}.json"
    try:
        _convert_office_to_pdf_hd(src, tmp_pdf)
        res = render_pdf_pages(tmp_pdf, max_pages=safe_max)
        tmp_json.write_text(json.dumps(res, ensure_ascii=False), encoding="utf-8")
        os.replace(tmp_json, cache_json)
        _prune_thumb_cache(cache_dir)
        return res
    finally:
        for f in (tmp_pdf, tmp_json):
            try:
                if f.exists():
                    f.unlink()
            except OSError:
                pass


def _extract_pptx_layout(src: Path, max_slides: int = 8) -> dict[str, Any]:
    from pptx import Presentation  # type: ignore
    from pptx.enum.shapes import MSO_SHAPE_TYPE  # type: ignore

    prs = Presentation(str(src))
    sw = float(prs.slide_width or 9144000)
    sh = float(prs.slide_height or 5143500)
    aspect = round(sw / sh, 4) if sh else 1.7778
    total = len(prs.slides)

    slides_out: list[dict[str, Any]] = []
    used_bytes = 512  # Wrapper JSON overhead reserve
    soft_limit = INTERNAL_BUDGET_BYTES - 2048
    budget_truncated = False

    for idx, slide in enumerate(list(prs.slides)[:max_slides], 1):
        if used_bytes >= soft_limit:
            budget_truncated = True
            break
        elements: list[dict[str, Any]] = []
        for shape in slide.shapes:
            if used_bytes >= soft_limit:
                budget_truncated = True
                break
            left = round(max(0.0, float(shape.left or 0) / sw * 100.0), 2)
            top = round(max(0.0, float(shape.top or 0) / sh * 100.0), 2)
            width = round(min(100.0, float(shape.width or 0) / sw * 100.0), 2)
            height = round(min(100.0, float(shape.height or 0) / sh * 100.0), 2)

            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                if used_bytes < soft_limit:
                    try:
                        converted = _blob_to_preview_data_url(shape.image.blob, max_width=720, quality=78)
                        if converted is not None:
                            data_url, _ = converted
                            elem = {
                                "type": "image",
                                "left": left,
                                "top": top,
                                "width": width,
                                "height": height,
                                "dataUrl": data_url,
                            }
                            elen = _json_utf8_len(elem) + 2
                            if used_bytes + elen <= soft_limit:
                                used_bytes += elen
                                elements.append(elem)
                            else:
                                budget_truncated = True
                    except Exception:
                        pass
                else:
                    budget_truncated = True
                continue

            if shape.has_table:
                rows_data: list[list[str]] = []
                for row in list(shape.table.rows)[:12]:
                    rows_data.append([c.text.strip()[:200] for c in list(row.cells)[:12]])
                elem = {
                    "type": "table",
                    "left": left,
                    "top": top,
                    "width": width,
                    "height": height,
                    "rows": rows_data,
                }
                elen = _json_utf8_len(elem) + 2
                if used_bytes + elen <= soft_limit:
                    used_bytes += elen
                    elements.append(elem)
                else:
                    budget_truncated = True
                    break
                continue

            if shape.has_text_frame:
                paras: list[dict[str, Any]] = []
                is_title = bool(
                    getattr(shape, "is_placeholder", False)
                    and shape.placeholder_format.idx == 0
                )
                for p in list(shape.text_frame.paragraphs)[:20]:
                    txt = p.text.strip()
                    if not txt:
                        continue
                    size_pt = 22 if is_title else 13
                    bold = is_title
                    for r in p.runs:
                        if r.font and r.font.size:
                            size_pt = round(r.font.size.pt, 1)
                            break
                    for r in p.runs:
                        if r.font and r.font.bold:
                            bold = True
                            break
                    paras.append({"text": txt[:600], "sizePt": size_pt, "bold": bold})
                if paras:
                    elem = {
                        "type": "text",
                        "isTitle": is_title,
                        "left": left,
                        "top": top,
                        "width": width,
                        "height": height,
                        "paragraphs": paras,
                    }
                    elen = _json_utf8_len(elem) + 2
                    if used_bytes + elen <= soft_limit:
                        used_bytes += elen
                        elements.append(elem)
                    else:
                        budget_truncated = True
                        break

        slides_out.append({"slide": idx, "elements": elements})
        used_bytes += 32

    return {
        "kind": "slides",
        "aspectRatio": aspect,
        "totalSlides": total,
        "renderedSlides": len(slides_out),
        "budgetTruncated": budget_truncated,
        "slides": slides_out,
        "canRenderHd": _has_office_hd_converter(".pptx"),
    }


def _extract_docx_layout(src: Path, max_blocks: int = 80) -> dict[str, Any]:
    from docx import Document  # type: ignore
    from docx.oxml.ns import qn  # type: ignore
    from docx.table import Table  # type: ignore
    from docx.text.paragraph import Paragraph  # type: ignore

    doc = Document(str(src))
    blocks: list[dict[str, Any]] = []
    decoded_images: dict[str, str | None] = {}
    used_bytes = 512
    soft_limit = INTERNAL_BUDGET_BYTES - 2048
    img_count = 0
    budget_truncated = False

    def _try_append_block(blk: dict[str, Any]) -> bool:
        nonlocal used_bytes, budget_truncated
        blen = _json_utf8_len(blk) + 2
        if used_bytes + blen > soft_limit:
            budget_truncated = True
            return False
        used_bytes += blen
        blocks.append(blk)
        return True

    def _get_rel_image(rel_id: str) -> str | None:
        nonlocal img_count, budget_truncated
        if rel_id in decoded_images:
            return decoded_images[rel_id]
        if img_count >= 12 or used_bytes >= soft_limit:
            budget_truncated = True
            decoded_images[rel_id] = None
            return None
        rel = doc.part.rels.get(rel_id)
        if not rel or "image" not in rel.reltype:
            decoded_images[rel_id] = None
            return None
        try:
            converted = _blob_to_preview_data_url(rel.target_part.blob, max_width=720, quality=78)
            if converted is None:
                decoded_images[rel_id] = None
                return None
            data_url, ulen = converted
            if used_bytes + ulen > soft_limit:
                budget_truncated = True
                decoded_images[rel_id] = None
                return None
            img_count += 1
            decoded_images[rel_id] = data_url
            return data_url
        except Exception:
            decoded_images[rel_id] = None
            return None

    for child in doc.element.body.iterchildren():
        if len(blocks) >= max_blocks or used_bytes >= soft_limit:
            budget_truncated = True
            break
        tag = child.tag.split("}")[-1]
        if tag == "p":
            para = Paragraph(child, doc)
            for blip in child.findall(".//" + qn("a:blip")):
                embed = blip.get(qn("r:embed"))
                if embed:
                    durl = _get_rel_image(embed)
                    if durl and not _try_append_block({"type": "image", "dataUrl": durl}):
                        break

            txt = para.text.strip()
            if not txt:
                continue
            style_name = (para.style.name if para.style else "").lower()
            level = 0
            if "heading 1" in style_name or style_name == "title":
                level = 1
            elif "heading 2" in style_name or style_name == "subtitle":
                level = 2
            elif "heading 3" in style_name:
                level = 3
            elif "heading" in style_name:
                level = 4
            is_list = "list" in style_name
            if not _try_append_block(
                {
                    "type": "heading" if level else ("list" if is_list else "paragraph"),
                    "level": level,
                    "text": txt[:2000],
                }
            ):
                break
        elif tag == "tbl":
            tbl = Table(child, doc)
            rows_data: list[list[str]] = []
            for row in list(tbl.rows)[:25]:
                rows_data.append([c.text.strip()[:300] for c in list(row.cells)[:16]])
            if rows_data and not _try_append_block({"type": "table", "rows": rows_data}):
                break

    return {
        "kind": "doc_blocks",
        "blocks": blocks,
        "truncated": len(blocks) >= max_blocks or budget_truncated,
        "budgetTruncated": budget_truncated,
        "canRenderHd": _has_office_hd_converter(".docx"),
    }


def _extract_xlsx_layout(src: Path, max_sheets: int = 6) -> dict[str, Any]:
    import openpyxl  # type: ignore

    wb = openpyxl.load_workbook(str(src), data_only=True, read_only=True)
    try:
        sheets_out: list[dict[str, Any]] = []
        for name in wb.sheetnames[:max_sheets]:
            ws = wb[name]
            rows_out: list[list[str]] = []
            for idx, row in enumerate(ws.iter_rows(values_only=True)):
                if idx >= 35:
                    break
                cells = ["" if v is None else str(v)[:250] for v in list(row)[:14]]
                if any(c.strip() for c in cells) or rows_out:
                    rows_out.append(cells)
            max_col = 0
            for r in rows_out:
                for c_idx, val in enumerate(r):
                    if val.strip():
                        max_col = max(max_col, c_idx + 1)
            trimmed = [r[: max(1, max_col)] for r in rows_out] if rows_out else []
            sheets_out.append({"name": name, "rows": trimmed})
        return {
            "kind": "sheets",
            "totalSheets": len(wb.sheetnames),
            "sheets": sheets_out,
        }
    finally:
        wb.close()


def get_visual_preview(
    path: str,
    cache_dir: str | Path,
    *,
    hd: bool = False,
    max_pages: int = 6,
) -> dict[str, Any]:
    """Generate thread-safe, payload-bounded visual preview for a document."""
    p = Path(path).expanduser().resolve()
    if not p.exists() or not p.is_file():
        raise FileNotFoundError(f"File not found: {p}")

    st_size = p.stat().st_size
    if st_size > MAX_PREVIEW_FILE_BYTES:
        raise ValueError(
            f"File size ({format_size(st_size)}) exceeds visual preview limit ({format_size(MAX_PREVIEW_FILE_BYTES)})."
        )

    ext = p.suffix.lower()
    safe_max = clamp_max_pages(max_pages)
    c_dir = Path(cache_dir).expanduser().resolve()

    if ext == ".pdf":
        return enforce_total_json_budget(render_pdf_pages(p, max_pages=safe_max))

    if ext in (".png", ".jpg", ".jpeg", ".webp"):
        from PIL import Image

        old_max = Image.MAX_IMAGE_PIXELS
        Image.MAX_IMAGE_PIXELS = MAX_IMAGE_PIXELS
        try:
            with Image.open(p) as im:
                orig_w, orig_h = im.width, im.height
                data_url, _ = _pil_to_webp_data_url(
                    im,
                    max_width=920,
                    max_height=1600,
                    quality=82,
                    max_url_bytes=INTERNAL_BUDGET_BYTES - 2048,
                )
                return enforce_total_json_budget(
                    {
                        "kind": "pages",
                        "totalPages": 1,
                        "renderedPages": 1,
                        "pages": [
                            {
                                "page": 1,
                                "width": orig_w,
                                "height": orig_h,
                                "dataUrl": data_url,
                            }
                        ],
                        "isHd": True,
                    }
                )
        finally:
            Image.MAX_IMAGE_PIXELS = old_max

    if ext == ".svg":
        if st_size > MAX_SVG_BYTES:
            raise ValueError(
                f"SVG size ({format_size(st_size)}) exceeds inline preview limit ({format_size(MAX_SVG_BYTES)})."
            )
        raw = p.read_bytes()
        b64 = base64.b64encode(raw).decode("ascii")
        return enforce_total_json_budget(
            {
                "kind": "pages",
                "totalPages": 1,
                "renderedPages": 1,
                "pages": [
                    {
                        "page": 1,
                        "width": 512,
                        "height": 512,
                        "dataUrl": f"data:image/svg+xml;base64,{b64}",
                    }
                ],
                "isHd": True,
            }
        )

    if ext == ".ppt":
        if not _has_office_hd_converter(".ppt"):
            raise ValueError(
                "Legacy binary .ppt preview requires Microsoft PowerPoint or LibreOffice installed locally."
            )
        return enforce_total_json_budget(_render_office_hd_cached(p, c_dir, max_pages=safe_max))

    if ext == ".doc":
        if not _has_office_hd_converter(".doc"):
            raise ValueError(
                "Legacy binary .doc preview requires Microsoft Word or LibreOffice installed locally."
            )
        return enforce_total_json_budget(_render_office_hd_cached(p, c_dir, max_pages=safe_max))

    if ext == ".pptx":
        if hd:
            return enforce_total_json_budget(_render_office_hd_cached(p, c_dir, max_pages=safe_max))
        return enforce_total_json_budget(_extract_pptx_layout(p, max_slides=min(max(safe_max, 8), MAX_PAGES_LIMIT)))

    if ext == ".docx":
        if hd:
            return enforce_total_json_budget(_render_office_hd_cached(p, c_dir, max_pages=safe_max))
        return enforce_total_json_budget(_extract_docx_layout(p))

    if ext in (".xlsx", ".xlsm"):
        return enforce_total_json_budget(_extract_xlsx_layout(p))

    raise ValueError(f"Visual layout preview is not supported for '{ext}' files.")
