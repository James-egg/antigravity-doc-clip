"""Automated regression & concurrency test suite for Antigravity Doc Clip (v0.3.2)."""

from __future__ import annotations

import asyncio
import concurrent.futures
import io
import json
import multiprocessing as mp
import os
import shutil
import stat
import subprocess
import sys
import time
import zipfile
from pathlib import Path

import openpyxl
import pytest
from docx import Document
from mcp import ClientSession, StdioServerParameters
from mcp.client.stdio import stdio_client
from PIL import Image
from pptx import Presentation
from pptx.util import Inches
from pypdf import PdfWriter


REPO_ROOT = Path(__file__).resolve().parent.parent
SERVER_DIR = REPO_ROOT / "server"
if str(SERVER_DIR) not in sys.path:
    sys.path.insert(0, str(SERVER_DIR))

from extract import extract_text
from ops import package_zip_and_copy, rename_document
from preview import MAX_VISUAL_PAYLOAD_BYTES, get_visual_preview, render_pdf_pages
from store import DocStore


def _make_sample_docx(path: Path, text: str = "Hello Doc Clip") -> Path:
    doc = Document()
    doc.add_heading("Sample Heading", level=1)
    doc.add_paragraph(text)
    tbl = doc.add_table(rows=2, cols=2)
    tbl.cell(0, 0).text = "Key"
    tbl.cell(0, 1).text = "Value"
    tbl.cell(1, 0).text = "Status"
    tbl.cell(1, 1).text = "OK"
    doc.save(str(path))
    return path


def _make_sample_pdf(path: Path, pages: int = 2) -> Path:
    writer = PdfWriter()
    for _ in range(pages):
        writer.add_blank_page(width=595, height=842)
    with path.open("wb") as fh:
        writer.write(fh)
    return path


def _worker_record_doc(args: tuple[str, str]) -> None:
    data_dir, file_path = args
    store = DocStore(data_dir)
    store.record_documents([file_path], title="Concurrent Worker")


# ---------------------------------------------------------------------------
# 1–2: Multi-Process SQLite WAL Store & Legacy JSON Migration
# ---------------------------------------------------------------------------
def test_24_process_concurrent_store_writes(tmp_path: Path) -> None:
    data_dir = tmp_path / "data"
    files_dir = tmp_path / "docs"
    files_dir.mkdir()
    targets = []
    for i in range(24):
        f = files_dir / f"doc_{i:02d}.txt"
        f.write_text(f"document {i}", encoding="utf-8")
        targets.append((str(data_dir), str(f)))

    ctx = mp.get_context("spawn")
    with ctx.Pool(processes=8) as pool:
        pool.map(_worker_record_doc, targets)

    store = DocStore(data_dir)
    history = store.list_history(limit=50)
    recorded_names = {item["name"] for item in history}
    assert len(recorded_names) == 24


def test_legacy_json_migration_and_corrupt_backup(tmp_path: Path) -> None:
    d1 = tmp_path / "valid_legacy"
    d1.mkdir()
    f1 = tmp_path / "migrated.txt"
    f1.write_text("hi", encoding="utf-8")
    (d1 / "state.json").write_text(
        json.dumps(
            {
                "autoCopy": True,
                "localeOverride": "en",
                "history": [{"path": str(f1), "title": "Old Doc", "deliveredAt": "2026-12-25T00:00:00Z"}, "bad_non_dict"],
            }
        ),
        encoding="utf-8",
    )
    s1 = DocStore(d1)
    assert s1.get_settings() == {"autoCopy": True, "localeOverride": "en"}
    assert len(s1.list_history()) == 1
    assert (d1 / "state.json.migrated.bak").exists()
    assert not (d1 / "state.json").exists()

    d2 = tmp_path / "corrupt_legacy"
    d2.mkdir()
    (d2 / "state.json").write_text("{corrupt json...", encoding="utf-8")
    s2 = DocStore(d2)
    assert s2.get_settings()["autoCopy"] is False
    assert len(list(d2.glob("state.json.corrupt.*.bak"))) == 1


# ---------------------------------------------------------------------------
# 3: Read-Only PLUGIN_ROOT Execution Test (Zero `.venv` / `uv.lock` / `.pyc`)
# ---------------------------------------------------------------------------
def _set_tree_readonly(root: Path, readonly: bool) -> None:
    for p in sorted(root.rglob("*"), reverse=True):
        mode = p.stat().st_mode
        if readonly:
            p.chmod(mode & ~(stat.S_IWUSR | stat.S_IWGRP | stat.S_IWOTH))
        else:
            p.chmod(mode | stat.S_IWUSR)
    mode = root.stat().st_mode
    if readonly:
        root.chmod(mode & ~(stat.S_IWUSR | stat.S_IWGRP | stat.S_IWOTH))
    else:
        root.chmod(mode | stat.S_IWUSR)


def test_readonly_plugin_root_no_writes(tmp_path: Path) -> None:
    ro_plugin = tmp_path / "ro_plugin"
    ro_plugin.mkdir()
    for name in ("plugin.json", "mcp_config.json", "hooks.json", "requirements.txt", "pyproject.toml", "server", "hooks", "ui"):
        src = REPO_ROOT / name
        dst = ro_plugin / name
        if src.is_dir():
            shutil.copytree(src, dst, ignore=shutil.ignore_patterns("__pycache__"))
        else:
            shutil.copy2(src, dst)

    before_entries = {str(p.relative_to(ro_plugin)) for p in ro_plugin.rglob("*")}
    data_dir = tmp_path / "writable_data"
    sample = _make_sample_docx(tmp_path / "readonly_check.docx")

    _set_tree_readonly(ro_plugin, True)
    try:
        env = dict(os.environ, PLUGIN_ROOT=str(ro_plugin), PLUGIN_DATA=str(data_dir))
        hook_proc = subprocess.run(
            ["uv", "run", "--no-project", "--python", "3.12", "python", "-B", "-X", "utf8", "hooks/lifecycle.py"],
            input=json.dumps(
                {
                    "hookEventName": "PostToolUse",
                    "conversationId": "ro_test",
                    "toolCall": {"name": "write_file", "args": {"Path": str(sample)}},
                }
            ).encode("utf-8"),
            cwd=str(ro_plugin),
            env=env,
            capture_output=True,
            check=True,
        )
        assert json.loads(hook_proc.stdout.decode("utf-8")) == {}

        async def _probe_mcp() -> None:
            params = StdioServerParameters(
                command="uv",
                args=[
                    "run",
                    "--no-project",
                    "--python",
                    "3.12",
                    "--with-requirements",
                    str(ro_plugin / "requirements.txt"),
                    "python",
                    "-B",
                    "-X",
                    "utf8",
                    str(ro_plugin / "server" / "main.py"),
                    "--data-dir",
                    str(data_dir),
                ],
            )
            async with stdio_client(params) as (read, write):
                async with ClientSession(read, write) as session:
                    await session.initialize()
                    tools = await session.list_tools()
                    assert len(tools.tools) == 18
                    for tool in tools.tools:
                        assert tool.description and len(tool.description.strip()) > 10
                    pres = await session.call_tool("present_documents", {"paths": [str(sample)]})
                    assert not pres.is_error
                    dock = await session.call_tool("open_doc_dock", {})
                    assert "readonly_check.docx" in dock.content[0].text

        asyncio.run(_probe_mcp())

        after_entries = {str(p.relative_to(ro_plugin)) for p in ro_plugin.rglob("*")}
        assert after_entries == before_entries
        assert not (ro_plugin / ".venv").exists()
    finally:
        _set_tree_readonly(ro_plugin, False)


# ---------------------------------------------------------------------------
# 4–6: Lifecycle Hook Regressions (including Forced GBK Console Encoding!)
# ---------------------------------------------------------------------------
def _run_hook(payload: dict, data_dir: Path, extra_env: dict[str, str] | None = None) -> dict:
    env = dict(os.environ, PLUGIN_ROOT=str(REPO_ROOT), PLUGIN_DATA=str(data_dir))
    if extra_env:
        env.update(extra_env)
    proc = subprocess.run(
        ["uv", "run", "--no-project", "--python", "3.12", "python", "-B", "hooks/lifecycle.py"],
        input=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        cwd=str(REPO_ROOT),
        env=env,
        capture_output=True,
        check=True,
    )
    return json.loads(proc.stdout.decode("utf-8"))


def test_hook_utf8_under_forced_gbk_console_encoding(tmp_path: Path) -> None:
    """Reproduce Chinese Windows CP936/GBK stdio environment without `-X utf8` or `PYTHONUTF8=1`."""
    data_dir = tmp_path / "gbk_data"
    doc = _make_sample_docx(tmp_path / "中文路径_GBK兼容验证.docx")
    gbk_env = {"PYTHONUTF8": "0", "PYTHONIOENCODING": "gbk"}

    _run_hook(
        {
            "hookEventName": "PostToolUse",
            "conversationId": "c_gbk",
            "lastUserInput": "生成中文报告",
            "toolCall": {"name": "write_file", "args": {"Path": str(doc)}},
        },
        data_dir,
        extra_env=gbk_env,
    )
    stop_out = _run_hook(
        {
            "hookEventName": "Stop",
            "conversationId": "c_gbk",
            "lastUserInput": "生成中文报告",
            "terminationReason": "NO_TOOL_CALL",
            "continuationActive": False,
            "fullyIdle": True,
        },
        data_dir,
        extra_env=gbk_env,
    )
    assert stop_out["decision"] == "continue"
    assert "中文路径_GBK兼容验证.docx" in stop_out["reason"]


def test_hook_ignores_readonly_mcp_tool_with_path(tmp_path: Path) -> None:
    data_dir = tmp_path / "data"
    doc = _make_sample_docx(tmp_path / "read_only_target.docx")

    _run_hook(
        {
            "hookEventName": "PostToolUse",
            "conversationId": "c1",
            "toolCall": {
                "name": "mcp_filesystem_read_text_file",
                "args": {"path": str(doc)},
            },
        },
        data_dir,
    )
    stop_res = _run_hook(
        {
            "hookEventName": "Stop",
            "conversationId": "c1",
            "terminationReason": "NO_TOOL_CALL",
            "continuationActive": False,
            "fullyIdle": True,
        },
        data_dir,
    )
    assert stop_res == {"decision": "stop"}
    assert len(DocStore(data_dir).list_history()) == 0


def test_hook_repeated_identical_prompt_and_fully_idle(tmp_path: Path) -> None:
    data_dir = tmp_path / "data"
    work = tmp_path / "work space"
    work.mkdir()
    doc = _make_sample_docx(work / "季度 报告.docx", text="v1")

    _run_hook(
        {
            "hookEventName": "PostToolUse",
            "conversationId": "c_repeat",
            "lastUserInput": "继续",
            "cwd": str(work),
            "toolCall": {
                "name": "run_command",
                "args": {"CommandLine": f'python build.py "{doc}"'},
            },
        },
        data_dir,
    )

    # Background task still active -> wait without consuming events
    idle_false = _run_hook(
        {
            "hookEventName": "Stop",
            "conversationId": "c_repeat",
            "lastUserInput": "继续",
            "terminationReason": "NO_TOOL_CALL",
            "continuationActive": False,
            "fullyIdle": False,
        },
        data_dir,
    )
    assert idle_false == {"decision": "stop"}

    # Now idle -> triggers continue
    stop1 = _run_hook(
        {
            "hookEventName": "Stop",
            "conversationId": "c_repeat",
            "lastUserInput": "继续",
            "terminationReason": "NO_TOOL_CALL",
            "continuationActive": False,
            "fullyIdle": True,
        },
        data_dir,
    )
    assert stop1["decision"] == "continue"
    assert "季度 报告.docx" in stop1["reason"]

    # Simulate MCP server `present_documents` writing to SQLite history (with narrow PostToolUse matcher!)
    DocStore(data_dir).record_documents([str(doc)], source="agent")

    stop1_end = _run_hook(
        {
            "hookEventName": "Stop",
            "conversationId": "c_repeat",
            "lastUserInput": "继续",
            "terminationReason": "NO_TOOL_CALL",
            "continuationActive": True,
            "fullyIdle": True,
        },
        data_dir,
    )
    assert stop1_end == {"decision": "stop"}

    # Turn 2: identical prompt "继续" + overwrite exact same file path
    time.sleep(0.05)
    _make_sample_docx(doc, text="v2 regenerated")
    _run_hook(
        {
            "hookEventName": "PostToolUse",
            "conversationId": "c_repeat",
            "lastUserInput": "继续",
            "cwd": str(work),
            "toolCall": {
                "name": "run_command",
                "args": {"CommandLine": f'python build.py "{doc}"'},
            },
        },
        data_dir,
    )
    stop2 = _run_hook(
        {
            "hookEventName": "Stop",
            "conversationId": "c_repeat",
            "lastUserInput": "继续",
            "terminationReason": "NO_TOOL_CALL",
            "continuationActive": False,
            "fullyIdle": True,
        },
        data_dir,
    )
    assert stop2["decision"] == "continue"


def test_hook_clears_turn_events_on_user_canceled_when_not_idle(tmp_path: Path) -> None:
    data_dir = tmp_path / "cancel_data"
    doc = _make_sample_docx(tmp_path / "canceled.docx")
    _run_hook(
        {
            "hookEventName": "PostToolUse",
            "conversationId": "c_cancel",
            "toolCall": {"name": "write_file", "args": {"Path": str(doc)}},
        },
        data_dir,
    )
    res = _run_hook(
        {
            "hookEventName": "Stop",
            "conversationId": "c_cancel",
            "terminationReason": "USER_CANCELED",
            "continuationActive": False,
            "fullyIdle": False,
        },
        data_dir,
    )
    assert res == {"decision": "stop"}
    # Next normal Stop with no new detections must stay quiet
    res2 = _run_hook(
        {
            "hookEventName": "Stop",
            "conversationId": "c_cancel",
            "terminationReason": "NO_TOOL_CALL",
            "continuationActive": False,
            "fullyIdle": True,
        },
        data_dir,
    )
    assert res2 == {"decision": "stop"}


# ---------------------------------------------------------------------------
# 8–10: PDFium Thread Lock & 750 KiB Total JSON Payload Budget (Images + Text + Tables)
# ---------------------------------------------------------------------------
def test_pdfium_multithreaded_concurrent_rendering(tmp_path: Path) -> None:
    pdfs = [_make_sample_pdf(tmp_path / f"p_{i}.pdf", pages=3) for i in range(4)]

    def _task(idx: int) -> int:
        res = render_pdf_pages(pdfs[idx % len(pdfs)], max_pages=3)
        return len(res["pages"])

    with concurrent.futures.ThreadPoolExecutor(max_workers=8) as pool:
        results = list(pool.map(_task, range(16)))

    assert results == [3] * 16


def test_large_embedded_png_in_pptx_stays_within_payload_budget(tmp_path: Path) -> None:
    rng_bytes = os.urandom(1800 * 1400 * 3)
    big_img = Image.frombytes("RGB", (1800, 1400), rng_bytes)
    png_buf = io.BytesIO()
    big_img.save(png_buf, format="PNG", compress_level=0)
    raw_png = png_buf.getvalue()
    assert len(raw_png) > 3 * 1024 * 1024

    img_file = tmp_path / "huge.png"
    img_file.write_bytes(raw_png)

    pptx_file = tmp_path / "heavy_deck.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(str(img_file), Inches(0.5), Inches(0.5), width=Inches(8))
    prs.save(str(pptx_file))

    vis = get_visual_preview(str(pptx_file), tmp_path / "cache", hd=False)
    serialized = json.dumps(vis, ensure_ascii=False).encode("utf-8")
    assert len(serialized) <= MAX_VISUAL_PAYLOAD_BYTES
    assert vis["slides"][0]["elements"][0]["type"] == "image"


def test_heavy_text_pptx_and_heavy_table_docx_stay_within_750kib_total_json(tmp_path: Path) -> None:
    """Reproduce exact text-heavy PPTX (60 shapes x 20 paras x 600 chars) and table-heavy DOCX (9 tables)."""
    # 1. Single-slide PPTX with 65 dense text boxes
    pptx_heavy = tmp_path / "text_heavy.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    chunk = "这是一段高密度中文与英文混合段落测试文本" * 30  # ~600 chars
    for i in range(65):
        tb = slide.shapes.add_textbox(Inches(0.2), Inches(0.2), Inches(8), Inches(1))
        tf = tb.text_frame
        tf.text = f"Box {i}: {chunk}"
        for _ in range(19):
            p = tf.add_paragraph()
            p.text = chunk
    prs.save(str(pptx_heavy))

    vis_ppt = get_visual_preview(str(pptx_heavy), tmp_path / "cache", hd=False)
    ppt_bytes = len(json.dumps(vis_ppt, ensure_ascii=False).encode("utf-8"))
    assert ppt_bytes <= MAX_VISUAL_PAYLOAD_BYTES
    assert vis_ppt["budgetTruncated"] is True

    # 2. DOCX with 9 dense 25x16 tables x 300 chars
    docx_heavy = tmp_path / "table_heavy.docx"
    doc = Document()
    cell_txt = "单元格长文本预算验证数据_" * 25  # ~325 chars
    for _ in range(9):
        tbl = doc.add_table(rows=25, cols=16)
        for row in tbl.rows:
            for cell in row.cells:
                cell.text = cell_txt
    doc.save(str(docx_heavy))

    vis_doc = get_visual_preview(str(docx_heavy), tmp_path / "cache", hd=False)
    doc_bytes = len(json.dumps(vis_doc, ensure_ascii=False).encode("utf-8"))
    assert doc_bytes <= MAX_VISUAL_PAYLOAD_BYTES
    assert vis_doc["budgetTruncated"] is True
    assert vis_doc["truncated"] is True


def test_tall_screenshot_png_and_high_entropy_single_page_pdf_within_750kib(tmp_path: Path) -> None:
    """Reproduce exact 920x10000 tall PNG (~27.6 MB) and 1200x1600 high-entropy 1-page PDF."""
    from preview import enforce_total_json_budget

    # 1. 920x10000 tall high-entropy PNG (~27.6 MB uncompressed)
    tall_png = tmp_path / "tall_920x10000.png"
    tall_img = Image.frombytes("RGB", (920, 10000), os.urandom(920 * 10000 * 3))
    tall_img.save(str(tall_png), format="PNG", compress_level=0)
    assert tall_png.stat().st_size > 25 * 1024 * 1024

    vis_png = get_visual_preview(str(tall_png), tmp_path / "cache")
    wrapped_png = enforce_total_json_budget(
        {"ok": True, "path": str(tall_png), **vis_png},
        max_bytes=MAX_VISUAL_PAYLOAD_BYTES,
    )
    png_json_bytes = len(json.dumps(wrapped_png, ensure_ascii=False).encode("utf-8"))
    assert png_json_bytes <= MAX_VISUAL_PAYLOAD_BYTES
    assert len(wrapped_png["pages"]) == 1
    assert wrapped_png["pages"][0]["dataUrl"].startswith("data:image/webp;base64,")

    # 2. Single-page 1200x1600 high-entropy PDF
    noisy_pdf = tmp_path / "high_entropy_single_page.pdf"
    pdf_img = Image.frombytes("RGB", (1200, 1600), os.urandom(1200 * 1600 * 3))
    pdf_img.save(str(noisy_pdf), format="PDF", resolution=72.0)
    assert noisy_pdf.stat().st_size > 1 * 1024 * 1024

    vis_pdf = get_visual_preview(str(noisy_pdf), tmp_path / "cache")
    wrapped_pdf = enforce_total_json_budget(
        {"ok": True, "path": str(noisy_pdf), **vis_pdf},
        max_bytes=MAX_VISUAL_PAYLOAD_BYTES,
    )
    pdf_json_bytes = len(json.dumps(wrapped_pdf, ensure_ascii=False).encode("utf-8"))
    assert pdf_json_bytes <= MAX_VISUAL_PAYLOAD_BYTES
    assert len(wrapped_pdf["pages"]) == 1
    assert wrapped_pdf["pages"][0]["dataUrl"].startswith("data:image/webp;base64,")


# ---------------------------------------------------------------------------
# 11–13: Rename, ZIP Collisions, Excel Bounds & Strict Plugin Validator
# ---------------------------------------------------------------------------
def test_rename_preserves_extension_on_dotted_stem_and_rejects_reserved(tmp_path: Path) -> None:
    f1 = _make_sample_docx(tmp_path / "draft.docx")
    res = rename_document(str(f1), "report.v2")
    assert res["file"]["name"] == "report.v2.docx"
    assert Path(res["newPath"]).exists()

    with pytest.raises(ValueError, match="reserved"):
        rename_document(res["newPath"], "CON")

    sibling = _make_sample_docx(tmp_path / "existing.docx")
    with pytest.raises(FileExistsError):
        rename_document(res["newPath"], sibling.name)


def test_zip_collision_free_arcnames_and_rejects_directories(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    import ops

    copied_holder: list[list[str]] = []
    monkeypatch.setattr(ops, "copy_files_to_clipboard", lambda paths: copied_holder.append(list(paths)) or list(paths))

    d1, d2, d3 = tmp_path / "d1", tmp_path / "d2", tmp_path / "d3"
    for d in (d1, d2, d3):
        d.mkdir()
    p1 = d1 / "a.docx"
    p2 = d2 / "a.docx"
    p3 = d3 / "a (2).docx"
    for p in (p1, p2, p3):
        p.write_text(f"from {p.parent.name}", encoding="utf-8")

    res = package_zip_and_copy([str(p1), str(p2), str(p3)], tmp_path / "bundles", zip_name="collision_test")
    with zipfile.ZipFile(res["zipPath"], "r") as zf:
        names = zf.namelist()
    assert set(names) == {"a.docx", "a (2).docx", "a (3).docx"}

    with pytest.raises(ValueError, match="regular file"):
        package_zip_and_copy([str(d1)], tmp_path / "bundles")


def test_xlsx_extraction_and_strict_plugin_validator(tmp_path: Path) -> None:
    xlsx = tmp_path / "book.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Metrics"
    ws.append(["Metric", "Value"])
    ws.append(["Status", "Ready"])
    wb.save(str(xlsx))

    txt, stats = extract_text(str(xlsx))
    assert "Status\tReady" in txt
    assert stats["sheets"] == 1

    proc = subprocess.run(
        [sys.executable, str(REPO_ROOT / "scripts" / "validate_plugin.py")],
        capture_output=True,
        text=True,
    )
    assert proc.returncode == 0, proc.stderr
