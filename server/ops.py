"""File operations: safe inline rename and atomic ZIP bundling + clipboard copy."""

from __future__ import annotations

import datetime as dt
import os
import re
import uuid
import zipfile
from pathlib import Path
from typing import Any

from clipboard import copy_files_to_clipboard, normalize_existing_paths
from extract import format_size, inspect_file


INVALID_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}
MAX_BUNDLES_KEPT = 30
MAX_ZIP_FILES = 100
MAX_ZIP_TOTAL_BYTES = 500 * 1024 * 1024  # 500 MiB uncompressed cap


def sanitize_filename(name: str) -> str:
    cleaned = INVALID_FILENAME_CHARS.sub("_", name.strip()).rstrip(". ")
    base = cleaned.split(".")[0].upper()
    if base in WINDOWS_RESERVED_NAMES:
        cleaned = f"_{cleaned}"
    return cleaned


def rename_document(path: str, new_name: str) -> dict[str, Any]:
    """Safely rename a file in its existing directory without overwriting other files."""
    src = Path(path).expanduser().resolve()
    if not src.exists() or not src.is_file():
        raise FileNotFoundError(f"File not found: {src}")

    raw = (new_name or "").strip()
    if not raw:
        raise ValueError("New file name cannot be empty.")
    if "/" in raw or "\\" in raw:
        raise ValueError("File name must not contain path separators.")
    if INVALID_FILENAME_CHARS.search(raw):
        raise ValueError('File name contains invalid characters (< > : " / \\ | ? *).')

    cleaned = raw.rstrip(". ")
    if not cleaned or cleaned in (".", ".."):
        raise ValueError("Invalid file name.")

    # Always preserve original extension unless user explicitly ended with it
    # (prevents `report.v2` on `a.docx` from losing `.docx`!).
    orig_ext = src.suffix
    if orig_ext:
        has_same_ext = (
            len(cleaned) > len(orig_ext)
            and cleaned.lower().endswith(orig_ext.lower())
        )
        if not has_same_ext:
            cleaned = f"{cleaned}{orig_ext}"

    # Check Windows reserved device names (e.g. CON.docx, NUL.txt)
    device_stem = cleaned.split(".")[0].upper()
    if device_stem in WINDOWS_RESERVED_NAMES:
        raise ValueError(f"'{device_stem}' is a reserved system device name.")

    dst = src.with_name(cleaned)
    if str(dst) == str(src):
        return {
            "oldPath": str(src),
            "newPath": str(dst),
            "file": inspect_file(str(dst), include_stats=True),
        }

    is_same_physical_file = False
    if dst.exists():
        try:
            is_same_physical_file = os.path.samefile(src, dst)
        except OSError:
            is_same_physical_file = False
        if not is_same_physical_file:
            raise FileExistsError(f"A file named '{dst.name}' already exists in this folder.")

    if is_same_physical_file:
        tmp = src.with_name(f".__rename_tmp_{uuid.uuid4().hex[:8]}_{cleaned}")
        src.rename(tmp)
        tmp.rename(dst)
    else:
        # Extra guard against race-condition overwrites on POSIX
        if os.name != "nt":
            try:
                os.link(src, dst)
                src.unlink()
            except OSError:
                if dst.exists():
                    raise FileExistsError(f"A file named '{dst.name}' already exists in this folder.")
                src.rename(dst)
        else:
            src.rename(dst)

    return {
        "oldPath": str(src),
        "newPath": str(dst),
        "file": inspect_file(str(dst), include_stats=True),
    }


def _prune_old_bundles(bundles_dir: Path) -> None:
    try:
        zips = sorted(
            bundles_dir.glob("*.zip"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for old in zips[MAX_BUNDLES_KEPT:]:
            try:
                old.unlink()
            except OSError:
                pass
    except OSError:
        pass


def _unique_arcname(src: Path, used_lower: set[str]) -> str:
    """Guarantee clean collision-free archive entry names (`a.docx`, `a (2).docx`, `a (3).docx`)."""
    candidate = src.name
    base_stem = re.sub(r" \(\d+\)$", "", src.stem)
    counter = 2
    while candidate.casefold() in used_lower:
        candidate = f"{base_stem} ({counter}){src.suffix}"
        counter += 1
    used_lower.add(candidate.casefold())
    return candidate


def package_zip_and_copy(
    paths: list[str],
    bundles_dir: str | Path,
    zip_name: str = "",
) -> dict[str, Any]:
    """Atomically create a ZIP bundle in bundles_dir and copy it to OS clipboard."""
    valid_paths = [Path(p) for p in normalize_existing_paths(paths, files_only=True)]
    if len(valid_paths) > MAX_ZIP_FILES:
        raise ValueError(f"Cannot bundle more than {MAX_ZIP_FILES} files at once.")

    total_bytes = sum(p.stat().st_size for p in valid_paths)
    if total_bytes > MAX_ZIP_TOTAL_BYTES:
        raise ValueError(
            f"Total uncompressed size ({format_size(total_bytes)}) exceeds {format_size(MAX_ZIP_TOTAL_BYTES)} limit."
        )

    out_dir = Path(bundles_dir).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)

    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    if zip_name.strip():
        base = sanitize_filename(zip_name)
        if not base.lower().endswith(".zip"):
            base = f"{base}.zip"
    elif len(valid_paths) == 1:
        base = f"{sanitize_filename(valid_paths[0].stem) or 'DocClip'}.zip"
    else:
        first_stem = sanitize_filename(valid_paths[0].stem)[:24] or "DocClip"
        base = f"{first_stem}_+{len(valid_paths) - 1}files_{stamp}.zip"

    zip_path = out_dir / base
    if zip_path.exists():
        zip_path = out_dir / f"{zip_path.stem}_{stamp}_{uuid.uuid4().hex[:4]}.zip"

    tmp_zip = out_dir / f".__tmp_{os.getpid()}_{uuid.uuid4().hex[:8]}.zip.part"
    used_lower: set[str] = set()
    try:
        with zipfile.ZipFile(tmp_zip, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for src in valid_paths:
                arc = _unique_arcname(src, used_lower)
                zf.write(src, arcname=arc)
        os.replace(tmp_zip, zip_path)
    finally:
        if tmp_zip.exists():
            try:
                tmp_zip.unlink()
            except OSError:
                pass

    copy_files_to_clipboard([str(zip_path)])
    _prune_old_bundles(out_dir)

    st = zip_path.stat()
    return {
        "ok": True,
        "zipPath": str(zip_path),
        "zipName": zip_path.name,
        "zipSizeBytes": st.st_size,
        "zipSizeHuman": format_size(st.st_size),
        "fileCount": len(valid_paths),
    }
