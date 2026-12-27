"""Cross-platform system clipboard & file explorer helpers (pure stdlib).

Primary focus: placing real files onto the OS clipboard (CF_HDROP on Windows,
NSPasteboard on macOS, text/uri-list & GNOME copied-files on Linux) so users
can immediately press Ctrl+V / Cmd+V in chat apps, email clients, or Desktop.
"""

from __future__ import annotations

import ctypes
import os
import platform
import shutil
import struct
import subprocess
import time
from ctypes import wintypes
from pathlib import Path
from typing import Iterable


SYSTEM = platform.system()


# ---------------------------------------------------------------------------
# Windows native Win32 clipboard (zero subprocess overhead, zero handle leak)
# ---------------------------------------------------------------------------
if SYSTEM == "Windows":
    CF_UNICODETEXT = 13
    CF_HDROP = 15
    GMEM_MOVEABLE = 0x0002
    GMEM_ZEROINIT = 0x0040
    GHND = GMEM_MOVEABLE | GMEM_ZEROINIT

    user32 = ctypes.WinDLL("user32", use_last_error=True)
    kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

    user32.OpenClipboard.argtypes = [wintypes.HWND]
    user32.OpenClipboard.restype = wintypes.BOOL
    user32.CloseClipboard.argtypes = []
    user32.CloseClipboard.restype = wintypes.BOOL
    user32.EmptyClipboard.argtypes = []
    user32.EmptyClipboard.restype = wintypes.BOOL
    user32.SetClipboardData.argtypes = [wintypes.UINT, wintypes.HANDLE]
    user32.SetClipboardData.restype = wintypes.HANDLE

    kernel32.GlobalAlloc.argtypes = [wintypes.UINT, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = wintypes.HGLOBAL
    kernel32.GlobalLock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalLock.restype = wintypes.LPVOID
    kernel32.GlobalUnlock.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalUnlock.restype = wintypes.BOOL
    kernel32.GlobalFree.argtypes = [wintypes.HGLOBAL]
    kernel32.GlobalFree.restype = wintypes.HGLOBAL

    def _win32_open_clipboard(retries: int = 10, delay: float = 0.035) -> None:
        for attempt in range(retries):
            if user32.OpenClipboard(None):
                return
            if attempt < retries - 1:
                time.sleep(delay)
        err = ctypes.get_last_error()
        raise OSError(f"Failed to open Windows clipboard (WinError {err}).")

    def _win32_set_clipboard_bytes(fmt: int, payload: bytes) -> None:
        h_global = kernel32.GlobalAlloc(GHND, len(payload))
        if not h_global:
            raise OSError(f"GlobalAlloc failed (WinError {ctypes.get_last_error()}).")
        transferred = False
        try:
            ptr = kernel32.GlobalLock(h_global)
            if not ptr:
                raise OSError(f"GlobalLock failed (WinError {ctypes.get_last_error()}).")
            try:
                ctypes.memmove(ptr, payload, len(payload))
            finally:
                kernel32.GlobalUnlock(h_global)

            _win32_open_clipboard()
            try:
                if not user32.EmptyClipboard():
                    raise OSError(f"EmptyClipboard failed (WinError {ctypes.get_last_error()}).")
                if not user32.SetClipboardData(fmt, h_global):
                    raise OSError(f"SetClipboardData failed (WinError {ctypes.get_last_error()}).")
                # Ownership of h_global now belongs to the OS clipboard.
                transferred = True
            finally:
                user32.CloseClipboard()
        finally:
            if not transferred:
                kernel32.GlobalFree(h_global)


def normalize_existing_paths(paths: Iterable[str], *, files_only: bool = True) -> list[str]:
    """Resolve and validate file paths, deduplicating by real filesystem identity."""
    resolved: list[str] = []
    seen_inodes: set[tuple[int, int]] = set()
    seen_paths: set[str] = set()
    for raw in paths:
        if not raw or not str(raw).strip():
            continue
        p = Path(raw).expanduser().resolve()
        if not p.exists():
            raise FileNotFoundError(f"File not found: {p}")
        if files_only and not p.is_file():
            raise ValueError(f"Expected a regular file, got directory or special path: {p}")
        st = p.stat()
        if st.st_ino:
            ikey = (st.st_dev, st.st_ino)
            if ikey in seen_inodes:
                continue
            seen_inodes.add(ikey)
        pkey = os.path.normcase(str(p))
        if pkey not in seen_paths:
            seen_paths.add(pkey)
            resolved.append(str(p))
    if not resolved:
        raise ValueError("No valid file paths provided.")
    return resolved


def _is_wayland_session() -> bool:
    return bool(
        os.environ.get("WAYLAND_DISPLAY")
        or os.environ.get("XDG_SESSION_TYPE", "").lower() == "wayland"
    )


def _linux_copy_bytes(data: bytes, mime_type: str | None = None) -> None:
    """Copy bytes on Linux with session-aware Wayland -> X11 fallback."""
    errors: list[str] = []
    candidates = ["wl-copy", "xclip"] if _is_wayland_session() else ["xclip", "wl-copy"]

    for tool in candidates:
        if not shutil.which(tool):
            continue
        cmd = (
            ["wl-copy", "--type", mime_type]
            if (tool == "wl-copy" and mime_type)
            else ["wl-copy"]
            if tool == "wl-copy"
            else ["xclip", "-selection", "clipboard", "-t", mime_type]
            if mime_type
            else ["xclip", "-selection", "clipboard"]
        )
        try:
            subprocess.run(
                cmd,
                input=data,
                check=True,
                timeout=6,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.PIPE,
            )
            return
        except Exception as exc:
            errors.append(f"{tool}: {exc}")

    if errors:
        raise RuntimeError("Linux clipboard command failed (" + "; ".join(errors) + ").")
    raise RuntimeError("Linux clipboard requires 'wl-copy' (Wayland) or 'xclip' (X11).")


def copy_files_to_clipboard(paths: Iterable[str]) -> list[str]:
    """Copy one or more real files to the OS clipboard (pasteable via Ctrl+V / Cmd+V)."""
    valid_paths = normalize_existing_paths(paths, files_only=True)

    if SYSTEM == "Windows":
        # DROPFILES struct: DWORD pFiles (20), POINT pt (8 bytes), BOOL fNC (4), BOOL fWide (4)
        header = struct.pack("<IiiII", 20, 0, 0, 0, 1)
        joined = ("\0".join(valid_paths) + "\0\0").encode("utf-16le")
        _win32_set_clipboard_bytes(CF_HDROP, header + joined)
        return valid_paths

    if SYSTEM == "Darwin":
        if len(valid_paths) == 1:
            escaped = valid_paths[0].replace("\\", "\\\\").replace('"', '\\"')
            script = f'set the clipboard to (POSIX file "{escaped}")'
            subprocess.run(["osascript", "-e", script], check=True, timeout=8)
        else:
            items = ", ".join(
                f'(current application\'s NSURL\'s fileURLWithPath:"'
                f'{p.replace(chr(92), chr(92)*2).replace(chr(34), chr(92)+chr(34))}")'
                for p in valid_paths
            )
            script = (
                'use framework "AppKit"\n'
                "set pb to current application's NSPasteboard's generalPasteboard()\n"
                "pb's clearContents()\n"
                f"set ok to pb's writeObjects:{{{items}}}\n"
                'if not (ok as boolean) then error "NSPasteboard writeObjects failed"\n'
            )
            subprocess.run(["osascript", "-e", script], check=True, timeout=8)
        return valid_paths

    # Linux (Wayland / X11)
    desktop = os.environ.get("XDG_CURRENT_DESKTOP", "").lower()
    uri_lines = [Path(p).as_uri() for p in valid_paths]
    if any(k in desktop for k in ("gnome", "unity", "cinnamon", "mate", "xfce")):
        gnome_payload = ("copy\n" + "\n".join(uri_lines)).encode("utf-8")
        try:
            _linux_copy_bytes(gnome_payload, mime_type="x-special/gnome-copied-files")
            return valid_paths
        except Exception:
            pass
    uris = "".join(u + "\r\n" for u in uri_lines).encode("utf-8")
    _linux_copy_bytes(uris, mime_type="text/uri-list")
    return valid_paths


def copy_text_to_clipboard(text: str) -> int:
    """Copy plain UTF-8 text to the OS clipboard. Returns character count."""
    if text is None:
        text = ""

    if SYSTEM == "Windows":
        normalized = text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")
        payload = (normalized + "\0").encode("utf-16le")
        _win32_set_clipboard_bytes(CF_UNICODETEXT, payload)
        return len(text)

    if SYSTEM == "Darwin":
        subprocess.run(["pbcopy"], input=text.encode("utf-8"), check=True, timeout=6)
        return len(text)

    _linux_copy_bytes(text.encode("utf-8"), mime_type=None)
    return len(text)


def open_file_default(path: str) -> str:
    """Open a file with the OS default application."""
    target = normalize_existing_paths([path], files_only=True)[0]
    if SYSTEM == "Windows":
        os.startfile(target)  # type: ignore[attr-defined]
    elif SYSTEM == "Darwin":
        subprocess.Popen(["open", target])
    else:
        subprocess.Popen(["xdg-open", target])
    return target


def reveal_in_file_manager(path: str) -> str:
    """Open the containing folder and highlight the target file."""
    target = normalize_existing_paths([path], files_only=True)[0]
    if SYSTEM == "Windows":
        subprocess.Popen(["explorer", f"/select,{os.path.normpath(target)}"])
    elif SYSTEM == "Darwin":
        subprocess.Popen(["open", "-R", target])
    else:
        subprocess.Popen(["xdg-open", str(Path(target).parent)])
    return target
