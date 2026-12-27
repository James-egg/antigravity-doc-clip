"""Cross-process transactional state & history store backed by SQLite (WAL).

Replaces raw JSON read-modify-write so concurrent MCP server sessions and
parallel lifecycle hooks never suffer lost updates or temp-file collisions.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import platform
import shutil
import sqlite3
import sys
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Iterator

from extract import inspect_file


MAX_HISTORY = 120
_DIR_CASE_CACHE: dict[str, bool] = {}


def _is_dir_case_insensitive(directory: Path) -> bool:
    """Detect whether a directory resides on a case-insensitive volume (handles case-sensitive APFS)."""
    if os.name == "nt":
        return True
    key = str(directory)
    if key in _DIR_CASE_CACHE:
        return _DIR_CASE_CACHE[key]
    res = False
    try:
        probe_name = directory.name
        swapped = probe_name.swapcase()
        if swapped != probe_name and directory.parent != directory:
            alt = directory.parent / swapped
            res = alt.exists() and os.path.samefile(directory, alt)
        else:
            for child in directory.iterdir():
                sw = child.name.swapcase()
                if sw != child.name:
                    alt = directory / sw
                    res = alt.exists() and os.path.samefile(child, alt)
                    break
    except OSError:
        res = False
    _DIR_CASE_CACHE[key] = res
    return res


def normalize_path_key(p: str) -> str:
    resolved_path = Path(p).expanduser().resolve()
    resolved = str(resolved_path)
    if _is_dir_case_insensitive(resolved_path.parent):
        return resolved.casefold()
    return resolved


def utc_now_iso() -> str:
    return dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds")


class DocStore:
    def __init__(self, data_dir: str | Path) -> None:
        self.data_dir = Path(data_dir).expanduser().resolve()
        self.data_dir.mkdir(parents=True, exist_ok=True)
        self.db_path = self.data_dir / "doc_clip.db"
        self.legacy_json_path = self.data_dir / "state.json"
        self.bundles_dir = self.data_dir / "bundles"
        self.thumb_cache_dir = self.data_dir / "thumb_cache"
        self._init_db()
        self._migrate_legacy_json_if_needed()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(
            str(self.db_path),
            timeout=20.0,
            isolation_level=None,  # Explicit transaction management
        )
        conn.row_factory = sqlite3.Row
        # Set busy_timeout FIRST before acquiring any lock (such as WAL initialization)
        conn.execute("PRAGMA busy_timeout=20000;")
        for attempt in range(8):
            try:
                conn.execute("PRAGMA journal_mode=WAL;")
                conn.execute("PRAGMA synchronous=NORMAL;")
                break
            except sqlite3.OperationalError as exc:
                if "locked" in str(exc).lower() and attempt < 7:
                    time.sleep(0.03 * (attempt + 1))
                    continue
                raise
        return conn

    @contextmanager
    def _tx(self, *, write: bool = False) -> Iterator[sqlite3.Connection]:
        conn = self._connect()
        try:
            if write:
                for attempt in range(8):
                    try:
                        conn.execute("BEGIN IMMEDIATE;")
                        break
                    except sqlite3.OperationalError as exc:
                        if "locked" in str(exc).lower() and attempt < 7:
                            time.sleep(0.03 * (attempt + 1))
                            continue
                        raise
            yield conn
            if write:
                conn.execute("COMMIT;")
        except Exception:
            if write and conn.in_transaction:
                try:
                    conn.execute("ROLLBACK;")
                except sqlite3.Error:
                    pass
            raise
        finally:
            conn.close()

    def _init_db(self) -> None:
        with self._tx(write=True) as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS settings (
                    key   TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                );
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS history (
                    path_key      TEXT PRIMARY KEY,
                    path          TEXT NOT NULL,
                    title         TEXT NOT NULL DEFAULT '',
                    delivered_at  TEXT NOT NULL,
                    delivered_ts  REAL NOT NULL,
                    source        TEXT NOT NULL DEFAULT 'agent',
                    file_mtime_ns INTEGER NOT NULL DEFAULT 0
                );
                """
            )
            # Ensure older v0.3.x tables gain `file_mtime_ns` seamlessly
            cols = {r["name"] for r in conn.execute("PRAGMA table_info(history)").fetchall()}
            if "file_mtime_ns" not in cols:
                conn.execute("ALTER TABLE history ADD COLUMN file_mtime_ns INTEGER NOT NULL DEFAULT 0;")
            conn.execute(
                """
                CREATE INDEX IF NOT EXISTS idx_history_delivered_ts
                ON history (delivered_ts DESC);
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS turn_meta (
                    conv_id       TEXT PRIMARY KEY,
                    turn_start_ts REAL NOT NULL,
                    updated_ts    REAL NOT NULL
                );
                """
            )
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS turn_events (
                    id            INTEGER PRIMARY KEY AUTOINCREMENT,
                    conv_id       TEXT NOT NULL,
                    kind          TEXT NOT NULL,
                    path_key      TEXT NOT NULL,
                    path          TEXT NOT NULL,
                    file_mtime_ns INTEGER NOT NULL,
                    created_ts    REAL NOT NULL
                );
                """
            )
            conn.execute(
                """
                CREATE INDEX IF NOT EXISTS idx_turn_events_conv
                ON turn_events (conv_id, kind);
                """
            )

    def _migrate_legacy_json_if_needed(self) -> None:
        if not self.legacy_json_path.exists():
            return
        try:
            raw_text = self.legacy_json_path.read_text(encoding="utf-8")
            raw = json.loads(raw_text)
            if not isinstance(raw, dict):
                raise ValueError("Legacy state.json root is not a JSON object.")
        except Exception as exc:
            corrupt_bak = self.data_dir / f"state.json.corrupt.{int(time.time())}.bak"
            try:
                shutil.move(str(self.legacy_json_path), str(corrupt_bak))
            except OSError:
                pass
            print(
                f"[doc-clip] Backed up corrupt legacy state.json to {corrupt_bak}: {exc}",
                file=sys.stderr,
            )
            return

        try:
            with self._tx(write=True) as conn:
                if "autoCopy" in raw:
                    conn.execute(
                        "INSERT OR IGNORE INTO settings(key, value) VALUES ('autoCopy', ?)",
                        ("1" if raw.get("autoCopy") else "0",),
                    )
                if raw.get("localeOverride"):
                    conn.execute(
                        "INSERT OR IGNORE INTO settings(key, value) VALUES ('localeOverride', ?)",
                        (str(raw["localeOverride"]).strip(),),
                    )
                entries = raw.get("history")
                if isinstance(entries, list):
                    base_ts = time.time()
                    for idx, item in enumerate(entries):
                        if not isinstance(item, dict):
                            continue
                        p = str(item.get("path") or "").strip()
                        if not p:
                            continue
                        resolved = str(Path(p).expanduser().resolve())
                        pkey = normalize_path_key(resolved)
                        delivered_at = str(item.get("deliveredAt") or utc_now_iso())
                        conn.execute(
                            """
                            INSERT OR IGNORE INTO history
                            (path_key, path, title, delivered_at, delivered_ts, source)
                            VALUES (?, ?, ?, ?, ?, ?)
                            """,
                            (
                                pkey,
                                resolved,
                                str(item.get("title") or ""),
                                delivered_at,
                                base_ts - idx * 0.001,
                                str(item.get("source") or "migrated"),
                            ),
                        )
            migrated_bak = self.data_dir / "state.json.migrated.bak"
            os.replace(self.legacy_json_path, migrated_bak)
        except Exception as exc:
            print(f"[doc-clip] Legacy migration warning: {exc}", file=sys.stderr)

    def get_settings(self) -> dict[str, Any]:
        with self._tx(write=False) as conn:
            rows = conn.execute("SELECT key, value FROM settings").fetchall()
        kv = {r["key"]: r["value"] for r in rows}
        return {
            "autoCopy": kv.get("autoCopy") == "1",
            "localeOverride": kv.get("localeOverride", ""),
        }

    def set_auto_copy(self, enabled: bool) -> dict[str, Any]:
        val = "1" if enabled else "0"
        with self._tx(write=True) as conn:
            conn.execute(
                """
                INSERT INTO settings(key, value) VALUES ('autoCopy', ?)
                ON CONFLICT(key) DO UPDATE SET value = excluded.value
                """,
                (val,),
            )
        return {"autoCopy": bool(enabled)}

    def set_locale_override(self, locale: str) -> dict[str, Any]:
        clean = (locale or "").strip()
        with self._tx(write=True) as conn:
            conn.execute(
                """
                INSERT INTO settings(key, value) VALUES ('localeOverride', ?)
                ON CONFLICT(key) DO UPDATE SET value = excluded.value
                """,
                (clean,),
            )
        return {"localeOverride": clean}

    def record_documents(
        self,
        paths: list[str],
        *,
        title: str = "",
        source: str = "agent",
    ) -> list[dict[str, Any]]:
        now_iso = utc_now_iso()
        base_ts = time.time()
        records: list[dict[str, Any]] = []
        for idx, p in enumerate(paths):
            info = inspect_file(p, include_stats=True)
            try:
                mtime_ns = Path(info["path"]).stat().st_mtime_ns if info["exists"] else 0
            except OSError:
                mtime_ns = 0
            info["deliveredAt"] = now_iso
            info["deliveredTs"] = base_ts + idx * 1e-4
            info["fileMtimeNs"] = mtime_ns
            info["title"] = title
            info["source"] = source
            records.append(info)

        with self._tx(write=True) as conn:
            for r in records:
                pkey = normalize_path_key(r["path"])
                conn.execute(
                    """
                    INSERT INTO history (path_key, path, title, delivered_at, delivered_ts, source, file_mtime_ns)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(path_key) DO UPDATE SET
                        path          = excluded.path,
                        title         = excluded.title,
                        delivered_at  = excluded.delivered_at,
                        delivered_ts  = excluded.delivered_ts,
                        source        = excluded.source,
                        file_mtime_ns = excluded.file_mtime_ns
                    """,
                    (
                        pkey,
                        r["path"],
                        r.get("title", ""),
                        r["deliveredAt"],
                        r["deliveredTs"],
                        r.get("source", "agent"),
                        int(r.get("fileMtimeNs", 0)),
                    ),
                )
            # Cap history table cleanly at MAX_HISTORY newest items
            conn.execute(
                """
                DELETE FROM history
                WHERE path_key NOT IN (
                    SELECT path_key FROM history
                    ORDER BY delivered_ts DESC
                    LIMIT ?
                )
                """,
                (MAX_HISTORY,),
            )

        return records

    def replace_path(self, old_path: str, new_path: str) -> None:
        old_k = normalize_path_key(old_path)
        new_resolved = str(Path(new_path).expanduser().resolve())
        new_k = normalize_path_key(new_resolved)
        now_iso = utc_now_iso()
        now_ts = time.time()

        with self._tx(write=True) as conn:
            row = conn.execute(
                "SELECT title, delivered_at, delivered_ts, source FROM history WHERE path_key = ?",
                (old_k,),
            ).fetchone()
            conn.execute("DELETE FROM history WHERE path_key IN (?, ?)", (old_k, new_k))
            if row is not None:
                conn.execute(
                    """
                    INSERT INTO history (path_key, path, title, delivered_at, delivered_ts, source)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (
                        new_k,
                        new_resolved,
                        row["title"],
                        row["delivered_at"],
                        row["delivered_ts"],
                        row["source"],
                    ),
                )
            else:
                conn.execute(
                    """
                    INSERT INTO history (path_key, path, title, delivered_at, delivered_ts, source)
                    VALUES (?, ?, '', ?, ?, 'rename')
                    """,
                    (new_k, new_resolved, now_iso, now_ts),
                )

    def list_history(self, limit: int = 50, kind: str = "all", query: str = "") -> list[dict[str, Any]]:
        safe_limit = max(1, min(int(limit or 50), MAX_HISTORY))
        with self._tx(write=False) as conn:
            rows = conn.execute(
                """
                SELECT path, title, delivered_at, delivered_ts, source
                FROM history
                ORDER BY delivered_ts DESC
                LIMIT ?
                """,
                (MAX_HISTORY,),
            ).fetchall()

        q = (query or "").strip().lower()
        k = (kind or "all").strip().lower()
        results: list[dict[str, Any]] = []
        for entry in rows:
            p = entry["path"]
            if not p:
                continue
            try:
                info = inspect_file(p, include_stats=False)
            except Exception:
                continue
            info["deliveredAt"] = entry["delivered_at"]
            info["deliveredTs"] = entry["delivered_ts"]
            info["title"] = entry["title"]
            info["source"] = entry["source"]
            if k != "all" and info["kind"] != k:
                continue
            if (
                q
                and q not in info["name"].lower()
                and q not in info["path"].lower()
                and q not in info["title"].lower()
            ):
                continue
            results.append(info)
            if len(results) >= safe_limit:
                break
        return results

    def remove_from_history(self, paths: list[str]) -> int:
        keys = [normalize_path_key(p) for p in paths if isinstance(p, str) and p.strip()]
        if not keys:
            return 0
        placeholders = ",".join("?" for _ in keys)
        with self._tx(write=True) as conn:
            cur = conn.execute(
                f"DELETE FROM history WHERE path_key IN ({placeholders})",
                keys,
            )
            return cur.rowcount

    def clear_missing(self) -> int:
        with self._tx(write=False) as conn:
            rows = conn.execute("SELECT path_key, path FROM history").fetchall()
        missing_keys = [
            r["path_key"]
            for r in rows
            if not r["path"] or not Path(r["path"]).exists()
        ]
        if not missing_keys:
            return 0
        placeholders = ",".join("?" for _ in missing_keys)
        with self._tx(write=True) as conn:
            cur = conn.execute(
                f"DELETE FROM history WHERE path_key IN ({placeholders})",
                missing_keys,
            )
            return cur.rowcount
