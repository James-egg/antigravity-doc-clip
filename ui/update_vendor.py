"""Download and verify `@modelcontextprotocol/ext-apps` standalone browser bundle.

Updates `ui/vendor/app-with-deps.js` from the official npm registry tarball and
prints the SHA-256 digest for `THIRD_PARTY_NOTICES.md`.
"""

from __future__ import annotations

import argparse
import hashlib
import io
import tarfile
import urllib.request
from pathlib import Path


VENDOR_DIR = Path(__file__).resolve().parent / "vendor"
OUT_JS = VENDOR_DIR / "app-with-deps.js"


def update_vendor(version: str = "2.2.0") -> None:
    url = f"https://registry.npmjs.org/@modelcontextprotocol/ext-apps/-/ext-apps-{version}.tgz"
    print(f"Downloading {url} ...")
    with urllib.request.urlopen(url, timeout=30) as resp:
        tgz_bytes = resp.read()

    tgz_sha256 = hashlib.sha256(tgz_bytes).hexdigest()
    with tarfile.open(fileobj=io.BytesIO(tgz_bytes), mode="r:gz") as tf:
        member = tf.getmember("package/dist/src/app-with-deps.js")
        extracted = tf.extractfile(member)
        assert extracted is not None
        js_bytes = extracted.read()

    js_sha256 = hashlib.sha256(js_bytes).hexdigest()
    VENDOR_DIR.mkdir(parents=True, exist_ok=True)
    OUT_JS.write_bytes(js_bytes)
    print(f"Updated {OUT_JS} ({len(js_bytes):,} bytes)")
    print(f"Tarball SHA-256: {tgz_sha256}")
    print(f"Bundle  SHA-256: {js_sha256}")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--version", default="2.2.0")
    args = parser.parse_args()
    update_vendor(args.version)
