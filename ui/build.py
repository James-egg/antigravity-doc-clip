"""Build self-contained single-file MCP App HTML from template + ext-apps bundle.

Usage:
  python ui/build.py           # Build ui/dist/app.html
  python ui/build.py --check   # Verify ui/dist/app.html is byte-for-byte up to date (for CI)
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path


UI_DIR = Path(__file__).resolve().parent
PLUGIN_ROOT = UI_DIR.parent
MANIFEST_PATH = PLUGIN_ROOT / "plugin.json"
TEMPLATE_PATH = UI_DIR / "src" / "template.html"
SDK_PATH = UI_DIR / "vendor" / "app-with-deps.js"
OUT_PATH = UI_DIR / "dist" / "app.html"

NEEDED_EXPORTS = {"App", "applyDocumentTheme", "applyHostStyleVariables"}


def read_manifest_version() -> str:
    data = json.loads(MANIFEST_PATH.read_text(encoding="utf-8"))
    return str(data.get("version") or "0.3.0")


def wrap_sdk_for_inline_module(raw_js: str) -> str:
    """Convert trailing ESM `export{...};` into an inline module destructuring."""
    m = re.search(r"export\s*\{([^}]+)\}\s*;?\s*$", raw_js)
    if not m:
        raise RuntimeError("Could not locate trailing ESM export block in app-with-deps.js")

    body = raw_js[: m.start()]
    pairs: list[str] = []
    for item in m.group(1).split(","):
        item = item.strip()
        if not item:
            continue
        if " as " in item:
            local_name, exported_name = [p.strip() for p in item.split(" as ", 1)]
        else:
            local_name = exported_name = item
        if exported_name in NEEDED_EXPORTS:
            pairs.append(f"{exported_name}: {local_name}")

    if len(pairs) != len(NEEDED_EXPORTS):
        raise RuntimeError(f"Expected exports {NEEDED_EXPORTS}, matched {pairs}")

    # Case-insensitive escape of any `</script` sequence inside bundled JS strings
    safe_body = re.sub(r"</script", r"<\/script", body, flags=re.IGNORECASE)
    return (
        "const { App, applyDocumentTheme, applyHostStyleVariables } = (() => {\n"
        f"{safe_body}\n"
        f"return {{ {', '.join(sorted(pairs))} }};\n"
        "})();"
    )


def render_bundle() -> str:
    template = TEMPLATE_PATH.read_text(encoding="utf-8")
    sdk_js = SDK_PATH.read_text(encoding="utf-8")
    inlined = wrap_sdk_for_inline_module(sdk_js)
    version = read_manifest_version()

    bundle_marker = "/*__MCP_EXT_APPS_BUNDLE__*/"
    version_marker = "/*__APP_VERSION__*/"
    if bundle_marker not in template:
        raise RuntimeError(f"Marker {bundle_marker} not found in {TEMPLATE_PATH}")
    if version_marker not in template:
        raise RuntimeError(f"Marker {version_marker} not found in {TEMPLATE_PATH}")

    html = template.replace(version_marker, version)
    html = html.replace(bundle_marker, inlined, 1)
    return html


def build() -> Path:
    html = render_bundle()
    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)
    OUT_PATH.write_text(html, encoding="utf-8", newline="\n")
    return OUT_PATH


def check() -> bool:
    if not OUT_PATH.exists():
        print(f"MISSING: {OUT_PATH}", file=sys.stderr)
        return False
    expected = render_bundle().replace("\r\n", "\n")
    actual = OUT_PATH.read_text(encoding="utf-8").replace("\r\n", "\n")
    if expected != actual:
        print(
            "OUT_OF_DATE: ui/dist/app.html does not match ui/src/template.html + plugin.json. Run `python ui/build.py`.",
            file=sys.stderr,
        )
        return False
    print(f"CHECK_OK: {OUT_PATH} is up to date ({len(actual):,} chars).")
    return True


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build or check Doc Clip single-file UI bundle.")
    parser.add_argument("--check", action="store_true", help="Verify ui/dist/app.html is up to date.")
    args = parser.parse_args()
    if args.check:
        sys.exit(0 if check() else 1)
    out = build()
    print(f"Built {out} ({out.stat().st_size:,} bytes)")
