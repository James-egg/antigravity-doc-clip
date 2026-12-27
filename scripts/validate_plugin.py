"""Strict manifest, hook, UI bundle, and locked-requirements validator for Doc Clip.

Runs in CI across Linux, Windows, and macOS (and delegates to `agy plugin validate --strict`
additionally whenever the Antigravity CLI is installed in PATH).
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
import sys
import tomllib
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parent.parent

ALLOWED_PLUGIN_KEYS = {
    "name",
    "displayName",
    "version",
    "description",
    "logo",
    "suggestedPrompts",
    "author",
    "homepage",
    "repository",
    "disabled",
}


def fail(msg: str) -> None:
    print(f"VALIDATION_ERROR: {msg}", file=sys.stderr)
    sys.exit(1)


def validate() -> None:
    # 1. plugin.json
    pjson_path = REPO_ROOT / "plugin.json"
    if not pjson_path.is_file():
        fail("Missing plugin.json")
    pjson = json.loads(pjson_path.read_text(encoding="utf-8"))
    unknown = set(pjson.keys()) - ALLOWED_PLUGIN_KEYS
    if unknown:
        fail(f"plugin.json contains unsupported top-level keys: {sorted(unknown)}")

    name = pjson.get("name", "")
    if not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", name):
        fail(f"Invalid plugin name '{name}' (must be lowercase kebab-case).")

    desc = pjson.get("description", "")
    if not (50 <= len(desc) <= 165):
        fail(f"plugin.json description length ({len(desc)}) should be 50..165 chars.")

    logo = pjson.get("logo", "")
    if not logo or logo.startswith(("http://", "https://", "/")) or not (REPO_ROOT / logo).is_file():
        fail(f"plugin.json logo '{logo}' must be an existing relative file.")

    prompts = pjson.get("suggestedPrompts", [])
    if not isinstance(prompts, list) or not (1 <= len(prompts) <= 3) or not all(isinstance(x, str) and x.strip() for x in prompts):
        fail("plugin.json suggestedPrompts must be 1..3 non-empty strings.")

    # 2. Version sync with pyproject.toml
    pyproject = tomllib.loads((REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    py_ver = pyproject.get("project", {}).get("version")
    if pjson.get("version") != py_ver:
        fail(f"Version mismatch: plugin.json ({pjson.get('version')}) != pyproject.toml ({py_ver})")

    # 3. mcp_config.json
    mcp_cfg = json.loads((REPO_ROOT / "mcp_config.json").read_text(encoding="utf-8"))
    servers = mcp_cfg.get("mcpServers")
    if not isinstance(servers, dict) or not servers:
        fail("mcp_config.json must define at least one server under mcpServers.")
    for sname, scfg in servers.items():
        args = scfg.get("args") or []
        for flag in ("--no-project", "--python", "-B", "-X", "utf8"):
            if flag not in args:
                fail(f"mcpServers.{sname}.args missing required flag '{flag}'")

    # 4. hooks.json
    hooks_cfg = json.loads((REPO_ROOT / "hooks.json").read_text(encoding="utf-8"))
    if not isinstance(hooks_cfg, dict) or not hooks_cfg:
        fail("hooks.json must be a non-empty JSON object.")
    for hname, hspec in hooks_cfg.items():
        for grouped_ev in ("PreToolUse", "PostToolUse"):
            if grouped_ev in hspec:
                for grp in hspec[grouped_ev]:
                    if "matcher" not in grp or not isinstance(grp.get("hooks"), list):
                        fail(f"{hname}.{grouped_ev} must use grouped {{matcher, hooks}} format.")
                    for handler in grp["hooks"]:
                        cmd = handler.get("command", "")
                        for req in ("--no-project", "--python", "-B", "-X utf8"):
                            if req not in cmd:
                                fail(f"{hname}.{grouped_ev} command missing '{req}': {cmd}")
        for flat_ev in ("SessionStart", "PreInvocation", "PostInvocation", "Stop"):
            if flat_ev in hspec:
                for handler in hspec[flat_ev]:
                    if "hooks" in handler:
                        fail(f"{hname}.{flat_ev} must be a flat list of handler objects.")
                    cmd = handler.get("command", "")
                    for req in ("--no-project", "--python", "-B", "-X utf8"):
                        if req not in cmd:
                            fail(f"{hname}.{flat_ev} command missing '{req}': {cmd}")

    # 5. requirements.txt must be exact pinned (`==`) versions matching `uv.lock`
    def _norm_reqs(text: str) -> list[str]:
        out = []
        for raw_ln in text.splitlines():
            s = raw_ln.strip()
            if not s or s.startswith("#"):
                continue
            out.append(s)
        return sorted(out)

    req_lines = _norm_reqs((REPO_ROOT / "requirements.txt").read_text(encoding="utf-8"))
    if len(req_lines) < 7:
        fail("requirements.txt has unexpectedly few dependencies.")
    for ln in req_lines:
        pkg_part = ln.split(";")[0].strip()
        if "==" not in pkg_part:
            fail(f"requirements.txt entry is not pinned with '==': {ln}")

    uv_bin = shutil.which("uv")
    if uv_bin and (REPO_ROOT / "uv.lock").is_file():
        exp = subprocess.run(
            [uv_bin, "export", "--frozen", "--no-dev", "--no-hashes", "--no-emit-project"],
            cwd=str(REPO_ROOT),
            capture_output=True,
            text=True,
        )
        if exp.returncode != 0:
            fail(f"`uv export --frozen` check failed: {exp.stderr or exp.stdout}")
        exported_lines = _norm_reqs(exp.stdout)
        if exported_lines != req_lines:
            fail(
                "requirements.txt drifted from uv.lock! Run: "
                "uv export --frozen --no-dev --no-hashes --no-emit-project -o requirements.txt"
            )

    # 6. rules & skills & UI bundle check
    if not (REPO_ROOT / "rules" / "AGENTS.md").is_file():
        fail("Missing rules/AGENTS.md")
    skill_md = REPO_ROOT / "skills" / "doc-clip" / "SKILL.md"
    if not skill_md.is_file() or not skill_md.read_text(encoding="utf-8").startswith("---"):
        fail("Missing or invalid skills/doc-clip/SKILL.md frontmatter")

    chk = subprocess.run(
        [sys.executable, str(REPO_ROOT / "ui" / "build.py"), "--check"],
        capture_output=True,
        text=True,
    )
    if chk.returncode != 0:
        fail(f"UI bundle check failed: {chk.stderr or chk.stdout}")

    # 7. Optional native `agy plugin validate --strict` if installed
    agy = shutil.which("agy")
    if agy:
        res = subprocess.run([agy, "plugin", "validate", "--strict", str(REPO_ROOT)], capture_output=True, text=True)
        if res.returncode != 0:
            fail(f"agy plugin validate --strict failed: {res.stderr or res.stdout}")

    print("PLUGIN_VALIDATION_OK")


if __name__ == "__main__":
    validate()
