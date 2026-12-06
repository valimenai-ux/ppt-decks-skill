#!/usr/bin/env python3
"""Report whether this machine can build, render and activate, and what to do next.

Read-only. It installs nothing, changes no policy and opens no corporate file for
writing. Run it first on a new machine and again before corporate activation:

    python .claude/skills/ppt-decks/scripts/preflight.py

Exit code 0 means no blocking finding. The "Renderer plan" line says which
verification path this machine supports.
"""
from __future__ import annotations

import argparse
import importlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import zipfile

from deck_core import DEFAULT_TOKENS, DeckError, read_json, sha256
from render_slides import find_soffice

OK, WARN, FAIL = "OK", "WARN", "FAIL"
ALLOWING_POLICIES = {"remotesigned", "unrestricted", "bypass"}


def _powershell(command: str) -> str | None:
    """Run one inline command. Inline commands are not script files, so this
    works under any execution policy and changes nothing."""
    executable = shutil.which("powershell.exe") or shutil.which("pwsh.exe")
    if not executable:
        return None
    try:
        result = subprocess.run([executable, "-NoProfile", "-NonInteractive", "-Command", command],
                                capture_output=True, text=True, timeout=30, check=False)
    except (OSError, subprocess.TimeoutExpired):
        return None
    return result.stdout.strip() or None


def _powerpoint_registered() -> bool:
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application"):
            return True
    except (ImportError, OSError):
        return False


def _slide_size(path: Path) -> tuple[float, float] | None:
    with zipfile.ZipFile(path) as package:
        match = re.search(rb'<p:sldSz[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"', package.read("ppt/presentation.xml"))
    return (int(match[1]) / 914400, int(match[2]) / 914400) if match else None


def collect(tokens_path: Path | None = None, *, windows: bool | None = None) -> dict:
    windows = os.name == "nt" if windows is None else windows
    checks: list[dict] = []

    def add(name, status, detail, action=""):
        checks.append({"check": name, "status": status, "detail": detail, "action": action})

    # Python and virtual environment
    version = ".".join(map(str, sys.version_info[:3]))
    add("python", OK if sys.version_info >= (3, 10) else FAIL, f"{version} at {sys.executable}",
        "" if sys.version_info >= (3, 10) else "Install Python 3.10 or later (Microsoft Store Python is supported).")
    in_venv = sys.prefix != sys.base_prefix
    drive = Path(sys.prefix).drive.upper()
    if not in_venv:
        add("virtual environment", WARN, "Running outside a virtual environment",
            "Create the venv described in the README and run this with its python executable.")
    elif windows and drive != "C:":
        add("virtual environment", FAIL, f"{sys.prefix} is on {drive or 'an unknown drive'}",
            "Recreate the venv under %USERPROFILE%\\venvs\\ppt-decks on C:.")
    else:
        add("virtual environment", OK, sys.prefix)

    # Packages. python-pptx pulls binary wheels for lxml and Pillow.
    for module, needed in (("pptx", True), ("lxml", True), ("PIL", True), ("pypdfium2", False), ("pytest", False)):
        try:
            found = importlib.import_module(module)
            add(f"package {module}", OK, str(getattr(found, "__version__", "installed")))
        except ImportError:
            add(f"package {module}", FAIL if needed else WARN, "not importable",
                "Install requirements-dev.txt with the documented pip command." if needed else
                "Only needed for LibreOffice rendering." if module == "pypdfium2" else "Only needed to run the test suite.")

    # Renderers
    soffice = find_soffice()
    pdfium = any(c["check"] == "package pypdfium2" and c["status"] == OK for c in checks)
    add("LibreOffice", OK if soffice and pdfium else WARN,
        soffice or "not found (set SOFFICE_PATH if it is installed elsewhere)",
        "" if soffice and pdfium else "Optional. Without it, use PowerPoint automation or a manual export.")
    powerpoint_ready = False
    if windows:
        registered = _powerpoint_registered()
        policy = _powershell("Get-ExecutionPolicy")
        language = _powershell("$ExecutionContext.SessionState.LanguageMode")
        add("desktop PowerPoint", OK if registered else WARN, "registered for automation" if registered else "PowerPoint.Application is not registered",
            "" if registered else "Install or repair desktop PowerPoint, or use another renderer.")
        policy_ok = (policy or "").lower() in ALLOWING_POLICIES
        add("PowerShell execution policy", OK if policy_ok else WARN, policy or "PowerShell not found",
            "" if policy_ok else "The bundled render script cannot run under this policy. Do not change it yourself; "
                                 "use LibreOffice or the manual export path, or ask IT.")
        language_ok = (language or "").lower() == "fulllanguage"
        add("PowerShell language mode", OK if language_ok else WARN, language or "unknown",
            "" if language_ok else "Constrained language mode blocks COM automation; use LibreOffice or the manual export path.")
        powerpoint_ready = registered and policy_ok and language_ok
    plan = "powerpoint" if powerpoint_ready else "libreoffice" if soffice and pdfium else "manual"

    # Style gate and templates
    templates = {}
    try:
        tokens = read_json(tokens_path or DEFAULT_TOKENS)
        style = tokens["style"]
        approved = style.get("status") == "APPROVED" and not style.get("unresolved")
        add("style gate", OK if approved else WARN, f"{style.get('status')}; {len(style.get('unresolved', []))} unresolved topics",
            "" if approved else "Synthetic examples build now. Real data stays blocked until Step 5 passes.")
        for ratio, variable in style["template_env"].items():
            value = os.environ.get(variable)
            entry = templates[ratio] = {"variable": variable, "path": value, "sha256": None, "approved": False}
            if not value:
                add(f"template {ratio}", WARN, f"{variable} is not set",
                    "Set it to the approved master for this ratio. 4:3 alone is a valid activation; 16:9 then stays blocked.")
                continue
            path = Path(value).expanduser()
            if not path.is_file():
                add(f"template {ratio}", FAIL, f"{variable} points to a missing file", "Correct the path.")
                continue
            if path.suffix.lower() != ".pptx":
                add(f"template {ratio}", FAIL, f"{path.suffix or 'no extension'} is not a .pptx presentation",
                    "Open it in PowerPoint and use File > Save As > PowerPoint Presentation (.pptx), outside this repository.")
                continue
            try:
                size = _slide_size(path)
            except (OSError, KeyError, zipfile.BadZipFile):
                size = None
            grid = tokens["ratios"][ratio]
            if size is None or abs(size[0] - grid["width"]) > 0.002 or abs(size[1] - grid["height"]) > 0.002:
                add(f"template {ratio}", FAIL, f"slide size {size} does not match {grid['width']} x {grid['height']} in",
                    "Supply a master built at this ratio. Templates are never stretched.")
                continue
            entry["sha256"] = sha256(path)
            entry["approved"] = entry["sha256"] == (style.get("approved_template_sha256") or {}).get(ratio)
            add(f"template {ratio}", OK, f"size matches; sha256 {entry['sha256'][:12]}… "
                + ("matches the approved hash" if entry["approved"] else "is not yet recorded as approved"))
    except (DeckError, KeyError, TypeError) as exc:
        add("tokens", FAIL, str(exc), "Restore a valid assets/brand.json.")

    return {"platform": "windows" if windows else sys.platform, "renderer_plan": plan, "templates": templates,
            "checks": checks, "blocking": [c["check"] for c in checks if c["status"] == FAIL]}


PLANS = {
    "powerpoint": "Renderer plan: powerpoint. Use --renderer powerpoint.",
    "libreoffice": "Renderer plan: libreoffice. Use --renderer libreoffice. It does not prove PowerPoint fidelity; "
                   "open the final deck in PowerPoint before release.",
    "manual": "Renderer plan: manual. No automated renderer is usable. Build the deck, export every slide from PowerPoint "
              "by hand (File > Export > Change File Type > PNG > All Slides) and pass that folder with --rendered-dir.",
}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--tokens", type=Path)
    parser.add_argument("--json", action="store_true", help="Print machine-readable JSON only")
    args = parser.parse_args()
    report = collect(args.tokens)
    if args.json:
        print(json.dumps(report, indent=2))
    else:
        for check in report["checks"]:
            print(f"[{check['status']:4}] {check['check']}: {check['detail']}")
            if check["action"]:
                print(f"       -> {check['action']}")
        print()
        print(PLANS[report["renderer_plan"]])
        print("Blocking findings: " + (", ".join(report["blocking"]) or "none"))
    return 1 if report["blocking"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
