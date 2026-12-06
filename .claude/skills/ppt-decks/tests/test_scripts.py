"""Setup, rendering guidance and acceptance-run behaviour that Step 5 depends on."""
import json
import subprocess
import sys
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches

import preflight
from deck_core import sha256
from render_slides import powershell_hint

SCRIPTS = Path(preflight.__file__).resolve().parent


@pytest.mark.parametrize("detail,expected", [
    ("File C:\\repo\\render_powerpoint.ps1 cannot be loaded because running scripts is disabled on this system.", "execution policy"),
    ("render_powerpoint.ps1 is not digitally signed. You cannot run this script on the current system.", "execution policy"),
    ("Retrieving the COM class factory for component with CLSID failed due to the following error: 80040154 Class not registered", "automation is unavailable"),
    ("Cannot create type. Only core types are supported in this language mode.", "automation is unavailable"),
])
def test_powershell_failures_name_the_next_step(detail, expected):
    hint = powershell_hint(detail)
    assert expected in hint and "--rendered-dir" in hint
    # The fix is never to weaken policy from inside the tool.
    assert "bypass the policy yourself" in hint or "blocked" in hint
    assert "-ExecutionPolicy" not in hint


def test_unrelated_render_failure_has_no_invented_hint():
    assert powershell_hint("PowerPoint could not open the file because it is corrupt") == ""


def test_preflight_reports_a_plan_without_changing_anything(monkeypatch):
    monkeypatch.setattr(preflight, "find_soffice", lambda: None)
    report = preflight.collect(windows=False)
    names = {check["check"]: check for check in report["checks"]}
    assert report["renderer_plan"] == "manual"
    assert names["package pptx"]["status"] == "OK"
    assert names["style gate"]["status"] == "WARN" and "PENDING CNB STYLE GUIDE" in names["style gate"]["detail"]
    assert names["template 4:3"]["status"] == "WARN" and names["template 16:9"]["status"] == "WARN"
    assert report["blocking"] == []
    monkeypatch.setattr(preflight, "find_soffice", lambda: "/synthetic/soffice")
    assert preflight.collect(windows=False)["renderer_plan"] == "libreoffice"


def test_preflight_windows_plan_follows_policy(monkeypatch):
    monkeypatch.setattr(preflight, "find_soffice", lambda: None)
    monkeypatch.setattr(preflight, "_powerpoint_registered", lambda: True)
    answers = {"Get-ExecutionPolicy": "Restricted", "$ExecutionContext.SessionState.LanguageMode": "FullLanguage"}
    monkeypatch.setattr(preflight, "_powershell", lambda command: answers[command])
    report = preflight.collect(windows=True)
    assert report["renderer_plan"] == "manual"
    policy = next(check for check in report["checks"] if check["check"] == "PowerShell execution policy")
    assert policy["status"] == "WARN" and "Do not change it yourself" in policy["action"]
    answers["Get-ExecutionPolicy"] = "RemoteSigned"
    assert preflight.collect(windows=True)["renderer_plan"] == "powerpoint"
    answers["$ExecutionContext.SessionState.LanguageMode"] = "ConstrainedLanguage"
    assert preflight.collect(windows=True)["renderer_plan"] == "manual"


def test_preflight_validates_configured_templates(monkeypatch, tmp_path):
    def template(name, width):
        deck = Presentation()
        deck.slide_width, deck.slide_height = Inches(width), Inches(7.5)
        path = tmp_path / name
        deck.save(path)
        return path
    good, wrong = template("synthetic-4x3.pptx", 10), template("synthetic-wide-as-4x3.pptx", 13.333)
    potx = tmp_path / "synthetic.potx"
    potx.write_bytes(good.read_bytes())
    monkeypatch.setenv("CNB_TEMPLATE_4_3", str(good))
    monkeypatch.setenv("CNB_TEMPLATE_16_9", str(potx))
    report = preflight.collect(windows=False)
    assert report["templates"]["4:3"]["sha256"] == sha256(good) and report["templates"]["4:3"]["approved"] is False
    assert report["blocking"] == ["template 16:9"]
    assert "Save As" in next(c["action"] for c in report["checks"] if c["check"] == "template 16:9")
    monkeypatch.setenv("CNB_TEMPLATE_16_9", str(wrong))  # a 16:9 file is fine for 16:9 ...
    assert preflight.collect(windows=False)["blocking"] == []
    monkeypatch.setenv("CNB_TEMPLATE_4_3", str(wrong))   # ... and rejected for 4:3
    assert preflight.collect(windows=False)["blocking"] == ["template 4:3"]


def test_preflight_cli_runs(tmp_path):
    result = subprocess.run([sys.executable, str(SCRIPTS / "preflight.py"), "--json"], capture_output=True, text=True, timeout=60)
    assert result.returncode == 0, result.stdout + result.stderr
    assert json.loads(result.stdout)["renderer_plan"] in ("libreoffice", "powerpoint", "manual")


def test_acceptance_run_refuses_to_pass_without_the_master(tmp_path):
    """With only a 4:3 master configured, 16:9 must not be reported as accepted."""
    command = [sys.executable, str(SCRIPTS / "build_examples.py"), "--require-template", "--output-dir", str(tmp_path)]
    result = subprocess.run(command, capture_output=True, text=True, timeout=60,
                            env={key: value for key, value in __import__("os").environ.items() if not key.startswith("CNB_TEMPLATE")})
    assert result.returncode == 1
    results = json.loads((tmp_path / "verification.json").read_text())
    assert len(results) == 6 and not any(item["passed"] for item in results)
    assert all("No template configured" in item["error"] for item in results)
    assert not list(tmp_path.glob("*.pptx"))
    only = subprocess.run(command + ["--ratios", "4:3"], capture_output=True, text=True, timeout=60,
                          env={key: value for key, value in __import__("os").environ.items() if not key.startswith("CNB_TEMPLATE")})
    assert only.returncode == 1 and len(json.loads((tmp_path / "verification.json").read_text())) == 3


def test_example_run_writes_portable_verification(tmp_path):
    """Structural pass over the real examples through the manual-export path (no renderer needed)."""
    from PIL import Image
    command = [sys.executable, str(SCRIPTS / "build_examples.py"), "--output-dir", str(tmp_path), "--rendered-root", str(tmp_path / "exported")]
    first = subprocess.run(command, capture_output=True, text=True, timeout=120)
    assert first.returncode == 1 and "Export its slides as PNG" in first.stdout
    for deck in sorted(tmp_path.glob("*.pptx")):
        size = (1920, 1080) if "16x9" in deck.stem else (1440, 1080)
        folder = tmp_path / "exported" / deck.stem
        folder.mkdir(parents=True)
        for index in range(1, len(Presentation(deck).slides) + 1):
            Image.new("RGB", size, "white").save(folder / f"Slide{index}.PNG")
    built = {deck.name: sha256(deck) for deck in tmp_path.glob("*.pptx")}
    second = subprocess.run(command, capture_output=True, text=True, timeout=120)
    assert second.returncode == 0, second.stdout + second.stderr
    # A hand export belongs to one exact file: the rerun must check it, not rebuild it.
    assert built == {deck.name: sha256(deck) for deck in tmp_path.glob("*.pptx")}
    text = (tmp_path / "verification.json").read_text()
    results = json.loads(text)
    assert [item["status"] for item in results] == ["PASSED_MANUAL_RENDER"] * 6
    assert str(tmp_path) not in text and results[0]["report"] == "margin-nim-4x3/report.json"
