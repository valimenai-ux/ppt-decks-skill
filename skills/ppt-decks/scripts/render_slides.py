"""Render actual PowerPoint slides. No structural-only or synthetic-image fallback.

LibreOffice is an external optional dependency. PDFium is only imported for that
backend. Windows desktop PowerPoint can export PNGs using the bundled PowerShell
script, avoiding pywin32 and any administrator installation.
"""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import shutil
import subprocess
import tempfile


class RenderError(RuntimeError):
    """Rendering did not produce all requested slides."""


def find_soffice() -> str | None:
    explicit = os.environ.get("SOFFICE_PATH")
    candidates = [explicit, shutil.which("soffice"), shutil.which("libreoffice"),
                  "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
    for env_name in ("PROGRAMFILES", "PROGRAMFILES(X86)"):
        if os.environ.get(env_name):
            candidates.append(str(Path(os.environ[env_name]) / "LibreOffice/program/soffice.exe"))
    return next((str(Path(p)) for p in candidates if p and Path(p).is_file()), None)


def _run(args: list[str], timeout: int) -> subprocess.CompletedProcess:
    try:
        result = subprocess.run(args, capture_output=True, text=True, timeout=timeout,
                                encoding="utf-8", errors="replace", check=False)
    except (OSError, subprocess.TimeoutExpired) as exc:
        raise RenderError(f"Renderer failed: {exc}") from exc
    if result.returncode:
        detail = (result.stderr or result.stdout).strip()[-2000:]
        raise RenderError(f"Renderer exited {result.returncode}: {detail}")
    return result


def powershell_hint(detail: str) -> str:
    """Turn a raw PowerShell/COM failure into the next step. Never suggests changing policy."""
    lowered = detail.lower()
    manual = ("Options: render with LibreOffice (--renderer libreoffice, SOFFICE_PATH), or export the slides by hand in "
              "PowerPoint (File > Export > Change File Type > PNG > All Slides) and pass that folder to "
              "check_deck.py --rendered-dir. See references/verification.md.")
    if any(text in lowered for text in ("running scripts is disabled", "not digitally signed", "execution polic",
                                        "unauthorizedaccess", "pssecurityexception")):
        return ("The PowerShell execution policy on this machine blocks the bundled render script. Do not change or "
                "bypass the policy yourself; ask IT if script execution can be allowed. " + manual)
    if any(text in lowered for text in ("80040154", "class not registered", "com class factory", "cannot create type",
                                        "constrainedlanguage", "language mode", "powerpoint.application")):
        return ("Desktop PowerPoint automation is unavailable or blocked (PowerPoint not installed, COM blocked, or "
                "PowerShell constrained language mode). " + manual)
    return ""


def render_slides(pptx_path, output_dir, *, renderer="auto", dpi=144,
                  expected_count=None, timeout=120) -> dict:
    source = Path(pptx_path).resolve()
    destination = Path(output_dir).resolve()
    if source.suffix.lower() != ".pptx" or not source.is_file():
        raise RenderError("A readable .pptx file is required")
    if renderer not in {"auto", "libreoffice", "powerpoint"}:
        raise RenderError(f"Unknown renderer: {renderer}")
    if not isinstance(dpi, int) or not 72 <= dpi <= 300:
        raise RenderError("DPI must be an integer from 72 to 300")
    destination.mkdir(parents=True, exist_ok=True)
    soffice = find_soffice()
    selected = renderer
    if selected == "auto":
        selected = "powerpoint" if os.name == "nt" else "libreoffice"
        if selected == "libreoffice" and not soffice:
            raise RenderError("LibreOffice is unavailable. Set SOFFICE_PATH, or run the PowerPoint backend on Windows.")

    # Render to a clean staging area. Stale PNGs cannot satisfy a failed render.
    with tempfile.TemporaryDirectory(prefix="ppt-decks-render-") as temporary:
        stage = Path(temporary)
        metadata = {}
        if selected == "powerpoint":
            if os.name != "nt":
                raise RenderError("PowerPoint rendering requires Windows desktop PowerPoint")
            powershell = shutil.which("powershell.exe") or shutil.which("pwsh.exe")
            if not powershell:
                raise RenderError("PowerShell is unavailable")
            script = Path(__file__).with_name("render_powerpoint.ps1")
            try:
                _run([powershell, "-NoProfile", "-NonInteractive", "-File", str(script),
                      "-InputPptx", str(source), "-OutputDirectory", str(stage),
                      "-Dpi", str(dpi)], timeout)
            except RenderError as exc:
                if renderer == "auto" and soffice:
                    return render_slides(source, destination, renderer="libreoffice", dpi=dpi,
                                         expected_count=expected_count, timeout=timeout)
                hint = powershell_hint(str(exc))
                if hint:
                    raise RenderError(f"{exc}\n{hint}") from exc
                raise
            metrics_file = stage / "powerpoint-metrics.json"
            if metrics_file.exists():
                metadata = json.loads(metrics_file.read_text(encoding="utf-8-sig"))
        else:
            if not soffice:
                raise RenderError("LibreOffice is unavailable; set SOFFICE_PATH to its executable")
            try:
                import pypdfium2 as pdfium
            except ImportError as exc:
                raise RenderError("Install requirements-render.txt for the LibreOffice PDF-to-PNG backend") from exc
            profile = stage / "profile"
            _run([soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless",
                  "--convert-to", "pdf:impress_pdf_Export", "--outdir", str(stage),
                  str(source)], timeout)
            pdf_path = stage / f"{source.stem}.pdf"
            if not pdf_path.is_file() or pdf_path.stat().st_size == 0:
                raise RenderError("LibreOffice returned without producing a PDF")
            document = pdfium.PdfDocument(str(pdf_path))
            try:
                for index in range(len(document)):
                    page = document[index]
                    bitmap = page.render(scale=dpi / 72)
                    try:
                        bitmap.to_pil().save(stage / f"slide-{index + 1:03d}.png")
                    finally:
                        bitmap.close()
                        page.close()
            finally:
                document.close()
            shutil.copy2(pdf_path, destination / "deck.pdf")

        pngs = sorted(stage.glob("slide-*.png"))
        if not pngs or (expected_count is not None and len(pngs) != expected_count):
            raise RenderError(f"Rendered {len(pngs)} slides; expected {expected_count}")
        from PIL import Image
        dimensions = []
        for png in pngs:
            with Image.open(png) as image:
                image.verify()
            with Image.open(png) as image:
                dimensions.append([image.width, image.height])
        # Remove only this renderer's known outputs after a successful render.
        for old in destination.glob("slide-*.png"):
            old.unlink()
        paths = []
        for png in pngs:
            target = destination / png.name
            shutil.copy2(png, target)
            paths.append(str(target))
        if metadata:
            (destination / "powerpoint-metrics.json").write_text(
                json.dumps(metadata, indent=2), encoding="utf-8")
        return {"status": "rendered", "renderer": selected, "slides": paths,
                "dimensions": dimensions, "dpi": dpi, "metrics": metadata,
                "visual_review_required": True}


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pptx", type=Path)
    parser.add_argument("--output-dir", type=Path, required=True)
    parser.add_argument("--renderer", choices=("auto", "libreoffice", "powerpoint"), default="auto")
    parser.add_argument("--dpi", type=int, default=144)
    args = parser.parse_args()
    try:
        result = render_slides(args.pptx, args.output_dir, renderer=args.renderer, dpi=args.dpi)
    except (RenderError, OSError, ValueError) as exc:
        parser.exit(1, f"Rendering failed: {exc}\n")
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
