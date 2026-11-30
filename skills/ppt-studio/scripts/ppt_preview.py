"""Headless LibreOffice PPTX-to-PNG preview & contact-sheet renderer with graceful degradation."""

from __future__ import annotations

import math
import os
import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw, ImageFont

from fonts import find_pillow_font_path

INSTALL_INSTRUCTIONS: dict[str, str] = {
    "macos": "brew install --cask libreoffice && brew install poppler",
    "ubuntu_debian": "sudo apt-get update && sudo apt-get install -y libreoffice-impress poppler-utils fonts-noto-cjk",
    "windows": "winget install TheDocumentFoundation.LibreOffice && winget install oschwartz10612.Poppler",
    "arch": "sudo pacman -S libreoffice-fresh poppler noto-fonts-cjk",
}


def find_libreoffice_bin() -> str | None:
    """Auto-detect LibreOffice soffice executable across Linux, macOS, and Windows."""
    override = os.environ.get("DSH_PPT_SOFFICE_BIN", "").strip()
    if override:
        if override.lower() == "none":
            return None
        return override if Path(override).exists() or shutil.which(override) else None

    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found

    known_paths = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for p in known_paths:
        if Path(p).exists():
            return p
    return None


def find_pdftoppm_bin() -> str | None:
    override = os.environ.get("DSH_PPT_PDFTOPPM_BIN", "").strip()
    if override:
        if override.lower() == "none":
            return None
        return override if Path(override).exists() or shutil.which(override) else None
    return shutil.which("pdftoppm")


def _load_label_font(size: int = 20) -> Any:
    font_path = find_pillow_font_path(style="sans")
    if font_path:
        try:
            return ImageFont.truetype(font_path, size=size)
        except Exception:
            pass
    return ImageFont.load_default()


def build_contact_sheet(
    image_paths: list[Path],
    output_path: Path,
    columns: int = 2,
    thumb_width: int = 720,
    padding: int = 28,
) -> Path:
    """Stitch slide PNGs into a crisp labeled contact-sheet grid image."""
    if not image_paths:
        raise ValueError("Cannot create contact sheet from empty image list")

    cols = max(1, min(columns, len(image_paths)))
    rows = math.ceil(len(image_paths) / cols)

    thumbs: list[Image.Image] = []
    for p in image_paths:
        with Image.open(p) as im:
            rgb = im.convert("RGB")
            ratio = thumb_width / float(rgb.width)
            th = max(1, int(round(rgb.height * ratio)))
            thumbs.append(rgb.resize((thumb_width, th), Image.Resampling.LANCZOS))

    cell_h = max(t.height for t in thumbs)
    label_h = 34
    sheet_w = padding + cols * (thumb_width + padding)
    sheet_h = padding + rows * (cell_h + label_h + padding)

    sheet = Image.new("RGB", (sheet_w, sheet_h), (241, 245, 249))
    draw = ImageDraw.Draw(sheet)
    font = _load_label_font(size=20)

    for idx, thumb in enumerate(thumbs):
        r = idx // cols
        c = idx % cols
        x = padding + c * (thumb_width + padding)
        y = padding + r * (cell_h + label_h + padding)

        # Subtle card frame + border
        draw.rectangle(
            [x - 2, y - 2, x + thumb_width + 2, y + thumb.height + 2],
            fill=(255, 255, 255),
            outline=(203, 213, 225),
            width=2,
        )
        sheet.paste(thumb, (x, y))
        draw.text((x + 4, y + thumb.height + 7), f"Slide {idx + 1:02d}", fill=(30, 41, 59), font=font)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(str(output_path), format="PNG")
    return output_path


def render_preview(
    input_path: str,
    output_dir: str | None = None,
    dpi: int = 150,
    columns: int = 2,
    make_contact_sheet: bool = True,
) -> dict[str, Any]:
    """Render each slide of a .pptx to PNG and assemble a contact-sheet.png via LibreOffice Headless."""
    src = Path(input_path)
    if not src.exists():
        raise FileNotFoundError(f"PPTX file not found: {input_path}")

    soffice = find_libreoffice_bin()
    pdftoppm = find_pdftoppm_bin()
    missing: list[str] = []
    if not soffice:
        missing.append("libreoffice (soffice)")
    if not pdftoppm:
        missing.append("poppler-utils (pdftoppm)")

    if missing:
        return {
            "available": False,
            "status": "unavailable",
            "inputPath": str(src),
            "outputDir": str(output_dir) if output_dir else None,
            "missingTools": missing,
            "slideCount": 0,
            "slideImages": [],
            "contactSheetPath": None,
            "message": f"当前环境未检测到 {', '.join(missing)}，已优雅降级跳过位图渲染。安装后即可自动生成逐页 PNG 与拼图预览。",
            "installInstructions": INSTALL_INSTRUCTIONS,
        }

    out_dir = Path(output_dir) if output_dir else src.with_name(f"{src.stem}-preview")
    out_dir.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory() as tmp_dir:
        tmp_path = Path(tmp_dir)
        # Use isolated LibreOffice user profile so parallel/headless runs never lock
        user_profile_uri = (tmp_path / "lo-profile").as_uri()
        lo_cmd = [
            soffice,
            "--headless",
            "--nologo",
            "--nofirststartwizard",
            f"-env:UserInstallation={user_profile_uri}",
            "--convert-to",
            "pdf",
            "--outdir",
            str(tmp_path),
            str(src),
        ]
        proc_lo = subprocess.run(lo_cmd, capture_output=True, text=True, timeout=120, check=False)
        pdf_path = tmp_path / f"{src.stem}.pdf"
        if proc_lo.returncode != 0 or not pdf_path.exists():
            raise RuntimeError(
                f"LibreOffice failed to convert PPTX to PDF (exit {proc_lo.returncode}): {proc_lo.stderr.strip() or proc_lo.stdout.strip()}"
            )

        prefix = tmp_path / "page"
        ppm_cmd = [pdftoppm, "-png", "-r", str(int(dpi)), str(pdf_path), str(prefix)]
        proc_ppm = subprocess.run(ppm_cmd, capture_output=True, text=True, timeout=120, check=False)
        if proc_ppm.returncode != 0:
            raise RuntimeError(f"pdftoppm failed (exit {proc_ppm.returncode}): {proc_ppm.stderr.strip()}")

        raw_pngs = sorted(tmp_path.glob("page-*.png"))
        if not raw_pngs:
            raise RuntimeError("No PNG pages were generated from the rendered PDF.")

        final_images: list[Path] = []
        for idx, raw_png in enumerate(raw_pngs, start=1):
            dest = out_dir / f"slide-{idx:02d}.png"
            shutil.copy2(raw_png, dest)
            final_images.append(dest)

    contact_sheet_path: str | None = None
    if make_contact_sheet and final_images:
        cs_out = out_dir / "contact-sheet.png"
        build_contact_sheet(final_images, cs_out, columns=int(columns))
        contact_sheet_path = str(cs_out)

    return {
        "available": True,
        "status": "ok",
        "inputPath": str(src),
        "outputDir": str(out_dir),
        "missingTools": [],
        "slideCount": len(final_images),
        "slideImages": [str(p) for p in final_images],
        "contactSheetPath": contact_sheet_path,
        "message": f"已渲染 {len(final_images)} 页高清预览图" + ("及 contact-sheet.png 拼图。" if contact_sheet_path else "。"),
        "installInstructions": None,
    }
