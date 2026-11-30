"""Theme token loading, custom theme cache, template theme extraction, and WCAG contrast helpers."""

from __future__ import annotations

import json
import os
import re
import zipfile
from collections import Counter
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL_TYPE

from fonts import configure_matplotlib_fonts as _configure_mpl_fonts
from fonts import resolve_cjk_font

ASSETS_DIR = Path(__file__).resolve().parent.parent / "assets"
THEMES_FILE = ASSETS_DIR / "themes.json"

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"


def get_custom_themes_path() -> Path:
    """Resolve the persistent user cache path for custom extracted themes."""
    explicit = os.environ.get("DSH_PPT_CUSTOM_THEMES_PATH", "").strip()
    if explicit:
        return Path(explicit)
    dsh_home = os.environ.get("DSH_HOME", "").strip()
    if dsh_home:
        return Path(dsh_home) / "cache" / "dsh-ppt-studio" / "custom-themes.json"
    xdg_cache = os.environ.get("XDG_CACHE_HOME", "").strip()
    if xdg_cache:
        return Path(xdg_cache) / "dsh-ppt-studio" / "custom-themes.json"
    return Path.home() / ".cache" / "dsh-ppt-studio" / "custom-themes.json"


def _load_builtin_themes() -> list[dict[str, Any]]:
    with THEMES_FILE.open("r", encoding="utf-8") as fh:
        data = json.load(fh)
    themes = []
    for item in data.get("themes", []):
        copied = dict(item)
        copied.setdefault("source", "builtin")
        themes.append(copied)
    return themes


def load_custom_themes() -> list[dict[str, Any]]:
    cache_file = get_custom_themes_path()
    if not cache_file.exists():
        return []
    try:
        with cache_file.open("r", encoding="utf-8") as fh:
            data = json.load(fh)
        raw_list = data.get("themes", []) if isinstance(data, dict) else []
        result = []
        for item in raw_list:
            if isinstance(item, dict) and item.get("id"):
                copied = dict(item)
                copied["source"] = "custom"
                result.append(copied)
        return result
    except Exception:
        return []


def save_custom_theme(theme: dict[str, Any]) -> Path:
    """Upsert a custom theme into the user cache JSON file."""
    cache_file = get_custom_themes_path()
    cache_file.parent.mkdir(parents=True, exist_ok=True)
    existing = load_custom_themes()
    theme_to_save = dict(theme)
    theme_to_save["source"] = "custom"
    updated = [t for t in existing if t.get("id") != theme_to_save["id"]]
    updated.append(theme_to_save)
    with cache_file.open("w", encoding="utf-8") as fh:
        json.dump({"themes": updated}, fh, ensure_ascii=False, indent=2)
    return cache_file


def load_themes() -> list[dict[str, Any]]:
    """Load built-in themes merged with any cached custom themes (custom overrides same ID)."""
    merged: dict[str, dict[str, Any]] = {}
    for t in _load_builtin_themes():
        merged[t["id"]] = t
    for t in load_custom_themes():
        merged[t["id"]] = t
    return list(merged.values())


def get_theme(theme_id: str | None = None) -> dict[str, Any]:
    themes = load_themes()
    if not theme_id:
        return themes[0]
    for theme in themes:
        if theme["id"] == theme_id:
            return theme
    valid = ", ".join(t["id"] for t in themes)
    raise ValueError(f"Unknown theme '{theme_id}'. Available themes: {valid}")


def hex_to_rgb_tuple(hex_color: str) -> tuple[int, int, int]:
    cleaned = hex_color.strip().lstrip("#")
    if len(cleaned) != 6:
        raise ValueError(f"Invalid hex color: {hex_color}")
    return (
        int(cleaned[0:2], 16),
        int(cleaned[2:4], 16),
        int(cleaned[4:6], 16),
    )


def rgb_tuple_to_hex(rgb: tuple[int, int, int]) -> str:
    r, g, b = (max(0, min(255, int(c))) for c in rgb)
    return f"#{r:02X}{g:02X}{b:02X}"


def hex_to_pptx_rgb(hex_color: str) -> RGBColor:
    r, g, b = hex_to_rgb_tuple(hex_color)
    return RGBColor(r, g, b)


def pptx_rgb_to_hex(rgb: RGBColor | None) -> str | None:
    if rgb is None:
        return None
    return f"#{int(rgb[0]):02X}{int(rgb[1]):02X}{int(rgb[2]):02X}"


def blend_hex(color_a: str, color_b: str, weight_b: float = 0.5) -> str:
    """Linearly interpolate between two hex colors."""
    ra, ga, ba = hex_to_rgb_tuple(color_a)
    rb, gb, bb = hex_to_rgb_tuple(color_b)
    w = max(0.0, min(1.0, float(weight_b)))
    return rgb_tuple_to_hex((
        round(ra * (1 - w) + rb * w),
        round(ga * (1 - w) + gb * w),
        round(ba * (1 - w) + bb * w),
    ))


def _linearize_channel(channel_8bit: int) -> float:
    srgb = channel_8bit / 255.0
    if srgb <= 0.03928:
        return srgb / 12.92
    return ((srgb + 0.055) / 1.055) ** 2.4


def relative_luminance(hex_color: str) -> float:
    r, g, b = hex_to_rgb_tuple(hex_color)
    return (
        0.2126 * _linearize_channel(r)
        + 0.7152 * _linearize_channel(g)
        + 0.0722 * _linearize_channel(b)
    )


def wcag_contrast_ratio(color_a: str, color_b: str) -> float:
    l1 = relative_luminance(color_a)
    l2 = relative_luminance(color_b)
    lighter = max(l1, l2)
    darker = min(l1, l2)
    return (lighter + 0.05) / (darker + 0.05)


def is_dark_color(hex_color: str) -> bool:
    return relative_luminance(hex_color) < 0.35


def pick_contrast_color(
    bg_hex: str,
    light_candidate: str = "#F8FAFC",
    dark_candidate: str = "#0F172A",
) -> str:
    light_ratio = wcag_contrast_ratio(bg_hex, light_candidate)
    dark_ratio = wcag_contrast_ratio(bg_hex, dark_candidate)
    return light_candidate if light_ratio >= dark_ratio else dark_candidate


def configure_matplotlib_fonts(preferred_font: str | None = None, style: str = "sans") -> str:
    """Configure matplotlib to use an installed CJK-capable font fallback chain."""
    return _configure_mpl_fonts(preferred_font=preferred_font, style=style)


def env_truthy(name: str) -> bool:
    return os.environ.get(name, "").strip().lower() in {"1", "true", "yes"}


def _slugify_theme_id(raw: str) -> str:
    slug = re.sub(r"[^a-zA-Z0-9_-]+", "-", raw.strip().lower()).strip("-_")
    return slug or "custom-template"


def _parse_clr_node(node: ET.Element | None) -> str | None:
    if node is None:
        return None
    srgb = node.find(f"{{{_A_NS}}}srgbClr")
    if srgb is not None and srgb.get("val"):
        val = srgb.get("val", "").strip().lstrip("#")
        if len(val) == 6:
            return f"#{val.upper()}"
    sys_clr = node.find(f"{{{_A_NS}}}sysClr")
    if sys_clr is not None:
        val = (sys_clr.get("lastClr") or "").strip().lstrip("#")
        if len(val) == 6:
            return f"#{val.upper()}"
    return None


def _parse_theme_xml_from_zip(pptx_path: Path) -> dict[str, Any]:
    """Read OOXML theme1.xml colorScheme and fontScheme directly from .pptx/.potx zip."""
    colors: dict[str, str] = {}
    fonts: dict[str, str] = {}
    try:
        with zipfile.ZipFile(str(pptx_path), "r") as zf:
            theme_candidates = sorted(
                name for name in zf.namelist()
                if name.startswith("ppt/theme/theme") and name.endswith(".xml")
            )
            if not theme_candidates:
                return {"colors": colors, "fonts": fonts}
            xml_bytes = zf.read(theme_candidates[0])
        root = ET.fromstring(xml_bytes)
        clr_scheme = root.find(f".//{{{_A_NS}}}clrScheme")
        if clr_scheme is not None:
            for key in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"):
                found = _parse_clr_node(clr_scheme.find(f"{{{_A_NS}}}{key}"))
                if found:
                    colors[key] = found
        font_scheme = root.find(f".//{{{_A_NS}}}fontScheme")
        if font_scheme is not None:
            for section, key_prefix in (("majorFont", "major"), ("minorFont", "minor")):
                sec = font_scheme.find(f"{{{_A_NS}}}{section}")
                if sec is None:
                    continue
                ea = sec.find(f"{{{_A_NS}}}ea")
                latin = sec.find(f"{{{_A_NS}}}latin")
                if ea is not None and ea.get("typeface"):
                    fonts[f"{key_prefix}_ea"] = ea.get("typeface", "").strip()
                if latin is not None and latin.get("typeface"):
                    fonts[f"{key_prefix}_latin"] = latin.get("typeface", "").strip()
    except Exception:
        pass
    return {"colors": colors, "fonts": fonts}


def _scan_slide_visual_styles(pptx_path: Path) -> dict[str, Any]:
    """Scan slide backgrounds, shape fills, and run fonts/colors as concrete visual evidence."""
    bg_counter: Counter[str] = Counter()
    fill_counter: Counter[str] = Counter()
    text_counter: Counter[str] = Counter()
    font_counter: Counter[str] = Counter()
    try:
        prs = Presentation(str(pptx_path))
        for slide in prs.slides:
            try:
                if slide.background.fill.type == MSO_FILL_TYPE.SOLID:
                    bg_hex = pptx_rgb_to_hex(slide.background.fill.fore_color.rgb)
                    if bg_hex:
                        bg_counter[bg_hex] += 1
            except Exception:
                pass
            for shape in slide.shapes:
                try:
                    if hasattr(shape, "fill") and shape.fill.type == MSO_FILL_TYPE.SOLID:
                        fh = pptx_rgb_to_hex(shape.fill.fore_color.rgb)
                        if fh:
                            fill_counter[fh] += 1
                except Exception:
                    pass
                if shape.has_text_frame:
                    for p in shape.text_frame.paragraphs:
                        for r in p.runs:
                            if not r.text.strip():
                                continue
                            if r.font.name:
                                font_counter[r.font.name] += 1
                            try:
                                if r.font.color and r.font.color.rgb:
                                    th = pptx_rgb_to_hex(r.font.color.rgb)
                                    if th:
                                        text_counter[th] += 1
                            except Exception:
                                pass
    except Exception:
        pass
    return {
        "backgrounds": [c for c, _ in bg_counter.most_common(4)],
        "fills": [c for c, _ in fill_counter.most_common(8)],
        "textColors": [c for c, _ in text_counter.most_common(6)],
        "fonts": [f for f, _ in font_counter.most_common(6)],
    }


def extract_theme_from_pptx(
    input_path: str,
    theme_id: str | None = None,
    theme_name: str | None = None,
    audience: str | None = None,
    save: bool = True,
) -> dict[str, Any]:
    """Extract a reusable PPT Studio theme token set from an existing .pptx/.potx file."""
    path = Path(input_path)
    if not path.exists():
        raise FileNotFoundError(f"Template PPTX/POTX not found: {input_path}")

    xml_info = _parse_theme_xml_from_zip(path)
    slide_info = _scan_slide_visual_styles(path)
    xml_colors = xml_info["colors"]
    xml_fonts = xml_info["fonts"]

    # Determine background & light/dark mode
    bg = (
        (slide_info["backgrounds"][0] if slide_info["backgrounds"] else None)
        or xml_colors.get("lt1")
        or "#F8FAFC"
    )
    mode = "dark" if is_dark_color(bg) else "light"

    # Pick accent / brand colors (preferring saturated non-gray slide fills + theme accents)
    def _is_neutral(hx: str) -> bool:
        r, g, b = hex_to_rgb_tuple(hx)
        return max(r, g, b) - min(r, g, b) < 18

    candidate_accents: list[str] = []
    for c in slide_info["fills"]:
        if not _is_neutral(c) and c != bg and c not in candidate_accents:
            candidate_accents.append(c)
    for k in ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "dk2"):
        c = xml_colors.get(k)
        if c and not _is_neutral(c) and c not in candidate_accents:
            candidate_accents.append(c)

    primary = candidate_accents[0] if len(candidate_accents) >= 1 else (xml_colors.get("dk2") or "#1E3A8A")
    secondary = candidate_accents[1] if len(candidate_accents) >= 2 else blend_hex(primary, "#0284C7", 0.35)
    accent = candidate_accents[2] if len(candidate_accents) >= 3 else (xml_colors.get("accent2") or "#F59E0B")

    if mode == "dark":
        cover_bg = blend_hex(bg, "#000000", 0.25)
        surface = blend_hex(bg, "#FFFFFF", 0.10)
        surface_alt = blend_hex(bg, primary, 0.18)
        text_primary = "#F1F5F9"
        text_secondary = "#94A3B8"
        text_on_dark = "#F8FAFC"
        border = blend_hex(bg, "#FFFFFF", 0.22)
    else:
        cover_bg = primary if is_dark_color(primary) else blend_hex(primary, "#0F172A", 0.55)
        surface = "#FFFFFF"
        surface_alt = blend_hex(bg, primary, 0.08)
        raw_dk = xml_colors.get("dk1") or "#0F172A"
        text_primary = raw_dk if wcag_contrast_ratio(raw_dk, bg) >= 7.0 else "#0F172A"
        text_secondary = blend_hex(text_primary, bg, 0.32)
        text_on_dark = "#F8FAFC"
        border = blend_hex(bg, text_primary, 0.16)

    chart_palette = list(dict.fromkeys(
        candidate_accents[:6] + [primary, secondary, accent, "#059669", "#6366F1", "#64748B"]
    ))[:6]

    # Fonts
    fallback_cjk = resolve_cjk_font(style="sans")
    heading_font = (
        xml_fonts.get("major_ea")
        or (slide_info["fonts"][0] if slide_info["fonts"] else None)
        or xml_fonts.get("major_latin")
        or fallback_cjk
    )
    body_font = (
        xml_fonts.get("minor_ea")
        or (slide_info["fonts"][1] if len(slide_info["fonts"]) > 1 else None)
        or heading_font
    )
    latin_heading = xml_fonts.get("major_latin") or "Aptos"
    latin_body = xml_fonts.get("minor_latin") or latin_heading

    resolved_id = _slugify_theme_id(theme_id or path.stem)
    resolved_name = (theme_name or f"克隆模板 ({path.stem})").strip()
    resolved_audience = (audience or f"从模板 {path.name} 提取的自定义主题").strip()

    theme_obj: dict[str, Any] = {
        "id": resolved_id,
        "name": resolved_name,
        "mode": mode,
        "audience": resolved_audience,
        "source": "custom",
        "extractedFrom": str(path),
        "colors": {
            "background": bg,
            "coverBackground": cover_bg,
            "surface": surface,
            "surfaceAlt": surface_alt,
            "primary": primary,
            "secondary": secondary,
            "accent": accent,
            "textPrimary": text_primary,
            "textSecondary": text_secondary,
            "textOnDark": text_on_dark,
            "border": border,
            "success": "#059669",
            "warning": "#D97706",
            "danger": "#DC2626",
            "chartPalette": chart_palette,
        },
        "typography": {
            "headingFont": heading_font,
            "bodyFont": body_font,
            "latinHeadingFont": latin_heading,
            "latinBodyFont": latin_body,
            "coverTitlePt": 40,
            "slideTitlePt": 26,
            "sectionTitlePt": 16,
            "bodyPt": 14,
            "captionPt": 11,
        },
        "layout": {
            "marginLeftIn": 0.7,
            "marginRightIn": 0.7,
            "marginTopIn": 0.55,
            "marginBottomIn": 0.55,
            "gutterIn": 0.25,
            "cardRadiusRatio": 0.04,
            "accentBarHeightIn": 0.06,
        },
    }

    cache_path: str | None = None
    if save:
        cache_path = str(save_custom_theme(theme_obj))

    return {
        "theme": theme_obj,
        "saved": bool(save),
        "cachePath": cache_path,
        "detectedXmlColors": xml_colors,
        "detectedSlideFonts": slide_info["fonts"],
    }
