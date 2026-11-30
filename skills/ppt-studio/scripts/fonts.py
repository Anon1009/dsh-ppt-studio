"""Cross-platform CJK & Kaiti font detection, mixed CJK/ASCII wrapping, and font-size fitting."""

from __future__ import annotations

import os
import platform
import shutil
import subprocess
import unicodedata
from functools import lru_cache
from pathlib import Path
from typing import Any

SANS_CJK_FALLBACKS: tuple[str, ...] = (
    "PingFang SC",
    "Hiragino Sans GB",
    "Microsoft YaHei",
    "Microsoft YaHei UI",
    "Source Han Sans SC",
    "Source Han Sans CN",
    "Noto Sans CJK SC",
    "Noto Sans SC",
    "WenQuanYi Micro Hei",
    "WenQuanYi Zen Hei",
    "SimHei",
    "STHeiti",
    "Heiti SC",
    "Droid Sans Fallback",
    "DejaVu Sans",
)

SERIF_CJK_FALLBACKS: tuple[str, ...] = (
    "Songti SC",
    "STSong",
    "SimSun",
    "Source Han Serif SC",
    "Source Han Serif CN",
    "Noto Serif CJK SC",
    "Noto Serif SC",
    "AR PL UMing CN",
    "Georgia",
    "DejaVu Serif",
)

KAITI_CJK_FALLBACKS: tuple[str, ...] = (
    "Kaiti SC",
    "STKaiti",
    "KaiTi",
    "KaiTi_GB2312",
    "FZKai-Z03",
    "DFKai-SB",
    "AR PL UKai CN",
    "LXGW WenKai",
    "LXGW WenKai Screen",
    "Noto Serif CJK SC",
    "Noto Sans CJK SC",
    "WenQuanYi Zen Hei",
    "Microsoft YaHei",
    "PingFang SC",
    "DejaVu Sans",
)

_PLATFORM_DEFAULT_SANS = {
    "Windows": "Microsoft YaHei",
    "Darwin": "PingFang SC",
    "Linux": "Noto Sans CJK SC",
}

_PLATFORM_DEFAULT_SERIF = {
    "Windows": "SimSun",
    "Darwin": "Songti SC",
    "Linux": "Noto Serif CJK SC",
}

_PLATFORM_DEFAULT_KAITI = {
    "Windows": "KaiTi",
    "Darwin": "Kaiti SC",
    "Linux": "AR PL UKai CN",
}


def _scan_fc_list_families() -> set[str]:
    """Use fontconfig's fc-list when available (fast, no matplotlib dependency)."""
    if not shutil.which("fc-list"):
        return set()
    try:
        proc = subprocess.run(
            ["fc-list", ":", "family"],
            capture_output=True,
            text=True,
            timeout=5,
            check=False,
        )
        if proc.returncode != 0:
            return set()
        families: set[str] = set()
        for line in proc.stdout.splitlines():
            for part in line.split(","):
                cleaned = part.strip()
                if cleaned:
                    families.add(cleaned)
        return families
    except Exception:
        return set()


def _scan_windows_or_mac_font_names() -> set[str]:
    """Lightweight heuristic scan of standard font directories when fc-list is unavailable."""
    found: set[str] = set()
    sys_name = platform.system()
    dirs: list[Path] = []
    if sys_name == "Windows":
        win_dir = os.environ.get("WINDIR", r"C:\Windows")
        dirs.append(Path(win_dir) / "Fonts")
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            dirs.append(Path(local_app) / "Microsoft" / "Windows" / "Fonts")
    elif sys_name == "Darwin":
        dirs.extend([
            Path("/System/Library/Fonts"),
            Path("/Library/Fonts"),
            Path.home() / "Library" / "Fonts",
        ])
    else:
        dirs.extend([
            Path("/usr/share/fonts"),
            Path("/usr/local/share/fonts"),
            Path.home() / ".local" / "share" / "fonts",
        ])

    filename_hints = {
        "msyh": "Microsoft YaHei",
        "simhei": "SimHei",
        "simsun": "SimSun",
        "simkai": "KaiTi",
        "kaiti": "KaiTi",
        "pingfang": "PingFang SC",
        "hiragino": "Hiragino Sans GB",
        "songti": "Songti SC",
        "stkaiti": "STKaiti",
        "notosanscjk": "Noto Sans CJK SC",
        "notoserifcjk": "Noto Serif CJK SC",
        "wqy-zenhei": "WenQuanYi Zen Hei",
        "wqy-microhei": "WenQuanYi Micro Hei",
        "ukai": "AR PL UKai CN",
        "uming": "AR PL UMing CN",
        "lxgwwenkai": "LXGW WenKai",
    }

    for directory in dirs:
        if not directory.exists():
            continue
        try:
            for item in directory.rglob("*"):
                if item.suffix.lower() not in {".ttf", ".otf", ".ttc"}:
                    continue
                lower = item.stem.lower()
                for hint, fam in filename_hints.items():
                    if hint in lower:
                        found.add(fam)
        except Exception:
            continue
    return found


@lru_cache(maxsize=1)
def detect_installed_fonts() -> frozenset[str]:
    """Return a cached set of installed font family names across platforms."""
    families = _scan_fc_list_families()
    if not families:
        families = _scan_windows_or_mac_font_names()
    return frozenset(families)


def clear_font_cache() -> None:
    """Clear cached font discovery results (useful after installing fonts or in tests)."""
    detect_installed_fonts.cache_clear()


def _fallback_chain(style: str) -> tuple[str, ...]:
    normalized = (style or "sans").strip().lower()
    if normalized == "kaiti":
        return KAITI_CJK_FALLBACKS
    if normalized == "serif":
        return SERIF_CJK_FALLBACKS
    return SANS_CJK_FALLBACKS


def resolve_cjk_font(
    preferred: str | None = None,
    style: str = "sans",
    available_fonts: set[str] | frozenset[str] | None = None,
) -> str:
    """Resolve the best available CJK font family for the requested style."""
    installed = detect_installed_fonts() if available_fonts is None else available_fonts
    chain = _fallback_chain(style)
    candidates: list[str] = []
    if preferred and preferred.strip():
        candidates.append(preferred.strip())
    candidates.extend(chain)

    if installed:
        lower_map = {name.lower(): name for name in installed}
        for cand in candidates:
            if cand in installed:
                return cand
            matched = lower_map.get(cand.lower())
            if matched:
                return matched

    # When detection returns empty (e.g. stripped container), use platform default or preferred
    if preferred and preferred.strip():
        return preferred.strip()
    sys_name = platform.system()
    if style == "kaiti":
        return _PLATFORM_DEFAULT_KAITI.get(sys_name, "KaiTi")
    if style == "serif":
        return _PLATFORM_DEFAULT_SERIF.get(sys_name, "Noto Serif CJK SC")
    return _PLATFORM_DEFAULT_SANS.get(sys_name, "Microsoft YaHei")


def resolve_kaiti_font(
    preferred: str | None = None,
    available_fonts: set[str] | frozenset[str] | None = None,
) -> str:
    """Resolve the best available Kaiti (楷体) font for Hanzi stroke exemplars."""
    return resolve_cjk_font(preferred=preferred, style="kaiti", available_fonts=available_fonts)


def build_font_fallback_list(
    preferred: str | None = None,
    style: str = "sans",
    available_fonts: set[str] | frozenset[str] | None = None,
) -> list[str]:
    """Return an ordered font fallback list suitable for Matplotlib rcParams."""
    installed = detect_installed_fonts() if available_fonts is None else available_fonts
    chain = _fallback_chain(style)
    raw_candidates: list[str] = []
    if preferred and preferred.strip():
        raw_candidates.append(preferred.strip())
    raw_candidates.extend(chain)

    lower_map = {name.lower(): name for name in installed}
    chosen: list[str] = []
    seen: set[str] = set()
    for cand in raw_candidates:
        actual = cand if cand in installed else lower_map.get(cand.lower())
        if actual and actual not in seen:
            chosen.append(actual)
            seen.add(actual)

    for fallback in ("DejaVu Sans", "Arial"):
        if fallback not in seen:
            chosen.append(fallback)
            seen.add(fallback)
    return chosen


def configure_matplotlib_fonts(preferred_font: str | None = None, style: str = "sans") -> str:
    """Configure Matplotlib with an installed CJK fallback chain to prevent tofu glyphs."""
    import matplotlib
    from matplotlib import font_manager

    matplotlib.use("Agg")
    mpl_available = {f.name for f in font_manager.fontManager.ttflist}
    chosen_list = build_font_fallback_list(
        preferred=preferred_font,
        style=style,
        available_fonts=mpl_available,
    )
    if style == "serif":
        matplotlib.rcParams["font.serif"] = chosen_list
        matplotlib.rcParams["font.family"] = "serif"
    else:
        matplotlib.rcParams["font.sans-serif"] = chosen_list
        matplotlib.rcParams["font.family"] = "sans-serif"
    matplotlib.rcParams["axes.unicode_minus"] = False
    return chosen_list[0]


def find_pillow_font_path(preferred: str | None = None, style: str = "sans") -> str | None:
    """Locate a concrete font file path (.ttf/.otf/.ttc) for Pillow ImageFont rendering."""
    if shutil.which("fc-match"):
        fam = resolve_cjk_font(preferred=preferred, style=style)
        try:
            proc = subprocess.run(
                ["fc-match", "-f", "%{file}\n", fam],
                capture_output=True,
                text=True,
                timeout=5,
                check=False,
            )
            path_str = proc.stdout.strip().splitlines()[0] if proc.stdout.strip() else ""
            if path_str and Path(path_str).exists():
                return path_str
        except Exception:
            pass

    common_paths = [
        "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Medium.ttc",
        r"C:\Windows\Fonts\msyh.ttc",
        r"C:\Windows\Fonts\simhei.ttf",
    ]
    for candidate in common_paths:
        if Path(candidate).exists():
            return candidate
    return None


def set_run_font(run: Any, font_name: str, latin_font: str | None = None) -> None:
    """Set both Latin and East-Asian (a:ea) OOXML font faces on a python-pptx text run."""
    run.font.name = font_name
    try:
        from pptx.oxml.xmlchemy import OxmlElement

        rPr = run._r.get_or_add_rPr()
        # Set East Asian font explicitly so PowerPoint / WPS / LibreOffice render CJK reliably
        for tag, face in (("a:ea", font_name), ("a:cs", font_name)):
            existing = rPr.find(f"{{{rPr.nsmap['a']}}}{tag.split(':')[1]}")
            if existing is None:
                el = OxmlElement(tag)
                rPr.append(el)
            else:
                el = existing
            el.set("typeface", face)
        if latin_font:
            existing_latin = rPr.find(f"{{{rPr.nsmap['a']}}}latin")
            if existing_latin is None:
                el_lat = OxmlElement("a:latin")
                rPr.append(el_lat)
            else:
                el_lat = existing_latin
            el_lat.set("typeface", latin_font)
    except Exception:
        # Keep graceful behavior if XML helper is unavailable
        pass


def char_visual_width(ch: str) -> float:
    """Estimate character advance width in em-units (CJK full-width = 1.0, ASCII ≈ 0.54)."""
    if not ch:
        return 0.0
    if ch in ("\n", "\r"):
        return 0.0
    if ch == "\t":
        return 2.0
    if ch == " ":
        return 0.34
    eaw = unicodedata.east_asian_width(ch)
    if eaw in ("W", "F"):
        return 1.02
    if ch.isupper():
        return 0.64
    if ch in "ilIj1.,;:'\"!|":
        return 0.34
    if ch in "mwMW@#%&":
        return 0.78
    return 0.55


def text_visual_width(text: str) -> float:
    """Compute the maximum visual width in em-units across lines of text."""
    if not text:
        return 0.0
    return max(sum(char_visual_width(ch) for ch in line) for line in text.splitlines())


def wrap_cjk_text(text: str, max_units: float) -> list[str]:
    """Wrap mixed CJK/ASCII text to fit within `max_units` em-widths per line."""
    if not text:
        return [""]
    limit = max(2.0, float(max_units))
    result: list[str] = []

    for raw_para in text.split("\n"):
        if not raw_para:
            result.append("")
            continue
        # Tokenize into CJK single chars and contiguous ASCII/word chunks
        tokens: list[str] = []
        buf: list[str] = []
        for ch in raw_para:
            eaw = unicodedata.east_asian_width(ch)
            if eaw in ("W", "F") or ch == " ":
                if buf:
                    tokens.append("".join(buf))
                    buf = []
                tokens.append(ch)
            else:
                buf.append(ch)
        if buf:
            tokens.append("".join(buf))

        line_parts: list[str] = []
        line_w = 0.0

        for tok in tokens:
            tok_w = sum(char_visual_width(c) for c in tok)
            if tok == " " and not line_parts:
                continue
            if line_w + tok_w <= limit or not line_parts:
                if tok_w > limit and len(tok) > 1:
                    # Break overlong ASCII token gracefully
                    for c in tok:
                        cw = char_visual_width(c)
                        if line_w + cw > limit and line_parts:
                            result.append("".join(line_parts).rstrip())
                            line_parts = [c]
                            line_w = cw
                        else:
                            line_parts.append(c)
                            line_w += cw
                else:
                    line_parts.append(tok)
                    line_w += tok_w
            else:
                result.append("".join(line_parts).rstrip())
                if tok == " ":
                    line_parts = []
                    line_w = 0.0
                else:
                    line_parts = [tok]
                    line_w = tok_w

        if line_parts:
            result.append("".join(line_parts).rstrip())

    return result or [""]


def estimate_wrapped_lines(
    text: str,
    box_width_in: float,
    font_size_pt: float,
    margin_x_in: float = 0.14,
) -> list[str]:
    """Estimate wrapped lines for a PPTX text box of `box_width_in` inches at `font_size_pt`."""
    usable_in = max(0.25, box_width_in - margin_x_in)
    max_units = (usable_in * 72.0) / max(6.0, float(font_size_pt))
    return wrap_cjk_text(text, max_units=max_units)


def fit_font_size(
    text: str,
    box_width_in: float,
    box_height_in: float,
    preferred_pt: float,
    min_pt: float = 10.0,
    line_spacing: float = 1.24,
    margin_x_in: float = 0.14,
    margin_y_in: float = 0.10,
    para_space_pt: float = 4.0,
) -> float:
    """Automatically shrink `preferred_pt` (in 0.5pt steps down to `min_pt`) to prevent overflow."""
    if not text or not text.strip():
        return float(preferred_pt)
    usable_h = max(0.18, box_height_in - margin_y_in)
    para_count = max(1, len(text.split("\n")))
    pt = float(preferred_pt)
    floor_pt = float(min(min_pt, preferred_pt))

    while pt > floor_pt:
        lines = estimate_wrapped_lines(text, box_width_in, pt, margin_x_in=margin_x_in)
        est_height_in = (
            len(lines) * pt * line_spacing + max(0, para_count - 1) * para_space_pt
        ) / 72.0
        if est_height_in <= usable_h:
            return round(pt, 1)
        pt = round(pt - 0.5, 1)

    return round(floor_pt, 1)
