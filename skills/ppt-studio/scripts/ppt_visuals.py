"""High-DPI theme-synced statistical charts (PNG & native editable PPTX) and 8 structured diagrams."""

from __future__ import annotations

import math
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.util import Inches, Pt

from fonts import configure_matplotlib_fonts, resolve_cjk_font, wrap_cjk_text
from themes import get_theme, hex_to_pptx_rgb, pick_contrast_color

NATIVE_CHART_TYPES = {"bar", "horizontal_bar", "line", "area", "donut"}
ALL_CHART_TYPES = ("bar", "horizontal_bar", "line", "area", "donut", "radar", "waterfall", "combo")
ALL_DIAGRAM_TYPES = ("architecture", "flowchart", "quadrant", "funnel", "roadmap", "cycle", "matrix", "tree")


def _embed_image_into_pptx(
    image_path: Path,
    insert_into: dict[str, Any],
) -> dict[str, Any]:
    pptx_path = Path(insert_into["pptxPath"])
    if not pptx_path.exists():
        raise FileNotFoundError(f"Target PPTX not found for insertion: {pptx_path}")
    prs = Presentation(str(pptx_path))
    slide_index = int(insert_into.get("slideIndex", len(prs.slides)))
    if slide_index < 1 or slide_index > len(prs.slides):
        raise ValueError(f"slideIndex {slide_index} out of range (1..{len(prs.slides)})")
    slide = prs.slides[slide_index - 1]
    left = float(insert_into.get("leftIn", 0.75))
    top = float(insert_into.get("topIn", 1.55))
    width = insert_into.get("widthIn")
    height = insert_into.get("heightIn")
    kwargs: dict[str, Any] = {}
    if width is not None:
        kwargs["width"] = Inches(float(width))
    if height is not None:
        kwargs["height"] = Inches(float(height))
    if not kwargs:
        kwargs["width"] = Inches(7.2)
    slide.shapes.add_picture(str(image_path), Inches(left), Inches(top), **kwargs)
    prs.save(str(pptx_path))
    return {"pptxPath": str(pptx_path), "slideIndex": slide_index}


def _format_num(val: float) -> str:
    if abs(val) >= 1_000_000:
        return f"{val / 1_000_000:.1f}M"
    if abs(val) >= 10_000:
        return f"{val / 1_000:.1f}k"
    if float(val).is_integer():
        return f"{int(val)}"
    return f"{val:.1f}"


def add_native_chart_to_slide(
    slide: Any,
    chart_type: str,
    categories: list[str],
    series: list[dict[str, Any]],
    theme: dict[str, Any],
    left_in: float = 0.75,
    top_in: float = 1.55,
    width_in: float = 7.4,
    height_in: float = 4.6,
    title: str | None = None,
) -> Any:
    """Create a PowerPoint/WPS native editable chart directly on `slide`."""
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

    type_map = {
        "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
        "horizontal_bar": XL_CHART_TYPE.BAR_CLUSTERED,
        "line": XL_CHART_TYPE.LINE_MARKERS,
        "area": XL_CHART_TYPE.AREA,
        "donut": XL_CHART_TYPE.DOUGHNUT,
    }
    if chart_type not in type_map:
        raise ValueError(f"Native chart does not support '{chart_type}'")

    chart_data = CategoryChartData()
    chart_data.categories = [str(c) for c in categories]

    target_series = series[:1] if chart_type == "donut" else series
    for idx, s in enumerate(target_series):
        vals = [float(v) for v in s["values"]]
        if len(vals) != len(categories):
            raise ValueError(f"Series '{s.get('name', idx)}' length mismatch with categories")
        chart_data.add_series(str(s.get("name", f"系列 {idx + 1}")), tuple(vals))

    chart_shape = slide.shapes.add_chart(
        type_map[chart_type],
        Inches(left_in),
        Inches(top_in),
        Inches(width_in),
        Inches(height_in),
        chart_data,
    )
    chart = chart_shape.chart
    colors = theme["colors"]
    palette = colors["chartPalette"]
    font_name = resolve_cjk_font(theme["typography"].get("bodyFont"), style="sans")

    try:
        chart.font.name = font_name
        chart.font.size = Pt(11)
        chart.font.color.rgb = hex_to_pptx_rgb(colors["textPrimary"])
    except Exception:
        pass

    if title:
        chart.has_title = True
        tf = chart.chart_title.text_frame
        tf.text = title
        for p in tf.paragraphs:
            for r in p.runs:
                r.font.name = font_name
                r.font.size = Pt(14)
                r.font.bold = True
                r.font.color.rgb = hex_to_pptx_rgb(colors["textPrimary"])
    else:
        chart.has_title = False

    if len(target_series) > 1 or chart_type == "donut":
        chart.has_legend = True
        chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    else:
        chart.has_legend = False

    # Apply theme colors to series (or points for donut)
    try:
        if chart_type == "donut":
            ser0 = chart.series[0]
            for pt_idx in range(len(categories)):
                pt = ser0.points[pt_idx]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = hex_to_pptx_rgb(palette[pt_idx % len(palette)])
        else:
            for idx, ser in enumerate(chart.series):
                c_hex = target_series[idx].get("color") or palette[idx % len(palette)]
                if chart_type == "line":
                    ser.format.line.color.rgb = hex_to_pptx_rgb(c_hex)
                    ser.format.line.width = Pt(2.5)
                else:
                    ser.format.fill.solid()
                    ser.format.fill.fore_color.rgb = hex_to_pptx_rgb(c_hex)
    except Exception:
        pass

    # Clean data labels on plot
    try:
        plot = chart.plots[0]
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.size = Pt(10)
        dl.font.name = font_name
        dl.font.color.rgb = hex_to_pptx_rgb(colors["textPrimary"])
    except Exception:
        pass

    return chart_shape


def _generate_native_chart_in_pptx(
    chart_type: str,
    categories: list[str],
    series: list[dict[str, Any]],
    theme: dict[str, Any],
    title: str | None,
    width_in: float,
    height_in: float,
    insert_into: dict[str, Any],
) -> dict[str, Any]:
    pptx_path = Path(insert_into["pptxPath"])
    if not pptx_path.exists():
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        blank = prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]
        prs.slides.add_slide(blank)
        pptx_path.parent.mkdir(parents=True, exist_ok=True)
    else:
        prs = Presentation(str(pptx_path))

    slide_index = int(insert_into.get("slideIndex", len(prs.slides)))
    if slide_index < 1 or slide_index > len(prs.slides):
        raise ValueError(f"slideIndex {slide_index} out of range (1..{len(prs.slides)})")
    slide = prs.slides[slide_index - 1]
    left = float(insert_into.get("leftIn", 0.75))
    top = float(insert_into.get("topIn", 1.55))
    w = float(insert_into.get("widthIn", width_in))
    h = float(insert_into.get("heightIn", height_in))

    add_native_chart_to_slide(
        slide=slide,
        chart_type=chart_type,
        categories=categories,
        series=series,
        theme=theme,
        left_in=left,
        top_in=top,
        width_in=w,
        height_in=h,
        title=title,
    )
    prs.save(str(pptx_path))
    return {"pptxPath": str(pptx_path), "slideIndex": slide_index}


def generate_chart(
    output_path: str | None,
    chart_type: str,
    categories: list[str],
    series: list[dict[str, Any]],
    theme_id: str = "executive-navy",
    title: str | None = None,
    subtitle: str | None = None,
    unit: str | None = None,
    dpi: int = 300,
    transparent: bool = False,
    width_in: float = 7.6,
    height_in: float = 4.6,
    insert_into: dict[str, Any] | None = None,
    mode: str = "image",
) -> dict[str, Any]:
    if not categories:
        raise ValueError("categories must be a non-empty list")
    if not series:
        raise ValueError("series must be a non-empty list")

    requested_mode = (mode or "image").strip().lower()
    if requested_mode not in {"image", "native"}:
        raise ValueError(f"Unsupported chart mode '{mode}'. Expected 'image' or 'native'.")

    theme = get_theme(theme_id)
    fallback_used = False
    fallback_reason: str | None = None

    # Native editable PowerPoint/WPS chart path
    if requested_mode == "native":
        if chart_type in NATIVE_CHART_TYPES and insert_into and insert_into.get("pptxPath"):
            inserted = _generate_native_chart_in_pptx(
                chart_type=chart_type,
                categories=categories,
                series=series,
                theme=theme,
                title=title,
                width_in=width_in,
                height_in=height_in,
                insert_into=insert_into,
            )
            return {
                "outputPath": str(output_path or inserted["pptxPath"]),
                "chartType": chart_type,
                "theme": theme["id"],
                "dpi": dpi,
                "requestedMode": requested_mode,
                "actualMode": "native",
                "fallbackUsed": False,
                "fallbackReason": None,
                "insertedInto": inserted,
            }
        fallback_used = True
        if chart_type not in NATIVE_CHART_TYPES:
            fallback_reason = f"图表类型 '{chart_type}' 超出原生可编辑图表支持范围 ({', '.join(sorted(NATIVE_CHART_TYPES))})，已优雅降级为 {dpi} DPI 高清位图。"
        else:
            fallback_reason = "未指定 insertInto.pptxPath，已优雅降级为高分辨率 PNG 位图输出。"

    if not output_path:
        raise ValueError("outputPath is required when rendering chart as PNG image")

    # Lazy import matplotlib & numpy only for raster image rendering
    import matplotlib.pyplot as plt
    import numpy as np

    colors = theme["colors"]
    configure_matplotlib_fonts(theme["typography"].get("headingFont"), style="sans")

    fg_primary = colors["textPrimary"]
    fg_secondary = colors["textSecondary"]
    grid_color = colors["border"]
    palette = colors["chartPalette"]

    fig = plt.figure(figsize=(width_in, height_in), dpi=dpi)
    if not transparent:
        fig.patch.set_facecolor(colors["surface"])
    else:
        fig.patch.set_alpha(0.0)

    if chart_type == "radar":
        ax = fig.add_subplot(111, polar=True)
        if not transparent:
            ax.set_facecolor(colors["surface"])
        else:
            ax.patch.set_alpha(0.0)
        angles = np.linspace(0, 2 * np.pi, len(categories), endpoint=False).tolist()
        angles += angles[:1]
        ax.set_theta_offset(np.pi / 2)
        ax.set_theta_direction(-1)
        ax.set_xticks(angles[:-1])
        ax.set_xticklabels(categories, color=fg_primary, fontsize=10, fontweight="bold")
        ax.tick_params(axis="y", colors=fg_secondary, labelsize=8)
        ax.spines["polar"].set_color(grid_color)
        ax.grid(color=grid_color, linestyle="--", linewidth=0.7, alpha=0.8)

        for idx, s in enumerate(series):
            vals = list(map(float, s["values"]))
            if len(vals) != len(categories):
                raise ValueError(f"Series '{s.get('name', idx)}' length mismatch with categories")
            vals_closed = vals + vals[:1]
            c = s.get("color") or palette[idx % len(palette)]
            ax.plot(angles, vals_closed, color=c, linewidth=2.2, label=s.get("name", f"Series {idx + 1}"))
            ax.fill(angles, vals_closed, color=c, alpha=0.18)
        if len(series) > 1 or series[0].get("name"):
            ax.legend(loc="upper right", bbox_to_anchor=(1.22, 1.12), frameon=False, labelcolor=fg_primary, fontsize=9)

    elif chart_type == "donut":
        ax = fig.add_subplot(111)
        if not transparent:
            ax.set_facecolor(colors["surface"])
        else:
            ax.patch.set_alpha(0.0)
        vals = list(map(float, series[0]["values"]))
        if len(vals) != len(categories):
            raise ValueError("Series length mismatch with categories")
        slice_colors = [palette[i % len(palette)] for i in range(len(categories))]
        wedges, texts, autotexts = ax.pie(
            vals,
            labels=categories,
            colors=slice_colors,
            autopct="%1.1f%%",
            pctdistance=0.78,
            startangle=90,
            wedgeprops={"width": 0.42, "edgecolor": colors["surface"], "linewidth": 2},
            textprops={"color": fg_primary, "fontsize": 10},
        )
        for t in autotexts:
            t.set_fontsize(9)
            t.set_fontweight("bold")
            t.set_color("#FFFFFF")
        total_val = sum(vals)
        ax.text(0, 0.04, _format_num(total_val), ha="center", va="center", fontsize=18, fontweight="bold", color=fg_primary)
        ax.text(0, -0.14, series[0].get("name", "总计"), ha="center", va="center", fontsize=9.5, color=fg_secondary)
        ax.axis("equal")

    elif chart_type == "waterfall":
        ax = fig.add_subplot(111)
        if not transparent:
            ax.set_facecolor(colors["surface"])
        else:
            ax.patch.set_alpha(0.0)
        vals = list(map(float, series[0]["values"]))
        if len(vals) != len(categories):
            raise ValueError("Series length mismatch with categories")
        bottoms = []
        running = 0.0
        bar_colors = []
        for i, v in enumerate(vals):
            if i == len(vals) - 1 and str(categories[i]).lower() in {"total", "合计", "总计", "net", "净额"}:
                bottoms.append(0.0)
                bar_colors.append(colors["primary"])
            else:
                bottoms.append(running if v >= 0 else running + v)
                running += v
                bar_colors.append(colors["success"] if v >= 0 else colors["danger"])
        heights = [abs(v) for v in vals]
        x = np.arange(len(categories))
        bars = ax.bar(x, heights, bottom=bottoms, width=0.56, color=bar_colors, edgecolor="none", zorder=3)
        max_h = max(heights) if heights else 1.0
        for idx_b, bar in enumerate(bars):
            v = vals[idx_b]
            top_y = bottoms[idx_b] + heights[idx_b]
            label = f"{'+' if v > 0 and idx_b > 0 and idx_b < len(vals) - 1 else ''}{_format_num(v)}"
            ax.text(bar.get_x() + bar.get_width() / 2, top_y + max_h * 0.025, label, ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=fg_primary)
        ax.set_xticks(x)
        ax.set_xticklabels(categories, color=fg_primary, fontsize=10)
        ax.grid(axis="y", color=grid_color, linestyle="--", linewidth=0.7, alpha=0.7, zorder=0)
        for sp in ("top", "right"):
            ax.spines[sp].set_visible(False)
        for sp in ("left", "bottom"):
            ax.spines[sp].set_color(grid_color)
        ax.tick_params(axis="y", colors=fg_secondary, labelsize=9)

    else:
        ax = fig.add_subplot(111)
        if not transparent:
            ax.set_facecolor(colors["surface"])
        else:
            ax.patch.set_alpha(0.0)

        x = np.arange(len(categories))
        n_series = len(series)

        if chart_type == "horizontal_bar":
            bar_h = min(0.72 / max(1, n_series), 0.52)
            for idx, s in enumerate(series):
                vals = list(map(float, s["values"]))
                if len(vals) != len(categories):
                    raise ValueError(f"Series '{s.get('name', idx)}' length mismatch")
                offset = (idx - (n_series - 1) / 2) * bar_h
                c = s.get("color") or palette[idx % len(palette)]
                bars = ax.barh(x + offset, vals, height=bar_h * 0.9, color=c, label=s.get("name", f"Series {idx + 1}"), zorder=3)
                max_v = max(abs(v) for v in vals) or 1.0
                for b, v in zip(bars, vals):
                    ax.text(v + max_v * 0.018, b.get_y() + b.get_height() / 2, _format_num(v), va="center", ha="left", fontsize=9, fontweight="bold", color=fg_primary)
            ax.set_yticks(x)
            ax.set_yticklabels(categories, color=fg_primary, fontsize=10)
            ax.invert_yaxis()
            ax.grid(axis="x", color=grid_color, linestyle="--", linewidth=0.7, alpha=0.7, zorder=0)
            ax.set_xlim(right=ax.get_xlim()[1] * 1.14)

        elif chart_type == "combo":
            ax2 = ax.twinx()
            bar_series = [s for s in series if s.get("kind", "bar") == "bar"] or [series[0]]
            line_series = [s for s in series if s.get("kind") == "line"] or (series[1:] if len(series) > 1 else [])
            bar_w = min(0.65 / max(1, len(bar_series)), 0.48)
            for idx, s in enumerate(bar_series):
                vals = list(map(float, s["values"]))
                offset = (idx - (len(bar_series) - 1) / 2) * bar_w
                c = s.get("color") or palette[idx % len(palette)]
                bars = ax.bar(x + offset, vals, width=bar_w * 0.9, color=c, label=s.get("name", f"Bar {idx + 1}"), zorder=3)
                max_v = max(abs(v) for v in vals) or 1.0
                for b, v in zip(bars, vals):
                    ax.text(b.get_x() + b.get_width() / 2, v + max_v * 0.02, _format_num(v), ha="center", va="bottom", fontsize=8.5, color=fg_primary)
            for idx, s in enumerate(line_series):
                vals = list(map(float, s["values"]))
                c = s.get("color") or palette[(len(bar_series) + idx) % len(palette)]
                ax2.plot(x, vals, color=c, marker="o", linewidth=2.4, markersize=6, label=s.get("name", f"Line {idx + 1}"), zorder=5)
                for xi, yi in zip(x, vals):
                    ax2.text(xi, yi, f" {_format_num(yi)}", va="bottom", ha="center", fontsize=8.5, fontweight="bold", color=c)
            ax.set_xticks(x)
            ax.set_xticklabels(categories, color=fg_primary, fontsize=10)
            ax.grid(axis="y", color=grid_color, linestyle="--", linewidth=0.7, alpha=0.7, zorder=0)
            ax2.spines["top"].set_visible(False)
            ax2.spines["left"].set_visible(False)
            ax2.spines["right"].set_color(grid_color)
            ax2.tick_params(axis="y", colors=fg_secondary, labelsize=9)
            h1, l1 = ax.get_legend_handles_labels()
            h2, l2 = ax2.get_legend_handles_labels()
            if h1 or h2:
                ax.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, labelcolor=fg_primary, fontsize=9, ncol=min(4, len(l1) + len(l2)))

        elif chart_type in {"line", "area"}:
            for idx, s in enumerate(series):
                vals = list(map(float, s["values"]))
                if len(vals) != len(categories):
                    raise ValueError(f"Series '{s.get('name', idx)}' length mismatch")
                c = s.get("color") or palette[idx % len(palette)]
                ax.plot(x, vals, color=c, marker="o", linewidth=2.5, markersize=6.5, label=s.get("name", f"Series {idx + 1}"), zorder=4)
                if chart_type == "area":
                    ax.fill_between(x, vals, color=c, alpha=0.16, zorder=2)
                max_v = max(vals) if vals else 1.0
                min_v = min(vals) if vals else 0.0
                span = (max_v - min_v) or 1.0
                for xi, yi in zip(x, vals):
                    ax.text(xi, yi + span * 0.04, _format_num(yi), ha="center", va="bottom", fontsize=9, fontweight="bold", color=fg_primary)
            ax.set_xticks(x)
            ax.set_xticklabels(categories, color=fg_primary, fontsize=10)
            ax.grid(axis="y", color=grid_color, linestyle="--", linewidth=0.7, alpha=0.7, zorder=0)

        else:  # default: bar
            bar_w = min(0.70 / max(1, n_series), 0.52)
            for idx, s in enumerate(series):
                vals = list(map(float, s["values"]))
                if len(vals) != len(categories):
                    raise ValueError(f"Series '{s.get('name', idx)}' length mismatch")
                offset = (idx - (n_series - 1) / 2) * bar_w
                c = s.get("color") or palette[idx % len(palette)]
                bars = ax.bar(x + offset, vals, width=bar_w * 0.9, color=c, label=s.get("name", f"Series {idx + 1}"), zorder=3)
                max_v = max(abs(v) for v in vals) or 1.0
                for b, v in zip(bars, vals):
                    ax.text(b.get_x() + b.get_width() / 2, v + max_v * 0.02, _format_num(v), ha="center", va="bottom", fontsize=9, fontweight="bold", color=fg_primary)
            ax.set_xticks(x)
            ax.set_xticklabels(categories, color=fg_primary, fontsize=10)
            ax.grid(axis="y", color=grid_color, linestyle="--", linewidth=0.7, alpha=0.7, zorder=0)
            ax.set_ylim(top=ax.get_ylim()[1] * 1.12)

        for sp in ("top", "right"):
            ax.spines[sp].set_visible(False)
        for sp in ("left", "bottom"):
            ax.spines[sp].set_color(grid_color)
        ax.tick_params(axis="y", colors=fg_secondary, labelsize=9)
        ax.tick_params(axis="x", colors=fg_primary, labelsize=10)
        if chart_type != "combo" and (n_series > 1 or series[0].get("name")):
            ax.legend(loc="upper right", frameon=False, labelcolor=fg_primary, fontsize=9, ncol=min(4, n_series))

    if title:
        fig.suptitle(title, x=0.04, y=0.96, ha="left", fontsize=14, fontweight="bold", color=fg_primary)
    if subtitle:
        fig.text(0.04, 0.895, subtitle, ha="left", fontsize=10, color=fg_secondary)
    if unit:
        fig.text(0.96, 0.94, f"单位: {unit}", ha="right", fontsize=9, color=fg_secondary)

    top_rect = 0.84 if (title or subtitle) else 0.94
    plt.tight_layout(rect=(0.02, 0.02, 0.98, top_rect))

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(str(out), dpi=dpi, transparent=transparent, facecolor=None if transparent else colors["surface"])
    plt.close(fig)

    inserted = _embed_image_into_pptx(out, insert_into) if insert_into else None
    return {
        "outputPath": str(out),
        "chartType": chart_type,
        "theme": theme["id"],
        "dpi": dpi,
        "requestedMode": requested_mode,
        "actualMode": "image",
        "fallbackUsed": fallback_used,
        "fallbackReason": fallback_reason,
        "insertedInto": inserted,
    }


def _wrap_cjk(text: str, max_units: float = 12.0) -> str:
    return "\n".join(wrap_cjk_text(text, max_units=max_units)) if text else ""


def _normalize_tree_node(node: Any) -> dict[str, Any]:
    if isinstance(node, str):
        return {"label": node, "sub": "", "children": []}
    return {
        "label": str(node.get("label", node.get("title", ""))),
        "sub": str(node.get("sub", node.get("desc", ""))),
        "children": [_normalize_tree_node(ch) for ch in node.get("children", [])],
    }


def generate_diagram(
    output_path: str,
    diagram_type: str,
    spec: dict[str, Any],
    theme_id: str = "executive-navy",
    title: str | None = None,
    dpi: int = 300,
    transparent: bool = False,
    width_in: float = 9.0,
    height_in: float = 5.2,
    insert_into: dict[str, Any] | None = None,
) -> dict[str, Any]:
    import matplotlib.pyplot as plt
    from matplotlib.patches import Circle, FancyArrowPatch, FancyBboxPatch, Polygon

    theme = get_theme(theme_id)
    colors = theme["colors"]
    configure_matplotlib_fonts(theme["typography"].get("headingFont"), style="sans")
    palette = colors["chartPalette"]

    fig, ax = plt.subplots(figsize=(width_in, height_in), dpi=dpi)
    if not transparent:
        fig.patch.set_facecolor(colors["surface"])
        ax.set_facecolor(colors["surface"])
    else:
        fig.patch.set_alpha(0.0)
        ax.patch.set_alpha(0.0)
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 100)
    ax.axis("off")

    content_top = 88 if title else 95
    if title:
        ax.text(3, 94, title, fontsize=15, fontweight="bold", color=colors["textPrimary"], va="center", ha="left")

    if diagram_type == "architecture":
        layers = spec.get("layers", [])
        if not layers:
            raise ValueError("architecture diagram requires spec.layers")
        n_layers = len(layers)
        usable_h = content_top - 6
        gap_y = 3.5
        layer_h = (usable_h - gap_y * (n_layers - 1)) / n_layers

        for li, layer in enumerate(layers):
            ly = content_top - (li + 1) * layer_h - li * gap_y
            layer_color = palette[li % len(palette)]
            bg_rect = FancyBboxPatch(
                (3, ly), 94, layer_h,
                boxstyle="round,pad=0.3,rounding_size=2.0",
                linewidth=1.2, edgecolor=layer_color, facecolor=colors["surfaceAlt"], alpha=0.9,
            )
            ax.add_patch(bg_rect)
            pill = FancyBboxPatch(
                (4.5, ly + 1.5), 17, layer_h - 3.0,
                boxstyle="round,pad=0.2,rounding_size=1.5",
                linewidth=0, facecolor=layer_color,
            )
            ax.add_patch(pill)
            pill_fg = pick_contrast_color(layer_color, colors["textOnDark"], colors["textPrimary"])
            ax.text(13, ly + layer_h / 2, _wrap_cjk(layer.get("name", f"Layer {li + 1}"), 7), ha="center", va="center", fontsize=10, fontweight="bold", color=pill_fg)

            nodes = layer.get("nodes", [])
            if nodes:
                nx0 = 23.5
                nw_total = 71.5
                ngap = 2.0
                nw = (nw_total - ngap * (len(nodes) - 1)) / len(nodes)
                max_u = max(6.0, nw * 0.42)
                for ni, node in enumerate(nodes):
                    nx = nx0 + ni * (nw + ngap)
                    nbox = FancyBboxPatch(
                        (nx, ly + 1.8), nw, layer_h - 3.6,
                        boxstyle="round,pad=0.2,rounding_size=1.5",
                        linewidth=1.0, edgecolor=colors["border"], facecolor=colors["surface"],
                    )
                    ax.add_patch(nbox)
                    label = node if isinstance(node, str) else node.get("label", "")
                    sub = "" if isinstance(node, str) else node.get("sub", "")
                    if sub:
                        ax.text(nx + nw / 2, ly + layer_h * 0.60, _wrap_cjk(label, max_u), ha="center", va="center", fontsize=9.5, fontweight="bold", color=colors["textPrimary"])
                        ax.text(nx + nw / 2, ly + layer_h * 0.32, _wrap_cjk(sub, max_u + 2), ha="center", va="center", fontsize=8, color=colors["textSecondary"])
                    else:
                        ax.text(nx + nw / 2, ly + layer_h / 2, _wrap_cjk(label, max_u), ha="center", va="center", fontsize=9.5, fontweight="bold", color=colors["textPrimary"])

            if li < n_layers - 1:
                arr = FancyArrowPatch(
                    (50, ly - 0.3), (50, ly - gap_y + 0.3),
                    arrowstyle="-|>,head_length=4,head_width=3",
                    color=colors["secondary"], linewidth=1.4,
                )
                ax.add_patch(arr)

    elif diagram_type == "flowchart":
        steps = spec.get("steps", [])
        if not steps:
            raise ValueError("flowchart diagram requires spec.steps")
        n = len(steps)
        gap = 3.2
        box_w = (92 - gap * (n - 1)) / n
        box_h = 44
        cy = content_top * 0.52 - box_h / 2
        max_u = max(6.0, box_w * 0.42)

        for i, step in enumerate(steps):
            bx = 4 + i * (box_w + gap)
            c = palette[i % len(palette)]
            card = FancyBboxPatch(
                (bx, cy), box_w, box_h,
                boxstyle="round,pad=0.3,rounding_size=2.2",
                linewidth=1.2, edgecolor=colors["border"], facecolor=colors["surfaceAlt"],
            )
            ax.add_patch(card)
            header = FancyBboxPatch(
                (bx, cy + box_h - 11), box_w, 11,
                boxstyle="round,pad=0.2,rounding_size=1.8",
                linewidth=0, facecolor=c,
            )
            ax.add_patch(header)
            h_fg = pick_contrast_color(c, colors["textOnDark"], colors["textPrimary"])
            ax.text(bx + box_w / 2, cy + box_h - 5.5, f"STEP {i + 1:02d}", ha="center", va="center", fontsize=9, fontweight="bold", color=h_fg)
            title_txt = step if isinstance(step, str) else step.get("title", "")
            desc_txt = "" if isinstance(step, str) else step.get("desc", "")
            ax.text(bx + box_w / 2, cy + box_h * 0.56, _wrap_cjk(title_txt, max_u), ha="center", va="center", fontsize=10.5, fontweight="bold", color=colors["textPrimary"])
            if desc_txt:
                ax.text(bx + box_w / 2, cy + box_h * 0.25, _wrap_cjk(desc_txt, max_u + 2), ha="center", va="center", fontsize=8.5, color=colors["textSecondary"])

            if i < n - 1:
                arr = FancyArrowPatch(
                    (bx + box_w + 0.4, cy + box_h / 2),
                    (bx + box_w + gap - 0.4, cy + box_h / 2),
                    arrowstyle="-|>,head_length=5,head_width=3.5",
                    color=colors["primary"], linewidth=1.8,
                )
                ax.add_patch(arr)

    elif diagram_type == "quadrant":
        x_label = spec.get("xAxis", "执行复杂度 / 成本 →")
        y_label = spec.get("yAxis", "业务影响 / 收益 ↑")
        quads = spec.get("quadrants", ["高收益·低成本", "高收益·高成本", "低收益·低成本", "低收益·高成本"])
        items = spec.get("items", [])

        cx, cy = 52, content_top * 0.50
        half_w, half_h = 38, content_top * 0.38
        q_rects = [
            (cx - half_w, cy + 1, half_w - 1, half_h - 1, colors["surfaceAlt"], quads[0] if len(quads) > 0 else ""),
            (cx + 1, cy + 1, half_w - 1, half_h - 1, colors["surfaceAlt"], quads[1] if len(quads) > 1 else ""),
            (cx - half_w, cy - half_h, half_w - 1, half_h - 1, colors["background"], quads[2] if len(quads) > 2 else ""),
            (cx + 1, cy - half_h, half_w - 1, half_h - 1, colors["background"], quads[3] if len(quads) > 3 else ""),
        ]
        for qx, qy, qw, qh, qbg, qtitle in q_rects:
            patch = FancyBboxPatch((qx, qy), qw, qh, boxstyle="round,pad=0.2,rounding_size=1.5", linewidth=0.9, edgecolor=colors["border"], facecolor=qbg)
            ax.add_patch(patch)
            ax.text(qx + 2, qy + qh - 3.5, qtitle, fontsize=9, fontweight="bold", color=colors["textSecondary"], va="top", ha="left")

        ax.plot([cx - half_w - 2, cx + half_w + 2], [cy, cy], color=colors["primary"], linewidth=1.4)
        ax.plot([cx, cx], [cy - half_h - 2, cy + half_h + 2], color=colors["primary"], linewidth=1.4)
        ax.text(cx + half_w + 1, cy - 3.5, x_label, ha="right", va="top", fontsize=9.5, fontweight="bold", color=colors["primary"])
        ax.text(cx - 2, cy + half_h + 3, y_label, ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=colors["primary"])

        for idx, item in enumerate(items):
            px = cx + (float(item.get("x", 0.5)) - 0.5) * 2 * (half_w - 5)
            py = cy + (float(item.get("y", 0.5)) - 0.5) * 2 * (half_h - 5)
            c = palette[idx % len(palette)]
            ax.scatter([px], [py], s=180, color=c, edgecolors=colors["surface"], linewidth=1.5, zorder=6)
            ax.text(px, py + 3.2, item.get("label", f"Item {idx + 1}"), ha="center", va="bottom", fontsize=9, fontweight="bold", color=colors["textPrimary"], zorder=7)

    elif diagram_type == "funnel":
        stages = spec.get("stages", [])
        if not stages:
            raise ValueError("funnel diagram requires spec.stages")
        n = len(stages)
        top_y = content_top - 4
        bot_y = 8
        stage_h = (top_y - bot_y) / n
        max_w = 72.0
        min_w = 24.0

        for i, st in enumerate(stages):
            w_top = max_w - (max_w - min_w) * (i / n)
            w_bot = max_w - (max_w - min_w) * ((i + 1) / n)
            y1 = top_y - i * stage_h
            y0 = y1 - stage_h * 0.88
            cx = 46.0
            verts = [
                (cx - w_top / 2, y1),
                (cx + w_top / 2, y1),
                (cx + w_bot / 2, y0),
                (cx - w_bot / 2, y0),
            ]
            c = palette[i % len(palette)]
            poly = Polygon(verts, closed=True, facecolor=c, edgecolor=colors["surface"], linewidth=1.5)
            ax.add_patch(poly)
            fg = pick_contrast_color(c, colors["textOnDark"], colors["textPrimary"])
            label = st.get("label", f"Stage {i + 1}")
            val = st.get("value", "")
            ax.text(cx, (y1 + y0) / 2, f"{label}  {val}".strip(), ha="center", va="center", fontsize=10.5, fontweight="bold", color=fg)
            if st.get("rate"):
                ax.text(cx + w_top / 2 + 3, (y1 + y0) / 2, str(st["rate"]), ha="left", va="center", fontsize=9.5, fontweight="bold", color=colors["secondary"])

    elif diagram_type == "roadmap":
        phases = spec.get("phases", [])
        if not phases:
            raise ValueError("roadmap diagram requires spec.phases")
        n = len(phases)
        gap = 2.4
        phase_w = (92 - gap * (n - 1)) / n
        axis_y = content_top - 14
        ax.plot([4, 96], [axis_y, axis_y], color=colors["border"], linewidth=2.5, zorder=1)
        max_u = max(7.0, phase_w * 0.45)

        for i, ph in enumerate(phases):
            px = 4 + i * (phase_w + gap)
            c = palette[i % len(palette)]
            # Header chevron / pill on timeline
            pill = FancyBboxPatch(
                (px, axis_y - 4.5), phase_w, 9.5,
                boxstyle="round,pad=0.2,rounding_size=2.0",
                linewidth=0, facecolor=c, zorder=3,
            )
            ax.add_patch(pill)
            fg = pick_contrast_color(c, colors["textOnDark"], colors["textPrimary"])
            period = str(ph.get("period", f"Phase {i + 1}"))
            name = str(ph.get("name", ""))
            hdr_txt = f"{period} · {name}" if name else period
            ax.text(px + phase_w / 2, axis_y + 0.2, _wrap_cjk(hdr_txt, max_u), ha="center", va="center", fontsize=9.5, fontweight="bold", color=fg, zorder=4)

            # Vertical drop stem
            ax.plot([px + phase_w / 2, px + phase_w / 2], [axis_y - 4.5, axis_y - 10], color=c, linewidth=1.6, zorder=2)

            # Milestones card below
            card_top = axis_y - 10
            card_h = card_top - 8
            card = FancyBboxPatch(
                (px, 8), phase_w, card_h,
                boxstyle="round,pad=0.3,rounding_size=2.0",
                linewidth=1.2, edgecolor=colors["border"], facecolor=colors["surfaceAlt"], zorder=2,
            )
            ax.add_patch(card)
            milestones = ph.get("milestones", ph.get("items", []))
            if milestones:
                step_h = (card_h - 6) / max(1, len(milestones))
                for mi, ms in enumerate(milestones[:5]):
                    my = card_top - 4 - (mi + 0.5) * step_h
                    dot = Circle((px + 3.2, my), radius=1.1, facecolor=c, edgecolor="none", zorder=4)
                    ax.add_patch(dot)
                    ms_txt = ms if isinstance(ms, str) else ms.get("title", "")
                    ax.text(px + 5.6, my, _wrap_cjk(ms_txt, max_u - 1.5), ha="left", va="center", fontsize=8.8, color=colors["textPrimary"], zorder=4)

    elif diagram_type == "cycle":
        steps = spec.get("steps", [])
        if not steps:
            raise ValueError("cycle diagram requires spec.steps")
        n = min(6, len(steps))
        steps = steps[:n]
        cx, cy = 50.0, content_top * 0.49
        rx, ry = 31.0, content_top * 0.34

        # Center hub
        center_label = str(spec.get("centerLabel", "持续闭环"))
        hub = Circle((cx, cy), radius=10.5, facecolor=colors["surfaceAlt"], edgecolor=colors["primary"], linewidth=1.8, zorder=3)
        ax.add_patch(hub)
        ax.text(cx, cy, _wrap_cjk(center_label, 6), ha="center", va="center", fontsize=10.5, fontweight="bold", color=colors["primary"], zorder=4)

        node_w = 21.0
        node_h = 15.0
        coords: list[tuple[float, float]] = []
        for i in range(n):
            angle = math.pi / 2 - (2 * math.pi * i / n)
            nx = cx + rx * math.cos(angle)
            ny = cy + ry * math.sin(angle)
            coords.append((nx, ny))

        # Curved connecting arrows between consecutive nodes
        for i in range(n):
            x1, y1 = coords[i]
            x2, y2 = coords[(i + 1) % n]
            arr = FancyArrowPatch(
                (x1, y1), (x2, y2),
                connectionstyle="arc3,rad=-0.22",
                arrowstyle="-|>,head_length=5,head_width=3.5",
                color=colors["secondary"],
                linewidth=1.8,
                shrinkA=28,
                shrinkB=28,
                zorder=2,
            )
            ax.add_patch(arr)

        for i, (st, (nx, ny)) in enumerate(zip(steps, coords)):
            c = palette[i % len(palette)]
            box = FancyBboxPatch(
                (nx - node_w / 2, ny - node_h / 2), node_w, node_h,
                boxstyle="round,pad=0.3,rounding_size=2.2",
                linewidth=1.4, edgecolor=c, facecolor=colors["surface"], zorder=5,
            )
            ax.add_patch(box)
            # Top color bar inside node
            bar = FancyBboxPatch(
                (nx - node_w / 2 + 0.5, ny + node_h / 2 - 2.6), node_w - 1.0, 2.2,
                boxstyle="round,pad=0.1,rounding_size=1.0",
                linewidth=0, facecolor=c, zorder=6,
            )
            ax.add_patch(bar)
            st_title = st if isinstance(st, str) else st.get("title", "")
            st_desc = "" if isinstance(st, str) else st.get("desc", "")
            if st_desc:
                ax.text(nx, ny + 1.8, _wrap_cjk(st_title, 9), ha="center", va="center", fontsize=9.8, fontweight="bold", color=c, zorder=7)
                ax.text(nx, ny - 3.6, _wrap_cjk(st_desc, 11), ha="center", va="center", fontsize=8.0, color=colors["textSecondary"], zorder=7)
            else:
                ax.text(nx, ny - 0.5, _wrap_cjk(st_title, 9), ha="center", va="center", fontsize=10.0, fontweight="bold", color=colors["textPrimary"], zorder=7)

    elif diagram_type == "matrix":
        rows = [str(r) for r in spec.get("rows", [])]
        cols = [str(c) for c in spec.get("columns", [])]
        cells = spec.get("cells", [])
        if not rows or not cols:
            raise ValueError("matrix diagram requires spec.rows and spec.columns")

        left_x = 4.0
        row_hdr_w = 18.0
        grid_x = left_x + row_hdr_w + 1.5
        grid_w = 96.0 - grid_x
        col_w = grid_w / len(cols)
        col_hdr_h = 10.0
        grid_top = content_top - col_hdr_h - 1.5
        grid_h = grid_top - 6.0
        row_h = grid_h / len(rows)

        # Column headers
        for ci, col_name in enumerate(cols):
            cx = grid_x + ci * col_w
            c = palette[ci % len(palette)]
            hdr = FancyBboxPatch(
                (cx + 0.5, grid_top + 1.2), col_w - 1.0, col_hdr_h - 0.6,
                boxstyle="round,pad=0.2,rounding_size=1.5",
                linewidth=0, facecolor=c,
            )
            ax.add_patch(hdr)
            fg = pick_contrast_color(c, colors["textOnDark"], colors["textPrimary"])
            ax.text(cx + col_w / 2, grid_top + 1.2 + (col_hdr_h - 0.6) / 2, _wrap_cjk(col_name, max(6.0, col_w * 0.42)), ha="center", va="center", fontsize=9.5, fontweight="bold", color=fg)

        # Rows & cells
        for ri, row_name in enumerate(rows):
            ry = grid_top - (ri + 1) * row_h
            rhdr = FancyBboxPatch(
                (left_x, ry + 0.6), row_hdr_w, row_h - 1.2,
                boxstyle="round,pad=0.2,rounding_size=1.5",
                linewidth=1.0, edgecolor=colors["border"], facecolor=colors["surfaceAlt"],
            )
            ax.add_patch(rhdr)
            ax.text(left_x + row_hdr_w / 2, ry + row_h / 2, _wrap_cjk(row_name, 8), ha="center", va="center", fontsize=9.5, fontweight="bold", color=colors["primary"])

            row_vals = cells[ri] if ri < len(cells) else []
            for ci in range(len(cols)):
                cx = grid_x + ci * col_w
                val = str(row_vals[ci]) if ci < len(row_vals) else "—"
                cell_bg = colors["surface"] if ri % 2 == 0 else colors["surfaceAlt"]
                box = FancyBboxPatch(
                    (cx + 0.5, ry + 0.6), col_w - 1.0, row_h - 1.2,
                    boxstyle="round,pad=0.2,rounding_size=1.2",
                    linewidth=0.9, edgecolor=colors["border"], facecolor=cell_bg,
                )
                ax.add_patch(box)
                txt_color = colors["success"] if val.startswith(("✓", "高", "强")) else colors["textPrimary"]
                ax.text(cx + col_w / 2, ry + row_h / 2, _wrap_cjk(val, max(6.0, col_w * 0.42)), ha="center", va="center", fontsize=9.0, fontweight="bold" if txt_color != colors["textPrimary"] else "normal", color=txt_color)

    elif diagram_type == "tree":
        raw_root = spec.get("root")
        if not raw_root:
            raise ValueError("tree diagram requires spec.root")
        root = _normalize_tree_node(raw_root)

        # Compute depth and assign (x, y) positions bottom-up for leaf spans
        levels: dict[int, list[dict[str, Any]]] = {}

        def _measure(node: dict[str, Any], depth: int) -> int:
            node["_depth"] = depth
            levels.setdefault(depth, []).append(node)
            if not node["children"]:
                node["_leaves"] = 1
                return 1
            total = sum(_measure(ch, depth + 1) for ch in node["children"])
            node["_leaves"] = total
            return total

        total_leaves = _measure(root, 0)
        max_depth = max(levels.keys()) if levels else 0
        usable_h = content_top - 10
        row_step = usable_h / max(1, max_depth + 1)

        def _assign_pos(node: dict[str, Any], x_start: float, x_end: float) -> None:
            node["_x"] = (x_start + x_end) / 2
            node["_y"] = content_top - (node["_depth"] + 0.5) * row_step
            if node["children"]:
                cur = x_start
                span = x_end - x_start
                for ch in node["children"]:
                    w_ch = span * (ch["_leaves"] / node["_leaves"])
                    _assign_pos(ch, cur, cur + w_ch)
                    cur += w_ch

        _assign_pos(root, 4.0, 96.0)
        node_h = min(13.0, row_step * 0.58)
        base_w = min(22.0, 86.0 / max(1, total_leaves) - 2.0)

        def _draw_edges(node: dict[str, Any]) -> None:
            px, py = node["_x"], node["_y"] - node_h / 2
            for ch in node["children"]:
                cx_c, cy_c = ch["_x"], ch["_y"] + node_h / 2
                mid_y = (py + cy_c) / 2
                ax.plot([px, px, cx_c, cx_c], [py, mid_y, mid_y, cy_c], color=colors["border"], linewidth=1.6, zorder=1)
                _draw_edges(ch)

        def _draw_nodes(node: dict[str, Any]) -> None:
            depth = node["_depth"]
            c = palette[depth % len(palette)]
            nw = max(13.0, base_w * (1.25 if depth == 0 else 1.0))
            nx = node["_x"] - nw / 2
            ny = node["_y"] - node_h / 2
            is_root = depth == 0
            bg = c if is_root else colors["surface"]
            fg = pick_contrast_color(c, colors["textOnDark"], colors["textPrimary"]) if is_root else colors["textPrimary"]
            patch = FancyBboxPatch(
                (nx, ny), nw, node_h,
                boxstyle="round,pad=0.2,rounding_size=1.8",
                linewidth=1.4, edgecolor=c, facecolor=bg, zorder=3,
            )
            ax.add_patch(patch)
            max_u = max(5.5, nw * 0.42)
            if node["sub"] and not is_root:
                ax.text(node["_x"], node["_y"] + node_h * 0.16, _wrap_cjk(node["label"], max_u), ha="center", va="center", fontsize=9.2, fontweight="bold", color=c, zorder=4)
                ax.text(node["_x"], node["_y"] - node_h * 0.22, _wrap_cjk(node["sub"], max_u + 1.5), ha="center", va="center", fontsize=7.8, color=colors["textSecondary"], zorder=4)
            else:
                ax.text(node["_x"], node["_y"], _wrap_cjk(node["label"], max_u), ha="center", va="center", fontsize=10.0 if is_root else 9.2, fontweight="bold", color=fg, zorder=4)
            for ch in node["children"]:
                _draw_nodes(ch)

        _draw_edges(root)
        _draw_nodes(root)

    else:
        valid = ", ".join(ALL_DIAGRAM_TYPES)
        raise ValueError(f"Unsupported diagram_type '{diagram_type}'. Supported: {valid}")

    plt.tight_layout(pad=0.3)
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(str(out), dpi=dpi, transparent=transparent, facecolor=None if transparent else colors["surface"])
    plt.close(fig)

    inserted = _embed_image_into_pptx(out, insert_into) if insert_into else None
    return {
        "outputPath": str(out),
        "diagramType": diagram_type,
        "theme": theme["id"],
        "dpi": dpi,
        "insertedInto": inserted,
    }
