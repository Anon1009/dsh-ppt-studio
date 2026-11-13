"""High-DPI theme-synced statistical chart and structured diagram generator for PPTX."""

from __future__ import annotations

import math
import textwrap
from pathlib import Path
from typing import Any

import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch, Polygon
import numpy as np
from pptx import Presentation
from pptx.util import Inches

from themes import configure_matplotlib_fonts, get_theme, pick_contrast_color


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


def generate_chart(
    output_path: str,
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
) -> dict[str, Any]:
    if not categories:
        raise ValueError("categories must be a non-empty list")
    if not series:
        raise ValueError("series must be a non-empty list")

    theme = get_theme(theme_id)
    colors = theme["colors"]
    configure_matplotlib_fonts(theme["typography"].get("headingFont"))

    bg_color = "none" if transparent else colors["surface"]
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
        for idx_b, bar in enumerate(bars):
            v = vals[idx_b]
            top_y = bottoms[idx_b] + heights[idx_b]
            label = f"{'+' if v > 0 and idx_b > 0 and idx_b < len(vals) - 1 else ''}{_format_num(v)}"
            ax.text(bar.get_x() + bar.get_width() / 2, top_y + max(heights) * 0.025, label, ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=fg_primary)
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
        "insertedInto": inserted,
    }


def _wrap_text(text: str, width: int = 16) -> str:
    return "\n".join(textwrap.wrap(text, width=width)) if text else ""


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
    theme = get_theme(theme_id)
    colors = theme["colors"]
    configure_matplotlib_fonts(theme["typography"].get("headingFont"))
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
            # Layer label pill on left
            pill = FancyBboxPatch(
                (4.5, ly + 1.5), 17, layer_h - 3.0,
                boxstyle="round,pad=0.2,rounding_size=1.5",
                linewidth=0, facecolor=layer_color,
            )
            ax.add_patch(pill)
            pill_fg = pick_contrast_color(layer_color, colors["textOnDark"], colors["textPrimary"])
            ax.text(13, ly + layer_h / 2, _wrap_text(layer.get("name", f"Layer {li + 1}"), 10), ha="center", va="center", fontsize=10, fontweight="bold", color=pill_fg)

            nodes = layer.get("nodes", [])
            if nodes:
                nx0 = 23.5
                nw_total = 71.5
                ngap = 2.0
                nw = (nw_total - ngap * (len(nodes) - 1)) / len(nodes)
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
                        ax.text(nx + nw / 2, ly + layer_h * 0.60, _wrap_text(label, 14), ha="center", va="center", fontsize=9.5, fontweight="bold", color=colors["textPrimary"])
                        ax.text(nx + nw / 2, ly + layer_h * 0.32, _wrap_text(sub, 16), ha="center", va="center", fontsize=8, color=colors["textSecondary"])
                    else:
                        ax.text(nx + nw / 2, ly + layer_h / 2, _wrap_text(label, 14), ha="center", va="center", fontsize=9.5, fontweight="bold", color=colors["textPrimary"])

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
            ax.text(bx + box_w / 2, cy + box_h * 0.56, _wrap_text(title_txt, 12), ha="center", va="center", fontsize=10.5, fontweight="bold", color=colors["textPrimary"])
            if desc_txt:
                ax.text(bx + box_w / 2, cy + box_h * 0.25, _wrap_text(desc_txt, 14), ha="center", va="center", fontsize=8.5, color=colors["textSecondary"])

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
    else:
        raise ValueError(f"Unsupported diagram_type '{diagram_type}'. Supported: architecture, flowchart, quadrant, funnel")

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
