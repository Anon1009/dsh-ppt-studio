---
name: ppt-design-mastery
description: PPT visual design, layout grid, typography hierarchy, 60-30-10 color theory, chart styling, and beautification workflow using PPT Studio tools.
---

# PPT Design & Beautification Mastery

Use this skill whenever creating a new PowerPoint presentation (`.pptx`) or polishing/redesigning an existing deck so that every slide looks like it came from a top consulting or design studio rather than a plain text dump.

If `office_render` is available (via the `office` skill), always render finished or beautified slides to images at the end to perform a visual check.

## 1. Visual Design Principles (Non-Negotiable Rules)

### 1.1 Canvas & Grid Geometry (16:9 Widescreen)
- Standard canvas: `13.333 in × 7.5 in`.
- Safe margins: `0.70 in` left/right, `0.55 in` top/bottom (content box width ≈ `11.93 in`, height ≈ `6.40 in`).
- Consistent gutter between columns/cards: `0.25 in` to `0.30 in`.
- Never place shapes or text boxes flush against slide edges or overlapping each other unintentionally.
- Target **25%–40% whitespace** per slide. If a slide exceeds ~55% ink coverage, split it into two slides or convert prose into structured cards.

### 1.2 Typography Hierarchy
- Limit to **1–2 font families** per deck (e.g., `Microsoft YaHei` or `PingFang SC` for CJK + `Aptos` / `Inter` / `Segoe UI` for Latin).
- Enforce a clear 4-tier size scale:
  1. **Cover Title**: `38–44 pt`, Bold
  2. **Slide Title (Action Title)**: `24–28 pt`, Bold — always write an *insightful takeaway* (e.g., `"Q3 营收同比增长 34%，主要由企业版订阅驱动"`), never a generic label like `"市场分析"`.
  3. **Card / Section Header**: `15–18 pt`, Bold
  4. **Body / Bullets**: `13–15 pt`, Regular (never drop body text below `11 pt`; reserve `10–11 pt` strictly for footers/captions/sources).
- Line spacing: `1.20x–1.35x` for body paragraphs; `4–8 pt` paragraph space-after.

### 1.3 Color Discipline (60-30-10 Rule & WCAG Contrast)
- **60%** Background canvas (`background` token)
- **30%** Cards, containers, subtle surfaces (`surface` / `surfaceAlt` tokens)
- **10%** Primary brand color + 1 Accent color (`primary` / `accent` tokens)
- Never use raw `#000000` black text on pure `#FFFFFF` or garish `#FF0000` / `#0000FF` defaults.
- Ensure text contrast ratio ≥ **4.5:1** against its immediate container/background.

### 1.4 Anti-Slop Layout Transformations
When beautifying or drafting content, replace boring patterns with high-craft equivalents:
- **Wall of bullets** → **3-column or 4-column Cards** (`kpi_cards` or rounded surface cards with top/left accent stripe + bold keyword header + 2-line concise description).
- **Before/After or Pros/Cons list** → **Two-Column Contrast Layout** (`two_column_comparison`).
- **Sequential steps / Roadmap** → **Horizontal Timeline / Stepper** (`timeline_steps`) or **Flowchart Diagram** (`ppt_generate_diagram`).
- **Numeric tables or dense stats** → **Chart + Key Insights Split** (`chart_with_insights` + `ppt_generate_chart` with direct data labels and zero chart-junk).
- **Architecture / System explanations** → **Layered Architecture Diagram** (`ppt_generate_diagram` with `type: "architecture"`).

## 2. Recommended PPT Studio Workflow

### Scenario A: Beautify an Existing `.pptx`
1. Call `ppt_audit` on the input `.pptx` to get the 0–100 design score and exact per-slide issues (overflows, overlaps, tiny fonts, low contrast, text walls, misalignment).
2. Call `ppt_list_themes` and select an appropriate theme (`executive-navy`, `minimal-ivory`, `tech-obsidian`, `academic-emerald`, `editorial-terracotta`, `morandi-slate`), or call `ppt_get_theme` for exact tokens.
3. Call `ppt_beautify` to normalize fonts, apply the unified color palette, fix low-contrast text, upgrade table styling, align nearby edges, and add clean header accents & slide numbers.
4. For any slide flagged by `ppt_audit` as a "text wall" or "missing visuals", replace or supplement it using `ppt_generate_chart`, `ppt_generate_diagram`, or `ppt_apply_layout`.
5. Run `ppt_audit` again to verify score improvement, and call `office_render` (if available) to visually inspect the rendered slides.

### Scenario B: Create a New High-Craft `.pptx`
1. Call `ppt_get_theme` for the target audience's theme.
2. Plan a narrative arc where every slide title states the conclusion.
3. Use `ppt_apply_layout` for structured pages (`cover`, `section_divider`, `kpi_cards`, `two_column_comparison`, `timeline_steps`, `chart_with_insights`) and `ppt_generate_chart` / `ppt_generate_diagram` for crisp 300-DPI visuals synced to the same theme.
4. Finish with `ppt_audit` (target score ≥ 85) and `office_render` visual verification.
