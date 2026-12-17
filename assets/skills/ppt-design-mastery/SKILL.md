---
name: ppt-design-mastery
description: PPT visual design, 16:9 grid geometry, typography hierarchy, 60-30-10 color theory, 12 universal layouts, 8 diagram types, native charts, template theme cloning, and visual verification workflow using PPT Studio v1.0 tools.
---

# PPT Design & Beautification Mastery

Use this skill whenever creating a new PowerPoint presentation (`.pptx`) or inspecting/polishing/redesigning an existing deck so that every slide looks like it came from a top consulting or design studio rather than a plain text dump.

Always finish with `ppt_audit` and `ppt_render_preview` (or `document_render` if available) to visually inspect rendered PNGs and `contact-sheet.png`.

## 1. Visual Design Principles (Non-Negotiable Rules)

### 1.1 Canvas & Grid Geometry (16:9 Widescreen)
- Standard canvas: `13.333 in × 7.5 in`.
- Safe margins: `0.70 in` left/right, `0.55 in` top/bottom (content box width ≈ `11.93 in`, height ≈ `6.40 in`).
- Consistent gutter between columns/cards: `0.25 in` to `0.30 in`.
- Never place shapes or text boxes flush against slide edges or overlapping each other unintentionally.
- Target **25%–40% whitespace** per slide. If a slide exceeds ~55% ink coverage, split it or refactor with `ppt_redesign_slide`.

### 1.2 Typography Hierarchy & CJK Anti-Overflow
- Limit to **1–2 font families** per deck (PPT Studio automatically resolves cross-platform CJK/Kaiti fallbacks and sets `a:ea` OOXML font faces via `fonts.py`).
- Enforce a clear 4-tier size scale:
  1. **Cover Title**: `38–44 pt`, Bold
  2. **Slide Title (Action Title)**: `24–28 pt`, Bold — always write an *insightful takeaway*, never a generic label.
  3. **Card / Section Header**: `15–18 pt`, Bold
  4. **Body / Bullets**: `13–15 pt`, Regular (never drop body text below `11 pt`; reserve `10–11 pt` strictly for footers/captions/sources).
- Line spacing: `1.20x–1.35x` for body paragraphs; `4–8 pt` paragraph space-after.

### 1.3 Color Discipline (60-30-10 Rule & WCAG Contrast)
- **60%** Background canvas (`background` token)
- **30%** Cards, containers, subtle surfaces (`surface` / `surfaceAlt` tokens)
- **10%** Primary brand color + 1 Accent color (`primary` / `accent` tokens)
- Never use raw `#000000` black text on pure `#FFFFFF` or garish `#FF0000` / `#0000FF` defaults.
- Ensure text contrast ratio ≥ **4.5:1** against its immediate container/background.

### 1.4 12 Universal Layouts & 8 Diagram Archetypes
Replace text walls with high-craft archetypes:
- **Opening & Navigation**: `cover`, `agenda`, `section_divider`, `closing`
- **Metrics & Capabilities**: `kpi_cards`, `bento_grid`, `styled_table`
- **Comparison & Process**: `two_column_comparison`, `timeline_steps`
- **Insights & Conclusions**: `chart_with_insights`, `quote_highlight`, `takeaways`
- **Charts (`ppt_generate_chart`)**: `bar`, `horizontal_bar`, `line`, `area`, `donut` (supports `mode: "native"` for editable PowerPoint/WPS charts!), plus `radar`, `waterfall`, `combo` (300 DPI PNG with graceful fallback).
- **Diagrams (`ppt_generate_diagram`)**: `architecture`, `flowchart`, `quadrant`, `funnel`, `roadmap`, `cycle`, `matrix`, `tree`.

## 2. Recommended PPT Studio v1.0 Workflows

### Scenario A: Build a Full Deck from Scratch (Fastest)
1. Call `ppt_list_themes` (8 curated built-in themes + any custom themes extracted via `ppt_extract_theme`).
2. Design a Blueprint JSON array combining varied layouts (`cover` → `agenda` → `kpi_cards` / `bento_grid` / `chart_with_insights` / `styled_table` / `timeline_steps` → `takeaways` → `closing`), including `section`, `durationMin`, `speakerNotes`, and inline `visual` charts/diagrams.
3. Call `ppt_build_deck` once — it generates all slides, accurate page numbers, header breadcrumbs, visuals, notes, and runs `ppt_audit` automatically.
4. Call `ppt_render_preview` to inspect `contact-sheet.png` and per-slide PNGs.

### Scenario B: Inspect, Redesign & Beautify an Existing `.pptx`
1. Call `ppt_inspect` to read structure, dimensions, text, visuals, and speaker notes, and `ppt_audit` for a 0–100 score.
2. If matching a corporate/school template, call `ppt_extract_theme` on the `.pptx`/`.potx` first.
3. Call `ppt_beautify` (enable `migrateToWidescreen: true` for legacy 4:3 decks; `GroupShape` children are safely styled recursively).
4. For dense text-wall slides, call `ppt_redesign_slide` to refactor them into `bento_grid`, `kpi_cards`, `takeaways`, or `chart_with_insights` while protecting existing pictures and native charts.
5. Verify with `ppt_audit` + `ppt_render_preview`.
