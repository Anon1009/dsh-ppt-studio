# PPT Studio (v1.0.0)

PPT Studio equips DeepSeek Harness agents with a complete presentation creation, refactoring, auditing, native-charting, and visual-preview pipeline — plus a dedicated **35-minute Primary School Chinese Classroom** courseware sub-plugin.

## 4 Modular Sub-Plugins

Each row in `cordis.patch.yml` can be enabled, disabled, or configured independently:

1. **`dsh-ppt-studio/design-skill`**
   - **Skill**: `ppt-design-mastery` — 16:9 safe grid, 4-tier typography scale, 60-30-10 color discipline, WCAG contrast, and anti-wall-of-text design rules.
   - **Tools**: `ppt_list_themes`, `ppt_get_theme`, `ppt_extract_theme` (extracts color palette & fonts from any existing `.pptx`/`.potx` template and persists them to the user cache so all tools can reuse them).
   - **8 Built-In Themes**: `executive-navy`, `minimal-ivory`, `tech-obsidian`, `academic-emerald`, `editorial-terracotta`, `morandi-slate`, plus 2 eye-care classroom themes (`warm-storybook`, `ink-ricepaper`).

2. **`dsh-ppt-studio/beautifier`**
   - **Tools**:
     - `ppt_inspect`: Structurally reads dimensions, aspect ratio, titles, bullets, image/table/chart/group counts, speaker notes, and duration tags.
     - `ppt_build_deck`: Builds an entire cohesive 16:9 `.pptx` in one call from a Blueprint JSON (header breadcrumbs, accurate page numbers, inline charts/diagrams, `durationMin`, `speakerNotes`) with automatic `ppt_audit`.
     - `ppt_apply_layout`: 12 universal layouts (`cover`, `section_divider`, `agenda`, `kpi_cards`, `bento_grid`, `two_column_comparison`, `timeline_steps`, `chart_with_insights`, `styled_table`, `quote_highlight`, `takeaways`, `closing`).
     - `ppt_audit`: 0–100 scoring across general design checks and `profile: "primary_chinese"` classroom checks (projector font redline ≥24pt body / ≥18pt aux, banned AI-ese jargon detector, sentence length, grade-band word limits, and 35-min duration verification).
     - `ppt_beautify`: Non-destructive deck beautification with `migrateToWidescreen` (4:3 → 16:9 preserving picture/chart aspect ratios) and recursive `GroupShape` safety.
     - `ppt_redesign_slide`: Refactors a text-wall slide into a structured layout while preserving existing images, native charts, and notes.
     - `ppt_render_preview`: Auto-detects LibreOffice Headless + `pdftoppm` to render per-slide PNGs and a labeled `contact-sheet.png`; gracefully degrades with platform-specific install instructions if missing.

3. **`dsh-ppt-studio/visuals`**
   - **Tools**:
     - `ppt_generate_chart`: Supports `mode: "image" | "native"`. Writes editable PowerPoint/WPS native charts for `bar`, `horizontal_bar`, `line`, `area`, `donut`, and gracefully falls back to 300-DPI PNG for `radar`, `waterfall`, `combo`.
     - `ppt_generate_diagram`: 8 theme-synced diagrams (`architecture`, `flowchart`, `quadrant`, `funnel`, `roadmap`, `cycle`, `matrix`, `tree`) backed by `python/fonts.py` cross-platform CJK font fallback & width-aware wrapping.

4. **`dsh-ppt-studio/classroom` (Primary School Chinese 35-Minute Edition)**
   - **Skill**: `primary-chinese-courseware` — 35-minute 5-stage pacing (`趣导入 0–3m → 初读识字 3–10m → 精读品味 10–23m → 闯关写字 23–29m → 小结任务 29–35m`), anti-AI-ese / plain classroom language rules, and spoken teacher-notes templates.
   - **Grade Band Switch (`gradeBand`)**: `lower` (Grades 1–2, pinyin on, ≤35 chars/slide), `middle` (Grades 3–4, key pinyin on, ≤50 chars/slide), `upper` (Grades 5–6, pinyin off by default, ≤65 chars/slide).
   - **Tools**:
     - `ppt_plan_chinese_lesson`: Produces a 5-stage 35-minute lesson plan and directly executable `ppt_build_deck` Blueprint JSON.
     - `ppt_apply_classroom_layout`: 6 classroom 16:9 layouts — `story_opener`, `hanzi_tianzige` (vector dashed Tianzige + pinyin + Kaiti exemplar + red tricky-stroke callout), `reading_passage`, `poem_appreciation`, `classroom_quiz` (auto-generates paired Question + Answer Reveal slides), and `lesson_wrapup`.

## Configuration & Stratified Python Dependencies

- `python/requirements-core.txt` (`python-pptx`, `Pillow`) is installed on demand for core PPTX/classroom/native-chart tools; `python/requirements-visuals.txt` adds `matplotlib` only when raster charts or diagrams are invoked.
- Set `pipIndexUrl` in plugin config or `DSH_PPT_PIP_INDEX_URL` in environment for custom PyPI mirrors.
- Run `npx dsh-ppt-studio-setup --level core|visuals [--index-url <url>]` to pre-warm the isolated cache venv offline or ahead of time.
