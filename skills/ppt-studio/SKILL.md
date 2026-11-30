---
name: ppt-studio
description: "Create, inspect, audit, beautify, redesign, and visually preview PowerPoint (.pptx) presentations — including 8 curated themes + template theme cloning, 12 universal 16:9 layouts, native editable charts & 8 structured diagrams, LibreOffice contact-sheet previews, AND a complete 35-minute Primary School Chinese Classroom (小学语文课件、田字格识字、课文精读、古诗赏析、互动闯关与去 AI 味体检) courseware suite. Use whenever the user asks to make, polish, inspect, or convert a PPT/PPTX deck or prepare a primary school Chinese lesson slide deck."
---

# PPT Studio (Standalone Agent Skill — v1.0.0)

This self-contained skill bundles the complete Python PPT Studio v1.0 engine (`scripts/cli.py`, 10 Python modules, `assets/themes.json`, and `references/primary-chinese-courseware.md`) so any Agent Skills–compatible client (Antigravity Desktop/Cloud, `.agents/skills`, Claude Code, Codex, etc.) can create, inspect, audit, beautify, redesign, and preview `.pptx` decks with zero external repo setup.

## 1. Quick Setup

### Step A: Locate the Skill Directory (`SKILL_DIR`)
- **Local installation** (e.g., `~/.agents/skills/ppt-studio`, `~/.gemini/antigravity/skills/ppt-studio`, or `<workspace>/.agents/skills/ppt-studio`): `scripts/cli.py`, `assets/themes.json`, and `references/primary-chinese-courseware.md` are already located right next to this `SKILL.md`.
- **Cloud / virtualized skill store**: if `scripts/` is not materialized on disk yet, fetch the bundled files via `get_skill_resources` (`scripts/*.py`, `scripts/requirements-*.txt`, `assets/themes.json`, and `references/primary-chinese-courseware.md`) preserving the sibling `scripts/` and `assets/` directory structure.

### Step B: Ensure Python Dependencies (Stratified)
```bash
# Core tier (inspect, audit, beautify, apply_layout, build_deck, redesign_slide, extract_theme, classroom, native charts, preview):
python3 -c "import pptx, PIL" 2>/dev/null || pip install -r "$SKILL_DIR/scripts/requirements-core.txt"

# Visuals tier (only needed when generating 300-DPI PNG charts or 8 structured diagrams):
python3 -c "import matplotlib" 2>/dev/null || pip install -r "$SKILL_DIR/scripts/requirements-visuals.txt"
```
(Optional mirror acceleration: add `-i https://pypi.tuna.tsinghua.edu.cn/simple` or set `DSH_PPT_PIP_INDEX_URL`.)

### Step C: Invoke `scripts/cli.py` via JSON stdin
Every command reads JSON from `stdin` and writes structured JSON to `stdout`:
```bash
python3 "$SKILL_DIR/scripts/cli.py" <command> <<'EOF'
{ ...json payload... }
EOF
```

---

## 2. Design Principles & Available Themes

### 8 Built-In Themes (`assets/themes.json`)
- **Business & Tech**: `executive-navy` (深海蓝+琥珀金), `minimal-ivory` (极简暖白), `tech-obsidian` (科技暗夜), `academic-emerald` (学术墨绿金), `editorial-terracotta` (杂志陶土暖橙), `morandi-slate` (莫兰迪灰蓝)
- **Primary Chinese Classroom Eye-Care**: `warm-storybook` (暖阳绘本风), `ink-ricepaper` (水墨宣纸风)
- **Custom Templates**: Run `extract_theme` on any `.pptx`/`.potx` to extract and cache custom theme IDs automatically loaded by all commands.

### Non-Negotiable Visual Rules
- Standard 16:9 canvas (`13.333 in × 7.5 in`), 25%–40% whitespace, 60-30-10 color balance, WCAG AA contrast (≥ 4.5:1 body, ≥ 3:1 large text).
- Action titles (state conclusions, not generic labels).
- Never pile walls of bullets — map content to structured layouts (`bento_grid`, `kpi_cards`, `two_column_comparison`, `timeline_steps`, `styled_table`, `chart_with_insights`, `takeaways`, `quote_highlight`).
- CJK & Kaiti fonts are auto-resolved cross-platform by `scripts/fonts.py` (sets OOXML `a:ea` + `fit_font_size` anti-overflow).

---

## 3. CLI Command Reference (`scripts/cli.py <command>`)

### A. Read, Audit, Beautify & Redesign Existing Decks
1. **`inspect`** — Structured PPTX reader:
   ```json
   { "inputPath": "deck.pptx" }
   ```
2. **`audit`** — 0–100 aesthetic & layout auditor (or Primary Chinese classroom redline auditor):
   ```json
   {
     "inputPath": "deck.pptx",
     "profile": "general",
     "gradeBand": "middle",
     "targetMinutes": 35
   }
   ```
   Use `"profile": "primary_chinese"` to check classroom projector font redlines (body ≥ 24pt, aux ≥ 18pt), banned AI-ese jargon, long sentences, grade-band word limits (35/50/65 chars), and 35-min total pacing.
3. **`beautify`** — Non-destructive theme & typography upgrade (recursive `GroupShape` safe, smart 4:3→16:9 widescreen migration):
   ```json
   {
     "inputPath": "old.pptx",
     "outputPath": "nice.pptx",
     "theme": "executive-navy",
     "options": {
       "migrateToWidescreen": true,
       "normalizeFonts": true,
       "applyThemeColors": true,
       "fixContrast": true,
       "fixAlignment": true,
       "upgradeTables": true,
       "addHeaderAccent": true,
       "addSlideNumbers": true
     }
   }
   ```
4. **`redesign_slide`** — Refactor a text-wall slide into a structured layout while preserving original images, native charts, and speaker notes:
   ```json
   {
     "inputPath": "old.pptx",
     "slideIndex": 3,
     "layoutType": "bento_grid",
     "theme": "executive-navy",
     "preserveVisuals": true
   }
   ```
5. **`extract_theme`** — Clone colors & fonts from an existing `.pptx`/`.potx` into the persistent custom-theme cache:
   ```json
   { "inputPath": "corp.potx", "themeId": "corp-brand", "themeName": "公司品牌主题", "save": true }
   ```

### B. One-Shot Deck Building & 12 Universal Layouts
6. **`build_deck`** — Build an entire cohesive `.pptx` from Blueprint JSON in one call (header nav pills, accurate page numbers, inline charts/diagrams, `durationMin`, `speakerNotes`, and automatic `audit`):
   ```json
   {
     "outputPath": "report.pptx",
     "theme": "executive-navy",
     "title": "Q3 业务复盘",
     "showHeaderNav": true,
     "showPageNumbers": true,
     "slides": [
       { "layout": "cover", "durationMin": 2, "speakerNotes": "开场", "data": { "title": "Q3 复盘", "subtitle": "核心增长洞察", "meta": "战略部" } },
       {
         "layout": "chart_with_insights",
         "section": "营收",
         "durationMin": 5,
         "data": { "title": "Q4 收入创新高", "insights": [{ "title": "同比 +42%", "detail": "企业版续费驱动" }] },
         "visual": {
           "kind": "chart",
           "mode": "native",
           "chartType": "bar",
           "title": "季度营收",
           "categories": ["Q1", "Q2", "Q3", "Q4"],
           "series": [{ "name": "营收", "values": [100, 140, 190, 230] }]
         }
       },
       { "layout": "closing", "data": { "title": "感谢聆听 · Q&A" } }
     ]
   }
   ```
   - **12 universal `layout` values**: `cover`, `section_divider`, `agenda`, `kpi_cards`, `bento_grid`, `two_column_comparison`, `timeline_steps`, `chart_with_insights`, `styled_table`, `quote_highlight`, `takeaways`, `closing`.
   - Also accepts all **6 primary-Chinese classroom layouts** directly in `slides[]`.
7. **`apply_layout`** — Append a single slide using any of the 12 universal layouts:
   ```json
   { "pptxPath": "deck.pptx", "layoutType": "kpi_cards", "theme": "executive-navy", "data": { ... } }
   ```

### C. Charts (Native Editable & 300 DPI) & 8 Diagrams
8. **`generate_chart`** — `chartType`: `bar`, `horizontal_bar`, `line`, `area`, `donut`, `radar`, `waterfall`, `combo`.
   - Set `"mode": "native"` with `insertInto` to write editable PowerPoint/WPS native charts (`bar`/`horizontal_bar`/`line`/`area`/`donut`); unsupported types (`radar`/`waterfall`/`combo`) gracefully degrade to 300-DPI PNG.
   ```json
   {
     "outputPath": "rev.png",
     "chartType": "bar",
     "mode": "native",
     "categories": ["Q1", "Q2", "Q3"],
     "series": [{ "name": "营收", "values": [100, 145, 210] }],
     "theme": "executive-navy",
     "insertInto": { "pptxPath": "deck.pptx", "slideIndex": 2, "leftIn": 0.8, "topIn": 1.6, "widthIn": 7.0, "heightIn": 4.4 }
   }
   ```
9. **`generate_diagram`** — `diagramType` (8 types): `architecture`, `flowchart`, `quadrant`, `funnel`, `roadmap`, `cycle`, `matrix`, `tree`.
   ```json
   {
     "outputPath": "roadmap.png",
     "diagramType": "roadmap",
     "theme": "executive-navy",
     "title": "产品演进路线图",
     "spec": { "phases": [{ "period": "Q1", "name": "底座", "milestones": ["中文引擎", "依赖分层"] }] }
   }
   ```

### D. Primary School Chinese 35-Minute Classroom Suite (小学语文 35 分钟课堂版)
Always read `references/primary-chinese-courseware.md` before drafting classroom copy!
- **Golden 5-stage 35-minute cadence**: 趣导入 (`0–3m`) → 初读识字 (`3–10m`) → 精读品味 (`10–23m`) → 闯关写字 (`23–29m`) → 小结任务 (`29–35m`).
- **Grade bands (`gradeBand`)**:
  - `lower` (1–2 年级): pinyin ON, ≤ 35 chars/slide, interaction every 5 min, body ≥ 26pt
  - `middle` (3–4 年级): key pinyin ON, ≤ 50 chars/slide, interaction every 7 min, body ≥ 24pt
  - `upper` (5–6 年级): pinyin OFF by default, ≤ 65 chars/slide, interaction every 9 min, body ≥ 24pt
- **Strictly NO AI-ese / bureaucratic jargon** (`赋能`, `抓手`, `闭环`, `底层逻辑`, `深度剖析`, `核心素养落地`, `综上所述`, etc.). Write plain, warm, spoken classroom Chinese.

10. **`plan_chinese_lesson`** — Generates a 35-min 5-stage schedule + directly executable `build_deck` Blueprint JSON:
    ```json
    {
      "title": "找春天",
      "gradeBand": "lower",
      "lessonMinutes": 35,
      "genre": "story",
      "theme": "warm-storybook",
      "outputPath": "找春天-35min.pptx"
    }
    ```
11. **`apply_classroom_layout`** — 6 classroom 16:9 layouts: `story_opener`, `hanzi_tianzige` (vector dashed Tianzige + pinyin + Kaiti exemplar + red tricky-stroke callout), `reading_passage` (wide line spacing + keyword highlights + callout bubbles), `poem_appreciation`, `classroom_quiz` (automatically creates paired Question + Answer Reveal slides), `lesson_wrapup`.
    ```json
    {
      "pptxPath": "lesson.pptx",
      "layoutType": "hanzi_tianzige",
      "gradeBand": "lower",
      "theme": "warm-storybook",
      "data": {
        "title": "田字格写好字",
        "characters": [{ "char": "春", "pinyin": "chūn", "radical": "日", "structure": "上下结构", "words": ["春天", "春风"], "trickyStroke": "上面三横要写匀！" }]
      }
    }
    ```

### E. Visual Verification Loop (LibreOffice Headless)
12. **`render_preview`** — Auto-detects LibreOffice (`soffice`) + `pdftoppm` to render `slide-01.png`, `slide-02.png`, ... and a labeled `contact-sheet.png`. Gracefully returns platform install instructions if LibreOffice is absent.
    ```json
    { "inputPath": "deck.pptx", "outputDir": "preview", "dpi": 150, "columns": 2, "makeContactSheet": true }
    ```
    After rendering, visually inspect `contact-sheet.png` (and key slides) before delivering the `.pptx` to the user.
