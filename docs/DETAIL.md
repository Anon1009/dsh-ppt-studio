# PPT Studio

PPT Studio equips DeepSeek Harness agents with a visual design system, an automated PPTX layout auditor & beautifier, and a high-DPI chart/diagram generator.

## Registered Capabilities

- **Skill**: `ppt-design-mastery` — grid geometry, typography scale, 60-30-10 color harmony, WCAG contrast rules, and anti-wall-of-text transformations.
- **Theme Tools**: `ppt_list_themes`, `ppt_get_theme` (6 curated themes: `executive-navy`, `minimal-ivory`, `tech-obsidian`, `academic-emerald`, `editorial-terracotta`, `morandi-slate`).
- **Audit & Beautify Tools**: `ppt_audit`, `ppt_beautify`, `ppt_apply_layout`.
- **Visual Asset Tools**: `ppt_generate_chart`, `ppt_generate_diagram` (supports direct `insertInto` embedding into `.pptx` slides).

## Configuration

Each sub-plugin row in `cordis.patch.yml` can be configured independently:
- `defaultTheme`: Default theme ID used when omitted in tool calls.
- `defaultDpi`: Raster DPI for generated charts and diagrams (default `300`).
- `pythonExecutable`: `"auto"` (prefers local `.venv`, then `VIRTUAL_ENV`, then `python3`/`python`) or an explicit interpreter path.
- `injectPromptHint`: Whether to inject a short reminder into the system prompt (`true` by default).
