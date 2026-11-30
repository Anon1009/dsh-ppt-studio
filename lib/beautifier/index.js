import z from '@deepseek-ai/schemastery';
import { defineTool } from '@deepseek-ai/dsh-tools';
import { resolveToolPath, resolveWorkingDirectory } from '../shared/path-resolve.js';
import { runPythonCli } from '../shared/python-runner.js';
import { THEME_IDS } from '../shared/themes.js';
export const Config = z.object({
    defaultTheme: z.union([
        z.const('executive-navy'),
        z.const('minimal-ivory'),
        z.const('tech-obsidian'),
        z.const('academic-emerald'),
        z.const('editorial-terracotta'),
        z.const('morandi-slate'),
        z.const('warm-storybook'),
        z.const('ink-ricepaper'),
    ]).default('executive-navy').description('Default PPT Studio theme ID for beautification and layouts.'),
    pythonExecutable: z.string().default('auto').description('Python executable path, or "auto" to auto-detect .venv / cache venv / PATH.'),
    autoInstallPythonDeps: z.boolean().default(true).description('Automatically create an isolated cache venv on first run if missing.'),
    pipIndexUrl: z.string().default('').description('Optional custom PyPI mirror URL (or set DSH_PPT_PIP_INDEX_URL).'),
});
export const name = 'ppt-studio-beautifier';
export const inject = ['tools'];
const GENERAL_LAYOUTS = [
    'cover',
    'section_divider',
    'agenda',
    'kpi_cards',
    'bento_grid',
    'two_column_comparison',
    'timeline_steps',
    'chart_with_insights',
    'styled_table',
    'quote_highlight',
    'takeaways',
    'closing',
];
function deckRequiresMatplotlib(slides) {
    for (const s of slides) {
        if (!s || typeof s !== 'object')
            continue;
        const visual = s.visual;
        if (!visual || typeof visual !== 'object')
            continue;
        const v = visual;
        if (v.kind === 'diagram')
            return true;
        if (v.kind === 'chart') {
            const mode = String(v.mode ?? 'image').toLowerCase();
            const chartType = String(v.chartType ?? 'bar').toLowerCase();
            const nativeTypes = new Set(['bar', 'horizontal_bar', 'line', 'area', 'donut']);
            if (mode !== 'native' || !nativeTypes.has(chartType))
                return true;
        }
    }
    return false;
}
export function apply(ctx, config = {}) {
    const defaultTheme = config.defaultTheme ?? 'executive-navy';
    const pythonExecutable = config.pythonExecutable ?? 'auto';
    const autoInstallPythonDeps = config.autoInstallPythonDeps ?? true;
    const pipIndexUrl = config.pipIndexUrl || undefined;
    const themeHint = `Built-in IDs: ${THEME_IDS.join(', ')}; or any custom extracted theme ID.`;
    ctx.tools.register(defineTool({
        name: 'ppt_inspect',
        description: 'Read an existing .pptx presentation into structured JSON: slide dimensions/aspect ratio, slide count, per-slide titles, bullet points, image/table/chart/group counts, speaker notes, and estimated duration.',
        timeoutMs: 30_000,
        parameters: {
            inputPath: {
                type: 'string',
                required: true,
                description: 'Path to the .pptx file (relative to workspace or absolute).',
            },
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    path: { type: 'string', required: true },
                    slideCount: { type: 'integer', required: true },
                    slideWidthIn: { type: 'number', required: true },
                    slideHeightIn: { type: 'number', required: true },
                    aspectRatio: { type: 'number', required: true },
                    aspectLabel: { type: 'string', required: true },
                    summary: { type: 'json', required: true },
                    slides: { type: 'json', required: true },
                },
            },
            render: (_args, v) => {
                const summary = v.summary;
                const slides = v.slides;
                const lines = [
                    `PPT 结构读取完成: ${v.path}`,
                    `画布: ${v.slideWidthIn}"×${v.slideHeightIn}" (${v.aspectLabel}) | 共 ${v.slideCount} 页 | 图片 ${summary.totalImages} / 表格 ${summary.totalTables} / 图表 ${summary.totalCharts} | 含备注页数 ${summary.slidesWithNotes}`,
                    ...slides.map(s => `- 第 ${s.slideIndex} 页: ${s.title || '(无标题)'} (${s.charCount}字, 图${s.imageCount}/表${s.tableCount}/图表${s.chartCount}${s.speakerNotes ? ', 含备注' : ''})`),
                ];
                return [{ type: 'text', text: lines.join('\n') }];
            },
        },
        isConcurrencySafe: () => true,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedInput = resolveToolPath(cwd, args.inputPath);
            const res = await runPythonCli('inspect', { inputPath: resolvedInput }, {
                pythonExecutable,
                autoInstallPythonDeps,
                pipIndexUrl,
                depLevel: 'core',
                cwd,
                signal: exec.signal,
            });
            return {
                path: res.path,
                slideCount: res.slideCount,
                slideWidthIn: res.slideWidthIn,
                slideHeightIn: res.slideHeightIn,
                aspectRatio: res.aspectRatio,
                aspectLabel: res.aspectLabel,
                summary: res.summary,
                slides: res.slides,
            };
        },
        presentCall: args => ({
            card: 'generic',
            title: `Inspect PPT structure: ${args.inputPath}`,
            kind: 'read',
            locations: [{ path: args.inputPath }],
        }),
    }));
    ctx.tools.register(defineTool({
        name: 'ppt_audit',
        description: 'Audit a .pptx presentation for layout overflows, overlapping elements, tiny/inconsistent typography, WCAG color contrast failures, dense text walls, alignment drift, or (with profile="primary_chinese") classroom projector font redlines (>=24pt body / >=18pt aux), banned AI-ese jargon, grade-band word limits, and 35-minute pacing.',
        timeoutMs: 45_000,
        parameters: {
            inputPath: {
                type: 'string',
                required: true,
                description: 'Path to the .pptx file (relative to workspace or absolute).',
            },
            profile: {
                type: 'string',
                enum: ['general', 'primary_chinese'],
                description: 'Audit profile: "general" (default) or "primary_chinese" (35-minute primary school Chinese classroom checks).',
            },
            gradeBand: {
                type: 'string',
                enum: ['lower', 'middle', 'upper'],
                description: 'Grade band when profile is "primary_chinese": lower (1-2, <=35 chars), middle (3-4, <=50 chars), upper (5-6, <=65 chars).',
            },
            targetMinutes: {
                type: 'integer',
                description: 'Target lesson duration in minutes when profile is "primary_chinese" (default 35).',
            },
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    path: { type: 'string', required: true },
                    profile: { type: 'string', required: true },
                    slideCount: { type: 'integer', required: true },
                    slideWidthIn: { type: 'number', required: true },
                    slideHeightIn: { type: 'number', required: true },
                    aspectRatio: { type: 'number', required: true },
                    score: { type: 'integer', required: true },
                    grade: { type: 'string', required: true },
                    issueCounts: {
                        type: 'object',
                        additionalProperties: false,
                        required: true,
                        properties: {
                            error: { type: 'integer', required: true },
                            warning: { type: 'integer', required: true },
                            info: { type: 'integer', required: true },
                        },
                    },
                    fontFamilies: { type: 'array', required: true, items: { type: 'string' } },
                    fontSizesPt: { type: 'array', required: true, items: { type: 'number' } },
                    colorCount: { type: 'integer', required: true },
                    issues: {
                        type: 'array',
                        required: true,
                        items: {
                            type: 'object',
                            additionalProperties: false,
                            properties: {
                                slideIndex: { type: 'integer', required: true },
                                severity: { type: 'string', required: true },
                                category: { type: 'string', required: true },
                                shapeName: { type: 'string', required: true },
                                message: { type: 'string', required: true },
                                suggestion: { type: 'string', required: true },
                            },
                        },
                    },
                    classroomMetrics: {
                        oneOf: [{ type: 'json' }, { type: 'null' }],
                    },
                },
            },
            render: (_args, v) => {
                const modeTag = v.profile === 'primary_chinese' ? ' [小学语文课堂体检]' : '';
                const header = `PPT 设计体检报告${modeTag}: ${v.score}/100 (等级 ${v.grade}) | 共 ${v.slideCount} 页 (${v.slideWidthIn}"×${v.slideHeightIn}") | 错误 ${v.issueCounts.error} / 警告 ${v.issueCounts.warning} / 提示 ${v.issueCounts.info}`;
                const topIssues = v.issues.slice(0, 20).map(i => `- [Slide ${i.slideIndex === 0 ? 'Deck' : i.slideIndex}][${i.severity}/${i.category}] ${i.shapeName}: ${i.message} → 建议: ${i.suggestion}`);
                const extra = v.issues.length > 20 ? `\n... 另有 ${v.issues.length - 20} 条诊断详见返回 JSON。` : '';
                return [{
                        type: 'text',
                        text: topIssues.length ? `${header}\n\n${topIssues.join('\n')}${extra}` : `${header}\n\n未发现明显排版与审美缺陷。`,
                    }];
            },
        },
        isConcurrencySafe: () => true,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedInput = resolveToolPath(cwd, args.inputPath);
            const res = await runPythonCli('audit', {
                inputPath: resolvedInput,
                profile: args.profile ?? 'general',
                gradeBand: args.gradeBand,
                targetMinutes: args.targetMinutes,
            }, {
                pythonExecutable,
                autoInstallPythonDeps,
                pipIndexUrl,
                depLevel: 'core',
                cwd,
                signal: exec.signal,
            });
            return {
                ...res,
                classroomMetrics: (res.classroomMetrics ?? null),
            };
        },
        presentCall: args => ({
            card: 'generic',
            title: `Audit PPT (${args.profile ?? 'general'}): ${args.inputPath}`,
            kind: 'read',
            locations: [{ path: args.inputPath }],
        }),
    }));
    ctx.tools.register(defineTool({
        name: 'ppt_beautify',
        description: 'Non-destructively beautify an existing .pptx presentation by applying a theme palette, recursively handling GroupShapes, normalizing CJK/Latin typography, fixing WCAG contrast, upgrading tables, snapping alignment, and optionally migrating legacy 4:3 decks to 16:9 widescreen without distorting pictures/charts.',
        timeoutMs: 60_000,
        parameters: {
            inputPath: {
                type: 'string',
                required: true,
                description: 'Source .pptx file path.',
            },
            outputPath: {
                type: 'string',
                description: 'Destination .pptx path. Omit to write "<stem>-beautified.pptx" beside the input file.',
            },
            theme: {
                type: 'string',
                description: `Target theme ID. ${themeHint}`,
            },
            normalizeFonts: { type: 'boolean', description: 'Unify font families and boost tiny body text (default true).' },
            applyThemeColors: { type: 'boolean', description: 'Apply theme background, card surface, border, and text colors (default true).' },
            fixContrast: { type: 'boolean', description: 'Ensure WCAG AA text contrast against shape/slide background (default true).' },
            fixAlignment: { type: 'boolean', description: 'Snap near-aligned sibling shapes and clamp out-of-bounds shapes (default true).' },
            upgradeTables: { type: 'boolean', description: 'Style native tables with branded header and zebra rows (default true).' },
            addHeaderAccent: { type: 'boolean', description: 'Add a subtle top brand accent stripe on content slides (default true).' },
            addSlideNumbers: { type: 'boolean', description: 'Add clean "02 / 10" page numbers at bottom-right (default true).' },
            migrateToWidescreen: { type: 'boolean', description: 'Safely migrate legacy 4:3 slides to 16:9 widescreen while preserving image/chart aspect ratios (default false).' },
            enforceWidescreen: { type: 'boolean', description: 'Deprecated alias for migrateToWidescreen.' },
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    inputPath: { type: 'string', required: true },
                    outputPath: { type: 'string', required: true },
                    theme: { type: 'string', required: true },
                    slideCount: { type: 'integer', required: true },
                    beforeScore: { type: 'integer', required: true },
                    afterScore: { type: 'integer', required: true },
                    scoreDelta: { type: 'integer', required: true },
                    beforeIssueCounts: { type: 'json', required: true },
                    afterIssueCounts: { type: 'json', required: true },
                    changesApplied: { type: 'array', required: true, items: { type: 'string' } },
                },
            },
            render: (_args, v) => [{
                    type: 'text',
                    text: [
                        `PPT 美化完成: ${v.outputPath}`,
                        `主题: ${v.theme} | 共 ${v.slideCount} 页`,
                        `设计评分变化: ${v.beforeScore} → ${v.afterScore} (${v.scoreDelta >= 0 ? `+${v.scoreDelta}` : v.scoreDelta})`,
                        '已执行优化:',
                        ...v.changesApplied.map(c => `- ${c}`),
                    ].join('\n'),
                }],
        },
        isConcurrencySafe: () => false,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedInput = resolveToolPath(cwd, args.inputPath);
            const resolvedOutput = args.outputPath ? resolveToolPath(cwd, args.outputPath) : undefined;
            return runPythonCli('beautify', {
                inputPath: resolvedInput,
                outputPath: resolvedOutput,
                theme: args.theme ?? defaultTheme,
                options: {
                    normalizeFonts: args.normalizeFonts ?? true,
                    applyThemeColors: args.applyThemeColors ?? true,
                    fixContrast: args.fixContrast ?? true,
                    fixAlignment: args.fixAlignment ?? true,
                    upgradeTables: args.upgradeTables ?? true,
                    addHeaderAccent: args.addHeaderAccent ?? true,
                    addSlideNumbers: args.addSlideNumbers ?? true,
                    migrateToWidescreen: args.migrateToWidescreen ?? args.enforceWidescreen ?? false,
                },
            }, {
                pythonExecutable,
                autoInstallPythonDeps,
                pipIndexUrl,
                depLevel: 'core',
                cwd,
                signal: exec.signal,
            });
        },
        presentCall: args => ({
            card: 'generic',
            title: `Beautify PPT (${args.theme ?? defaultTheme}): ${args.inputPath}`,
            kind: 'edit',
            locations: [{ path: args.outputPath ?? args.inputPath }],
        }),
    }));
    ctx.tools.register(defineTool({
        name: 'ppt_apply_layout',
        description: `Create a new 16:9 presentation or append a pixel-aligned slide using any of 12 universal layout archetypes (${GENERAL_LAYOUTS.join(', ')}).`,
        timeoutMs: 45_000,
        parameters: {
            pptxPath: {
                type: 'string',
                required: true,
                description: 'Target .pptx path (created automatically if it does not exist yet).',
            },
            layoutType: {
                type: 'string',
                required: true,
                enum: GENERAL_LAYOUTS,
                description: 'Slide layout archetype (12 universal types).',
            },
            theme: {
                type: 'string',
                description: `Theme ID to style this slide. ${themeHint}`,
            },
            data: {
                type: 'json',
                required: true,
                description: 'Layout content object (title, subtitle, kicker, items[], cards[], headers/rows, quote/author, left/right, steps[], imagePath, insights[], speakerNotes, durationMin, etc.).',
            },
            outputPath: {
                type: 'string',
                description: 'Optional separate output .pptx path; omit to save back to pptxPath.',
            },
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    outputPath: { type: 'string', required: true },
                    layoutType: { type: 'string', required: true },
                    theme: { type: 'string', required: true },
                    slideIndex: { type: 'integer', required: true },
                    totalSlides: { type: 'integer', required: true },
                },
            },
            render: (_args, v) => [{
                    type: 'text',
                    text: `已按 "${v.layoutType}" 版式生成第 ${v.slideIndex}/${v.totalSlides} 页（主题 ${v.theme}）并保存至: ${v.outputPath}`,
                }],
        },
        isConcurrencySafe: () => false,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedPptx = resolveToolPath(cwd, args.pptxPath);
            const resolvedOut = args.outputPath ? resolveToolPath(cwd, args.outputPath) : undefined;
            const dataObj = (typeof args.data === 'object' && args.data !== null && !Array.isArray(args.data))
                ? { ...args.data }
                : {};
            if (typeof dataObj.imagePath === 'string' && dataObj.imagePath.trim()) {
                dataObj.imagePath = resolveToolPath(cwd, dataObj.imagePath);
            }
            return runPythonCli('apply_layout', {
                pptxPath: resolvedPptx,
                layoutType: args.layoutType,
                theme: args.theme ?? defaultTheme,
                data: dataObj,
                outputPath: resolvedOut,
            }, {
                pythonExecutable,
                autoInstallPythonDeps,
                pipIndexUrl,
                depLevel: 'core',
                cwd,
                signal: exec.signal,
            });
        },
        presentCall: args => ({
            card: 'generic',
            title: `Build ${args.layoutType} slide → ${args.outputPath ?? args.pptxPath}`,
            kind: 'edit',
            locations: [{ path: args.outputPath ?? args.pptxPath }],
        }),
    }));
    ctx.tools.register(defineTool({
        name: 'ppt_build_deck',
        description: 'Build an entire style-consistent 16:9 .pptx presentation in a single call from a Blueprint JSON (supporting all 12 universal layouts + 6 primary-Chinese classroom layouts, header section navigation, accurate page numbers, inline charts/diagrams, durationMin & speakerNotes, and automatic ppt_audit verification).',
        timeoutMs: 120_000,
        parameters: {
            outputPath: {
                type: 'string',
                required: true,
                description: 'Destination .pptx file path.',
            },
            theme: {
                type: 'string',
                description: `Deck theme ID. ${themeHint}`,
            },
            title: {
                type: 'string',
                description: 'Optional presentation metadata title.',
            },
            showHeaderNav: {
                type: 'boolean',
                description: 'Render current section breadcrumb pill at top-right of content slides (default true).',
            },
            showPageNumbers: {
                type: 'boolean',
                description: 'Render unified "02 / 10" page numbers across the deck (default true).',
            },
            auditProfile: {
                type: 'string',
                enum: ['general', 'primary_chinese'],
                description: 'Automatic post-build audit profile (auto-switches to primary_chinese when classroom layouts are used).',
            },
            gradeBand: {
                type: 'string',
                enum: ['lower', 'middle', 'upper'],
                description: 'Grade band when building a primary-Chinese classroom deck.',
            },
            targetMinutes: {
                type: 'integer',
                description: 'Target lesson duration in minutes for classroom pacing audit (default 35).',
            },
            dpi: {
                type: 'integer',
                description: 'DPI for any inline rendered charts/diagrams (default 300).',
            },
            slides: {
                type: 'json',
                required: true,
                description: 'Array of slide blueprint objects: [{ layout, section?, durationMin?, speakerNotes?, data: {...}, visual?: { kind: "chart"|"diagram", ... } }].',
            },
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    outputPath: { type: 'string', required: true },
                    theme: { type: 'string', required: true },
                    slideCount: { type: 'integer', required: true },
                    layoutsUsed: { type: 'array', required: true, items: { type: 'string' } },
                    visualsGenerated: { type: 'integer', required: true },
                    totalDurationMin: {
                        oneOf: [{ type: 'number' }, { type: 'null' }],
                        required: true,
                    },
                    audit: { type: 'json', required: true },
                },
            },
            render: (_args, v) => {
                const audit = v.audit;
                const durPart = v.totalDurationMin != null ? ` | 预计总时长 ${v.totalDurationMin} 分钟` : '';
                return [{
                        type: 'text',
                        text: [
                            `整套 PPT 已生成: ${v.outputPath}`,
                            `主题: ${v.theme} | 共 ${v.slideCount} 页 | 内嵌图表/图示 ${v.visualsGenerated} 个${durPart}`,
                            `自动体检评分: ${audit.score}/100 (等级 ${audit.grade} | 错误 ${audit.issueCounts.error} / 警告 ${audit.issueCounts.warning} / 提示 ${audit.issueCounts.info})`,
                        ].join('\n'),
                    }];
            },
        },
        isConcurrencySafe: () => false,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedOut = resolveToolPath(cwd, args.outputPath);
            const rawSlides = Array.isArray(args.slides) ? args.slides : [];
            const normalizedSlides = rawSlides.map(item => {
                if (!item || typeof item !== 'object')
                    return item;
                const copy = { ...item };
                if (copy.data && typeof copy.data === 'object' && !Array.isArray(copy.data)) {
                    const dataCopy = { ...copy.data };
                    if (typeof dataCopy.imagePath === 'string' && dataCopy.imagePath.trim()) {
                        dataCopy.imagePath = resolveToolPath(cwd, dataCopy.imagePath);
                    }
                    copy.data = dataCopy;
                }
                return copy;
            });
            const depLevel = deckRequiresMatplotlib(normalizedSlides) ? 'visuals' : 'core';
            const res = await runPythonCli('build_deck', {
                outputPath: resolvedOut,
                theme: args.theme ?? defaultTheme,
                title: args.title,
                showHeaderNav: args.showHeaderNav ?? true,
                showPageNumbers: args.showPageNumbers ?? true,
                auditProfile: args.auditProfile ?? 'general',
                gradeBand: args.gradeBand,
                targetMinutes: args.targetMinutes,
                dpi: args.dpi ?? 300,
                slides: normalizedSlides,
            }, {
                pythonExecutable,
                autoInstallPythonDeps,
                pipIndexUrl,
                depLevel,
                cwd,
                signal: exec.signal,
                timeoutMs: 120_000,
            });
            return {
                ...res,
                audit: res.audit,
            };
        },
        presentCall: args => ({
            card: 'generic',
            title: `Build full PPT deck → ${args.outputPath}`,
            kind: 'edit',
            locations: [{ path: args.outputPath }],
        }),
    }));
    ctx.tools.register(defineTool({
        name: 'ppt_redesign_slide',
        description: 'Refactor a dense text-wall slide inside an existing .pptx into a modern structured layout (bento_grid, kpi_cards, two_column_comparison, timeline_steps, chart_with_insights, takeaways, quote_highlight, agenda, styled_table) while preserving original pictures, native charts, and speaker notes.',
        timeoutMs: 60_000,
        parameters: {
            inputPath: {
                type: 'string',
                required: true,
                description: 'Source .pptx file path.',
            },
            slideIndex: {
                type: 'integer',
                required: true,
                description: '1-based index of the slide to redesign.',
            },
            layoutType: {
                type: 'string',
                enum: ['auto', ...GENERAL_LAYOUTS],
                description: 'Target layout archetype (default "auto" picks chart_with_insights when visuals exist, otherwise bento_grid).',
            },
            theme: {
                type: 'string',
                description: `Theme ID. ${themeHint}`,
            },
            data: {
                type: 'json',
                description: 'Optional partial or full structured layout content overrides; omitted fields are auto-extracted from the original slide.',
            },
            outputPath: {
                type: 'string',
                description: 'Optional output .pptx path; omit to write "<stem>-redesigned.pptx".',
            },
            preserveVisuals: {
                type: 'boolean',
                description: 'Preserve existing images and native charts from the original slide (default true).',
            },
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    inputPath: { type: 'string', required: true },
                    outputPath: { type: 'string', required: true },
                    slideIndex: { type: 'integer', required: true },
                    layoutType: { type: 'string', required: true },
                    theme: { type: 'string', required: true },
                    preservedImages: { type: 'integer', required: true },
                    preservedCharts: { type: 'integer', required: true },
                    beforeScore: { type: 'integer', required: true },
                    afterScore: { type: 'integer', required: true },
                    scoreDelta: { type: 'integer', required: true },
                },
            },
            render: (_args, v) => [{
                    type: 'text',
                    text: [
                        `已重构第 ${v.slideIndex} 页为 "${v.layoutType}" 版式（主题 ${v.theme}）: ${v.outputPath}`,
                        `保护原视觉元素: 图片 ${v.preservedImages} 张 / 原生图表 ${v.preservedCharts} 个`,
                        `整稿评分变化: ${v.beforeScore} → ${v.afterScore} (${v.scoreDelta >= 0 ? `+${v.scoreDelta}` : v.scoreDelta})`,
                    ].join('\n'),
                }],
        },
        isConcurrencySafe: () => false,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedInput = resolveToolPath(cwd, args.inputPath);
            const resolvedOut = args.outputPath ? resolveToolPath(cwd, args.outputPath) : undefined;
            return runPythonCli('redesign_slide', {
                inputPath: resolvedInput,
                slideIndex: args.slideIndex,
                layoutType: args.layoutType ?? 'auto',
                theme: args.theme ?? defaultTheme,
                data: args.data,
                outputPath: resolvedOut,
                preserveVisuals: args.preserveVisuals ?? true,
            }, {
                pythonExecutable,
                autoInstallPythonDeps,
                pipIndexUrl,
                depLevel: 'core',
                cwd,
                signal: exec.signal,
            });
        },
        presentCall: args => ({
            card: 'generic',
            title: `Redesign slide #${args.slideIndex} → ${args.layoutType ?? 'auto'}`,
            kind: 'edit',
            locations: [{ path: args.outputPath ?? args.inputPath }],
        }),
    }));
    ctx.tools.register(defineTool({
        name: 'ppt_render_preview',
        description: 'Auto-detect LibreOffice Headless + Poppler (pdftoppm) to render every slide of a .pptx into PNG images and a labeled contact-sheet.png grid. Gracefully degrades with platform-specific installation instructions when LibreOffice is not installed.',
        timeoutMs: 120_000,
        parameters: {
            inputPath: {
                type: 'string',
                required: true,
                description: 'Path to the .pptx file to render.',
            },
            outputDir: {
                type: 'string',
                description: 'Directory to write slide-XX.png and contact-sheet.png (defaults to "<stem>-preview" beside input).',
            },
            dpi: {
                type: 'integer',
                description: 'Rendering resolution DPI (default 150).',
            },
            columns: {
                type: 'integer',
                description: 'Number of columns in contact-sheet.png (default 2).',
            },
            makeContactSheet: {
                type: 'boolean',
                description: 'Generate contact-sheet.png grid image (default true).',
            },
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    available: { type: 'boolean', required: true },
                    status: { type: 'string', required: true },
                    inputPath: { type: 'string', required: true },
                    outputDir: { oneOf: [{ type: 'string' }, { type: 'null' }], required: true },
                    missingTools: { type: 'array', required: true, items: { type: 'string' } },
                    slideCount: { type: 'integer', required: true },
                    slideImages: { type: 'array', required: true, items: { type: 'string' } },
                    contactSheetPath: { oneOf: [{ type: 'string' }, { type: 'null' }], required: true },
                    message: { type: 'string', required: true },
                    installInstructions: { oneOf: [{ type: 'json' }, { type: 'null' }], required: true },
                },
            },
            render: (_args, v) => {
                if (!v.available) {
                    const guides = v.installInstructions
                        ? Object.entries(v.installInstructions)
                            .map(([os, cmd]) => `- ${os}: \`${cmd}\``)
                            .join('\n')
                        : '';
                    return [{
                            type: 'text',
                            text: `${v.message}\n\n安装指引:\n${guides}`,
                        }];
                }
                return [{
                        type: 'text',
                        text: [
                            v.message,
                            `输出目录: ${v.outputDir}`,
                            v.contactSheetPath ? `拼图预览: ${v.contactSheetPath}` : '',
                            ...v.slideImages.map((img, i) => `- Slide ${String(i + 1).padStart(2, '0')}: ${img}`),
                        ].filter(Boolean).join('\n'),
                    }];
            },
        },
        isConcurrencySafe: () => true,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedInput = resolveToolPath(cwd, args.inputPath);
            const resolvedOutDir = args.outputDir ? resolveToolPath(cwd, args.outputDir) : undefined;
            return runPythonCli('render_preview', {
                inputPath: resolvedInput,
                outputDir: resolvedOutDir,
                dpi: args.dpi ?? 150,
                columns: args.columns ?? 2,
                makeContactSheet: args.makeContactSheet ?? true,
            }, {
                pythonExecutable,
                autoInstallPythonDeps,
                pipIndexUrl,
                depLevel: 'core',
                cwd,
                signal: exec.signal,
                timeoutMs: 120_000,
            });
        },
        presentCall: args => ({
            card: 'generic',
            title: `Render PPT preview: ${args.inputPath}`,
            kind: 'read',
            locations: [{ path: args.inputPath }],
        }),
    }));
}
export default { name, inject, Config, apply };
//# sourceMappingURL=index.js.map