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
    ]).default('executive-navy').description('Default PPT Studio theme ID for beautification and layouts.'),
    pythonExecutable: z.string().default('auto').description('Python executable path, or "auto" to auto-detect .venv / cache venv / PATH.'),
    autoInstallPythonDeps: z.boolean().default(true).description('Automatically create an isolated cache venv with python-pptx/matplotlib/Pillow on first run if missing.'),
});
export const name = 'ppt-studio-beautifier';
export const inject = ['tools'];
export function apply(ctx, config = {}) {
    const defaultTheme = config.defaultTheme ?? 'executive-navy';
    const pythonExecutable = config.pythonExecutable ?? 'auto';
    const autoInstallPythonDeps = config.autoInstallPythonDeps ?? true;
    ctx.tools.register(defineTool({
        name: 'ppt_audit',
        description: 'Audit a .pptx presentation for layout overflows, overlapping elements, tiny/inconsistent typography, WCAG color contrast failures, dense text walls, and alignment drift. Returns a 0-100 design score and actionable per-slide diagnostics.',
        timeoutMs: 45_000,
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
                },
            },
            render: (_args, v) => {
                const header = `PPT 设计体检报告: ${v.score}/100 (等级 ${v.grade}) | 共 ${v.slideCount} 页 (${v.slideWidthIn}"×${v.slideHeightIn}") | 错误 ${v.issueCounts.error} / 警告 ${v.issueCounts.warning} / 提示 ${v.issueCounts.info}`;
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
            return runPythonCli('audit', { inputPath: resolvedInput }, {
                pythonExecutable,
                autoInstallPythonDeps,
                cwd,
                signal: exec.signal,
            });
        },
        presentCall: args => ({
            card: 'generic',
            title: `Audit PPT design: ${args.inputPath}`,
            kind: 'read',
            locations: [{ path: args.inputPath }],
        }),
    }));
    ctx.tools.register(defineTool({
        name: 'ppt_beautify',
        description: 'Non-destructively beautify an existing .pptx presentation by applying a curated theme palette, normalizing typography hierarchy, fixing WCAG low-contrast text, upgrading native tables, snapping misaligned shapes, and adding clean header accents and slide numbers.',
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
                enum: THEME_IDS,
                description: 'Target PPT Studio design theme ID.',
            },
            normalizeFonts: { type: 'boolean', description: 'Unify font families and boost tiny body text (default true).' },
            applyThemeColors: { type: 'boolean', description: 'Apply theme background, card surface, border, and text colors (default true).' },
            fixContrast: { type: 'boolean', description: 'Ensure WCAG AA text contrast against shape/slide background (default true).' },
            fixAlignment: { type: 'boolean', description: 'Snap near-aligned sibling shapes and clamp out-of-bounds shapes (default true).' },
            upgradeTables: { type: 'boolean', description: 'Style native tables with branded header and zebra rows (default true).' },
            addHeaderAccent: { type: 'boolean', description: 'Add a subtle top brand accent stripe on content slides (default true).' },
            addSlideNumbers: { type: 'boolean', description: 'Add clean "02 / 10" page numbers at bottom-right (default true).' },
            enforceWidescreen: { type: 'boolean', description: 'Convert legacy 4:3 slides to 16:9 widescreen (default false).' },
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
                    enforceWidescreen: args.enforceWidescreen ?? false,
                },
            }, {
                pythonExecutable,
                autoInstallPythonDeps,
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
        description: 'Create a new 16:9 presentation or append a pixel-aligned, design-token-driven slide using a proven high-aesthetic layout archetype (cover, section_divider, kpi_cards, two_column_comparison, timeline_steps, chart_with_insights).',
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
                enum: ['cover', 'section_divider', 'kpi_cards', 'two_column_comparison', 'timeline_steps', 'chart_with_insights'],
                description: 'Slide layout archetype.',
            },
            theme: {
                type: 'string',
                enum: THEME_IDS,
                description: 'Theme ID to style this slide.',
            },
            data: {
                type: 'json',
                required: true,
                description: 'Layout content object (title, subtitle, kicker, cards[], left/right, steps[], imagePath, insights[], etc.).',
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
}
export default { name, inject, Config, apply };
//# sourceMappingURL=index.js.map