import { readFile } from 'node:fs/promises';
import { join, sep } from 'node:path';
import z from '@deepseek-ai/schemastery';
import { BUNDLED_SKILL_RANK } from '@deepseek-ai/dsh-skill';
import { defineTool } from '@deepseek-ai/dsh-tools';
import { parse as parseYaml } from 'yaml';
import { resolveToolPath, resolveWorkingDirectory } from '../shared/path-resolve.js';
import { runPythonCli } from '../shared/python-runner.js';
import { getPackageRoot, getThemeById, loadThemes, THEME_IDS } from '../shared/themes.js';
const SKILL_NAME = 'ppt-design-mastery';
export const Config = z.object({
    injectPromptHint: z.boolean().default(true).description('Inject a short PPT Studio design-system reminder into the system prompt.'),
    sectionOrder: z.number().default(165).description('System prompt section sort order.'),
    pythonExecutable: z.string().default('auto').description('Python executable path, or "auto" to auto-detect .venv / cache venv / PATH.'),
    autoInstallPythonDeps: z.boolean().default(true).description('Automatically install core Python deps (python-pptx/Pillow) in cache venv if missing.'),
    pipIndexUrl: z.string().default('').description('Optional custom PyPI mirror URL (or set DSH_PPT_PIP_INDEX_URL).'),
});
export const name = 'ppt-studio-design-skill';
export const inject = ['skills'];
function parseSkillMarkdown(raw, filePath) {
    const match = /^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/u.exec(raw);
    if (!match?.[1]) {
        throw new Error(`ppt-studio-design-skill: ${filePath} is missing YAML frontmatter`);
    }
    const meta = parseYaml(match[1]);
    if (!meta || typeof meta.description !== 'string' || !meta.description.trim()) {
        throw new Error(`ppt-studio-design-skill: ${filePath} frontmatter requires a non-empty description`);
    }
    const content = raw.slice(match[0].length).trim();
    return { description: meta.description.trim(), content };
}
export function apply(ctx, config = {}) {
    const injectPromptHint = config.injectPromptHint ?? true;
    const sectionOrder = config.sectionOrder ?? 165;
    const pythonExecutable = config.pythonExecutable ?? 'auto';
    const autoInstallPythonDeps = config.autoInstallPythonDeps ?? true;
    const pipIndexUrl = config.pipIndexUrl || undefined;
    const skillDir = join(getPackageRoot(), 'assets', 'skills', SKILL_NAME);
    const skillFile = join(skillDir, 'SKILL.md');
    ctx.skills.registerProvider(control => ({
        name: 'ppt-studio',
        async list(options) {
            try {
                const raw = await readFile(skillFile, { encoding: 'utf8', signal: options.signal });
                const parsed = parseSkillMarkdown(raw, skillFile);
                const candidate = {
                    name: SKILL_NAME,
                    description: parsed.description,
                    whenToUse: 'Use when designing, restructuring, auditing, or beautifying PowerPoint (.pptx) presentations.',
                    invocation: { modelInvocable: true, userInvocable: true },
                    provider: 'ppt-studio',
                    source: 'bundled',
                    rank: BUNDLED_SKILL_RANK,
                    resourceBase: { kind: 'directory', path: skillDir.split(sep).join('/') },
                    locator: skillFile,
                    path: skillFile,
                };
                return { candidates: [candidate], complete: true };
            }
            catch (err) {
                if (options.signal?.aborted)
                    throw err;
                ctx.logger?.warn?.(`ppt-studio-design-skill: failed to load ${skillFile}: ${String(err)}`);
                return { candidates: [], complete: true };
            }
        },
        async get(candidate, options) {
            try {
                const raw = await readFile(skillFile, { encoding: 'utf8', signal: options.signal });
                const parsed = parseSkillMarkdown(raw, skillFile);
                const { rank: _rank, locator: _locator, ...summary } = candidate;
                return {
                    ...summary,
                    content: parsed.content,
                };
            }
            catch (err) {
                if (options.signal?.aborted)
                    throw err;
                ctx.logger?.warn?.(`ppt-studio-design-skill: failed to read ${skillFile}: ${String(err)}`);
                control.invalidate();
                return undefined;
            }
        },
    }));
    ctx.inject(['tools'], innerCtx => {
        innerCtx.tools.register(defineTool({
            name: 'ppt_list_themes',
            description: 'List all built-in PPT Studio design themes (including classroom eye-care themes) merged with any custom themes extracted via ppt_extract_theme.',
            host: 'independent',
            parameters: {},
            output: {
                schema: {
                    type: 'object',
                    additionalProperties: false,
                    properties: {
                        themes: {
                            type: 'array',
                            required: true,
                            items: {
                                type: 'object',
                                additionalProperties: false,
                                properties: {
                                    id: { type: 'string', required: true },
                                    name: { type: 'string', required: true },
                                    mode: { type: 'string', enum: ['light', 'dark'], required: true },
                                    source: { type: 'string', enum: ['builtin', 'custom'], required: true },
                                    audience: { type: 'string', required: true },
                                    primary: { type: 'string', required: true },
                                    accent: { type: 'string', required: true },
                                    background: { type: 'string', required: true },
                                },
                            },
                        },
                    },
                },
                render: (_args, value) => {
                    const lines = value.themes.map(t => `- **${t.id}** (${t.name}, ${t.mode}, ${t.source}): ${t.audience} | 主色 ${t.primary} / 强调色 ${t.accent} / 背景 ${t.background}`);
                    return [{ type: 'text', text: `可用 PPT 设计主题 (${value.themes.length} 套):\n${lines.join('\n')}` }];
                },
            },
            isConcurrencySafe: () => true,
            async execute() {
                const themes = loadThemes().map(t => ({
                    id: t.id,
                    name: t.name,
                    mode: t.mode,
                    source: (t.source === 'custom' ? 'custom' : 'builtin'),
                    audience: t.audience,
                    primary: t.colors.primary,
                    accent: t.colors.accent,
                    background: t.colors.background,
                }));
                return { themes };
            },
            presentCall: () => ({ card: 'generic', title: 'List PPT design themes', kind: 'read' }),
        }));
        innerCtx.tools.register(defineTool({
            name: 'ppt_get_theme',
            description: `Get the full design tokens (colors, chart palette, typography sizes, margins, and gutters) for a built-in theme (${THEME_IDS.join(', ')}) or any custom extracted theme ID.`,
            host: 'independent',
            parameters: {
                theme: {
                    type: 'string',
                    required: true,
                    description: `Theme identifier. Built-in IDs: ${THEME_IDS.join(', ')}; or any custom theme ID saved via ppt_extract_theme.`,
                },
            },
            output: {
                schema: {
                    type: 'object',
                    additionalProperties: false,
                    properties: {
                        id: { type: 'string', required: true },
                        name: { type: 'string', required: true },
                        mode: { type: 'string', enum: ['light', 'dark'], required: true },
                        source: { type: 'string', enum: ['builtin', 'custom'], required: true },
                        audience: { type: 'string', required: true },
                        colors: { type: 'json', required: true },
                        typography: { type: 'json', required: true },
                        layout: { type: 'json', required: true },
                    },
                },
                render: (_args, value) => [{
                        type: 'text',
                        text: JSON.stringify(value, null, 2),
                    }],
            },
            isConcurrencySafe: () => true,
            async execute(args) {
                const t = getThemeById(args.theme);
                return {
                    id: t.id,
                    name: t.name,
                    mode: t.mode,
                    source: (t.source === 'custom' ? 'custom' : 'builtin'),
                    audience: t.audience,
                    colors: t.colors,
                    typography: t.typography,
                    layout: t.layout,
                };
            },
            presentCall: args => ({ card: 'generic', title: `Get theme tokens: ${args.theme}`, kind: 'read' }),
        }));
        innerCtx.tools.register(defineTool({
            name: 'ppt_extract_theme',
            description: 'Extract color palette and font tokens from an existing .pptx or .potx template file and persist them to the user custom-theme cache so ppt_list_themes, ppt_get_theme, ppt_build_deck, and ppt_beautify can reuse them.',
            timeoutMs: 30_000,
            parameters: {
                inputPath: {
                    type: 'string',
                    required: true,
                    description: 'Path to the source .pptx or .potx template file.',
                },
                themeId: {
                    type: 'string',
                    description: 'Optional custom theme slug ID (defaults to sanitized file stem).',
                },
                themeName: {
                    type: 'string',
                    description: 'Optional human-readable theme display name.',
                },
                audience: {
                    type: 'string',
                    description: 'Optional description of intended audience or brand.',
                },
                save: {
                    type: 'boolean',
                    description: 'Persist extracted theme to user cache (default true).',
                },
            },
            output: {
                schema: {
                    type: 'object',
                    additionalProperties: false,
                    properties: {
                        theme: { type: 'json', required: true },
                        saved: { type: 'boolean', required: true },
                        cachePath: {
                            oneOf: [{ type: 'string' }, { type: 'null' }],
                            required: true,
                        },
                        detectedXmlColors: { type: 'json', required: true },
                        detectedSlideFonts: { type: 'array', required: true, items: { type: 'string' } },
                    },
                },
                render: (_args, v) => {
                    const t = v.theme;
                    const savedLine = v.saved && v.cachePath ? `已保存到自定义主题缓存: ${v.cachePath}` : '未写入缓存（仅预览提取结果）';
                    return [{
                            type: 'text',
                            text: [
                                `已从模板提取主题 **${t.id}** (${t.name}, ${t.mode})`,
                                `主色 ${t.colors.primary} | 辅助色 ${t.colors.secondary} | 强调色 ${t.colors.accent} | 背景 ${t.colors.background}`,
                                `字体: 标题 ${t.typography.headingFont} / 正文 ${t.typography.bodyFont}`,
                                savedLine,
                            ].join('\n'),
                        }];
                },
            },
            isConcurrencySafe: () => false,
            async execute(args, exec) {
                const cwd = await resolveWorkingDirectory(ctx, exec);
                const resolvedInput = resolveToolPath(cwd, args.inputPath);
                const res = await runPythonCli('extract_theme', {
                    inputPath: resolvedInput,
                    themeId: args.themeId,
                    themeName: args.themeName,
                    audience: args.audience,
                    save: args.save ?? true,
                }, {
                    pythonExecutable,
                    autoInstallPythonDeps,
                    pipIndexUrl,
                    depLevel: 'core',
                    cwd,
                    signal: exec.signal,
                });
                return {
                    theme: res.theme,
                    saved: res.saved,
                    cachePath: res.cachePath,
                    detectedXmlColors: res.detectedXmlColors,
                    detectedSlideFonts: res.detectedSlideFonts,
                };
            },
            presentCall: args => ({
                card: 'generic',
                title: `Extract theme from template: ${args.inputPath}`,
                kind: 'read',
                locations: [{ path: args.inputPath }],
            }),
        }));
    });
    if (injectPromptHint) {
        ctx.inject(['systemPrompt'], innerCtx => {
            innerCtx.systemPrompt.section({
                name: 'ppt-studio:design',
                order: sectionOrder,
                interpolate: false,
                text: () => 'When creating, inspecting, restructuring, or beautifying PowerPoint (.pptx) presentations, load the `ppt-design-mastery` skill for grid, typography, and 60-30-10 color rules, and prefer `ppt_inspect`, `ppt_build_deck`, `ppt_audit`, `ppt_beautify`, `ppt_redesign_slide`, `ppt_apply_layout`, `ppt_extract_theme`, `ppt_generate_chart`, `ppt_generate_diagram`, and `ppt_render_preview`.',
            });
        });
    }
}
export default { name, inject, Config, apply };
//# sourceMappingURL=index.js.map