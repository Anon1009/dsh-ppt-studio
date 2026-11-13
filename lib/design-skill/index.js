import { readFile } from 'node:fs/promises';
import { join, sep } from 'node:path';
import z from '@deepseek-ai/schemastery';
import { BUNDLED_SKILL_RANK } from '@deepseek-ai/dsh-skill';
import { defineTool } from '@deepseek-ai/dsh-tools';
import { parse as parseYaml } from 'yaml';
import { getPackageRoot, getThemeById, loadThemes, THEME_IDS } from '../shared/themes.js';
const SKILL_NAME = 'ppt-design-mastery';
export const Config = z.object({
    injectPromptHint: z.boolean().default(true).description('Inject a short PPT Studio design-system reminder into the system prompt.'),
    sectionOrder: z.number().default(165).description('System prompt section sort order.'),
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
    const skillDir = join(getPackageRoot(), 'assets', 'skills', SKILL_NAME);
    const skillFile = join(skillDir, 'SKILL.md');
    ctx.skills.registerProvider(() => ({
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
            const raw = await readFile(skillFile, { encoding: 'utf8', signal: options.signal });
            const parsed = parseSkillMarkdown(raw, skillFile);
            const { rank: _rank, locator: _locator, ...summary } = candidate;
            return {
                ...summary,
                content: parsed.content,
            };
        },
    }));
    ctx.inject(['tools'], innerCtx => {
        innerCtx.tools.register(defineTool({
            name: 'ppt_list_themes',
            description: 'List all curated PPT Studio design themes with their mode, target audience, and primary/accent hex colors.',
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
                    const lines = value.themes.map(t => `- **${t.id}** (${t.name}, ${t.mode}): ${t.audience} | 主色 ${t.primary} / 强调色 ${t.accent} / 背景 ${t.background}`);
                    return [{ type: 'text', text: `可用 PPT 设计主题 (${value.themes.length} 套):\n${lines.join('\n')}` }];
                },
            },
            isConcurrencySafe: () => true,
            async execute() {
                const themes = loadThemes().map(t => ({
                    id: t.id,
                    name: t.name,
                    mode: t.mode,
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
            description: 'Get the full design tokens (colors, chart palette, typography sizes, margins, and gutters) for a specific PPT Studio theme.',
            parameters: {
                theme: {
                    type: 'string',
                    required: true,
                    enum: THEME_IDS,
                    description: 'Theme identifier.',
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
                    audience: t.audience,
                    colors: t.colors,
                    typography: t.typography,
                    layout: t.layout,
                };
            },
            presentCall: args => ({ card: 'generic', title: `Get theme tokens: ${args.theme}`, kind: 'read' }),
        }));
    });
    if (injectPromptHint) {
        ctx.inject(['systemPrompt'], innerCtx => {
            innerCtx.systemPrompt.section({
                name: 'ppt-studio:design',
                order: sectionOrder,
                interpolate: false,
                text: () => 'When creating, editing, or beautifying PowerPoint (.pptx) presentations, load the `ppt-design-mastery` skill for grid, typography, and 60-30-10 color rules, and prefer `ppt_audit`, `ppt_beautify`, `ppt_apply_layout`, `ppt_generate_chart`, and `ppt_generate_diagram` alongside `office_render` visual checks.',
            });
        });
    }
}
export default { name, inject, Config, apply };
//# sourceMappingURL=index.js.map