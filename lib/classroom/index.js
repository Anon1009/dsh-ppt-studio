import { readFile } from 'node:fs/promises';
import { join, sep } from 'node:path';
import z from '@deepseek-ai/schemastery';
import { BUNDLED_SKILL_RANK } from '@deepseek-ai/dsh-skill';
import { defineTool } from '@deepseek-ai/dsh-tools';
import { parse as parseYaml } from 'yaml';
import { resolveToolPath, resolveWorkingDirectory } from '../shared/path-resolve.js';
import { runPythonCli } from '../shared/python-runner.js';
import { getPackageRoot, THEME_IDS } from '../shared/themes.js';
const SKILL_NAME = 'primary-chinese-courseware';
export const Config = z.object({
    gradeBand: z.union([
        z.const('lower'),
        z.const('middle'),
        z.const('upper'),
    ]).default('middle').description('Primary school grade band: lower (1-2), middle (3-4), or upper (5-6). Controls default pinyin, char limit (35/50/65), and interaction cadence.'),
    defaultTheme: z.union([
        z.const('warm-storybook'),
        z.const('ink-ricepaper'),
        z.const('executive-navy'),
        z.const('minimal-ivory'),
        z.const('tech-obsidian'),
        z.const('academic-emerald'),
        z.const('editorial-terracotta'),
        z.const('morandi-slate'),
    ]).default('warm-storybook').description('Default eye-care classroom theme ID.'),
    defaultLessonMinutes: z.natural().min(20).max(45).default(35).description('Default Chinese lesson duration in minutes (default 35).'),
    injectPromptHint: z.boolean().default(true).description('Inject primary-Chinese 35-min classroom reminder into the system prompt.'),
    sectionOrder: z.number().default(168).description('System prompt section sort order.'),
    pythonExecutable: z.string().default('auto').description('Python executable path, or "auto" to auto-detect .venv / cache venv / PATH.'),
    autoInstallPythonDeps: z.boolean().default(true).description('Automatically install core Python deps (python-pptx/Pillow) in cache venv if missing.'),
    pipIndexUrl: z.string().default('').description('Optional custom PyPI mirror URL (or set DSH_PPT_PIP_INDEX_URL).'),
});
export const name = 'ppt-studio-classroom';
export const inject = ['tools'];
const CLASSROOM_LAYOUTS = [
    'story_opener',
    'hanzi_tianzige',
    'reading_passage',
    'poem_appreciation',
    'classroom_quiz',
    'lesson_wrapup',
];
const GRADE_BAND_META = {
    lower: { label: '低年级（1–2年级）', maxChars: 35, pinyin: '默认开启拼音', intervalMin: 5 },
    middle: { label: '中年级（3–4年级）', maxChars: 50, pinyin: '重点字词开启拼音', intervalMin: 7 },
    upper: { label: '高年级（5–6年级）', maxChars: 65, pinyin: '默认关闭拼音（生僻字按需）', intervalMin: 9 },
};
function parseSkillMarkdown(raw, filePath) {
    const match = /^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/u.exec(raw);
    if (!match?.[1]) {
        throw new Error(`ppt-studio-classroom: ${filePath} is missing YAML frontmatter`);
    }
    const meta = parseYaml(match[1]);
    if (!meta || typeof meta.description !== 'string' || !meta.description.trim()) {
        throw new Error(`ppt-studio-classroom: ${filePath} frontmatter requires a non-empty description`);
    }
    const content = raw.slice(match[0].length).trim();
    return { description: meta.description.trim(), content };
}
export function apply(ctx, config = {}) {
    const defaultGradeBand = config.gradeBand ?? 'middle';
    const defaultTheme = config.defaultTheme ?? 'warm-storybook';
    const defaultLessonMinutes = config.defaultLessonMinutes ?? 35;
    const injectPromptHint = config.injectPromptHint ?? true;
    const sectionOrder = config.sectionOrder ?? 168;
    const pythonExecutable = config.pythonExecutable ?? 'auto';
    const autoInstallPythonDeps = config.autoInstallPythonDeps ?? true;
    const pipIndexUrl = config.pipIndexUrl || undefined;
    const skillDir = join(getPackageRoot(), 'assets', 'skills', SKILL_NAME);
    const skillFile = join(skillDir, 'SKILL.md');
    const themeHint = `Recommended classroom themes: warm-storybook, ink-ricepaper (all built-in IDs: ${THEME_IDS.join(', ')}).`;
    ctx.inject(['skills'], innerCtx => {
        innerCtx.skills.registerProvider(control => ({
            name: 'ppt-studio-classroom',
            async list(options) {
                try {
                    const raw = await readFile(skillFile, { encoding: 'utf8', signal: options.signal });
                    const parsed = parseSkillMarkdown(raw, skillFile);
                    const candidate = {
                        name: SKILL_NAME,
                        description: parsed.description,
                        whenToUse: 'Use when designing 35-minute primary school Chinese (小学语文) classroom PPT courseware, Hanzi Tianzige writing slides, reading passages, poem appreciation, or classroom quizzes.',
                        invocation: { modelInvocable: true, userInvocable: true },
                        provider: 'ppt-studio-classroom',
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
                    ctx.logger?.warn?.(`ppt-studio-classroom: failed to load ${skillFile}: ${String(err)}`);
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
                    ctx.logger?.warn?.(`ppt-studio-classroom: failed to read ${skillFile}: ${String(err)}`);
                    control.invalidate();
                    return undefined;
                }
            },
        }));
    });
    ctx.tools.register(defineTool({
        name: 'ppt_plan_chinese_lesson',
        description: 'Plan a 35-minute 5-stage primary school Chinese lesson (趣导入 → 初读识字 → 精读品味 → 闯关写字 → 小结任务) adapted to lower/middle/upper grade bands with plain-spoken teacher notes (zero AI-ese) and an executable ppt_build_deck Blueprint JSON.',
        timeoutMs: 30_000,
        parameters: {
            title: {
                type: 'string',
                required: true,
                description: 'Lesson / text title (e.g. "春晓", "找春天", "坐井观天").',
            },
            gradeBand: {
                type: 'string',
                enum: ['lower', 'middle', 'upper'],
                description: `Grade band: lower (1-2, <=35 chars), middle (3-4, <=50 chars), upper (5-6, <=65 chars). Default: ${defaultGradeBand}.`,
            },
            lessonMinutes: {
                type: 'integer',
                description: `Total lesson duration in minutes (default ${defaultLessonMinutes}).`,
            },
            theme: {
                type: 'string',
                description: `Target eye-care theme ID (default ${defaultTheme}, or ink-ricepaper for poems). ${themeHint}`,
            },
            genre: {
                type: 'string',
                enum: ['story', 'poem', 'fable', 'essay'],
                description: 'Text genre (story, poem, fable, essay). Default "story".',
            },
            author: {
                type: 'string',
                description: 'Optional author / dynasty line (e.g. "〔唐〕孟浩然").',
            },
            hanziList: {
                type: 'json',
                description: 'Optional array of target Hanzi objects: [{ char, pinyin, radical?, structure?, words?: string[], trickyStroke? }].',
            },
            passageLines: {
                type: 'array',
                items: { type: 'string' },
                description: 'Optional core reading passage sentences for reading_passage slide.',
            },
            highlights: {
                type: 'array',
                items: { type: 'string' },
                description: 'Optional key words to highlight in the reading passage.',
            },
            poemLines: {
                type: 'array',
                items: { type: 'string' },
                description: 'Optional poem lines when genre is "poem".',
            },
            quizItem: {
                type: 'json',
                description: 'Optional quiz object: { question, options: string[], correctIndex, explanation }.',
            },
            homework: {
                type: 'array',
                items: { type: 'string' },
                description: 'Optional fun home task list.',
            },
            outputPath: {
                type: 'string',
                description: 'Optional suggested output .pptx path embedded in the returned blueprint.',
            },
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    lessonTitle: { type: 'string', required: true },
                    gradeBand: { type: 'string', required: true },
                    gradeLabel: { type: 'string', required: true },
                    lessonMinutes: { type: 'integer', required: true },
                    theme: { type: 'string', required: true },
                    gradeRules: { type: 'json', required: true },
                    stages: { type: 'json', required: true },
                    blueprint: { type: 'json', required: true },
                },
            },
            render: (_args, v) => {
                const stages = v.stages;
                const stageLines = stages.map(s => `- **${s.stage}** (${s.range}, ${s.durationMin}分钟): ${s.goal}`);
                return [{
                        type: 'text',
                        text: [
                            `已规划《${v.lessonTitle}》${v.lessonMinutes} 分钟小学语文课堂方案（${v.gradeLabel} · 主题 ${v.theme}）:`,
                            ...stageLines,
                            '',
                            '可直接将返回的 `blueprint` 传入 `ppt_build_deck` 一步生成完整课件并自动执行小学语文专项体检。',
                        ].join('\n'),
                    }];
            },
        },
        isConcurrencySafe: () => true,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedOut = args.outputPath ? resolveToolPath(cwd, args.outputPath) : undefined;
            const res = await runPythonCli('plan_chinese_lesson', {
                title: args.title,
                gradeBand: args.gradeBand ?? defaultGradeBand,
                lessonMinutes: args.lessonMinutes ?? defaultLessonMinutes,
                theme: args.theme ?? (args.genre === 'poem' ? 'ink-ricepaper' : defaultTheme),
                genre: args.genre ?? 'story',
                author: args.author,
                hanziList: args.hanziList,
                passageLines: args.passageLines,
                highlights: args.highlights,
                poemLines: args.poemLines,
                quizItem: args.quizItem,
                homework: args.homework,
                outputPath: resolvedOut,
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
                gradeRules: res.gradeRules,
                stages: res.stages,
                blueprint: res.blueprint,
            };
        },
        presentCall: args => ({
            card: 'generic',
            title: `Plan 35-min Chinese lesson: 《${args.title}》`,
            kind: 'read',
        }),
    }));
    ctx.tools.register(defineTool({
        name: 'ppt_apply_classroom_layout',
        description: `Create or append one of 6 primary school Chinese 16:9 classroom layouts (${CLASSROOM_LAYOUTS.join(', ')}). Supports vector Tianzige (田字格) with Kaiti exemplar & red tricky-stroke callout, wide-spacing reading passages with callout bubbles, poem appreciation, and auto-paired question+reveal classroom_quiz slides.`,
        timeoutMs: 45_000,
        parameters: {
            pptxPath: {
                type: 'string',
                required: true,
                description: 'Target .pptx file path (created automatically if it does not exist).',
            },
            layoutType: {
                type: 'string',
                required: true,
                enum: CLASSROOM_LAYOUTS,
                description: 'Primary Chinese classroom layout type.',
            },
            gradeBand: {
                type: 'string',
                enum: ['lower', 'middle', 'upper'],
                description: `Grade band controlling pinyin defaults and typography (default ${defaultGradeBand}).`,
            },
            theme: {
                type: 'string',
                description: `Classroom theme ID (default ${defaultTheme}). ${themeHint}`,
            },
            data: {
                type: 'json',
                required: true,
                description: 'Classroom slide data (title, characters[] for hanzi_tianzige, passage/highlights/annotations for reading_passage, poemLines/imagery/gloss for poem_appreciation, question/options/correctIndex/explanation for classroom_quiz, learnings/homework for lesson_wrapup, speakerNotes, durationMin).',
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
                    gradeBand: { type: 'string', required: true },
                    slideIndex: { type: 'integer', required: true },
                    slideIndices: { type: 'array', required: true, items: { type: 'integer' } },
                    slidesAdded: { type: 'integer', required: true },
                    totalSlides: { type: 'integer', required: true },
                },
            },
            render: (_args, v) => {
                const range = v.slidesAdded > 1
                    ? `第 ${v.slideIndices.join('、')} 页（成对生成提问页 + 揭晓答案页）`
                    : `第 ${v.slideIndex}/${v.totalSlides} 页`;
                return [{
                        type: 'text',
                        text: `已按小学语文版式 "${v.layoutType}"（${v.gradeBand} / 主题 ${v.theme}）生成${range}并保存至: ${v.outputPath}`,
                    }];
            },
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
            return runPythonCli('apply_classroom_layout', {
                pptxPath: resolvedPptx,
                layoutType: args.layoutType,
                gradeBand: args.gradeBand ?? defaultGradeBand,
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
            title: `Build classroom ${args.layoutType} slide → ${args.outputPath ?? args.pptxPath}`,
            kind: 'edit',
            locations: [{ path: args.outputPath ?? args.pptxPath }],
        }),
    }));
    if (injectPromptHint) {
        const meta = GRADE_BAND_META[defaultGradeBand];
        ctx.inject(['systemPrompt'], innerCtx => {
            innerCtx.systemPrompt.section({
                name: 'ppt-studio:classroom',
                order: sectionOrder,
                interpolate: false,
                text: () => `When creating primary school Chinese (小学语文) courseware, load the \`primary-chinese-courseware\` skill. Active classroom preset: ${meta.label} (${meta.pinyin}, <=${meta.maxChars} chars/slide, interaction every ~${meta.intervalMin} min, ${defaultLessonMinutes}-min 5-stage rhythm, theme \`${defaultTheme}\`). Avoid AI-ese/adult jargon; use \`ppt_plan_chinese_lesson\`, \`ppt_apply_classroom_layout\`, \`ppt_build_deck\`, and \`ppt_audit\` with \`profile: "primary_chinese"\`.`,
            });
        });
    }
}
export default { name, inject, Config, apply };
//# sourceMappingURL=index.js.map