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
    ]).default('executive-navy').description('Default PPT Studio theme ID for generated charts and diagrams.'),
    defaultDpi: z.natural().min(72).max(600).default(300).description('Default raster DPI for generated visual assets.'),
    pythonExecutable: z.string().default('auto').description('Python executable path, or "auto" to auto-detect .venv / cache venv / PATH.'),
    autoInstallPythonDeps: z.boolean().default(true).description('Automatically create an isolated cache venv with python-pptx/matplotlib/Pillow on first run if missing.'),
});
export const name = 'ppt-studio-visuals';
export const inject = ['tools'];
const INSERT_INTO_SCHEMA = {
    type: 'object',
    additionalProperties: false,
    description: 'Optional target .pptx file and slide coordinates to embed the generated visual directly.',
    properties: {
        pptxPath: { type: 'string', required: true },
        slideIndex: { type: 'integer', description: '1-based slide index; defaults to last slide.' },
        leftIn: { type: 'number', description: 'Left offset in inches (default 0.75).' },
        topIn: { type: 'number', description: 'Top offset in inches (default 1.55).' },
        widthIn: { type: 'number', description: 'Width in inches.' },
        heightIn: { type: 'number', description: 'Height in inches.' },
    },
};
export function apply(ctx, config = {}) {
    const defaultTheme = config.defaultTheme ?? 'executive-navy';
    const defaultDpi = config.defaultDpi ?? 300;
    const pythonExecutable = config.pythonExecutable ?? 'auto';
    const autoInstallPythonDeps = config.autoInstallPythonDeps ?? true;
    ctx.tools.register(defineTool({
        name: 'ppt_generate_chart',
        description: 'Generate a high-DPI, boardroom-styled statistical chart PNG (bar, horizontal_bar, line, area, donut, radar, waterfall, combo) synced to a PPT Studio theme, with optional direct insertion into a .pptx slide.',
        timeoutMs: 45_000,
        parameters: {
            outputPath: { type: 'string', required: true, description: 'Output PNG image path.' },
            chartType: {
                type: 'string',
                required: true,
                enum: ['bar', 'horizontal_bar', 'line', 'area', 'donut', 'radar', 'waterfall', 'combo'],
                description: 'Chart type.',
            },
            categories: {
                type: 'array',
                required: true,
                items: { type: 'string' },
                description: 'X-axis / category / spoke labels.',
            },
            series: {
                type: 'array',
                required: true,
                items: {
                    type: 'object',
                    additionalProperties: false,
                    properties: {
                        name: { type: 'string' },
                        values: { type: 'array', required: true, items: { type: 'number' } },
                        color: { type: 'string', description: 'Optional override hex color.' },
                        kind: { type: 'string', enum: ['bar', 'line'], description: 'Series kind when chartType is combo.' },
                    },
                },
                description: 'Data series list.',
            },
            theme: { type: 'string', enum: THEME_IDS, description: 'Theme ID for color palette and typography.' },
            title: { type: 'string', description: 'Chart title.' },
            subtitle: { type: 'string', description: 'Chart subtitle / takeaway.' },
            unit: { type: 'string', description: 'Optional unit label shown top-right.' },
            dpi: { type: 'integer', description: 'Output DPI (default 300).' },
            transparent: { type: 'boolean', description: 'Render with transparent background (default false).' },
            widthIn: { type: 'number', description: 'Figure width in inches (default 7.6).' },
            heightIn: { type: 'number', description: 'Figure height in inches (default 4.6).' },
            insertInto: INSERT_INTO_SCHEMA,
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    outputPath: { type: 'string', required: true },
                    chartType: { type: 'string', required: true },
                    theme: { type: 'string', required: true },
                    dpi: { type: 'integer', required: true },
                    insertedInto: {
                        oneOf: [
                            { type: 'null' },
                            {
                                type: 'object',
                                additionalProperties: false,
                                properties: {
                                    pptxPath: { type: 'string', required: true },
                                    slideIndex: { type: 'integer', required: true },
                                },
                            },
                        ],
                        required: true,
                    },
                },
            },
            render: (_args, v) => {
                const extra = v.insertedInto ? `，并已嵌入 ${v.insertedInto.pptxPath} 第 ${v.insertedInto.slideIndex} 页` : '';
                return [{ type: 'text', text: `已生成 ${v.dpi} DPI ${v.chartType} 图表（主题 ${v.theme}）: ${v.outputPath}${extra}` }];
            },
        },
        isConcurrencySafe: () => false,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedOut = resolveToolPath(cwd, args.outputPath);
            const insertInto = args.insertInto
                ? { ...args.insertInto, pptxPath: resolveToolPath(cwd, args.insertInto.pptxPath) }
                : undefined;
            const res = await runPythonCli('generate_chart', {
                outputPath: resolvedOut,
                chartType: args.chartType,
                categories: args.categories,
                series: args.series,
                theme: args.theme ?? defaultTheme,
                title: args.title,
                subtitle: args.subtitle,
                unit: args.unit,
                dpi: args.dpi ?? defaultDpi,
                transparent: args.transparent ?? false,
                widthIn: args.widthIn ?? 7.6,
                heightIn: args.heightIn ?? 4.6,
                insertInto,
            }, {
                pythonExecutable,
                autoInstallPythonDeps,
                cwd,
                signal: exec.signal,
            });
            return {
                outputPath: res.outputPath,
                chartType: res.chartType ?? args.chartType,
                theme: res.theme,
                dpi: res.dpi,
                insertedInto: res.insertedInto ?? null,
            };
        },
        presentCall: args => ({
            card: 'generic',
            title: `Generate ${args.chartType} chart → ${args.outputPath}`,
            kind: 'edit',
            locations: [{ path: args.outputPath }],
        }),
    }));
    ctx.tools.register(defineTool({
        name: 'ppt_generate_diagram',
        description: 'Generate a clean high-DPI structured visual diagram PNG (architecture, flowchart, quadrant, funnel) synced to a PPT Studio theme, with optional direct insertion into a .pptx slide.',
        timeoutMs: 45_000,
        parameters: {
            outputPath: { type: 'string', required: true, description: 'Output PNG image path.' },
            diagramType: {
                type: 'string',
                required: true,
                enum: ['architecture', 'flowchart', 'quadrant', 'funnel'],
                description: 'Structured diagram type.',
            },
            spec: {
                type: 'json',
                required: true,
                description: 'Diagram payload: architecture={layers:[{name,nodes}]}, flowchart={steps:[{title,desc}]}, quadrant={xAxis,yAxis,quadrants[],items:[{label,x,y}]}, funnel={stages:[{label,value,rate}]}.',
            },
            theme: { type: 'string', enum: THEME_IDS, description: 'Theme ID for color palette.' },
            title: { type: 'string', description: 'Optional diagram heading.' },
            dpi: { type: 'integer', description: 'Output DPI (default 300).' },
            transparent: { type: 'boolean', description: 'Render with transparent background (default false).' },
            widthIn: { type: 'number', description: 'Figure width in inches (default 9.0).' },
            heightIn: { type: 'number', description: 'Figure height in inches (default 5.2).' },
            insertInto: INSERT_INTO_SCHEMA,
        },
        output: {
            schema: {
                type: 'object',
                additionalProperties: false,
                properties: {
                    outputPath: { type: 'string', required: true },
                    diagramType: { type: 'string', required: true },
                    theme: { type: 'string', required: true },
                    dpi: { type: 'integer', required: true },
                    insertedInto: {
                        oneOf: [
                            { type: 'null' },
                            {
                                type: 'object',
                                additionalProperties: false,
                                properties: {
                                    pptxPath: { type: 'string', required: true },
                                    slideIndex: { type: 'integer', required: true },
                                },
                            },
                        ],
                        required: true,
                    },
                },
            },
            render: (_args, v) => {
                const extra = v.insertedInto ? `，并已嵌入 ${v.insertedInto.pptxPath} 第 ${v.insertedInto.slideIndex} 页` : '';
                return [{ type: 'text', text: `已生成 ${v.dpi} DPI ${v.diagramType} 图示（主题 ${v.theme}）: ${v.outputPath}${extra}` }];
            },
        },
        isConcurrencySafe: () => false,
        async execute(args, exec) {
            const cwd = await resolveWorkingDirectory(ctx, exec);
            const resolvedOut = resolveToolPath(cwd, args.outputPath);
            const insertInto = args.insertInto
                ? { ...args.insertInto, pptxPath: resolveToolPath(cwd, args.insertInto.pptxPath) }
                : undefined;
            const res = await runPythonCli('generate_diagram', {
                outputPath: resolvedOut,
                diagramType: args.diagramType,
                spec: args.spec,
                theme: args.theme ?? defaultTheme,
                title: args.title,
                dpi: args.dpi ?? defaultDpi,
                transparent: args.transparent ?? false,
                widthIn: args.widthIn ?? 9.0,
                heightIn: args.heightIn ?? 5.2,
                insertInto,
            }, {
                pythonExecutable,
                autoInstallPythonDeps,
                cwd,
                signal: exec.signal,
            });
            return {
                outputPath: res.outputPath,
                diagramType: res.diagramType ?? args.diagramType,
                theme: res.theme,
                dpi: res.dpi,
                insertedInto: res.insertedInto ?? null,
            };
        },
        presentCall: args => ({
            card: 'generic',
            title: `Generate ${args.diagramType} diagram → ${args.outputPath}`,
            kind: 'edit',
            locations: [{ path: args.outputPath }],
        }),
    }));
}
export default { name, inject, Config, apply };
//# sourceMappingURL=index.js.map