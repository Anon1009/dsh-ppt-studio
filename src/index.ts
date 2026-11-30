import type { Context } from '@deepseek-ai/cordis'
import z from '@deepseek-ai/schemastery'
import * as designSkill from './design-skill/index.js'
import * as beautifier from './beautifier/index.js'
import * as visuals from './visuals/index.js'
import * as classroom from './classroom/index.js'
import type { GradeBand } from './classroom/index.js'
import type { ClassroomThemeId, ThemeId } from './shared/themes.js'

export interface Config {
  defaultTheme: ThemeId
  classroomTheme: ClassroomThemeId | ThemeId
  gradeBand: GradeBand
  defaultLessonMinutes: number
  defaultDpi: number
  injectPromptHint: boolean
  sectionOrder: number
  pythonExecutable: string
  autoInstallPythonDeps: boolean
  pipIndexUrl: string
}

export const Config: z<Partial<Config>, Config> = z.object({
  defaultTheme: z.union([
    z.const('executive-navy'),
    z.const('minimal-ivory'),
    z.const('tech-obsidian'),
    z.const('academic-emerald'),
    z.const('editorial-terracotta'),
    z.const('morandi-slate'),
    z.const('warm-storybook'),
    z.const('ink-ricepaper'),
  ]).default('executive-navy'),
  classroomTheme: z.union([
    z.const('warm-storybook'),
    z.const('ink-ricepaper'),
    z.const('executive-navy'),
    z.const('minimal-ivory'),
    z.const('tech-obsidian'),
    z.const('academic-emerald'),
    z.const('editorial-terracotta'),
    z.const('morandi-slate'),
  ]).default('warm-storybook'),
  gradeBand: z.union([
    z.const('lower'),
    z.const('middle'),
    z.const('upper'),
  ]).default('middle'),
  defaultLessonMinutes: z.natural().min(20).max(45).default(35),
  defaultDpi: z.natural().min(72).max(600).default(300),
  injectPromptHint: z.boolean().default(true),
  sectionOrder: z.number().default(165),
  pythonExecutable: z.string().default('auto'),
  autoInstallPythonDeps: z.boolean().default(true),
  pipIndexUrl: z.string().default(''),
})

export const name = 'dsh-ppt-studio'

export function apply(ctx: Context, config: Partial<Config> = {}): void {
  const pythonExecutable = config.pythonExecutable ?? 'auto'
  const autoInstallPythonDeps = config.autoInstallPythonDeps ?? true
  const pipIndexUrl = config.pipIndexUrl ?? ''

  ctx.plugin(designSkill, {
    injectPromptHint: config.injectPromptHint ?? true,
    sectionOrder: config.sectionOrder ?? 165,
    pythonExecutable,
    autoInstallPythonDeps,
    pipIndexUrl,
  })
  ctx.plugin(beautifier, {
    defaultTheme: config.defaultTheme ?? 'executive-navy',
    pythonExecutable,
    autoInstallPythonDeps,
    pipIndexUrl,
  })
  ctx.plugin(visuals, {
    defaultTheme: config.defaultTheme ?? 'executive-navy',
    defaultDpi: config.defaultDpi ?? 300,
    pythonExecutable,
    autoInstallPythonDeps,
    pipIndexUrl,
  })
  ctx.plugin(classroom, {
    gradeBand: config.gradeBand ?? 'middle',
    defaultTheme: config.classroomTheme ?? 'warm-storybook',
    defaultLessonMinutes: config.defaultLessonMinutes ?? 35,
    injectPromptHint: config.injectPromptHint ?? true,
    sectionOrder: (config.sectionOrder ?? 165) + 3,
    pythonExecutable,
    autoInstallPythonDeps,
    pipIndexUrl,
  })
}

export { designSkill, beautifier, visuals, classroom }
export default { name, Config, apply }
