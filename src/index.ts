import type { Context } from '@deepseek-ai/cordis'
import z from '@deepseek-ai/schemastery'
import * as designSkill from './design-skill/index.js'
import * as beautifier from './beautifier/index.js'
import * as visuals from './visuals/index.js'
import type { ThemeId } from './shared/themes.js'

export interface Config {
  defaultTheme: ThemeId
  defaultDpi: number
  injectPromptHint: boolean
  sectionOrder: number
  pythonExecutable: string
  autoInstallPythonDeps: boolean
}

export const Config: z<Partial<Config>, Config> = z.object({
  defaultTheme: z.union([
    z.const('executive-navy'),
    z.const('minimal-ivory'),
    z.const('tech-obsidian'),
    z.const('academic-emerald'),
    z.const('editorial-terracotta'),
    z.const('morandi-slate'),
  ]).default('executive-navy'),
  defaultDpi: z.natural().min(72).max(600).default(300),
  injectPromptHint: z.boolean().default(true),
  sectionOrder: z.number().default(165),
  pythonExecutable: z.string().default('auto'),
  autoInstallPythonDeps: z.boolean().default(true),
})

export const name = 'dsh-ppt-studio'

export function apply(ctx: Context, config: Partial<Config> = {}): void {
  ctx.plugin(designSkill, {
    injectPromptHint: config.injectPromptHint ?? true,
    sectionOrder: config.sectionOrder ?? 165,
  })
  ctx.plugin(beautifier, {
    defaultTheme: config.defaultTheme ?? 'executive-navy',
    pythonExecutable: config.pythonExecutable ?? 'auto',
    autoInstallPythonDeps: config.autoInstallPythonDeps ?? true,
  })
  ctx.plugin(visuals, {
    defaultTheme: config.defaultTheme ?? 'executive-navy',
    defaultDpi: config.defaultDpi ?? 300,
    pythonExecutable: config.pythonExecutable ?? 'auto',
    autoInstallPythonDeps: config.autoInstallPythonDeps ?? true,
  })
}

export { designSkill, beautifier, visuals }
export default { name, Config, apply }
