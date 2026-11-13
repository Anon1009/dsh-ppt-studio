import assert from 'node:assert/strict'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import test from 'node:test'
import { Context } from '@deepseek-ai/cordis'
import SkillRegistry from '@deepseek-ai/dsh-skill'
import SystemPrompt from '@deepseek-ai/dsh-system-prompt'
import ToolsService from '@deepseek-ai/dsh-tools'
import pptStudioPlugin from '../lib/index.js'

async function flushContext(ctx) {
  await new Promise(resolve => setTimeout(resolve, 60))
  await ctx.events?.flush?.()
}

test('dsh-ppt-studio mounts skill, tools, and executes end-to-end PPT workflow', async () => {
  const workDir = await mkdtemp(join(tmpdir(), 'dsh-ppt-studio-test-'))
  const ctx = new Context()
  try {
    ctx.plugin(SystemPrompt)
    ctx.plugin(SkillRegistry)
    ctx.plugin(ToolsService)
    ctx.plugin(pptStudioPlugin, {
      defaultTheme: 'executive-navy',
      defaultDpi: 150,
    })

    await flushContext(ctx)

    // Register a minimal executor so systemPrompt.assemble() succeeds in isolated unit test
    ctx.tools.setExecutor({
      mode: 'native',
      describe: () => ({ schemas: ctx.tools.schemas() }),
      execute: async () => ({ results: [] }),
    })

    // 1. Verify Skill registration
    const skills = await ctx.skills.list()
    const designSkill = skills.find(s => s.name === 'ppt-design-mastery')
    assert.ok(designSkill, 'ppt-design-mastery skill should be registered')
    const loadedSkill = await ctx.skills.get('ppt-design-mastery')
    assert.ok(loadedSkill?.content.includes('60-30-10'), 'skill body should describe 60-30-10 rule')

    // 1b. Verify SystemPrompt section
    const assembled = await ctx.systemPrompt.assemble({})
    assert.ok(
      assembled.sections.some(s => s.name === 'ppt-studio:design'),
      'ppt-studio:design prompt section should be assembled',
    )

    // 2. Verify Tool registrations & projected schemas
    const defs = new Map(ctx.tools.definitions().map(d => [d.name, d]))
    const schemas = new Map(ctx.tools.schemas().map(s => [s.name, s]))
    const expectedTools = [
      'ppt_list_themes',
      'ppt_get_theme',
      'ppt_audit',
      'ppt_beautify',
      'ppt_apply_layout',
      'ppt_generate_chart',
      'ppt_generate_diagram',
    ]
    for (const name of expectedTools) {
      assert.ok(defs.has(name), `Tool "${name}" definition should be registered`)
      assert.ok(schemas.has(name), `Tool "${name}" schema should be projected`)
    }

    const fakeExec = {
      callId: 'call-1',
      name: 'test',
      arguments: {},
      signal: new AbortController().signal,
    }

    // 3. Call ppt_list_themes & ppt_get_theme
    const listRes = await defs.get('ppt_list_themes').execute({}, fakeExec)
    assert.equal(listRes.themes.length, 6)

    const themeRes = await defs.get('ppt_get_theme').execute({ theme: 'tech-obsidian' }, fakeExec)
    assert.equal(themeRes.mode, 'dark')

    // 4. Generate a slide via ppt_apply_layout + chart via ppt_generate_chart + audit via ppt_audit
    const deckPath = join(workDir, 'demo.pptx')
    const chartPath = join(workDir, 'rev.png')

    const chartRes = await defs.get('ppt_generate_chart').execute({
      outputPath: chartPath,
      chartType: 'bar',
      categories: ['Q1', 'Q2', 'Q3'],
      series: [{ name: '营收', values: [100, 140, 195] }],
      theme: 'executive-navy',
      title: '季度营收对比',
      dpi: 120,
    }, fakeExec)
    assert.equal(chartRes.chartType, 'bar')

    const slideRes = await defs.get('ppt_apply_layout').execute({
      pptxPath: deckPath,
      layoutType: 'chart_with_insights',
      theme: 'executive-navy',
      data: {
        title: 'Q3 营收实现突破性增长',
        imagePath: chartPath,
        insights: [
          { title: '同比 +42%', detail: '大型企业客户数翻倍' },
          { title: '毛利提升', detail: '自动化交付降低交付成本' },
        ],
      },
    }, fakeExec)
    assert.equal(slideRes.slideIndex, 1)

    const auditRes = await defs.get('ppt_audit').execute({ inputPath: deckPath }, fakeExec)
    assert.equal(auditRes.slideCount, 1)
    assert.ok(auditRes.score >= 90, `Expected high score for generated slide, got ${auditRes.score}`)

    const beautifyRes = await defs.get('ppt_beautify').execute({
      inputPath: deckPath,
      theme: 'morandi-slate',
    }, fakeExec)
    assert.equal(beautifyRes.theme, 'morandi-slate')
    assert.ok(beautifyRes.outputPath.endsWith('-beautified.pptx'))

    const diagPath = join(workDir, 'arch.png')
    const diagRes = await defs.get('ppt_generate_diagram').execute({
      outputPath: diagPath,
      diagramType: 'flowchart',
      theme: 'morandi-slate',
      title: 'PPT 美化流程',
      spec: {
        steps: [
          { title: '体检', desc: 'ppt_audit' },
          { title: '美化', desc: 'ppt_beautify' },
          { title: '配图', desc: 'ppt_generate_chart' },
        ],
      },
      dpi: 120,
      insertInto: { pptxPath: beautifyRes.outputPath, slideIndex: 1 },
    }, fakeExec)
    assert.equal(diagRes.diagramType, 'flowchart')
    assert.equal(diagRes.insertedInto?.slideIndex, 1)
  } finally {
    await ctx.fiber?.dispose?.()
    await rm(workDir, { recursive: true, force: true })
  }
})

test('individual subpath plugins from cordis.patch.yml mount cleanly', async () => {
  const designSkill = await import('../lib/design-skill/index.js')
  const beautifier = await import('../lib/beautifier/index.js')
  const visuals = await import('../lib/visuals/index.js')

  const ctx = new Context()
  try {
    ctx.plugin(SystemPrompt)
    ctx.plugin(SkillRegistry)
    ctx.plugin(ToolsService)
    ctx.plugin(designSkill)
    ctx.plugin(beautifier, { defaultTheme: 'minimal-ivory' })
    ctx.plugin(visuals, { defaultTheme: 'minimal-ivory', defaultDpi: 300 })

    await flushContext(ctx)
    const names = new Set(ctx.tools.definitions().map(d => d.name))
    assert.equal(names.size, 7)
    assert.ok(names.has('ppt_audit'))
    assert.ok(names.has('ppt_generate_diagram'))
    assert.ok(names.has('ppt_list_themes'))
  } finally {
    await ctx.fiber?.dispose?.()
  }
})
