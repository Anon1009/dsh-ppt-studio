import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import test from 'node:test'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { Context } from '@deepseek-ai/cordis'
import {
  composeEntries,
  evaluatePluginCompatibility,
  getDshRuntimeVersion,
  loadOverlayPatches,
  readPluginMeta,
} from '@deepseek-ai/dsh-app-boot'
import SessionData from '@deepseek-ai/dsh-session-data-persisted'
import SessionProjection from '@deepseek-ai/dsh-session-projection'
import SessionStore from '@deepseek-ai/dsh-session-store'
import SkillRegistry from '@deepseek-ai/dsh-skill'
import SystemPrompt from '@deepseek-ai/dsh-system-prompt'
import * as NativeRegistry from '@deepseek-ai/dsh-tool-registry-native'
import ToolsService from '@deepseek-ai/dsh-tools'
import pptStudioPlugin from '../lib/index.js'
import { getRequirementsPath, resolvePipIndexUrl } from '../lib/shared/python-runner.js'

const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..')

function mountDshCore(ctx) {
  ctx.plugin(SessionStore)
  ctx.plugin(SessionData)
  ctx.plugin(SessionProjection)
  ctx.plugin(SystemPrompt)
  ctx.plugin(SkillRegistry)
  ctx.plugin(ToolsService)
  ctx.plugin(NativeRegistry)
}

async function flushContext(ctx) {
  await new Promise(resolve => setTimeout(resolve, 100))
  await ctx.events?.flush?.()
}

const ALL_EXPECTED_TOOLS = [
  'ppt_list_themes',
  'ppt_get_theme',
  'ppt_extract_theme',
  'ppt_inspect',
  'ppt_audit',
  'ppt_beautify',
  'ppt_apply_layout',
  'ppt_build_deck',
  'ppt_redesign_slide',
  'ppt_render_preview',
  'ppt_generate_chart',
  'ppt_generate_diagram',
  'ppt_plan_chinese_lesson',
  'ppt_apply_classroom_layout',
]

test('python dependency stratification and pip mirror helpers work', () => {
  assert.ok(getRequirementsPath('core').endsWith('requirements-core.txt'))
  assert.ok(getRequirementsPath('visuals').endsWith('requirements-visuals.txt'))
  assert.equal(resolvePipIndexUrl('https://pypi.tuna.tsinghua.edu.cn/simple'), 'https://pypi.tuna.tsinghua.edu.cn/simple')
  const prev = process.env.DSH_PPT_PIP_INDEX_URL
  try {
    process.env.DSH_PPT_PIP_INDEX_URL = 'https://mirrors.aliyun.com/pypi/simple/'
    assert.equal(resolvePipIndexUrl(''), 'https://mirrors.aliyun.com/pypi/simple/')
  } finally {
    if (prev === undefined) delete process.env.DSH_PPT_PIP_INDEX_URL
    else process.env.DSH_PPT_PIP_INDEX_URL = prev
  }
})

test('DSH 0.3.0-rc.3 manifest compatibility, bundle patch, and localized metadata preflight pass', () => {
  const pkgPath = join(REPO_ROOT, 'package.json')
  const pkg = JSON.parse(readFileSync(pkgPath, 'utf8'))
  const runtimeVersion = getDshRuntimeVersion()

  assert.equal(evaluatePluginCompatibility(pkg, {}, runtimeVersion), undefined, `Should be compatible with DSH ${runtimeVersion}`)
  assert.equal(evaluatePluginCompatibility(pkg, {}, '0.2.2-rc.2'), undefined, 'Should stay compatible with DSH 0.2.2-rc.2')
  assert.equal(evaluatePluginCompatibility(pkg, {}, '0.3.0'), undefined, 'Should be compatible with DSH 0.3.0')

  const patches = loadOverlayPatches('dsh', join(REPO_ROOT, 'cordis.patch.yml'))
  const rows = composeEntries([patches])
  assert.deepEqual(
    rows.map(r => r.id),
    ['ppt-studio-design-skill', 'ppt-studio-beautifier', 'ppt-studio-visuals', 'ppt-studio-classroom'],
  )

  const parentURL = pathToFileURL(pkgPath).href
  const rootMeta = readPluginMeta('dsh-ppt-studio', parentURL)
  assert.ok(rootMeta?.title?.zh && rootMeta?.title?.en, 'Root plugin meta should expose localized title')
  assert.ok(rootMeta?.icon?.startsWith('data:image/svg+xml;base64,'), 'Root plugin meta should resolve icon')

  for (const sub of ['design-skill', 'beautifier', 'visuals', 'classroom']) {
    const subMeta = readPluginMeta(`dsh-ppt-studio/${sub}`, parentURL)
    assert.ok(subMeta?.title?.zh && subMeta?.title?.en, `Subpath ${sub} should expose localized title`)
    assert.ok(subMeta?.description?.zh && subMeta?.description?.en, `Subpath ${sub} should expose localized description`)
    assert.ok(subMeta?.icon?.startsWith('data:image/svg+xml;base64,'), `Subpath ${sub} should resolve icon`)
  }
})

test('dsh-ppt-studio mounts all 4 sub-plugins, 2 skills, 14 tools on DSH 0.3.0-rc.3 and runs end-to-end workflows', async () => {
  const workDir = await mkdtemp(join(tmpdir(), 'dsh-ppt-studio-v1-test-'))
  const customThemesFile = join(workDir, 'custom-themes.json')
  const prevCustomPath = process.env.DSH_PPT_CUSTOM_THEMES_PATH
  process.env.DSH_PPT_CUSTOM_THEMES_PATH = customThemesFile

  const ctx = new Context()
  try {
    mountDshCore(ctx)
    ctx.plugin(pptStudioPlugin, {
      defaultTheme: 'executive-navy',
      classroomTheme: 'warm-storybook',
      gradeBand: 'middle',
      defaultLessonMinutes: 35,
      defaultDpi: 120,
    })

    await flushContext(ctx)

    // 1. Verify both Skills are registered
    const skills = await ctx.skills.list()
    assert.ok(skills.some(s => s.name === 'ppt-design-mastery'), 'ppt-design-mastery skill should be registered')
    assert.ok(skills.some(s => s.name === 'primary-chinese-courseware'), 'primary-chinese-courseware skill should be registered')

    const classroomSkill = await ctx.skills.get('primary-chinese-courseware')
    assert.ok(classroomSkill?.content.includes('35 分钟'), 'classroom skill should document 35-minute rhythm')
    assert.ok(classroomSkill?.content.includes('赋能'), 'classroom skill should list banned AI-ese jargon')

    // 2. Verify both SystemPrompt sections & assembled native tools
    const assembled = await ctx.systemPrompt.assemble({})
    const sectionNames = new Set(assembled.sections.map(s => s.name))
    assert.ok(sectionNames.has('ppt-studio:design'))
    assert.ok(sectionNames.has('ppt-studio:classroom'))

    // 3. Verify all 14 tools are registered and schema-projected via DSH 0.3.0 NativeToolRegistry
    const defs = new Map(ctx.tools.getAll().map(d => [d.name, d]))
    const schemas = new Map(assembled.tools.map(s => [s.name, s]))
    for (const toolName of ALL_EXPECTED_TOOLS) {
      assert.ok(defs.has(toolName), `Tool "${toolName}" definition should be registered`)
      assert.ok(schemas.has(toolName), `Tool "${toolName}" schema should be projected`)
    }
    assert.equal(defs.get('ppt_list_themes').host, 'independent')
    assert.equal(defs.get('ppt_get_theme').host, 'independent')

    // 3b. Verify live dispatch through ctx.tools.execute() on DSH 0.3.0-rc.3
    const ac = new AbortController()
    const dispatched = await ctx.tools.execute({
      calls: [
        { id: 'c1', name: 'ppt_list_themes', arguments: {} },
        { id: 'c2', name: 'ppt_get_theme', arguments: { theme: 'warm-storybook' } },
      ],
      signal: ac.signal,
    })
    assert.equal(dispatched.results.length, 2)
    assert.ok(!dispatched.results[0].isError, 'ppt_list_themes dispatch should succeed')
    assert.ok(!dispatched.results[1].isError, 'ppt_get_theme dispatch should succeed')

    const fakeExec = {
      callId: 'call-v1',
      name: 'test',
      arguments: {},
      signal: ac.signal,
    }

    // 4. Built-in 8 themes (including warm-storybook & ink-ricepaper)
    const listRes = await defs.get('ppt_list_themes').execute({}, fakeExec)
    assert.equal(listRes.themes.length, 8)
    assert.ok(listRes.themes.some(t => t.id === 'warm-storybook'))
    assert.ok(listRes.themes.some(t => t.id === 'ink-ricepaper'))

    // 5. Primary Chinese 35-minute end-to-end pipeline: plan -> build_deck -> inspect -> audit
    const lessonPptx = join(workDir, 'chunxiao-35min.pptx')
    const planRes = await defs.get('ppt_plan_chinese_lesson').execute({
      title: '春晓',
      gradeBand: 'lower',
      lessonMinutes: 35,
      genre: 'poem',
      author: '〔唐〕孟浩然',
      outputPath: lessonPptx,
    }, fakeExec)
    assert.equal(planRes.lessonMinutes, 35)
    assert.equal(planRes.theme, 'ink-ricepaper')

    const builtLesson = await defs.get('ppt_build_deck').execute(planRes.blueprint, fakeExec)
    assert.equal(builtLesson.slideCount, 6)
    assert.equal(builtLesson.totalDurationMin, 35)
    assert.equal(builtLesson.audit.profile, 'primary_chinese')
    assert.equal(builtLesson.audit.issueCounts.error, 0)
    assert.ok(builtLesson.audit.score >= 90)

    const inspected = await defs.get('ppt_inspect').execute({ inputPath: lessonPptx }, fakeExec)
    assert.equal(inspected.slideCount, 6)
    assert.equal(inspected.aspectLabel, '16:9')

    // 6. Template theme extraction + merged lookup in ppt_list_themes & ppt_get_theme
    const extracted = await defs.get('ppt_extract_theme').execute({
      inputPath: lessonPptx,
      themeId: 'school-custom-ink',
      themeName: '本校宣纸定制主题',
    }, fakeExec)
    assert.equal(extracted.saved, true)
    assert.equal(extracted.theme.id, 'school-custom-ink')

    const listAfterExtract = await defs.get('ppt_list_themes').execute({}, fakeExec)
    assert.equal(listAfterExtract.themes.length, 9)
    const customFetched = await defs.get('ppt_get_theme').execute({ theme: 'school-custom-ink' }, fakeExec)
    assert.equal(customFetched.source, 'custom')

    // 7. Classroom paired quiz & Tianzige direct layout tool
    const clsDeck = join(workDir, 'cls-direct.pptx')
    const quizRes = await defs.get('ppt_apply_classroom_layout').execute({
      pptxPath: clsDeck,
      layoutType: 'classroom_quiz',
      gradeBand: 'middle',
      theme: 'warm-storybook',
      data: {
        title: '生字小闯关',
        question: '“春眠不觉晓”里“晓”是什么意思？',
        options: ['A. 天刚亮', 'B. 下午', 'C. 半夜'],
        correctIndex: 0,
        explanation: '“晓”指天刚亮的时候！',
      },
    }, fakeExec)
    assert.equal(quizRes.slidesAdded, 2)
    assert.deepEqual(quizRes.slideIndices, [1, 2])

    // 8. Universal new layout (bento_grid) + native chart + new diagram (cycle) + redesign_slide + render_preview
    const bizDeck = join(workDir, 'biz.pptx')
    await defs.get('ppt_apply_layout').execute({
      pptxPath: bizDeck,
      layoutType: 'bento_grid',
      theme: 'executive-navy',
      data: {
        title: '核心产品亮点',
        cards: [
          { title: '中文引擎', value: '零乱码', body: '跨平台字体回退与防溢出', accent: true },
          { title: '一键建稿', body: 'Blueprint JSON 直接出整套 PPT' },
          { title: '原生图表', body: '支持 WPS 与 PowerPoint 编辑' },
        ],
      },
    }, fakeExec)

    const nativeChartRes = await defs.get('ppt_generate_chart').execute({
      chartType: 'bar',
      mode: 'native',
      categories: ['Q1', 'Q2', 'Q3'],
      series: [{ name: '营收', values: [100, 145, 210] }],
      theme: 'executive-navy',
      title: '季度营收',
      insertInto: { pptxPath: bizDeck, slideIndex: 1, leftIn: 1.0, topIn: 2.0, widthIn: 6.0, heightIn: 3.5 },
    }, fakeExec)
    assert.equal(nativeChartRes.actualMode, 'native')
    assert.equal(nativeChartRes.fallbackUsed, false)

    const cycleImg = join(workDir, 'cycle.png')
    const cycleRes = await defs.get('ppt_generate_diagram').execute({
      outputPath: cycleImg,
      diagramType: 'cycle',
      theme: 'morandi-slate',
      title: '研发闭环',
      dpi: 100,
      spec: {
        centerLabel: '持续迭代',
        steps: [
          { title: '策划', desc: '梳理结论' },
          { title: '建稿', desc: '一键生成' },
          { title: '体检', desc: '自动评分' },
          { title: '预览', desc: '视觉核验' },
        ],
      },
    }, fakeExec)
    assert.equal(cycleRes.diagramType, 'cycle')

    const redesigned = await defs.get('ppt_redesign_slide').execute({
      inputPath: bizDeck,
      slideIndex: 1,
      layoutType: 'chart_with_insights',
      theme: 'minimal-ivory',
    }, fakeExec)
    assert.equal(redesigned.preservedCharts, 1)

    const previewRes = await defs.get('ppt_render_preview').execute({
      inputPath: lessonPptx,
      outputDir: join(workDir, 'preview'),
      dpi: 96,
    }, fakeExec)
    assert.equal(typeof previewRes.available, 'boolean')
    if (previewRes.available) {
      assert.equal(previewRes.slideCount, 6)
      assert.ok(previewRes.contactSheetPath)
    } else {
      assert.ok(previewRes.installInstructions)
    }
  } finally {
    if (prevCustomPath === undefined) delete process.env.DSH_PPT_CUSTOM_THEMES_PATH
    else process.env.DSH_PPT_CUSTOM_THEMES_PATH = prevCustomPath
    await ctx.fiber?.dispose?.()
    await rm(workDir, { recursive: true, force: true })
  }
})

test('all 4 individual subpath plugins from cordis.patch.yml mount cleanly and independently on DSH 0.3.0-rc.3', async () => {
  const designSkill = await import('../lib/design-skill/index.js')
  const beautifier = await import('../lib/beautifier/index.js')
  const visuals = await import('../lib/visuals/index.js')
  const classroom = await import('../lib/classroom/index.js')

  // Mount classroom alone to prove independent toggleability
  const clsCtx = new Context()
  try {
    mountDshCore(clsCtx)
    clsCtx.plugin(classroom, { gradeBand: 'lower', defaultTheme: 'warm-storybook', defaultLessonMinutes: 35 })
    await flushContext(clsCtx)
    const clsTools = new Set(clsCtx.tools.getAll().map(d => d.name))
    assert.deepEqual([...clsTools].sort(), ['ppt_apply_classroom_layout', 'ppt_plan_chinese_lesson'])
    const clsSkills = await clsCtx.skills.list()
    assert.ok(clsSkills.some(s => s.name === 'primary-chinese-courseware'))
  } finally {
    await clsCtx.fiber?.dispose?.()
  }

  // Mount all 4 subpaths together matching cordis.patch.yml
  const ctx = new Context()
  try {
    mountDshCore(ctx)
    ctx.plugin(designSkill)
    ctx.plugin(beautifier, { defaultTheme: 'minimal-ivory' })
    ctx.plugin(visuals, { defaultTheme: 'minimal-ivory', defaultDpi: 300 })
    ctx.plugin(classroom, { gradeBand: 'middle', defaultTheme: 'warm-storybook', defaultLessonMinutes: 35 })

    await flushContext(ctx)
    const names = new Set(ctx.tools.getAll().map(d => d.name))
    assert.equal(names.size, ALL_EXPECTED_TOOLS.length)
    for (const toolName of ALL_EXPECTED_TOOLS) {
      assert.ok(names.has(toolName), `Expected subpath mount to expose "${toolName}"`)
    }
  } finally {
    await ctx.fiber?.dispose?.()
  }
})
