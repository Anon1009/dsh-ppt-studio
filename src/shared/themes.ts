import { existsSync, readFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'

export type JsonValue = string | number | boolean | null | JsonValue[] | { [key: string]: JsonValue }
export type JsonObject = { [key: string]: JsonValue }

export interface ThemeColors {
  background: string
  coverBackground: string
  surface: string
  surfaceAlt: string
  primary: string
  secondary: string
  accent: string
  textPrimary: string
  textSecondary: string
  textOnDark: string
  border: string
  success: string
  warning: string
  danger: string
  chartPalette: string[]
}

export interface ThemeTypography {
  headingFont: string
  bodyFont: string
  latinHeadingFont: string
  latinBodyFont: string
  coverTitlePt: number
  slideTitlePt: number
  sectionTitlePt: number
  bodyPt: number
  captionPt: number
}

export interface ThemeLayout {
  marginLeftIn: number
  marginRightIn: number
  marginTopIn: number
  marginBottomIn: number
  gutterIn: number
  cardRadiusRatio: number
  accentBarHeightIn: number
}

export interface PptTheme {
  id: string
  name: string
  mode: 'light' | 'dark'
  audience: string
  source?: 'builtin' | 'custom'
  extractedFrom?: string
  colors: ThemeColors
  typography: ThemeTypography
  layout: ThemeLayout
}

export const THEME_IDS = [
  'executive-navy',
  'minimal-ivory',
  'tech-obsidian',
  'academic-emerald',
  'editorial-terracotta',
  'morandi-slate',
  'warm-storybook',
  'ink-ricepaper',
] as const

export type ThemeId = (typeof THEME_IDS)[number]

export const CLASSROOM_THEME_IDS = [
  'warm-storybook',
  'ink-ricepaper',
] as const

export type ClassroomThemeId = (typeof CLASSROOM_THEME_IDS)[number]

const PACKAGE_ROOT = join(dirname(fileURLToPath(import.meta.url)), '..', '..')
const THEMES_PATH = join(PACKAGE_ROOT, 'assets', 'themes.json')

let cachedBuiltinThemes: readonly PptTheme[] | undefined

export function getCustomThemesPath(): string {
  const explicit = process.env.DSH_PPT_CUSTOM_THEMES_PATH?.trim()
  if (explicit) return explicit
  const dshHome = process.env.DSH_HOME?.trim()
  if (dshHome) {
    return join(dshHome, 'cache', 'dsh-ppt-studio', 'custom-themes.json')
  }
  const xdgCache = process.env.XDG_CACHE_HOME?.trim()
  if (xdgCache) {
    return join(xdgCache, 'dsh-ppt-studio', 'custom-themes.json')
  }
  return join(homedir(), '.cache', 'dsh-ppt-studio', 'custom-themes.json')
}

function loadBuiltinThemes(): readonly PptTheme[] {
  if (!cachedBuiltinThemes) {
    const raw = readFileSync(THEMES_PATH, 'utf8')
    const parsed = JSON.parse(raw) as { themes: PptTheme[] }
    cachedBuiltinThemes = parsed.themes.map(t => ({ ...t, source: 'builtin' as const }))
  }
  return cachedBuiltinThemes
}

export function loadCustomThemes(): readonly PptTheme[] {
  const customPath = getCustomThemesPath()
  if (!existsSync(customPath)) return []
  try {
    const raw = readFileSync(customPath, 'utf8')
    const parsed = JSON.parse(raw) as { themes?: PptTheme[] }
    if (!Array.isArray(parsed.themes)) return []
    return parsed.themes
      .filter(t => t && typeof t.id === 'string' && t.id.trim().length > 0)
      .map(t => ({ ...t, source: 'custom' as const }))
  } catch {
    return []
  }
}

export function loadThemes(): readonly PptTheme[] {
  const merged = new Map<string, PptTheme>()
  for (const t of loadBuiltinThemes()) {
    merged.set(t.id, t)
  }
  for (const t of loadCustomThemes()) {
    merged.set(t.id, t)
  }
  return Array.from(merged.values())
}

export function getThemeById(themeId: string): PptTheme {
  const themes = loadThemes()
  const match = themes.find(t => t.id === themeId)
  if (!match) {
    throw new Error(`Unknown PPT theme "${themeId}". Available: ${themes.map(t => t.id).join(', ')}`)
  }
  return match
}

export function getPackageRoot(): string {
  return PACKAGE_ROOT
}
