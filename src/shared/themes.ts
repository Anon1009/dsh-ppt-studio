import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'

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
] as const

export type ThemeId = (typeof THEME_IDS)[number]

const PACKAGE_ROOT = join(dirname(fileURLToPath(import.meta.url)), '..', '..')
const THEMES_PATH = join(PACKAGE_ROOT, 'assets', 'themes.json')

let cachedThemes: readonly PptTheme[] | undefined

export function loadThemes(): readonly PptTheme[] {
  if (!cachedThemes) {
    const raw = readFileSync(THEMES_PATH, 'utf8')
    const parsed = JSON.parse(raw) as { themes: PptTheme[] }
    cachedThemes = parsed.themes
  }
  return cachedThemes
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
