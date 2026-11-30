import { existsSync, readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
export const THEME_IDS = [
    'executive-navy',
    'minimal-ivory',
    'tech-obsidian',
    'academic-emerald',
    'editorial-terracotta',
    'morandi-slate',
    'warm-storybook',
    'ink-ricepaper',
];
export const CLASSROOM_THEME_IDS = [
    'warm-storybook',
    'ink-ricepaper',
];
const PACKAGE_ROOT = join(dirname(fileURLToPath(import.meta.url)), '..', '..');
const THEMES_PATH = join(PACKAGE_ROOT, 'assets', 'themes.json');
let cachedBuiltinThemes;
export function getCustomThemesPath() {
    const explicit = process.env.DSH_PPT_CUSTOM_THEMES_PATH?.trim();
    if (explicit)
        return explicit;
    const dshHome = process.env.DSH_HOME?.trim();
    if (dshHome) {
        return join(dshHome, 'cache', 'dsh-ppt-studio', 'custom-themes.json');
    }
    const xdgCache = process.env.XDG_CACHE_HOME?.trim();
    if (xdgCache) {
        return join(xdgCache, 'dsh-ppt-studio', 'custom-themes.json');
    }
    return join(homedir(), '.cache', 'dsh-ppt-studio', 'custom-themes.json');
}
function loadBuiltinThemes() {
    if (!cachedBuiltinThemes) {
        const raw = readFileSync(THEMES_PATH, 'utf8');
        const parsed = JSON.parse(raw);
        cachedBuiltinThemes = parsed.themes.map(t => ({ ...t, source: 'builtin' }));
    }
    return cachedBuiltinThemes;
}
export function loadCustomThemes() {
    const customPath = getCustomThemesPath();
    if (!existsSync(customPath))
        return [];
    try {
        const raw = readFileSync(customPath, 'utf8');
        const parsed = JSON.parse(raw);
        if (!Array.isArray(parsed.themes))
            return [];
        return parsed.themes
            .filter(t => t && typeof t.id === 'string' && t.id.trim().length > 0)
            .map(t => ({ ...t, source: 'custom' }));
    }
    catch {
        return [];
    }
}
export function loadThemes() {
    const merged = new Map();
    for (const t of loadBuiltinThemes()) {
        merged.set(t.id, t);
    }
    for (const t of loadCustomThemes()) {
        merged.set(t.id, t);
    }
    return Array.from(merged.values());
}
export function getThemeById(themeId) {
    const themes = loadThemes();
    const match = themes.find(t => t.id === themeId);
    if (!match) {
        throw new Error(`Unknown PPT theme "${themeId}". Available: ${themes.map(t => t.id).join(', ')}`);
    }
    return match;
}
export function getPackageRoot() {
    return PACKAGE_ROOT;
}
//# sourceMappingURL=themes.js.map