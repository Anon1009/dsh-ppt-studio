import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';
export const THEME_IDS = [
    'executive-navy',
    'minimal-ivory',
    'tech-obsidian',
    'academic-emerald',
    'editorial-terracotta',
    'morandi-slate',
];
const PACKAGE_ROOT = join(dirname(fileURLToPath(import.meta.url)), '..', '..');
const THEMES_PATH = join(PACKAGE_ROOT, 'assets', 'themes.json');
let cachedThemes;
export function loadThemes() {
    if (!cachedThemes) {
        const raw = readFileSync(THEMES_PATH, 'utf8');
        const parsed = JSON.parse(raw);
        cachedThemes = parsed.themes;
    }
    return cachedThemes;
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