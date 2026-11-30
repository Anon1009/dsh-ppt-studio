export type JsonValue = string | number | boolean | null | JsonValue[] | {
    [key: string]: JsonValue;
};
export type JsonObject = {
    [key: string]: JsonValue;
};
export interface ThemeColors {
    background: string;
    coverBackground: string;
    surface: string;
    surfaceAlt: string;
    primary: string;
    secondary: string;
    accent: string;
    textPrimary: string;
    textSecondary: string;
    textOnDark: string;
    border: string;
    success: string;
    warning: string;
    danger: string;
    chartPalette: string[];
}
export interface ThemeTypography {
    headingFont: string;
    bodyFont: string;
    latinHeadingFont: string;
    latinBodyFont: string;
    coverTitlePt: number;
    slideTitlePt: number;
    sectionTitlePt: number;
    bodyPt: number;
    captionPt: number;
}
export interface ThemeLayout {
    marginLeftIn: number;
    marginRightIn: number;
    marginTopIn: number;
    marginBottomIn: number;
    gutterIn: number;
    cardRadiusRatio: number;
    accentBarHeightIn: number;
}
export interface PptTheme {
    id: string;
    name: string;
    mode: 'light' | 'dark';
    audience: string;
    source?: 'builtin' | 'custom';
    extractedFrom?: string;
    colors: ThemeColors;
    typography: ThemeTypography;
    layout: ThemeLayout;
}
export declare const THEME_IDS: readonly ["executive-navy", "minimal-ivory", "tech-obsidian", "academic-emerald", "editorial-terracotta", "morandi-slate", "warm-storybook", "ink-ricepaper"];
export type ThemeId = (typeof THEME_IDS)[number];
export declare const CLASSROOM_THEME_IDS: readonly ["warm-storybook", "ink-ricepaper"];
export type ClassroomThemeId = (typeof CLASSROOM_THEME_IDS)[number];
export declare function getCustomThemesPath(): string;
export declare function loadCustomThemes(): readonly PptTheme[];
export declare function loadThemes(): readonly PptTheme[];
export declare function getThemeById(themeId: string): PptTheme;
export declare function getPackageRoot(): string;
//# sourceMappingURL=themes.d.ts.map