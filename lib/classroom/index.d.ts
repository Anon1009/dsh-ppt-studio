import type { Context } from '@deepseek-ai/cordis';
import z from '@deepseek-ai/schemastery';
import { type ClassroomThemeId, type ThemeId } from '../shared/themes.js';
export type GradeBand = 'lower' | 'middle' | 'upper';
export interface Config {
    gradeBand: GradeBand;
    defaultTheme: ClassroomThemeId | ThemeId;
    defaultLessonMinutes: number;
    injectPromptHint: boolean;
    sectionOrder: number;
    pythonExecutable: string;
    autoInstallPythonDeps: boolean;
    pipIndexUrl: string;
}
export declare const Config: z<Partial<Config>, Config>;
export declare const name = "ppt-studio-classroom";
export declare const inject: readonly ["tools"];
export declare function apply(ctx: Context, config?: Partial<Config>): void;
declare const _default: {
    name: string;
    inject: readonly ["tools"];
    Config: z<Partial<Config>, Config>;
    apply: typeof apply;
};
export default _default;
//# sourceMappingURL=index.d.ts.map