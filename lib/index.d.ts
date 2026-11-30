import type { Context } from '@deepseek-ai/cordis';
import z from '@deepseek-ai/schemastery';
import * as designSkill from './design-skill/index.js';
import * as beautifier from './beautifier/index.js';
import * as visuals from './visuals/index.js';
import * as classroom from './classroom/index.js';
import type { GradeBand } from './classroom/index.js';
import type { ClassroomThemeId, ThemeId } from './shared/themes.js';
export interface Config {
    defaultTheme: ThemeId;
    classroomTheme: ClassroomThemeId | ThemeId;
    gradeBand: GradeBand;
    defaultLessonMinutes: number;
    defaultDpi: number;
    injectPromptHint: boolean;
    sectionOrder: number;
    pythonExecutable: string;
    autoInstallPythonDeps: boolean;
    pipIndexUrl: string;
}
export declare const Config: z<Partial<Config>, Config>;
export declare const name = "dsh-ppt-studio";
export declare function apply(ctx: Context, config?: Partial<Config>): void;
export { designSkill, beautifier, visuals, classroom };
declare const _default: {
    name: string;
    Config: z<Partial<Config>, Config>;
    apply: typeof apply;
};
export default _default;
//# sourceMappingURL=index.d.ts.map