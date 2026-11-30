import type { Context } from '@deepseek-ai/cordis';
import z from '@deepseek-ai/schemastery';
import { type ThemeId } from '../shared/themes.js';
export interface Config {
    defaultTheme: ThemeId;
    defaultDpi: number;
    pythonExecutable: string;
    autoInstallPythonDeps: boolean;
    pipIndexUrl: string;
}
export declare const Config: z<Partial<Config>, Config>;
export declare const name = "ppt-studio-visuals";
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