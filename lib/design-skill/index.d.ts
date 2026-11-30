import type { Context } from '@deepseek-ai/cordis';
import z from '@deepseek-ai/schemastery';
export interface Config {
    injectPromptHint: boolean;
    sectionOrder: number;
    pythonExecutable: string;
    autoInstallPythonDeps: boolean;
    pipIndexUrl: string;
}
export declare const Config: z<Partial<Config>, Config>;
export declare const name = "ppt-studio-design-skill";
export declare const inject: readonly ["skills"];
export declare function apply(ctx: Context, config?: Partial<Config>): void;
declare const _default: {
    name: string;
    inject: readonly ["skills"];
    Config: z<Partial<Config>, Config>;
    apply: typeof apply;
};
export default _default;
//# sourceMappingURL=index.d.ts.map