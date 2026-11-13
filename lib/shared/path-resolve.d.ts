import type { Context } from '@deepseek-ai/cordis';
import type { ToolRunContext } from '@deepseek-ai/dsh-tools';
export declare function resolveWorkingDirectory(ctx: Context, exec: ToolRunContext): Promise<string>;
export declare function resolveToolPath(cwd: string, targetPath: string): string;
//# sourceMappingURL=path-resolve.d.ts.map