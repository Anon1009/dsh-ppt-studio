import { isAbsolute, resolve } from 'node:path';
export async function resolveWorkingDirectory(ctx, exec) {
    const wdService = ctx.get('workingDirectory');
    if (wdService && exec.agent) {
        try {
            return await wdService.ensure(exec.agent, exec.signal);
        }
        catch {
            // Fallback to process cwd when working directory service is not bound to this agent.
        }
    }
    return process.cwd();
}
export function resolveToolPath(cwd, targetPath) {
    if (!targetPath || !targetPath.trim()) {
        throw new Error('File path must be a non-empty string');
    }
    return isAbsolute(targetPath) ? targetPath : resolve(cwd, targetPath);
}
//# sourceMappingURL=path-resolve.js.map