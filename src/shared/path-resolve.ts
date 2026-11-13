import { isAbsolute, resolve } from 'node:path'
import type { Context } from '@deepseek-ai/cordis'
import type { ToolRunContext } from '@deepseek-ai/dsh-tools'
import type {} from '@deepseek-ai/dsh-working-directory'

export async function resolveWorkingDirectory(ctx: Context, exec: ToolRunContext): Promise<string> {
  const wdService = ctx.get('workingDirectory')
  if (wdService && exec.agent) {
    try {
      return await wdService.ensure(exec.agent, exec.signal)
    } catch {
      // Fallback to process cwd when working directory service is not bound to this agent.
    }
  }
  return process.cwd()
}

export function resolveToolPath(cwd: string, targetPath: string): string {
  if (!targetPath || !targetPath.trim()) {
    throw new Error('File path must be a non-empty string')
  }
  return isAbsolute(targetPath) ? targetPath : resolve(cwd, targetPath)
}
