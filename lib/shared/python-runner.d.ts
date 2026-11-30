export type PythonDepLevel = 'core' | 'visuals';
export interface PythonCallOptions {
    pythonExecutable?: string;
    autoInstallPythonDeps?: boolean;
    depLevel?: PythonDepLevel;
    pipIndexUrl?: string;
    cwd?: string;
    signal?: AbortSignal;
    timeoutMs?: number;
}
export declare function getRequirementsPath(level?: PythonDepLevel): string;
export declare function resolvePipIndexUrl(configured?: string): string | undefined;
export declare function ensurePythonReady(options?: Pick<PythonCallOptions, 'pythonExecutable' | 'autoInstallPythonDeps' | 'depLevel' | 'pipIndexUrl'>): Promise<{
    bin: string;
    prefixArgs: string[];
}>;
export declare function resolvePythonExecutable(configured?: string): string;
export declare function runPythonCli<TResult>(command: string, payload: unknown, options?: PythonCallOptions): Promise<TResult>;
//# sourceMappingURL=python-runner.d.ts.map