export interface PythonCallOptions {
    pythonExecutable?: string;
    autoInstallPythonDeps?: boolean;
    cwd?: string;
    signal?: AbortSignal;
    timeoutMs?: number;
}
export declare function ensurePythonReady(options?: Pick<PythonCallOptions, 'pythonExecutable' | 'autoInstallPythonDeps'>): Promise<{
    bin: string;
    prefixArgs: string[];
}>;
export declare function resolvePythonExecutable(configured?: string): string;
export declare function runPythonCli<TResult>(command: string, payload: unknown, options?: PythonCallOptions): Promise<TResult>;
//# sourceMappingURL=python-runner.d.ts.map