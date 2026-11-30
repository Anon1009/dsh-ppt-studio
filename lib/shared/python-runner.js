import { existsSync } from 'node:fs';
import { mkdir } from 'node:fs/promises';
import { execFile, spawn } from 'node:child_process';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { getPackageRoot } from './themes.js';
const execFileAsync = promisify(execFile);
const CLI_PATH = join(getPackageRoot(), 'python', 'cli.py');
const REQUIREMENTS_CORE_PATH = join(getPackageRoot(), 'python', 'requirements-core.txt');
const REQUIREMENTS_VISUALS_PATH = join(getPackageRoot(), 'python', 'requirements-visuals.txt');
const VERIFY_IMPORTS = {
    core: 'import pptx, PIL',
    visuals: 'import pptx, matplotlib, PIL',
};
const REQUIREMENTS_FOR_LEVEL = {
    core: REQUIREMENTS_CORE_PATH,
    visuals: REQUIREMENTS_VISUALS_PATH,
};
const cachedReadyPython = {};
const bootstrapPromises = {};
export function getRequirementsPath(level = 'visuals') {
    return REQUIREMENTS_FOR_LEVEL[level];
}
export function resolvePipIndexUrl(configured) {
    const fromArg = configured?.trim();
    if (fromArg)
        return fromArg;
    const fromEnv = process.env.DSH_PPT_PIP_INDEX_URL?.trim();
    if (fromEnv)
        return fromEnv;
    return undefined;
}
function getCacheVenvDir() {
    const dshHome = process.env.DSH_HOME?.trim();
    if (dshHome) {
        return join(dshHome, 'cache', 'dsh-ppt-studio', 'venv');
    }
    const xdgCache = process.env.XDG_CACHE_HOME?.trim();
    if (xdgCache) {
        return join(xdgCache, 'dsh-ppt-studio', 'venv');
    }
    return join(homedir(), '.cache', 'dsh-ppt-studio', 'venv');
}
function venvPythonOf(venvDir) {
    return process.platform === 'win32'
        ? join(venvDir, 'Scripts', 'python.exe')
        : join(venvDir, 'bin', 'python');
}
function candidateCommands(configured) {
    if (configured && configured !== 'auto') {
        return [{ bin: configured, prefixArgs: [] }];
    }
    const root = getPackageRoot();
    const list = [];
    const localVenvPy = venvPythonOf(join(root, '.venv'));
    if (existsSync(localVenvPy)) {
        list.push({ bin: localVenvPy, prefixArgs: [] });
    }
    const cacheVenvPy = venvPythonOf(getCacheVenvDir());
    if (existsSync(cacheVenvPy)) {
        list.push({ bin: cacheVenvPy, prefixArgs: [] });
    }
    if (process.env.VIRTUAL_ENV) {
        const activeVenvPy = venvPythonOf(process.env.VIRTUAL_ENV);
        if (existsSync(activeVenvPy)) {
            list.push({ bin: activeVenvPy, prefixArgs: [] });
        }
    }
    if (process.platform === 'win32') {
        list.push({ bin: 'py', prefixArgs: ['-3'] });
        list.push({ bin: 'python', prefixArgs: [] });
        list.push({ bin: 'python3', prefixArgs: [] });
    }
    else {
        list.push({ bin: 'python3', prefixArgs: [] });
        list.push({ bin: 'python', prefixArgs: [] });
    }
    return list;
}
async function canRunPptStudio(bin, prefixArgs, level) {
    try {
        await execFileAsync(bin, [...prefixArgs, '-c', VERIFY_IMPORTS[level]], { timeout: 10_000 });
        return true;
    }
    catch {
        return false;
    }
}
async function findBasePython() {
    const candidates = process.platform === 'win32'
        ? [{ bin: 'py', prefixArgs: ['-3'] }, { bin: 'python', prefixArgs: [] }, { bin: 'python3', prefixArgs: [] }]
        : [{ bin: 'python3', prefixArgs: [] }, { bin: 'python', prefixArgs: [] }];
    for (const c of candidates) {
        try {
            await execFileAsync(c.bin, [...c.prefixArgs, '--version'], { timeout: 5_000 });
            return c;
        }
        catch {
            // try next
        }
    }
    throw new Error('Python 3.10+ was not found on PATH. Please install Python 3 (https://www.python.org) or configure `pythonExecutable` in plugin settings.');
}
async function hasUv() {
    try {
        await execFileAsync('uv', ['--version'], { timeout: 5_000 });
        return true;
    }
    catch {
        return false;
    }
}
export async function ensurePythonReady(options = {}) {
    const level = options.depLevel ?? 'visuals';
    const reqPath = REQUIREMENTS_FOR_LEVEL[level];
    const indexUrl = resolvePipIndexUrl(options.pipIndexUrl);
    if (options.pythonExecutable && options.pythonExecutable !== 'auto') {
        return { bin: options.pythonExecutable, prefixArgs: [] };
    }
    // Visuals level satisfies both visuals and core
    const cachedVisuals = cachedReadyPython.visuals;
    if (cachedVisuals && existsSync(cachedVisuals)) {
        return { bin: cachedVisuals, prefixArgs: [] };
    }
    const cachedForLevel = cachedReadyPython[level];
    if (cachedForLevel && existsSync(cachedForLevel)) {
        return { bin: cachedForLevel, prefixArgs: [] };
    }
    for (const c of candidateCommands(options.pythonExecutable)) {
        if (await canRunPptStudio(c.bin, c.prefixArgs, level)) {
            if (c.prefixArgs.length === 0) {
                cachedReadyPython[level] = c.bin;
                if (level === 'visuals') {
                    cachedReadyPython.core = c.bin;
                }
            }
            return c;
        }
    }
    if (options.autoInstallPythonDeps === false) {
        const depDesc = level === 'core' ? 'python-pptx, Pillow' : 'python-pptx, matplotlib, Pillow';
        const indexHint = indexUrl ? ` -i "${indexUrl}"` : '';
        throw new Error(`Python dependencies (${depDesc}) are missing and autoInstallPythonDeps is disabled. Install them via: pip install${indexHint} -r "${reqPath}"`);
    }
    if (!bootstrapPromises[level]) {
        bootstrapPromises[level] = (async () => {
            const venvDir = getCacheVenvDir();
            await mkdir(venvDir, { recursive: true });
            const venvPy = venvPythonOf(venvDir);
            const indexArgs = indexUrl ? ['--index-url', indexUrl] : [];
            if (await hasUv()) {
                await execFileAsync('uv', ['venv', '--allow-existing', venvDir], { timeout: 60_000 });
                await execFileAsync('uv', ['pip', 'install', '--python', venvPy, ...indexArgs, '-r', reqPath], { timeout: 240_000 });
            }
            else {
                const base = await findBasePython();
                if (!existsSync(venvPy)) {
                    await execFileAsync(base.bin, [...base.prefixArgs, '-m', 'venv', venvDir], { timeout: 90_000 });
                }
                await execFileAsync(venvPy, ['-m', 'pip', 'install', '--quiet', ...indexArgs, '-r', reqPath], { timeout: 240_000 });
            }
            if (!(await canRunPptStudio(venvPy, [], level))) {
                throw new Error(`Bootstrapped venv at ${venvDir} failed to import required "${level}" packages.`);
            }
            cachedReadyPython[level] = venvPy;
            if (level === 'visuals') {
                cachedReadyPython.core = venvPy;
            }
            return venvPy;
        })().finally(() => {
            bootstrapPromises[level] = undefined;
        });
    }
    const readyBin = await bootstrapPromises[level];
    return { bin: readyBin, prefixArgs: [] };
}
export function resolvePythonExecutable(configured) {
    return candidateCommands(configured)[0]?.bin ?? 'python3';
}
export async function runPythonCli(command, payload, options = {}) {
    const level = options.depLevel ?? (command === 'generate_chart' || command === 'generate_diagram' ? 'visuals' : 'core');
    const reqPath = REQUIREMENTS_FOR_LEVEL[level];
    const { bin: pythonBin, prefixArgs } = await ensurePythonReady({ ...options, depLevel: level });
    const timeoutMs = options.timeoutMs ?? 60_000;
    return new Promise((resolvePromise, rejectPromise) => {
        if (options.signal?.aborted) {
            rejectPromise(new Error(`PPT Studio "${command}" aborted before start`));
            return;
        }
        const child = spawn(pythonBin, [...prefixArgs, CLI_PATH, command], {
            cwd: options.cwd ?? getPackageRoot(),
            stdio: ['pipe', 'pipe', 'pipe'],
            env: {
                ...process.env,
                PYTHONIOENCODING: 'utf-8',
            },
        });
        let stdout = '';
        let stderr = '';
        let settled = false;
        const finish = (fn) => {
            if (settled)
                return;
            settled = true;
            clearTimeout(timer);
            options.signal?.removeEventListener('abort', onAbort);
            fn();
        };
        const onAbort = () => {
            child.kill('SIGTERM');
            finish(() => rejectPromise(new Error(`PPT Studio "${command}" cancelled`)));
        };
        const timer = setTimeout(() => {
            child.kill('SIGTERM');
            finish(() => rejectPromise(new Error(`PPT Studio "${command}" timed out after ${timeoutMs}ms`)));
        }, timeoutMs);
        options.signal?.addEventListener('abort', onAbort, { once: true });
        child.stdout.setEncoding('utf8');
        child.stderr.setEncoding('utf8');
        child.stdout.on('data', chunk => {
            stdout += chunk;
        });
        child.stderr.on('data', chunk => {
            stderr += chunk;
        });
        child.on('error', err => {
            finish(() => {
                rejectPromise(new Error(`Failed to launch Python (${pythonBin}): ${err.message}. `
                    + `Ensure Python 3.10+ dependencies are installed (pip install -r "${reqPath}").`));
            });
        });
        child.on('close', code => {
            finish(() => {
                if (code !== 0) {
                    let detail = stderr.trim() || `Exit code ${code}`;
                    try {
                        const parsedErr = JSON.parse(stderr);
                        if (parsedErr.error) {
                            detail = parsedErr.type ? `${parsedErr.type}: ${parsedErr.error}` : parsedErr.error;
                        }
                    }
                    catch {
                        // Keep raw stderr
                    }
                    if (detail.includes('ModuleNotFoundError')) {
                        detail += `\nInstall dependencies via: ${pythonBin} -m pip install -r "${reqPath}"`;
                    }
                    rejectPromise(new Error(detail));
                    return;
                }
                try {
                    resolvePromise(JSON.parse(stdout));
                }
                catch (err) {
                    rejectPromise(new Error(`Invalid JSON from PPT Studio CLI (${command}): ${err.message}\nOutput: ${stdout}`));
                }
            });
        });
        child.stdin.write(JSON.stringify(payload ?? {}));
        child.stdin.end();
    });
}
//# sourceMappingURL=python-runner.js.map