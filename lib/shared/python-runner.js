import { existsSync } from 'node:fs';
import { mkdir } from 'node:fs/promises';
import { execFile, spawn } from 'node:child_process';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { promisify } from 'node:util';
import { getPackageRoot } from './themes.js';
const execFileAsync = promisify(execFile);
const CLI_PATH = join(getPackageRoot(), 'python', 'cli.py');
const REQUIREMENTS_PATH = join(getPackageRoot(), 'python', 'requirements.txt');
const VERIFY_IMPORTS_CODE = 'import pptx, matplotlib, PIL';
let cachedReadyPython;
let bootstrapPromise;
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
async function canRunPptStudio(bin, prefixArgs) {
    try {
        await execFileAsync(bin, [...prefixArgs, '-c', VERIFY_IMPORTS_CODE], { timeout: 10_000 });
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
    if (options.pythonExecutable && options.pythonExecutable !== 'auto') {
        return { bin: options.pythonExecutable, prefixArgs: [] };
    }
    if (cachedReadyPython && existsSync(cachedReadyPython)) {
        return { bin: cachedReadyPython, prefixArgs: [] };
    }
    for (const c of candidateCommands(options.pythonExecutable)) {
        if (await canRunPptStudio(c.bin, c.prefixArgs)) {
            if (c.prefixArgs.length === 0)
                cachedReadyPython = c.bin;
            return c;
        }
    }
    if (options.autoInstallPythonDeps === false) {
        throw new Error(`Python dependencies (python-pptx, matplotlib, Pillow) are missing and autoInstallPythonDeps is disabled. Install them via: pip install -r "${REQUIREMENTS_PATH}"`);
    }
    if (!bootstrapPromise) {
        bootstrapPromise = (async () => {
            const venvDir = getCacheVenvDir();
            await mkdir(venvDir, { recursive: true });
            const venvPy = venvPythonOf(venvDir);
            if (await hasUv()) {
                await execFileAsync('uv', ['venv', '--allow-existing', venvDir], { timeout: 60_000 });
                await execFileAsync('uv', ['pip', 'install', '--python', venvPy, '-r', REQUIREMENTS_PATH], { timeout: 240_000 });
            }
            else {
                const base = await findBasePython();
                if (!existsSync(venvPy)) {
                    await execFileAsync(base.bin, [...base.prefixArgs, '-m', 'venv', venvDir], { timeout: 90_000 });
                }
                await execFileAsync(venvPy, ['-m', 'pip', 'install', '--quiet', '-r', REQUIREMENTS_PATH], { timeout: 240_000 });
            }
            if (!(await canRunPptStudio(venvPy, []))) {
                throw new Error(`Bootstrapped venv at ${venvDir} failed to import python-pptx/matplotlib/PIL.`);
            }
            cachedReadyPython = venvPy;
            return venvPy;
        })().finally(() => {
            bootstrapPromise = undefined;
        });
    }
    const readyBin = await bootstrapPromise;
    return { bin: readyBin, prefixArgs: [] };
}
export function resolvePythonExecutable(configured) {
    return candidateCommands(configured)[0]?.bin ?? 'python3';
}
export async function runPythonCli(command, payload, options = {}) {
    const { bin: pythonBin, prefixArgs } = await ensurePythonReady(options);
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
                    + `Ensure Python 3.10+ with python-pptx, matplotlib, and Pillow is installed (pip install -r "${REQUIREMENTS_PATH}").`));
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
                        detail += `\nInstall dependencies via: ${pythonBin} -m pip install -r "${REQUIREMENTS_PATH}"`;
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