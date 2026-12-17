#!/usr/bin/env node
import { ensurePythonReady } from '../lib/shared/python-runner.js'

function parseArgs(argv) {
  let depLevel = 'visuals'
  let pipIndexUrl = process.env.DSH_PPT_PIP_INDEX_URL || undefined
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i]
    if (arg === '--level' && argv[i + 1]) {
      depLevel = argv[i + 1]
      i += 1
    } else if (arg.startsWith('--level=')) {
      depLevel = arg.slice('--level='.length)
    } else if (arg === '--index-url' && argv[i + 1]) {
      pipIndexUrl = argv[i + 1]
      i += 1
    } else if (arg.startsWith('--index-url=')) {
      pipIndexUrl = arg.slice('--index-url='.length)
    } else if (arg === '-h' || arg === '--help') {
      console.log('Usage: dsh-ppt-studio-setup [--level core|visuals] [--index-url <pip-mirror-url>]')
      process.exit(0)
    }
  }
  if (depLevel !== 'core' && depLevel !== 'visuals') {
    throw new Error(`Invalid --level "${depLevel}". Expected "core" or "visuals".`)
  }
  return { depLevel, pipIndexUrl }
}

try {
  const { depLevel, pipIndexUrl } = parseArgs(process.argv.slice(2))
  const { bin, prefixArgs } = await ensurePythonReady({
    autoInstallPythonDeps: true,
    depLevel,
    pipIndexUrl,
  })
  console.log(`PPT Studio Python environment (${depLevel}) ready: ${[bin, ...prefixArgs].join(' ')}`)
} catch (error) {
  const msg = error instanceof Error ? error.message : String(error)
  console.error(`Failed to prepare PPT Studio Python environment: ${msg}`)
  process.exit(1)
}
