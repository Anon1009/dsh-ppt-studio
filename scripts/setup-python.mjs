#!/usr/bin/env node
import { ensurePythonReady } from '../lib/shared/python-runner.js'

try {
  const { bin, prefixArgs } = await ensurePythonReady({ autoInstallPythonDeps: true })
  console.log(`PPT Studio Python environment ready: ${[bin, ...prefixArgs].join(' ')}`)
} catch (error) {
  const msg = error instanceof Error ? error.message : String(error)
  console.error(`Failed to prepare PPT Studio Python environment: ${msg}`)
  process.exit(1)
}
