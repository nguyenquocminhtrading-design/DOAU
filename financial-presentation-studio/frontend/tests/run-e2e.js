import { randomUUID } from 'node:crypto'
import os from 'node:os'
import path from 'node:path'
import { spawnSync } from 'node:child_process'
import { rm } from 'node:fs/promises'

const storagePath = path.join(os.tmpdir(), `doau-studio-e2e-${randomUUID()}`)
const cliPath = path.resolve('node_modules', '@playwright', 'test', 'cli.js')
const result = spawnSync(process.execPath, [cliPath, 'test'], {
  stdio: 'inherit',
  env: { ...process.env, STUDIO_E2E_STORAGE: storagePath },
})

try {
  const tempRoot = path.resolve(os.tmpdir())
  if (
    path.dirname(path.resolve(storagePath)) === tempRoot &&
    path.basename(storagePath).startsWith('doau-studio-e2e-')
  ) {
    await rm(storagePath, { recursive: true, force: true })
  }
} catch (error) {
  console.error('Could not remove isolated E2E storage:', error)
  process.exitCode = 1
}

if (result.error) {
  console.error(result.error)
  process.exitCode = 1
} else if (result.status !== 0) {
  process.exitCode = result.status || 1
}
