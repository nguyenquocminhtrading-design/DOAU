import { randomUUID } from 'node:crypto'
import os from 'node:os'
import path from 'node:path'
import { defineConfig } from '@playwright/test'

const backendPort = Number(process.env.STUDIO_E2E_BACKEND_PORT || 8108)
const frontendPort = Number(process.env.STUDIO_E2E_FRONTEND_PORT || 5179)
const storagePath = process.env.STUDIO_E2E_STORAGE ||
  path.join(os.tmpdir(), `doau-studio-e2e-${randomUUID()}`)
process.env.STUDIO_E2E_STORAGE = storagePath
const reportsPath = path.join(storagePath, 'reports')

export default defineConfig({
  testDir: './tests',
  testMatch: '**/*.e2e.ts',
  fullyParallel: false,
  workers: 1,
  reporter: 'list',
  outputDir: path.join(storagePath, 'playwright-results'),
  use: {
    baseURL: `http://127.0.0.1:${frontendPort}`,
    headless: true,
    viewport: { width: 1920, height: 1080 },
    screenshot: 'only-on-failure',
    trace: 'retain-on-failure',
  },
  webServer: [
    {
      command: `python -m uvicorn main:app --host 127.0.0.1 --port ${backendPort}`,
      cwd: '../backend',
      url: `http://127.0.0.1:${backendPort}/api/health`,
      reuseExistingServer: false,
      timeout: 120_000,
      env: {
        STUDIO_STORAGE: storagePath,
        DOAU_REPORTS_ROOT: reportsPath,
        STUDIO_ALLOWED_ORIGINS: `http://127.0.0.1:${frontendPort}`,
      },
    },
    {
      command: `npm run dev -- --host 127.0.0.1 --port ${frontendPort} --strictPort --bypass-lock`,
      url: `http://127.0.0.1:${frontendPort}`,
      reuseExistingServer: false,
      timeout: 120_000,
      env: {
        VITE_API_BASE_URL: `http://127.0.0.1:${backendPort}`,
      },
    },
  ],
})
