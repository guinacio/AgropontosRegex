import { defineConfig } from '@playwright/test'

const executablePath = process.env.BROWSER_PATH
/** Runs against the built files, the way they ship: the local app on 5180 and the static demo on 5181. */
export default defineConfig({
  testDir: 'tests/e2e',
  workers: 1,
  reporter: 'list',
  use: { viewport: { width: 1440, height: 900 }, locale: 'pt-BR', launchOptions: executablePath ? { executablePath } : {}, screenshot: 'only-on-failure' },
  projects: [
    { name: 'app', testMatch: /app\.spec\.ts/, use: { baseURL: 'http://127.0.0.1:5180' } },
    { name: 'demo', testMatch: /demo\.spec\.ts/, use: { baseURL: 'http://127.0.0.1:5181' } },
  ],
  webServer: [
    { command: 'node dist/server/main.js', port: 5180, env: { PORT: '5180', ANTHROPIC_API_KEY: '', ANTHROPIC_AUTH_TOKEN: '', ANTHROPIC_PROFILE: '' } },
    { command: 'node node_modules/vite/bin/vite.js preview --outDir dist/demo --port 5181 --strictPort', port: 5181 },
  ],
})
