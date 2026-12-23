import { defineConfig } from '@playwright/test';
export default defineConfig({
  testDir: 'e2e', timeout: 30_000, fullyParallel: true, retries: 0, reporter: [['list']],
  use: { baseURL: 'http://127.0.0.1:5199', viewport: { width: 1300, height: 760 }, permissions: ['clipboard-read', 'clipboard-write'], actionTimeout: 5000 },
  webServer: { command: 'npm run dev', url: 'http://127.0.0.1:5199', reuseExistingServer: true },
});
