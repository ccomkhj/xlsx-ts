import { defineConfig } from '@playwright/test';
import base from './playwright.config.js';
// The data grid in Firefox and in WebKit, the engine of Safari. One test at a time, because all of them copy and paste through the one clipboard of the computer.
export default defineConfig({
  ...base, testMatch: 'datagrid.spec.ts', workers: 1, use: { ...base.use, permissions: [] },
  projects: [{ name: 'firefox', use: { browserName: 'firefox' } }, { name: 'webkit', use: { browserName: 'webkit' } }],
});
