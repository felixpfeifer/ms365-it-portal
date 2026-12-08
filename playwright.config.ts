import { defineConfig, devices } from '@playwright/test';

const CI = Boolean(process.env.CI);
const PORT = 4173;
const DEV_PORT = 4174;

/**
 * Run against both a production build and development React to catch runtime warnings.
 * Local server routes use a fake tenant (see tests/e2e/fixtures.ts), so no Azure account is needed.
 */
export default defineConfig({
  testDir: 'tests/e2e',
  fullyParallel: true,
  forbidOnly: CI,
  retries: CI ? 2 : 0,
  failOnFlakyTests: CI,
  workers: 2,
  reporter: CI
    ? [['list'], ['junit', { outputFile: 'e2e-junit.xml' }], ['html', { open: 'never' }]]
    : [['list'], ['html', { open: 'never' }]],
  use: {
    baseURL: `http://localhost:${PORT}`,
    trace: 'retain-on-failure',
    screenshot: 'only-on-failure',
  },
  projects: [
    { name: 'chromium', use: { ...devices['Desktop Chrome'] } },
    {
      name: 'react-development',
      timeout: 60_000,
      use: { ...devices['Desktop Chrome'], baseURL: `http://localhost:${DEV_PORT}` },
    },
  ],
  webServer: [
    {
      // A separate output folder, so `dist` keeps your own build.
      command: `npx vite build --outDir dist-e2e && npx vite preview --outDir dist-e2e --port ${PORT}`,
      url: `http://localhost:${PORT}`,
      reuseExistingServer: false,
      timeout: 180_000,
      // Empty values override .env.local, so the build always uses the az login mode the tests mock.
      env: {
        VITE_CLIENT_ID: '',
        VITE_TENANT_ID: '',
        VITE_PORTAL_NAME: '',
        VITE_PORTAL_ICON: '',
        PORTAL_DATA_DIR: 'test-results/preview/user_data',
      },
    },
    {
      command: `npx vite --port ${DEV_PORT} --strictPort`,
      url: `http://localhost:${DEV_PORT}`,
      reuseExistingServer: false,
      timeout: 180_000,
      env: {
        VITE_CLIENT_ID: '',
        VITE_TENANT_ID: '',
        VITE_PORTAL_NAME: '',
        VITE_PORTAL_ICON: '',
        PORTAL_DATA_DIR: 'test-results/development/user_data',
      },
    },
  ],
});
