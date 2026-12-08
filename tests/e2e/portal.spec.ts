import { test, expect } from './fixtures';
import type { Page } from '@playwright/test';

const header = (page: Page) => page.locator('.page-header');
const tile = (page: Page, label: string) => page.locator('.tile', { hasText: label }).locator('.tile-value');
const tableRows = (page: Page) => page.locator('.table-scroll tbody tr');

test.describe('signed out', () => {
  test.use({ signedIn: false });

  test('explains how to sign in with the Azure CLI', async ({ page }) => {
    await page.goto('/');
    await expect(page.getByText('AStA IT Portal')).toBeVisible();
    await expect(page.getByText('az login --allow-no-subscriptions')).toBeVisible();
    await expect(page.getByText('Please run "az login".')).toBeVisible();
    await expect(page.getByRole('button', { name: 'Retry' })).toBeVisible();
  });
});

test('dashboard summarises the tenant', async ({ page }) => {
  await page.goto('/');
  await expect(header(page)).toContainText('Example Student Union');
  await expect(tile(page, 'Users')).toHaveText('6');
  await expect(tile(page, 'Guests')).toHaveText('1');
  await expect(tile(page, 'Disabled accounts')).toHaveText('1');
  await expect(tile(page, 'Devices')).toHaveText('2');
  await expect(page.getByText('User Administrator')).toBeVisible();
  await expect(page.getByText('ENTERPRISEPACK')).toBeVisible();
  await expect(page.getByText('5 / 5')).toBeVisible();
});

test('runtime branding appears in the sidebar and browser tab', async ({ page }) => {
  await page.route('**/api/portal', (route) =>
    route.fulfill({ json: { name: 'Example IT', icon: '/api/portal-icon', hosted: false } }),
  );
  await page.route('**/api/portal-icon', (route) =>
    route.fulfill({
      contentType: 'image/svg+xml',
      body: '<svg xmlns="http://www.w3.org/2000/svg" width="24" height="24"><circle cx="12" cy="12" r="10"/></svg>',
    }),
  );
  await page.goto('/');
  await expect(page).toHaveTitle('Example IT');
  await expect(page.locator('.brand')).toHaveText('Example IT');
  await expect(page.locator('.brand img')).toHaveJSProperty('naturalWidth', 24);
  await expect(page.locator('head link[rel="icon"]')).toHaveAttribute('href', '/api/portal-icon');
});

test('every page opens without a crash', async ({ page }) => {
  const crashes: string[] = [];
  page.on('pageerror', (e) => crashes.push(e.message));
  await page.goto('/');
  const pages = [
    'Users',
    'Departments',
    'Groups',
    'Mailboxes',
    'Licenses',
    'Devices',
    'Inventory',
    'Statistics',
    'Graph viewer',
    'Graph explorer',
    'Dashboard',
  ];
  for (const name of pages) {
    await page.locator('.nav').getByRole('link', { name, exact: true }).click();
    await expect(page.locator('.nav-item.active')).toHaveText(name);
    await expect(page.locator('.content')).not.toBeEmpty();
  }
  expect(crashes).toEqual([]);
});

test('users can be searched and filtered by department', async ({ page }) => {
  await page.goto('/users');
  await expect(tableRows(page)).toHaveCount(6);

  await page.getByPlaceholder('Search…').fill('finanzen');
  await expect(tableRows(page)).toHaveCount(2);
  await expect(page.getByText('2 items')).toBeVisible();

  await page.getByRole('button', { name: 'Clear' }).click();
  await page.getByLabel('Filter by Department').selectOption('Kultur');
  await expect(tableRows(page)).toHaveCount(1);
  await expect(tableRows(page)).toContainText('Lea Fischer');
});

test('devices show a readable join type', async ({ page }) => {
  await page.goto('/devices');
  await expect(page.getByRole('row', { name: /IT-LAPTOP-01/ })).toContainText('Entra joined');
  await expect(page.getByRole('row', { name: /Mia-iPhone/ })).toContainText('Registered');
});

test('a license shows its service plans', async ({ page }) => {
  await page.goto('/licenses');
  await page.getByRole('row', { name: /ENTERPRISEPACK/ }).click();
  await expect(page.getByText('ENTERPRISEPACK – service plans')).toBeVisible();
  await expect(page.getByText('EXCHANGE_S_ENTERPRISE')).toBeVisible();
});

test('the theme choice survives a reload', async ({ page }) => {
  await page.goto('/');
  await expect(page.locator('body')).toHaveAttribute('data-theme', 'light');
  await page.getByRole('button', { name: 'Toggle theme' }).click();
  await expect(page.locator('body')).toHaveAttribute('data-theme', 'dark');
  await page.reload();
  await expect(page.locator('body')).toHaveAttribute('data-theme', 'dark');
});
