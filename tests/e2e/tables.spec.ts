import { readFile } from 'node:fs/promises';
import { test, expect } from './fixtures';
import { users } from './tenant';

test('large user tables page, sort, filter, and export the filtered rows', async ({ page }) => {
  const many = Array.from({ length: 123 }, (_, i) => ({
    ...users[1],
    id: `test-${i}`,
    displayName: `Person ${String(i).padStart(3, '0')}`,
    userPrincipalName: `person${i}@example.org`,
    department: i % 2 ? 'Odd' : 'Even',
  }));
  await page.route('**/graph/v1.0/users?*', (route) => route.fulfill({ json: { value: many } }));
  await page.goto('/users');
  const table = page.locator('.table-scroll tbody');
  await expect(table.getByRole('row')).toHaveCount(50);
  await expect(page.getByText('Page 1 / 3', { exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Previous page', exact: true })).toBeDisabled();
  await page.getByRole('button', { name: 'Next page', exact: true }).click();
  await page.getByRole('button', { name: 'Next page', exact: true }).click();
  await expect(table.getByRole('row')).toHaveCount(23);
  await expect(page.getByRole('button', { name: 'Next page', exact: true })).toBeDisabled();
  await page.getByPlaceholder('Search…').fill('Person 122');
  await expect(table.getByRole('row')).toHaveCount(1);
  await expect(table).toContainText('Person 122');
  await page.getByRole('button', { name: 'Clear', exact: true }).click();
  await page.getByLabel('Filter by Department').selectOption('Odd');
  await expect(page.getByText('61 items', { exact: true })).toBeVisible();
  await page.getByRole('button', { name: 'Name', exact: true }).click();
  await page.getByRole('button', { name: 'Name', exact: true }).click();
  await expect(table.getByRole('row').first()).toContainText('Person 121');
  const download = page.waitForEvent('download');
  await page.getByRole('button', { name: 'CSV', exact: true }).click();
  const file = await download;
  const text = await readFile((await file.path())!, 'utf8');
  expect(text).toContain('Person 121');
  expect(text).toContain('Person 001');
  expect(text).not.toContain('Person 122');
  expect(text.trim().split(/\r?\n/)).toHaveLength(62);
});

test('select all applies to filtered users and does not open user details', async ({ page }) => {
  await page.goto('/users');
  await page.getByLabel('Filter by Department').selectOption('Finanzen');
  const table = page.getByRole('table');
  await table.getByRole('row').first().getByRole('checkbox').check();
  await expect(page.getByText(/2 items.*2 selected/)).toBeVisible();
  await expect(page.getByRole('dialog')).toHaveCount(0);
  await table.getByRole('row').first().getByRole('checkbox').uncheck();
  await expect(page.getByText('2 items', { exact: true })).toBeVisible();
  await expect(page.getByRole('dialog')).toHaveCount(0);
});
