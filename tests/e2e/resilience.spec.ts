import { test, expect } from './fixtures';
import { users } from './tenant';

for (const { path, resource, row } of [
  { path: '/users', resource: '/graph/v1.0/users', row: 'Mia Schneider' },
  { path: '/groups', resource: '/graph/v1.0/groups', row: 'IT Admins' },
  { path: '/devices', resource: '/graph/v1.0/devices', row: 'IT-LAPTOP-01' },
  { path: '/licenses', resource: '/graph/v1.0/subscribedSkus', row: 'ENTERPRISEPACK' },
]) {
  test(`${path} recovers after a failed load and refresh`, async ({ page }) => {
    let fail = true;
    await page.route(
      (url) => url.pathname === resource,
      (route) =>
        fail ? route.fulfill({ status: 503, json: { error: { message: 'Temporary test outage' } } }) : route.fallback(),
    );
    await page.goto(path);
    await expect(page.getByRole('group', { name: 'Request failed' })).toContainText('Temporary test outage');
    fail = false;
    await page.getByRole('button', { name: 'Refresh', exact: true }).click();
    await expect(page.getByRole('row', { name: new RegExp(row) })).toBeVisible();
    await expect(page.getByRole('group', { name: 'Request failed' })).toHaveCount(0);
  });
}

for (const value of ['broken JSON', '{}', '[null,42,"Valid department"]']) {
  test(`departments tolerate invalid saved preferences: ${value}`, async ({ page }) => {
    await page.addInitScript((stored) => localStorage.setItem('asta.departments', stored), value);
    await page.goto('/departments');
    await expect(page.locator('.page-header')).toContainText('Departments');
    await expect(page.locator('.content')).toContainText('IT');
  });
}

test('slow group lookup for a previous user cannot overwrite the current user', async ({ page }) => {
  let releaseOld!: () => void;
  let oldStarted!: () => void;
  const oldRequest = new Promise<void>((resolve) => {
    oldStarted = resolve;
  });
  const holdOld = new Promise<void>((resolve) => {
    releaseOld = resolve;
  });
  await page.route('**/graph/v1.0/users?*', (route) =>
    route.fulfill({
      json: {
        value: users.map((u) =>
          u.id === 'u-mia' ? { ...u, manager: { id: 'u-admin', displayName: 'Alex Admin' } } : u,
        ),
      },
    }),
  );
  await page.route('**/graph/v1.0/users/*/memberOf/**', async (route) => {
    const old = route.request().url().includes('/u-mia/');
    if (old) {
      oldStarted();
      await holdOld;
    }
    await route.fulfill({
      json: {
        value: [
          {
            id: old ? 'mia-group' : 'admin-group',
            displayName: old ? 'Mia group only' : 'Admin group only',
            groupTypes: [],
            membershipRule: null,
          },
        ],
      },
    });
  });
  await page.goto('/users?user=u-mia');
  const oldResponse = page.waitForResponse((response) => response.url().includes('/u-mia/memberOf/'));
  try {
    await oldRequest;
    await page.getByRole('button', { name: 'Alex Admin', exact: true }).click();
    await expect(page.getByText('Admin group only', { exact: true })).toBeVisible();
  } finally {
    releaseOld();
  }
  await (await oldResponse).finished();
  await page.evaluate(
    () => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))),
  );
  await expect(page.getByRole('heading', { name: /Alex Admin/ })).toBeVisible();
  await expect.poll(async () => page.getByText('Mia group only', { exact: true }).count()).toBe(0);
  await expect(page.getByText('Admin group only', { exact: true })).toBeVisible();
});

test('user URL survives reload and repeated edits do not duplicate profile sections', async ({ page }) => {
  await page.goto('/users?user=u-lea');
  for (let visit = 0; visit < 3; visit++) {
    const drawer = page.getByRole('dialog');
    await expect(drawer.getByRole('heading', { name: /Lea Fischer/ })).toBeVisible();
    for (const title of ['Profile', 'Tags', 'Departments and roles', 'Reporting line', 'Licenses', 'Mailbox access']) {
      await expect(drawer.getByRole('heading', { name: title, exact: true })).toHaveCount(1);
    }
    await drawer.getByPlaceholder('Custom tag').fill(`draft ${visit}`);
    await drawer.getByRole('button', { name: 'Add', exact: true }).click();
    await drawer.getByRole('button', { name: 'Edit', exact: true }).click();
    await page
      .getByRole('dialog')
      .filter({ has: page.getByRole('button', { name: 'Cancel', exact: true }) })
      .getByRole('button', { name: 'Cancel', exact: true })
      .click();
    await expect(page.getByRole('heading', { name: 'Tags', exact: true })).toHaveCount(1);
    await page.reload();
  }
  await page.getByRole('button', { name: 'Close', exact: true }).click();
  await expect(page).toHaveURL(/\/users$/);
});

test('failed tag save preserves edits and allows retry without duplicating sections', async ({ page }) => {
  let attempts = 0;
  await page.route('**/graph/v1.0/users/u-mia', (route) => {
    expect(route.request().postDataJSON().onPremisesExtensionAttributes.extensionAttribute10).toBe('alumni');
    attempts++;
    return route.fulfill({ status: 403, json: { error: { message: 'Tag update denied' } } });
  });
  await page.goto('/users?user=u-mia');
  await page.getByRole('checkbox', { name: 'Alumni', exact: true }).check();
  for (let retry = 1; retry <= 2; retry++) {
    await page.getByRole('button', { name: 'Save tags', exact: true }).click();
    await expect.poll(() => attempts).toBe(retry);
    await expect(page.getByRole('checkbox', { name: 'Alumni', exact: true })).toBeChecked();
    await expect(page.getByRole('button', { name: 'Save tags', exact: true })).toBeEnabled();
    await expect(page.getByRole('heading', { name: 'Tags', exact: true })).toHaveCount(1);
  }
});
