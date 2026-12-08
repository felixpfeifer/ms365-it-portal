import { test, expect } from './fixtures';
import { groups, users } from './tenant';

test('group members can be added and removed and refresh reflects both changes', async ({ page }) => {
  let members: typeof users = [];
  const writes: string[] = [];
  await page.route('**/graph/v1.0/groups/g-it/members**', (route) => {
    const request = route.request();
    if (request.method() === 'POST') {
      expect(request.postDataJSON()).toEqual({
        '@odata.id': 'https://graph.microsoft.com/v1.0/directoryObjects/u-mia',
      });
      writes.push('add');
      members = [users.find((u) => u.id === 'u-mia')!];
      return route.fulfill({ status: 204 });
    }
    if (request.method() === 'DELETE') {
      expect(new URL(request.url()).pathname).toBe('/graph/v1.0/groups/g-it/members/u-mia/$ref');
      writes.push('remove');
      members = [];
      return route.fulfill({ status: 204 });
    }
    return route.fulfill({ json: { value: members } });
  });
  await page.goto('/groups');
  await page.getByRole('row', { name: /IT Admins/ }).click();
  const dialog = page.getByRole('dialog');
  await dialog.getByPlaceholder('Filter users by name or UPN…').fill('mia.schneider@example.org');
  await dialog.getByRole('button', { name: 'Add', exact: true }).click();
  const memberRow = dialog.getByRole('row', { name: /Mia Schneider/ });
  await expect(memberRow).toBeVisible();
  await memberRow.getByRole('checkbox').check();
  await dialog.getByRole('button', { name: 'Remove', exact: true }).click();
  await expect(memberRow).toHaveCount(0);
  expect(writes).toEqual(['add', 'remove']);
  await dialog.getByRole('button', { name: 'Close', exact: true }).click();
  await page.getByRole('row', { name: /IT Admins/ }).click();
  await expect(page.getByRole('dialog').getByRole('row', { name: /Mia Schneider/ })).toHaveCount(0);
});

test('dynamic group membership is read-only', async ({ page }) => {
  await page.route('**/graph/v1.0/groups?*', (route) =>
    route.fulfill({
      json: {
        value: [
          {
            ...groups[1],
            groupTypes: ['DynamicMembership'],
            membershipRule: 'user.department -eq "IT"',
          },
        ],
      },
    }),
  );
  await page.goto('/groups');
  await page.getByRole('row', { name: /IT Admins/ }).click();
  const dialog = page.getByRole('dialog');
  await expect(dialog.getByText('user.department -eq "IT"', { exact: true })).toBeVisible();
  await expect(dialog.getByRole('button', { name: 'Add', exact: true })).toHaveCount(0);
  await expect(dialog.getByRole('button', { name: 'Remove', exact: true })).toHaveCount(0);
  await expect(dialog.getByRole('checkbox')).toHaveCount(0);
});

test('new-user validation rejects invalid email without writing to the tenant', async ({ page }) => {
  await page.goto('/users');
  await page.getByRole('button', { name: 'New user', exact: true }).click();
  const dialog = page.getByRole('dialog');
  await dialog.getByLabel('First name', { exact: true }).fill('Test');
  await dialog.getByLabel('Last name', { exact: true }).fill('Person');
  await expect(dialog.getByRole('textbox', { name: 'Username', exact: true })).toHaveValue('test.person');
  await dialog.getByLabel('Student or secondary email', { exact: true }).fill('invalid email');
  await dialog.getByRole('button', { name: 'Save', exact: true }).click();
  await expect(page.locator('.toasts')).toContainText('Enter a valid secondary email address.');
  await expect(dialog.getByRole('button', { name: 'Save', exact: true })).toBeEnabled();
  await dialog.getByRole('button', { name: 'Cancel', exact: true }).click();
  await page.getByRole('button', { name: 'New user', exact: true }).click();
  await expect(page.getByLabel('First name', { exact: true })).toHaveValue('');
});

test('protected user password reset requires the account name and targets that user', async ({ page }) => {
  await page.route('**/graph/v1.0/users?*', (route) =>
    route.fulfill({
      json: {
        value: users.map((u) =>
          u.id === 'u-mia' ? { ...u, onPremisesExtensionAttributes: { extensionAttribute10: 'staff' } } : u,
        ),
      },
    }),
  );
  const payloads: Record<string, any>[] = [];
  await page.route('**/graph/v1.0/users/u-mia', (route) => {
    payloads.push(route.request().postDataJSON());
    return route.fulfill({ status: 204 });
  });
  await page.goto('/users?user=u-mia');
  await page.getByRole('button', { name: 'Reset password', exact: true }).click();
  const confirm = page.getByRole('dialog').filter({ has: page.getByRole('button', { name: 'Cancel', exact: true }) });
  const submit = confirm.getByRole('button', { name: 'Reset the password', exact: true });
  await expect(submit).toBeDisabled();
  const input = confirm.getByLabel('Type mia.schneider@example.org to confirm', { exact: true });
  await input.fill('someone.else@example.org');
  await expect(submit).toBeDisabled();
  expect(payloads).toEqual([]);
  await input.fill('mia.schneider@example.org');
  await submit.click();
  await expect(
    page.getByText('Temporary password (shown once, must be changed at next sign-in)', { exact: true }),
  ).toBeVisible();
  expect(payloads).toHaveLength(1);
  expect(payloads[0].passwordProfile.forceChangePasswordNextSignIn).toBe(true);
  expect(payloads[0].passwordProfile.password.length).toBeGreaterThanOrEqual(12);
  await expect(page.getByRole('heading', { name: 'Tags', exact: true })).toHaveCount(1);
});

test('theme changes and account popup do not cover the page after closing', async ({ page }) => {
  await page.goto('/users');
  for (let toggle = 0; toggle < 3; toggle++) {
    await page.getByRole('button', { name: 'Toggle theme', exact: true }).click();
    await page.getByRole('button', { name: /admin@example.org/ }).click();
    await expect(page.getByRole('menuitem', { name: 'Sign out', exact: true })).toBeVisible();
    await page.keyboard.press('Escape');
    await page.getByRole('row', { name: /Mia Schneider/ }).click();
    await expect(page.getByRole('heading', { name: 'Tags', exact: true })).toHaveCount(1);
    await page.getByRole('button', { name: 'Close', exact: true }).click();
  }
});
