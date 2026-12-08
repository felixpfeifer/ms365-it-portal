import { test, expect } from './fixtures';
import { users } from './tenant';

test('user details show one tag editor after reopening, saving and switching users', async ({ page }) => {
  let savedTags: string | null = null;
  await page.route('**/graph/v1.0/users?*', (route) =>
    route.fulfill({
      json: {
        value: users.map((user) =>
          user.id === 'u-old'
            ? {
                ...user,
                onPremisesExtensionAttributes: { extensionAttribute10: savedTags },
              }
            : user,
        ),
      },
    }),
  );
  await page.route('**/graph/v1.0/users/u-old', async (route) => {
    expect(route.request().method()).toBe('PATCH');
    savedTags = route.request().postDataJSON().onPremisesExtensionAttributes.extensionAttribute10;
    await route.fulfill({ status: 204 });
  });
  await page.goto('/users');
  for (const name of ['Former Member', 'Mia Schneider', 'Former Member']) {
    await page.getByRole('row', { name: new RegExp(name) }).click();
    await expect(page.getByRole('dialog')).toHaveCount(1);
    await expect(page.getByRole('heading', { name: 'Tags', exact: true })).toHaveCount(1);
    await expect(page.getByRole('button', { name: 'Save tags', exact: true })).toHaveCount(1);
    await page.getByRole('button', { name: 'Close', exact: true }).click();
    await expect(page.getByRole('dialog')).toHaveCount(0);
  }
  await page.getByRole('row', { name: /Former Member/ }).click();
  const drawer = page.getByRole('dialog');
  await expect(drawer.getByText('In no department. Offboard the account if the person has left.')).toBeVisible();
  await expect(drawer.getByRole('checkbox')).toHaveCount(6);
  await expect(drawer.getByRole('checkbox', { checked: true })).toHaveCount(0);
  await drawer.getByRole('checkbox', { name: 'Alumni', exact: true }).check();
  await drawer.getByRole('button', { name: 'Save tags', exact: true }).click();
  await expect(page.getByText('Tags saved for Former Member', { exact: true })).toBeVisible();
  expect(savedTags).toBe('alumni');
  await expect(page.getByRole('heading', { name: 'Tags', exact: true })).toHaveCount(1);
  await expect(drawer.getByRole('checkbox', { name: 'Alumni', exact: true })).toBeChecked();
  await drawer.getByRole('button', { name: 'Close', exact: true }).click();
  await page.getByRole('row', { name: /Former Member/ }).click();
  await expect(page.getByRole('heading', { name: 'Tags', exact: true })).toHaveCount(1);
  await expect(page.getByRole('checkbox', { name: 'Alumni', exact: true })).toBeChecked();
});
