import { test, expect } from './fixtures';

test('grants the selected account with the requested Exchange parameters', async ({ page, writes }) => {
  const commands: { CmdletName: string; Parameters: Record<string, unknown> }[] = [];
  await page.route('**/exo/**', async (route) => {
    const input = route.request().postDataJSON().CmdletInput;
    if (input.CmdletName.startsWith('Get-')) return route.fallback();
    commands.push(input);
    return route.fulfill({ json: { value: [] } });
  });
  await page.goto('/mailboxes');
  await page.getByRole('row', { name: /IT Shared/ }).click();
  const dialog = page.getByRole('dialog');
  await dialog.getByRole('combobox', { name: 'User to grant mailbox access' }).pressSequentially('Mia');
  await page.getByRole('option', { name: 'Mia Schneider (mia.schneider@example.org)' }).click();
  await dialog.getByRole('button', { name: 'Grant', exact: true }).click();
  await expect(page.getByText('Granted access to mia.schneider@example.org', { exact: true })).toBeVisible();
  expect(commands).toEqual([
    {
      CmdletName: 'Add-MailboxPermission',
      Parameters: {
        Identity: 'it@example.org',
        User: 'mia.schneider@example.org',
        AccessRights: ['FullAccess'],
        AutoMapping: true,
      },
    },
    {
      CmdletName: 'Add-RecipientPermission',
      Parameters: {
        Identity: 'it@example.org',
        Trustee: 'mia.schneider@example.org',
        AccessRights: ['SendAs'],
        Confirm: false,
      },
    },
  ]);
  await expect(dialog.getByRole('button', { name: 'Grant', exact: true })).toBeDisabled();
  expect(writes).toEqual([]);
});

test('failed user lookup shows an error and keeps the mailbox usable', async ({ page }) => {
  await page.route('**/graph/v1.0/users?*', (route) =>
    route.fulfill({ status: 403, json: { error: { message: 'Directory access denied' } } }),
  );
  await page.goto('/mailboxes');
  await page.getByRole('row', { name: /IT Shared/ }).click();
  const dialog = page.getByRole('dialog');
  await expect(dialog.getByRole('group', { name: 'Could not load users for autocomplete' })).toContainText(
    'Directory access denied',
  );
  await expect(dialog.getByRole('button', { name: 'Grant', exact: true })).toBeDisabled();
  await dialog.getByRole('button', { name: 'Close', exact: true }).click();
  await expect(page.getByRole('row', { name: /IT Shared/ })).toBeVisible();
});

test('a partial grant failure explains that Full Access succeeded', async ({ page }) => {
  await page.route('**/exo/**', async (route) => {
    const cmd = route.request().postDataJSON().CmdletInput.CmdletName;
    if (cmd === 'Add-MailboxPermission') return route.fulfill({ json: { value: [] } });
    if (cmd === 'Add-RecipientPermission')
      return route.fulfill({ status: 403, json: { error: { message: 'Send As denied' } } });
    return route.fallback();
  });
  await page.goto('/mailboxes');
  await page.getByRole('row', { name: /IT Shared/ }).click();
  const dialog = page.getByRole('dialog');
  await dialog.getByRole('combobox', { name: 'User to grant mailbox access' }).pressSequentially('Mia');
  await page.getByRole('option', { name: 'Mia Schneider (mia.schneider@example.org)' }).click();
  await dialog.getByRole('button', { name: 'Grant', exact: true }).click();
  await expect(page.getByText(/Full Access was granted, but Send As failed:/)).toBeVisible();
  await expect(dialog.getByRole('button', { name: 'Grant', exact: true })).toBeEnabled();
});

test('person mailbox overview displays grants and partial lookup failures', async ({ page }) => {
  await page.route('**/exo/**', async (route) => {
    const { CmdletName: cmd, Parameters: params } = route.request().postDataJSON().CmdletInput;
    if (cmd === 'Get-MailboxPermission' && params.User)
      return route.fulfill({ json: { value: [{ AccessRights: ['FullAccess'], Deny: false, IsInherited: false }] } });
    if (cmd === 'Get-RecipientPermission')
      return route.fulfill({ status: 403, json: { error: { message: 'Permission lookup denied' } } });
    return route.fallback();
  });
  await page.goto('/users');
  await page.getByRole('row', { name: /Mia Schneider/ }).click();
  await page.getByRole('button', { name: 'Load mailbox access', exact: true }).click();
  await expect(page.getByText('Incomplete overview: 1 permission checks failed')).toBeVisible();
  await expect(page.getByRole('term').filter({ hasText: 'IT Shared' })).toContainText('it@example.org');
  await expect(page.getByText('Full Access', { exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Refresh mailbox access' })).toBeEnabled();
});

test('shared mailbox user search stays visible while typing and selecting', async ({ page }) => {
  await page.goto('/mailboxes');
  await page.getByRole('row', { name: /IT Shared/ }).click();
  const dialog = page.getByRole('dialog');
  const search = dialog.getByRole('combobox', { name: 'User to grant mailbox access' });
  await expect(search).toBeEnabled();
  await search.pressSequentially('Mia', { delay: 50 });
  await expect(page.getByRole('option', { name: 'Mia Schneider (mia.schneider@example.org)' })).toBeVisible();
  await page.getByRole('option', { name: 'Mia Schneider (mia.schneider@example.org)' }).click();
  await expect(dialog.getByRole('button', { name: 'Grant', exact: true })).toBeEnabled();
  await search.fill('nobody matches');
  await search.press('ArrowDown');
  await expect(page.getByRole('option', { name: 'No users found' })).toBeVisible();
  await expect(dialog.getByRole('button', { name: 'Grant', exact: true })).toBeDisabled();
  await search.fill('mia.schneider@');
  await search.press('ArrowDown');
  await search.press('Enter');
  await expect(dialog.getByRole('button', { name: 'Grant', exact: true })).toBeEnabled();
  await dialog.getByRole('button', { name: 'Close', exact: true }).click();
  await expect(page.getByRole('row', { name: /IT Shared/ })).toBeVisible();
});

test('mailbox search handles directory users without a display name', async ({ page }) => {
  await page.route('**/graph/v1.0/users?*', (route) =>
    route.fulfill({
      json: {
        value: [
          { id: 'named', displayName: 'Named Person', userPrincipalName: 'named@example.org' },
          { id: 'unnamed', displayName: null, userPrincipalName: 'unnamed@example.org', mail: null },
        ],
      },
    }),
  );
  await page.goto('/mailboxes');
  await page.getByRole('row', { name: /IT Shared/ }).click();
  const search = page.getByRole('combobox', { name: 'User to grant mailbox access' });
  await expect(search).toBeVisible();
  await search.pressSequentially('unnamed');
  await page.getByRole('option', { name: 'unnamed@example.org', exact: true }).click();
  await expect(page.getByRole('button', { name: 'Grant', exact: true })).toBeEnabled();
});
