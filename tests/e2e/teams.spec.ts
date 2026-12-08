import { test, expect } from './fixtures';
import type { Page } from '@playwright/test';

const userId = 'u-mia';
const teamId = 't-operations';
const privateId = '19:private@thread.tacv2';
const sharedId = '19:shared@thread.tacv2';
const teamMember = { id: 'opaque+team/id=', userId, roles: [] };
const channelMember = { id: 'opaque+channel/id=', userId, roles: [] };
const team = { id: teamId, displayName: 'Operations', groupTypes: ['Unified'], resourceProvisioningOptions: ['Team'] };
const channels = [
  { id: 'general', displayName: 'General', membershipType: 'standard' },
  { id: privateId, displayName: 'Planning', membershipType: 'private' },
  { id: sharedId, displayName: 'Partner desk', membershipType: 'shared' },
];

async function mockTeams(page: Page, { inherited = false } = {}) {
  let teamMemberExists = false;
  const channelMembers = new Set(inherited ? [sharedId] : []);
  const requests: string[] = [];

  await page.route(
    (url) => url.pathname === '/graph/v1.0/groups' && url.searchParams.get('$filter')?.includes("x eq 'Team'") === true,
    (route) => route.fulfill({ json: { value: [team] } }),
  );
  await page.route('**/graph/v1.0/users/u-mia/memberOf/**', (route) =>
    route.fulfill({ json: { value: teamMemberExists ? [team] : [] } }),
  );
  await page.route(`**/graph/v1.0/teams/${teamId}/**`, async (route) => {
    const request = route.request();
    const url = new URL(request.url());
    const segments = url.pathname.split('/').slice(5).map(decodeURIComponent);
    const method = request.method();
    const list = (value: unknown[]) => route.fulfill({ json: { value } });

    if (method === 'GET') {
      if (segments[0] === 'members') {
        expect(url.searchParams.get('$filter')).toContain(`userId eq '${userId}'`);
        return list(teamMemberExists ? [teamMember] : []);
      }
      if (segments.length === 1) return list(channels);
      expect(url.searchParams.get('$filter')).toContain(`userId eq '${userId}'`);
      const membership = channelMembers.has(segments[1]) ? [channelMember] : [];
      if (segments[1] === sharedId) expect(segments[2]).toBe('allMembers');
      return list(
        inherited && segments[1] === sharedId
          ? [
              ...membership,
              { ...channelMember, id: 'indirect', '@microsoft.graph.originalSourceMembershipUrl': 'fixture' },
            ]
          : membership,
      );
    }

    requests.push(`${method} ${url.pathname}`);
    if (method === 'POST') {
      expect(request.postDataJSON()).toEqual({
        '@odata.type': '#microsoft.graph.aadUserConversationMember',
        roles: [],
        'user@odata.bind': `https://graph.microsoft.com/v1.0/users('${userId}')`,
      });
      if (segments[0] === 'members') teamMemberExists = true;
      else channelMembers.add(segments[1]);
      return route.fulfill({ status: 201, json: segments[0] === 'members' ? teamMember : channelMember });
    }
    if (segments[0] === 'members') {
      expect(segments[1]).toBe(teamMember.id);
      teamMemberExists = false;
    } else {
      expect(segments[3]).toBe(channelMember.id);
      channelMembers.delete(segments[1]);
    }
    return route.fulfill({ status: 204 });
  });
  return requests;
}

async function openTeam(page: Page) {
  await page.goto(`/users?user=${userId}`);
  await page.getByRole('button', { name: 'Manage Teams access' }).click();
  await page.getByRole('combobox', { name: 'Team', exact: true }).fill('Opera');
  await page.getByRole('option', { name: 'Operations', exact: true }).click();
}

test('account panel changes team and private channel membership', async ({ page }) => {
  const requests = await mockTeams(page);
  await openTeam(page);
  const addTeam = page.getByRole('button', { name: 'Add to team', exact: true });
  const addChannel = page.getByRole('button', { name: 'Add to channel', exact: true });
  const removeChannel = page.getByRole('button', { name: 'Remove from channel', exact: true });
  const channel = page.getByLabel('Channel', { exact: true });

  await channel.selectOption(privateId);
  await expect(page.getByText('Private channels require membership in the team.')).toBeVisible();
  await expect(addChannel).toHaveCount(0);
  await addTeam.click();
  await addChannel.click();
  await expect(page.getByText('Direct channel member')).toBeVisible();

  page.once('dialog', (dialog) => dialog.accept());
  await removeChannel.click();
  await expect(addChannel).toBeVisible();

  await channel.selectOption('general');
  await expect(page.getByText('Access through team membership.')).toBeVisible();
  await expect(addChannel).toHaveCount(0);
  await expect(removeChannel).toHaveCount(0);
  page.once('dialog', (dialog) => dialog.accept());
  await page.getByRole('button', { name: 'Remove from team', exact: true }).click();
  await expect(addTeam).toBeVisible();

  await channel.selectOption(sharedId);
  await addChannel.click();
  await expect(page.getByText('Direct channel member')).toBeVisible();
  page.once('dialog', (dialog) => dialog.accept());
  await removeChannel.click();
  await expect(addChannel).toBeVisible();

  const teamRoot = `/graph/v1.0/teams/${teamId}`;
  const privateRoot = `${teamRoot}/channels/${encodeURIComponent(privateId)}/members`;
  const sharedRoot = `${teamRoot}/channels/${encodeURIComponent(sharedId)}/members`;
  expect(requests).toEqual([
    `POST ${teamRoot}/members`,
    `POST ${privateRoot}`,
    `DELETE ${privateRoot}/${encodeURIComponent(channelMember.id)}`,
    `DELETE ${teamRoot}/members/${encodeURIComponent(teamMember.id)}`,
    `POST ${sharedRoot}`,
    `DELETE ${sharedRoot}/${encodeURIComponent(channelMember.id)}`,
  ]);
});

test('removing a direct shared channel member preserves inherited access', async ({ page }) => {
  const requests = await mockTeams(page, { inherited: true });
  await openTeam(page);
  await expect(page.getByRole('button', { name: 'Add to team', exact: true })).toBeVisible();
  await page.getByLabel('Channel', { exact: true }).selectOption(sharedId);
  await expect(page.getByText('Access through a team', { exact: true })).toBeVisible();
  await expect(page.getByText('Direct channel member')).toBeVisible();
  page.once('dialog', (dialog) => dialog.accept());
  await page.getByRole('button', { name: 'Remove from channel', exact: true }).click();
  await expect(page.getByText('Direct channel member')).toHaveCount(0);
  await expect(page.getByText('Access through a team', { exact: true })).toBeVisible();
  await expect(page.getByRole('button', { name: 'Add to channel', exact: true })).toHaveCount(0);
  expect(requests).toEqual([
    `DELETE /graph/v1.0/teams/${teamId}/channels/${encodeURIComponent(sharedId)}/members/${encodeURIComponent(channelMember.id)}`,
  ]);
});
