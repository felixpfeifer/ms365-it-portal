import { test, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { getUserMailboxAccess } from '../src/api/exchange.ts';

const originalFetch = globalThis.fetch;
afterEach(() => {
  globalThis.fetch = originalFetch;
});

test('mailbox overview filters grants, skips own mailbox and reports partial failures', async () => {
  const calls = [];
  globalThis.fetch = async (_url, options) => {
    const { CmdletName: cmd, Parameters: params } = JSON.parse(options.body).CmdletInput;
    calls.push({ cmd, params });
    let value;
    if (cmd === 'Get-Mailbox')
      value = [
        {
          Guid: 'own',
          DisplayName: 'Own',
          PrimarySmtpAddress: 'person@example.com',
          UserPrincipalName: 'person@example.com',
        },
        { Guid: 'shared', DisplayName: 'Shared', PrimarySmtpAddress: 'shared@example.com' },
        { Guid: 'failed', DisplayName: 'Failed', PrimarySmtpAddress: 'failed@example.com' },
      ];
    else if (params.Identity === 'failed@example.com' && cmd === 'Get-MailboxPermission') {
      return new Response(JSON.stringify({ error: { message: 'Access denied' } }), { status: 403 });
    } else if (cmd === 'Get-MailboxPermission')
      value = [
        { AccessRights: ['FullAccess'], Deny: false, IsInherited: false },
        { AccessRights: ['ReadPermission'], Deny: false, IsInherited: false },
      ];
    else
      value =
        params.Identity === 'shared@example.com'
          ? [{ AccessRights: ['SendAs'], AccessControlType: 'Allow', IsInherited: false }]
          : [
              { AccessRights: ['SendAs'], AccessControlType: 'Deny', IsInherited: false },
              { AccessRights: ['SendAs'], AccessControlType: 'Allow', IsInherited: true },
            ];
    return new Response(JSON.stringify({ value }));
  };
  const result = await getUserMailboxAccess('person@example.com');
  assert.deepEqual(
    result.access.map(({ mailbox, rights }) => [mailbox.Guid, rights]),
    [['shared', ['Full Access', 'Send As']]],
  );
  assert.equal(result.errors.length, 1);
  assert.match(result.errors[0], /failed@example.com.*Access denied/);
  assert.equal(calls.length, 5);
  for (const { cmd, params } of calls.slice(1)) {
    assert.equal(params[cmd === 'Get-MailboxPermission' ? 'User' : 'Trustee'], 'person@example.com');
  }
});

test('mailbox overview rejects an empty user before making Exchange requests', async () => {
  globalThis.fetch = () => {
    assert.fail('must not fetch');
  };
  await assert.rejects(getUserMailboxAccess(' '), /principal name is required/);
});
