import { test, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { inactiveMailAddresses, saveInactiveMailRule } from '../src/config/inactiveMail.ts';

const originalFetch = globalThis.fetch;
afterEach(() => {
  globalThis.fetch = originalFetch;
});

test('inactive mail validates addresses and rejects an empty rule without requests', async () => {
  assert.deepEqual(inactiveMailAddresses('A@example.com; a@example.com'), ['a@example.com']);
  globalThis.fetch = () => assert.fail('must not fetch');
  await assert.rejects(saveInactiveMailRule('', 'Inactive'), /valid email/);
  await assert.rejects(saveInactiveMailRule('a@example.com', ''), /message/);
});

test('inactive rule matches exact addresses and clears both forwarding settings only on matching mailboxes', async () => {
  const calls = [];
  globalThis.fetch = async (_url, options) => {
    const { CmdletName: cmd, Parameters: params } = JSON.parse(options.body).CmdletInput;
    calls.push({ cmd, params });
    const value =
      cmd === 'Get-Mailbox'
        ? [
            { PrimarySmtpAddress: 'a+b@example.com', EmailAddresses: [] },
            { PrimarySmtpAddress: 'active@example.com', EmailAddresses: [] },
          ]
        : [];
    return new Response(JSON.stringify({ value }));
  };
  await saveInactiveMailRule('a+b@example.com', 'Inactive');
  const rule = calls.find((c) => c.cmd === 'New-TransportRule').params;
  assert.deepEqual(rule.RecipientAddressMatchesPatterns, ['^a\\+b@example\\.com$']);
  assert.equal(rule.RejectMessageReasonText, 'Inactive');
  assert.equal(rule.RejectMessageEnhancedStatusCode, undefined);
  assert.equal(rule.RecipientAddressType, 'Resolved');
  const forwarding = calls.filter((c) => c.cmd === 'Set-Mailbox');
  assert.equal(forwarding.length, 1);
  assert.equal(forwarding[0].params.ForwardingAddress, null);
  assert.equal(forwarding[0].params.ForwardingSmtpAddress, null);
});

test('failure reading existing rules never creates or changes a rule', async () => {
  const calls = [];
  globalThis.fetch = async (_url, options) => {
    calls.push(JSON.parse(options.body).CmdletInput.CmdletName);
    return new Response(JSON.stringify({ error: { message: 'Access denied' } }), { status: 403 });
  };
  await assert.rejects(saveInactiveMailRule('a@example.com', 'Inactive'), /Access denied/);
  assert.deepEqual(calls, ['Get-TransportRule']);
});
