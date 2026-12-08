import { test, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import { departmentPatch } from '../src/api/graph.ts';
import {
  defaultOffboardOptions,
  matchMembers,
  offboardUser,
  planDepartmentSync,
  readMemberRows,
} from '../src/config/offboarding.ts';

const user = (id, displayName, upn, department, extra = {}) => ({
  id,
  displayName,
  userPrincipalName: upn,
  mail: upn,
  otherMails: [],
  department,
  jobTitle: null,
  ...extra,
});

test('member list is read by header, as a plain address list, and rejects unknown layouts', () => {
  assert.deepEqual(
    readMemberRows('Vorname;Nachname;E-Mail\nMax;Mustermann;max@x.de\n').map(({ line, givenName, email }) => ({
      line,
      givenName,
      email,
    })),
    [{ line: 2, givenName: 'Max', email: 'max@x.de' }],
  );
  assert.equal(readMemberRows('Vollständiger Name\nErika Musterfrau')[0].name, 'Erika Musterfrau');
  assert.deepEqual(
    readMemberRows('a@x.de\nb@x.de').map((r) => r.email),
    ['a@x.de', 'b@x.de'],
  );
  assert.throws(() => readMemberRows('foo;bar\n1;2'), /header row/);
  assert.throws(() => readMemberRows('Vorname\nMax'), /E-Mail column/);
});

test('members match by address, vorname.nachname, then display name; ambiguous rows are reported', () => {
  const users = [
    user('1', 'Max Mustermann', 'max.mustermann@asta.example', 'IT'),
    user('2', 'Erika Musterfrau', 'e.m@asta.example', 'IT', { otherMails: ['erika@stud.example'] }),
    user('3', 'Jörg Müller', 'joerg.mueller@asta.example', 'IT'),
    user('4', 'Anna Bauer', 'anna1@asta.example', 'IT'),
    user('5', 'Anna Bauer', 'anna2@asta.example', 'StuPa'),
  ];
  const rows = readMemberRows(
    'Vorname;Nachname;E-Mail\nMax;Mustermann;\n;;ERIKA@stud.example\nJörg;Müller;\nAnna;Bauer;\nNie;Mand;\n',
  );
  const m = matchMembers(rows, users, 'asta.example');
  assert.deepEqual(
    m.map((x) => x.user?.id ?? x.problem),
    ['1', '2', '3', '2 accounts match this name', 'No account found'],
  );
});

test('department sync keeps listed members, removes the rest and offboards people left without a department', () => {
  const users = [
    user('keep', 'Keep', 'keep@x', 'IT Referat'),
    user('stays', 'Stays', 'stays@x', 'IT Referat, StuPa'),
    user('gone', 'Gone', 'gone@x', 'it referat'),
    user('new', 'New', 'new@x', 'StuPa'),
    user('other', 'Other', 'other@x', 'StuPa'),
  ];
  const matches = matchMembers(readMemberRows('E-Mail\nkeep@x\nnew@x\nghost@x'), users);
  const plan = planDepartmentSync('IT Referat', matches, users);
  assert.deepEqual(
    plan.keep.map((u) => u.id),
    ['keep'],
  );
  assert.deepEqual(
    plan.add.map((u) => u.id),
    ['new'],
  );
  assert.deepEqual(
    plan.remove.map((r) => [r.user.id, r.remaining]),
    [
      ['stays', ['StuPa']],
      ['gone', []],
    ],
  );
  assert.equal(plan.unmatched[0].label, 'ghost@x');
});

test('department patch keeps each remaining role', () => {
  assert.deepEqual(departmentPatch({ department: 'IT, StuPa', jobTitle: 'Referent, Mitglied' }, ['StuPa']), {
    department: 'StuPa',
    jobTitle: 'Mitglied',
  });
  assert.deepEqual(departmentPatch({ department: 'IT', jobTitle: 'Referent' }, []), {
    department: null,
    jobTitle: null,
  });
});

const originalFetch = globalThis.fetch;
afterEach(() => {
  globalThis.fetch = originalFetch;
});
const json = (body, status = 200) => new Response(JSON.stringify(body), { status });

test('offboarding blocks, signs out, leaves editable groups, removes licenses and keeps going after failures', async () => {
  const calls = [];
  let exchange;
  globalThis.fetch = async (url, options) => {
    calls.push(`${options.method} ${url.replace('/graph/v1.0', '')}`);
    if (url.startsWith('/exo/')) {
      exchange = JSON.parse(options.body).CmdletInput;
      return json({ value: [] });
    }
    if (url.includes('/memberOf/'))
      return json({
        value: [
          { id: 'team', displayName: 'Team', groupTypes: ['Unified'], mailEnabled: true },
          { id: 'sec', displayName: 'Security', groupTypes: [], mailEnabled: false },
          { id: 'dyn', displayName: 'Dynamic', groupTypes: ['DynamicMembership'], membershipRule: 'x' },
          { id: 'dl', displayName: 'Verteiler', groupTypes: [], mailEnabled: true },
        ],
      });
    if (url.includes('/manager/')) return json({ error: { message: 'Resource does not exist' } }, 404);
    if (url.includes('/groups/sec/')) return json({ error: { message: 'Denied' } }, 403);
    return new Response(null, { status: 204 });
  };
  const failures = await offboardUser(
    { id: 'u', userPrincipalName: 'u@x', assignedLicenses: [{ skuId: 's1' }] },
    defaultOffboardOptions,
  );
  assert.deepEqual(calls, [
    'PATCH /users/u',
    'POST /users/u/revokeSignInSessions',
    'PATCH /users/u',
    'DELETE /users/u/manager/$ref',
    'GET /users/u/memberOf/microsoft.graph.group?$select=id,displayName,groupTypes,membershipRule,mailEnabled,securityEnabled,resourceProvisioningOptions&$top=999',
    'DELETE /groups/team/members/u/$ref',
    'DELETE /groups/sec/members/u/$ref',
    'POST /exo/adminapi/beta/tenant/InvokeCommand',
    'POST /users/u/assignLicense',
  ]);
  // Mail-enabled groups are left through Exchange, with the UPN as member.
  assert.deepEqual(exchange, {
    CmdletName: 'Remove-DistributionGroupMember',
    Parameters: { Identity: 'dl', Member: 'u@x', BypassSecurityGroupManagerCheck: true, Confirm: false },
  });
  assert.deepEqual(failures, ['Group Security: Denied']);
});

test('offboarding with delete only deletes the account', async () => {
  const calls = [];
  globalThis.fetch = async (url, options) => {
    calls.push(`${options.method} ${url}`);
    return new Response(null, { status: 204 });
  };
  await offboardUser({ id: 'u' }, { ...defaultOffboardOptions, deleteAccount: true });
  assert.deepEqual(calls, ['DELETE /graph/v1.0/users/u']);
});

test('offboarding with retained licenses appends the primary mailbox address and preserves the existing mail rule', async () => {
  const calls = [];
  globalThis.fetch = async (url, options) => {
    if (!url.startsWith('/exo/')) return new Response(null, { status: 204 });
    const input = JSON.parse(options.body).CmdletInput;
    calls.push(input);
    if (input.CmdletName === 'Get-Mailbox')
      return json({
        value: [
          {
            ExternalDirectoryObjectId: 'u',
            PrimarySmtpAddress: 'primary@example.com',
            UserPrincipalName: 'login@example.com',
          },
        ],
      });
    if (input.CmdletName === 'Get-TransportRule')
      return json({
        value: [
          {
            Name: 'AStA IT Portal - inactive accounts',
            State: 'Enabled',
            RecipientAddressMatchesPatterns: ['^former@example\\.com$'],
            RejectMessageReasonText: 'Custom inactive message',
          },
        ],
      });
    return json({ value: [] });
  };
  const failures = await offboardUser(
    { id: 'u', userPrincipalName: 'login@example.com' },
    {
      ...defaultOffboardOptions,
      removeLicenses: false,
      removeGroups: false,
    },
  );
  assert.deepEqual(failures, []);
  const rule = calls.find((c) => c.CmdletName === 'Set-TransportRule').Parameters;
  assert.deepEqual(rule.RecipientAddressMatchesPatterns, ['^former@example\\.com$', '^primary@example\\.com$']);
  assert.equal(rule.RejectMessageReasonText, 'Custom inactive message');
  const forwarding = calls.find((c) => c.CmdletName === 'Set-Mailbox').Parameters;
  assert.equal(forwarding.Identity, 'primary@example.com');
  assert.equal(forwarding.ForwardingAddress, null);
  assert.equal(forwarding.ForwardingSmtpAddress, null);
});

test('a missing mailbox reports an offboarding failure without writing a mail rule', async () => {
  const calls = [];
  globalThis.fetch = async (url, options) => {
    if (url.startsWith('/exo/')) {
      calls.push(JSON.parse(options.body).CmdletInput.CmdletName);
      return json({ value: [] });
    }
    return new Response(null, { status: 204 });
  };
  const failures = await offboardUser(
    { id: 'u' },
    { ...defaultOffboardOptions, removeLicenses: false, removeGroups: false },
  );
  assert.match(failures.join(';'), /Inactive account mail rule: No mailbox found/);
  assert.deepEqual(calls, ['Get-Mailbox']);
});
