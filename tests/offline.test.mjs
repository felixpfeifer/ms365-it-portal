import { test, afterEach } from 'node:test';
import assert from 'node:assert/strict';
import {
  graph,
  graphAll,
  graphBatchGet,
  GraphError,
  assignLicenses,
  setManager,
  listUsersWithSignIn,
  groupKind,
  userRoles,
  sendWelcomeMail,
} from '../src/api/graph.ts';
import { exo, createSharedMailbox, setForwarding } from '../src/api/exchange.ts';
import { runInventory } from '../src/api/inventory.ts';
import { toCsv, formatBytes } from '../src/utils/format.ts';
import {
  mergeDepartments,
  planManagerSync,
  planTeamSync,
  removeDepartment,
  renameDepartment,
  similarDepartments,
  suggestManager,
  validateRanking,
} from '../src/config/ranking.ts';
import {
  generatePassword,
  mailAlias,
  onboardingCsvTemplate,
  onboardingGroups,
  onboardUser,
  parseCsv,
  planImport,
  readImportRows,
  resolveGroups,
} from '../src/config/onboarding.ts';

const onboardingFixture = {
  domain: 'example.org',
  usageLocation: 'DE',
  groups: { General: '11111111-2222-4333-8444-555555555555' },
  baseGroups: ['General', 'Staff', 'Everyone'],
  locations: { Headquarters: ['Office staff'], Campus: ['Campus members'] },
  roles: {
    IT: { groups: ['IT admins'], locationGroups: true, locations: { Campus: ['Campus IT'] } },
    Finance: { locations: { Headquarters: ['Finance staff'] } },
    'Site lead': { locations: { Campus: ['Campus leads'] } },
    'Student representative': { groups: ['Student representatives'] },
  },
};

test('onboarding builds the alias and groups like the Power Automate flow', () => {
  assert.equal(mailAlias(' Jörg Peter ', 'Müller-Weiß'), 'joerg-peter.mueller-weiss');
  assert.equal(mailAlias('Zoë', 'Ärger'), 'zoe.aerger');
  const { baseGroups: base } = onboardingFixture;
  const groups = (role, location) => onboardingGroups(role, location, onboardingFixture);
  assert.deepEqual(groups('IT', 'Campus').groups, [...base, 'IT admins', 'Campus members', 'Campus IT']);
  assert.deepEqual(groups('finance', 'Headquarters').groups, [...base, 'Finance staff']);
  assert.deepEqual(groups('Site lead', 'Campus').groups, [...base, 'Campus leads']);
  assert.deepEqual(groups('Site lead', 'Headquarters').groups, base);
  assert.deepEqual(groups('Student representative', '').groups, [...base, 'Student representatives']);
  assert.match(groups('IT', '').error, /needs a location/);
  assert.match(groups('Unknown', 'Headquarters').error, /Unknown role/);
  const { ids, warnings } = resolveGroups(
    ['General', 'Staff', 'Everyone'],
    [
      { id: 'p1', displayName: 'staff', membershipRule: null },
      { id: 'a1', displayName: 'Everyone', membershipRule: 'user.accountEnabled -eq true' },
    ],
    onboardingFixture,
  );
  assert.deepEqual(ids, [
    { name: 'General', id: onboardingFixture.groups.General },
    { name: 'Staff', id: 'p1' },
  ]);
  assert.match(warnings[0], /dynamic/);
  for (let i = 0; i < 200; i++) assert.doesNotMatch(generatePassword(), /^[+\-@]/);
});

test('CSV import reads German Excel and Forms exports and checks every row', () => {
  assert.deepEqual(parseCsv('﻿a;b\r\n"x;1";"say ""hi"""\n\n'), [
    ['a', 'b'],
    ['x;1', 'say "hi"'],
  ]);
  // Forms puts the respondent's E-Mail first; the question column after it wins.
  const rows = readImportRows(
    'ID,E-Mail,Vorname,Nachname,Rolle,Vertretung,Position,Private E-Mail-Adresse\n' +
      '1,anonymous,Max,Mustermann,IT,Campus,Referent,max@stud.example.org\n' +
      '2,anonymous,Erika,Muster,Unknown,Headquarters,,erika@stud\n' +
      '3,anonymous,Max,Mustermann,Student representative,,,\n' +
      '4,anonymous,Anna,Alt,Student representative,,,\n',
  );
  assert.equal(rows[0].email, 'max@stud.example.org');
  const plan = planImport(
    rows,
    [{ userPrincipalName: 'anna.alt@example.org', mail: null }],
    'example.org',
    onboardingFixture,
  );
  assert.equal(plan[0].upn, 'max.mustermann@example.org');
  assert.deepEqual(plan[0].errors, []);
  assert.match(plan[1].errors.join(), /Unknown role.*Invalid email/);
  assert.match(plan[2].errors.join(), /appears twice/);
  assert.match(plan[3].errors.join(), /already exists/);
  assert.throws(() => readImportRows('Name;Mail\nx;y'), /Missing columns: givenName, surname, role/);
  assert.deepEqual(planImport(readImportRows(onboardingCsvTemplate()), [], 'example.org')[0].errors, []);
});

test('onboarding creates the user, retries a group add while it replicates and keeps going after failures', async () => {
  const calls = [];
  let groupTries = 0;
  globalThis.fetch = async (url, options) => {
    calls.push({ url, method: options.method, body: options.body && JSON.parse(options.body) });
    if (url.endsWith('/users')) return json({ id: 'new' });
    if (url.includes('/groups/g1/')) return ++groupTries === 1 ? json({ error: { message: 'gone' } }, 404) : json({});
    if (url.includes('assignLicense')) return json({ error: { message: 'No usage location' } }, 400);
    return new Response(null, { status: 204 });
  };
  const input = {
    givenName: 'Max',
    surname: 'Mustermann',
    displayName: 'Max Mustermann',
    alias: 'max.mustermann',
    upn: 'max.mustermann@example.org',
    role: 'IT Referat',
    location: 'Heilbronn',
    position: 'Referent',
    email: 'max@stud.example.org',
  };
  const r = await onboardUser(input, {
    groupIds: [{ name: 'General', id: 'g1' }],
    licenses: ['sku'],
    managerId: 'boss',
    sendWelcome: true,
    retryDelay: 0,
  });
  const created = calls[0].body;
  assert.equal(created.department, 'IT Referat');
  assert.equal(created.jobTitle, 'Referent');
  assert.equal(created.usageLocation, 'DE');
  assert.deepEqual(created.otherMails, ['max@stud.example.org']);
  assert.equal(created.passwordProfile.password, r.password);
  assert.equal(groupTries, 2);
  assert.deepEqual(r.failures, ['Licenses: No usage location']);
  assert.ok(calls.some((c) => c.url.includes('/manager/$ref')));
  const mail = calls.find((c) => c.url.endsWith('/me/sendMail'));
  assert.ok(mail);
  assert.ok(mail.body.message.body.content.includes(r.password));
});

test('manager ranking resolves director and function accounts without guessing', () => {
  const config = {
    roles: { director: 'Director', assistant: 'Assistant', member: 'Member' },
    departments: { IT: { manager: 'director' }, Board: { manager: 'function', functionAccount: 'office@example.org' } },
  };
  const users = [
    {
      id: 'd',
      displayName: 'Director',
      userPrincipalName: 'director@example.org',
      department: 'IT',
      jobTitle: 'Director',
    },
    { id: 'f', displayName: 'Office', userPrincipalName: 'office@example.org' },
  ];
  assert.equal(validateRanking(config), true);
  assert.equal(suggestManager([{ department: 'IT', role: 'Member' }], users, config).id, 'd');
  assert.equal(suggestManager([{ department: 'Board', role: 'Assistant' }], users, config).id, 'f');
  assert.equal(suggestManager([{ department: 'IT', role: 'Director' }], users, config, 'd').id, undefined);
  assert.equal(
    suggestManager([{ department: 'IT', role: 'Member' }], [...users, { ...users[0], id: 'd2' }], config).id,
    undefined,
  );
});

test('custom titles use saved hierarchy ranks to resolve department managers', () => {
  const config = {
    roles: { director: 'Director', assistant: 'Assistant', member: 'Member' },
    departments: {},
    assignments: { IT: { d: 'director', a: 'assistant', m: 'member' } },
  };
  const users = [
    { id: 'd', displayName: 'Director', userPrincipalName: 'd@example.org', department: 'IT', jobTitle: 'Head of IT' },
    {
      id: 'a',
      displayName: 'Assistant',
      userPrincipalName: 'a@example.org',
      department: 'IT',
      jobTitle: 'Coordinator',
    },
    { id: 'm', displayName: 'Member', userPrincipalName: 'm@example.org', department: 'IT', jobTitle: 'Developer' },
  ];
  assert.equal(suggestManager(userRoles(users[1]), users, config, 'a').id, 'd');
  // Members report to the director, and to the assistant only when the department has no director.
  assert.equal(suggestManager(userRoles(users[2]), users, config, 'm').id, 'd');
  assert.equal(suggestManager(userRoles(users[2]), [users[1], users[2]], config, 'm').id, 'a');
  assert.equal(suggestManager(userRoles(users[0]), users, config, 'd').id, undefined);
});

test('directors report to the director of the parent department and sync covers every user', () => {
  const config = {
    roles: { director: 'Director', assistant: 'Assistant', member: 'Member' },
    departments: { IT: { manager: 'director', parent: 'Board' }, Web: { manager: 'director', parent: 'IT' } },
  };
  const user = (id, department, jobTitle, manager) => ({
    id,
    displayName: id,
    userPrincipalName: `${id}@example.org`,
    department,
    jobTitle,
    manager: manager ? { id: manager } : null,
  });
  const users = [
    user('chair', 'Board', 'Director'),
    user('it', 'IT', 'Director', 'chair'),
    user('dev', 'IT', 'Member', 'old'),
    user('web', 'Web', 'Member'),
  ];
  assert.equal(suggestManager(userRoles(users[1]), users, config, 'it').id, 'chair');
  // Web has no director, so its members go up to the IT director.
  assert.equal(suggestManager(userRoles(users[3]), users, config, 'web').id, 'it');
  assert.equal(suggestManager(userRoles(users[0]), users, config, 'chair').id, undefined);
  const plan = planManagerSync(users, config);
  assert.deepEqual(
    plan.changes.map((c) => [c.user.id, c.managerId]),
    [
      ['dev', 'it'],
      ['web', 'it'],
    ],
  );
  assert.equal(plan.unresolved, 1);
  assert.equal(
    validateRanking({
      ...config,
      departments: { ...config.departments, Board: { manager: 'director', parent: 'Web' } },
    }),
    false,
  );
  const renamed = renameDepartment(config, 'IT', 'Tech');
  assert.equal(renamed.departments.Web.parent, 'Tech');
  assert.equal(config.departments.Web.parent, 'IT');
});

test('department leaders are set by UPN and count even without the department attribute', () => {
  const config = {
    roles: { director: 'Director', assistant: 'Assistant', member: 'Member' },
    departments: {
      Board: { manager: 'director', director: 'chair@example.org' },
      IT: { manager: 'director', parent: 'Board', director: 'lead@example.org', assistant: 'deputy@example.org' },
    },
  };
  assert.equal(validateRanking(config), true);
  const user = (id, department = null, jobTitle = null) => ({
    id,
    displayName: id,
    userPrincipalName: `${id}@example.org`,
    department,
    jobTitle,
    manager: null,
  });
  // The leaders have no department attribute; dev2's "Director" title is overridden by the configured leader.
  const users = [user('chair'), user('lead'), user('deputy', 'IT'), user('dev', 'IT'), user('dev2', 'IT', 'Director')];
  assert.deepEqual(
    planManagerSync(users, config).changes.map((c) => [c.user.id, c.managerId]),
    [
      ['lead', 'chair'],
      ['deputy', 'lead'],
      ['dev', 'lead'],
      ['dev2', 'lead'],
    ],
  );
});

test('a leader of several departments is placed by the highest one, and no manager loop is written', () => {
  // "top" leads Board and the sub-sub-department Team; placing them by Team made them report to Unit's
  // director, who reports to them.
  const config = {
    roles: { director: 'Director', assistant: 'Assistant', member: 'Member' },
    departments: {
      Team: { manager: 'director', parent: 'Unit', director: 'top@example.org' },
      Unit: { manager: 'director', parent: 'Board', director: 'mid@example.org' },
      Board: { manager: 'director', director: 'top@example.org' },
    },
  };
  const user = (id, manager) => ({
    id,
    displayName: id,
    userPrincipalName: `${id}@example.org`,
    department: null,
    jobTitle: null,
    manager: manager ? { id: manager } : null,
  });
  const users = [user('top', 'mid'), user('mid', 'top')];
  assert.equal(suggestManager([], users, config, 'top').id, undefined);
  assert.equal(suggestManager([], users, config, 'mid').id, 'top');
  // top's existing manager (mid) is left alone because it could not be resolved, so mid -> top would loop.
  const plan = planManagerSync(users, config);
  assert.deepEqual(plan.changes, []);
  assert.equal(plan.unresolved, 1);
});

test('departments written differently are detected, combined and removed', () => {
  assert.deepEqual(
    similarDepartments(['IT', 'it ', 'I.T.', 'Öffentlichkeits-Arbeit', 'Oeffentlichkeitsarbeit', 'Finanzen']),
    [
      ['IT', 'it ', 'I.T.'],
      ['Öffentlichkeits-Arbeit', 'Oeffentlichkeitsarbeit'],
    ],
  );
  const config = {
    roles: { director: 'Director', assistant: 'Assistant', member: 'Member' },
    departments: {
      Board: { manager: 'director', director: 'chair@example.org' },
      IT: { manager: 'director', director: 'lead@example.org' },
      'I.T.': { manager: 'director', parent: 'Board', assistant: 'deputy@example.org' },
      Web: { manager: 'director', parent: 'I.T.' },
    },
    assignments: { IT: { a: 'member' }, 'I.T.': { a: 'assistant', b: 'director' } },
  };
  const merged = mergeDepartments(config, ['I.T.'], 'IT');
  // The kept department's leader wins; missing values come from the merged one.
  assert.deepEqual(merged.departments.IT, {
    manager: 'director',
    director: 'lead@example.org',
    assistant: 'deputy@example.org',
    parent: 'Board',
  });
  assert.equal(merged.departments['I.T.'], undefined);
  assert.equal(merged.departments.Web.parent, 'IT');
  assert.deepEqual(merged.assignments, { IT: { a: 'member', b: 'director' } });
  assert.equal(validateRanking(merged), true);

  const removed = removeDepartment(merged, 'IT');
  assert.equal(removed.departments.IT, undefined);
  assert.equal(removed.departments.Web.parent, 'Board');
  assert.deepEqual(removed.assignments, {});
  assert.equal(removeDepartment(config, 'Board').departments['I.T.'].parent, undefined);
});

test('team sync adds department people and removes former members but never owners or outsiders', () => {
  const config = {
    roles: { director: 'Director', assistant: 'Assistant', member: 'Member' },
    departments: { Fachschaft: { manager: 'director', director: 'lead@example.org', team: 'g1' } },
  };
  const user = (id, department = null) => ({ id, displayName: id, userPrincipalName: `${id}@example.org`, department });
  const users = [
    user('lead'),
    user('anna', 'Fachschaft'),
    user('ben', 'Fachschaft, IT'),
    user('old', 'IT'),
    user('owner'),
  ];
  const members = [{ id: 'ben' }, { id: 'old' }, { id: 'owner' }, { id: 'external-guest' }];
  const plan = planTeamSync(users, config, 'fachschaft', members, [{ id: 'owner' }]);
  assert.deepEqual(
    plan.add.map((u) => u.id),
    ['anna', 'lead'],
  );
  assert.deepEqual(
    plan.remove.map((m) => m.id),
    ['old'],
  );
});

const originalFetch = globalThis.fetch;
afterEach(() => {
  globalThis.fetch = originalFetch;
});
const json = (body, status = 200) => new Response(JSON.stringify(body), { status });

test('welcome email goes from the sender mailbox to the secondary address with the password', async () => {
  globalThis.fetch = async (url, options) => {
    assert.equal(url, '/graph/v1.0/users/service%40example.com/sendMail');
    const { message, saveToSentItems } = JSON.parse(options.body);
    assert.equal(message.toRecipients[0].emailAddress.address, 'student@example.org');
    assert.match(message.body.content, /alice@example.com/);
    assert.match(message.body.content, /Temporäres Passwort: Secret#123/);
    assert.equal(saveToSentItems, true);
    return new Response(null, { status: 202 });
  };
  await sendWelcomeMail('student@example.org', 'Alice', 'alice@example.com', 'Secret#123', 'service@example.com');
});

test('Graph sends authenticated requests and parses errors', async () => {
  globalThis.fetch = async (url, options) => {
    assert.equal(url, '/graph/v1.0/users');
    assert.equal(options.method, 'POST');
    assert.equal(options.headers['X-Portal'], '1');
    assert.deepEqual(JSON.parse(options.body), { displayName: 'Alice' });
    return json({ id: '1' });
  };
  assert.deepEqual(await graph('/users', { method: 'POST', body: { displayName: 'Alice' } }), { id: '1' });
  globalThis.fetch = async () => json({ error: { code: 'Denied', message: 'Access denied' } }, 403);
  await assert.rejects(graph('/users'), (e) => e instanceof GraphError && e.status === 403 && e.code === 'Denied');
  globalThis.fetch = async () => new Response(null, { status: 204 });
  assert.equal(await graph('/users/1', { method: 'DELETE' }), undefined);
});

test('Graph follows pagination and batches at most 20 requests', async () => {
  const calls = [];
  globalThis.fetch = async (url, options) => {
    calls.push(url);
    if (url.includes('$batch')) {
      const { requests } = JSON.parse(options.body);
      assert.ok(requests.length <= 20);
      return json({ responses: requests.map((r) => ({ id: r.id, status: 200, body: { url: r.url } })) });
    }
    return json(
      calls.length === 1
        ? { value: [1], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/users?page=2' }
        : { value: [2] },
    );
  };
  assert.deepEqual(await graphAll('/users'), [1, 2]);
  const paths = Array.from({ length: 21 }, (_, i) => `/users/${i}`);
  const result = await graphBatchGet(paths);
  assert.deepEqual(result[paths[20]], { url: paths[20] });
  assert.equal(calls.filter((x) => x.includes('$batch')).length, 2);
});

test('user operations build the expected Graph payloads and fallback', async () => {
  const calls = [];
  globalThis.fetch = async (url, options) => {
    calls.push({ url, options });
    return json(
      url.includes('signInActivity') ? { error: { message: 'unavailable' } } : { value: [{ id: '1' }] },
      url.includes('signInActivity') ? 403 : 200,
    );
  };
  assert.deepEqual(await listUsersWithSignIn(), [{ id: '1' }]);
  await assignLicenses('1', ['sku'], ['old']);
  assert.deepEqual(JSON.parse(calls[2].options.body), {
    addLicenses: [{ skuId: 'sku', disabledPlans: [] }],
    removeLicenses: ['old'],
  });
  await setManager('1', null);
  assert.equal(calls[3].options.method, 'DELETE');
  assert.deepEqual(userRoles({ department: 'IT; Board', jobTitle: 'Member' }), [
    { department: 'IT', role: 'Member' },
    { department: 'Board', role: 'Member' },
  ]);
  assert.equal(groupKind({ groupTypes: ['Unified'], mailEnabled: true, securityEnabled: false }), 'Microsoft 365');
});

test('department roles retain their positions when a role is empty', () => {
  assert.deepEqual(userRoles({ department: 'IT, Board', jobTitle: ', Chair' }), [
    { department: 'IT', role: '' },
    { department: 'Board', role: 'Chair' },
  ]);
});

test('Exchange sends cmdlets, follows pages and reports errors', async () => {
  const calls = [];
  globalThis.fetch = async (url, options) => {
    calls.push({ url, options });
    return json(
      calls.length === 1 ? { value: [1], '@odata.nextLink': 'https://outlook.office365.com/next' } : { value: [2] },
    );
  };
  assert.deepEqual(await exo('Get-Mailbox', { ResultSize: 'Unlimited' }), [1, 2]);
  assert.equal(calls[1].url, '/exo/next');
  assert.equal(calls[0].options.headers['X-AnchorMailbox'], 'UPN:admin@example.com');
  assert.equal(calls[0].options.headers['X-Portal'], '1');
  assert.deepEqual(JSON.parse(calls[0].options.body).CmdletInput, {
    CmdletName: 'Get-Mailbox',
    Parameters: { ResultSize: 'Unlimited' },
  });
  globalThis.fetch = async () => json({ error: { details: [{ message: 'Denied' }] } }, 403);
  await assert.rejects(exo('Get-Mailbox'), /Get-Mailbox: Denied/);
});

test('mailbox helpers construct parameters', async () => {
  const commands = [];
  globalThis.fetch = async (_url, options) => {
    commands.push(JSON.parse(options.body).CmdletInput);
    return json({ value: [] });
  };
  await createSharedMailbox('Room', 'room', 'room@example.com', 'Room');
  await setForwarding('room', 'alice@example.com');
  assert.deepEqual(commands[0].Parameters, {
    Room: true,
    Name: 'Room',
    DisplayName: 'Room',
    Alias: 'room',
    PrimarySmtpAddress: 'room@example.com',
  });
  assert.equal(commands[1].Parameters.ForwardingSmtpAddress, 'smtp:alice@example.com');
});

test('inventory reports success and errors independently', async () => {
  globalThis.fetch = async (url) =>
    url.includes('/domains') ? json({ error: { message: 'Denied' } }, 403) : json({ value: [{ id: 1 }, { id: 2 }] });
  const updates = [];
  await runInventory(['organization', 'domains'], (key, result) => updates.push({ key, ...result }), 2);
  assert.equal(updates.find((x) => x.key === 'organization' && x.status === 'done').count, 2);
  assert.equal(updates.find((x) => x.key === 'domains' && x.status === 'error').error, 'Denied');
  assert.equal(updates.filter((x) => x.status === 'pending').length, 2);
});

test('CSV escapes values and neutralizes spreadsheet formulas', () => {
  assert.equal(
    toCsv([
      { name: 'A, B', value: '=1+1' },
      { name: '"Alice"', extra: null },
    ]),
    'name,value,extra\n"A, B",\'=1+1,\n"""Alice""",,',
  );
  assert.equal(formatBytes(1536), '1.5 KB');
  assert.equal(formatBytes(0), '0 B');
});
