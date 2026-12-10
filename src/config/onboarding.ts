import defaults from '../../defaults/onboarding.json' with { type: 'json' };
import { departmentKey } from './ranking';
import {
  addGroupMember,
  assignLicenses,
  createUser,
  GraphError,
  sendWelcomeMail,
  setManager,
  type Group,
  type User,
} from '../api/graph';
import { errMsg, toCsv } from '../utils/format';

/**
 * Account creation rules taken over from the Power Automate flow "Automatische Accounterstellung"
 * (aad/Microsoft.Flow): alias from the name, General group, then groups by role (Rolle) and location (Vertretung).
 */

export interface RoleRule {
  /** Groups every member of this role joins. */
  groups?: string[];
  /** Also join the location's default groups from `locations` at the top level. */
  locationGroups?: boolean;
  /** Extra groups per location, added on top of the defaults. */
  locations?: Record<string, string[]>;
}
export interface OnboardingConfig {
  domain: string;
  usageLocation: string;
  /** Mailbox the welcome email is sent from; empty sends from the signed-in admin. */
  welcomeSender?: string;
  /** Group name → object id, or a display name that is looked up in the tenant. */
  groups: Record<string, string>;
  baseGroups: string[];
  locations: Record<string, string[]>;
  roles: Record<string, RoleRule>;
}

export let onboarding: OnboardingConfig =
  import.meta.env?.VITE_HOSTED_BUILD === '1'
    ? { domain: '', usageLocation: '', groups: {}, baseGroups: [], locations: {}, roles: {} }
    : defaults;

const isRecord = (value: unknown): value is Record<string, unknown> =>
  !!value && typeof value === 'object' && !Array.isArray(value);
const strings = (value: unknown) => Array.isArray(value) && value.every((item) => typeof item === 'string');
const lists = (value: unknown) => isRecord(value) && Object.values(value).every(strings);

export function configureOnboarding(value: unknown) {
  const config = value as Partial<OnboardingConfig> | null;
  if (
    !config ||
    typeof config.domain !== 'string' ||
    typeof config.usageLocation !== 'string' ||
    (config.welcomeSender !== undefined && typeof config.welcomeSender !== 'string') ||
    !isRecord(config.groups) ||
    !Object.values(config.groups).every((group) => typeof group === 'string') ||
    !strings(config.baseGroups) ||
    !lists(config.locations) ||
    !isRecord(config.roles) ||
    !Object.values(config.roles).every(
      (role) =>
        isRecord(role) &&
        (role.groups === undefined || strings(role.groups)) &&
        (role.locations === undefined || lists(role.locations)) &&
        (role.locationGroups === undefined || typeof role.locationGroups === 'boolean'),
    )
  )
    throw new Error('Invalid user_data/onboarding.json');
  onboarding = config as OnboardingConfig;
}

// Uniform integer in [0, max) without modulo bias: mask to the next power of two and reject draws >= max.
function randomInt(max: number): number {
  const mask = 2 ** Math.ceil(Math.log2(max)) - 1;
  const buf = new Uint32Array(1);
  do crypto.getRandomValues(buf);
  while ((buf[0] & mask) >= max);
  return buf[0] & mask;
}

export function generatePassword(len = 16): string {
  const sets = ['ABCDEFGHJKLMNPQRSTUVWXYZ', 'abcdefghijkmnopqrstuvwxyz', '23456789', '!#$%&*+-?@'];
  const all = sets.join('');
  const chars = Array.from({ length: len }, (_, i) => {
    const set = i < sets.length ? sets[i] : all;
    return set[randomInt(set.length)];
  });
  for (let i = len - 1; i > 0; i--) {
    const j = randomInt(i + 1);
    [chars[i], chars[j]] = [chars[j], chars[i]];
  }
  // A leading + - @ would be prefixed with ' by the CSV export, so the exported password would be wrong.
  return /^[+\-@]/.test(chars[0]) ? generatePassword(len) : chars.join('');
}

const aliasPart = (s: string) =>
  s
    .trim()
    .toLowerCase()
    .replace(/ä/g, 'ae')
    .replace(/ö/g, 'oe')
    .replace(/ü/g, 'ue')
    .replace(/ß/g, 'ss')
    .normalize('NFKD')
    .replace(/[̀-ͯ]/g, '')
    .replace(/\s+/g, '-')
    .replace(/[^a-z0-9-]/g, '');

/** "Jörg Peter" + "Müller" → "joerg-peter.mueller", as the flow builds the mail prefix. */
export const mailAlias = (givenName: string, surname: string) => `${aliasPart(givenName)}.${aliasPart(surname)}`;

const findKey = (record: Record<string, unknown>, name: string) =>
  Object.keys(record).find((k) => departmentKey(k) === departmentKey(name));

export const onboardingRoles = (config = onboarding) => Object.keys(config.roles);
export const onboardingLocations = (config = onboarding) => Object.keys(config.locations);

/** Group names for a role and location; `error` when the role or a needed location is unknown. */
export function onboardingGroups(role: string, location: string, config = onboarding) {
  const roleKey = findKey(config.roles, role);
  if (!roleKey) return { groups: [...config.baseGroups], error: `Unknown role "${role}"` };
  const rule = config.roles[roleKey];
  const locationKey = findKey(config.locations, location);
  const needsLocation = rule.locationGroups || !!rule.locations;
  if (needsLocation && !locationKey)
    return {
      role: roleKey,
      groups: [...config.baseGroups, ...(rule.groups ?? [])],
      error: location.trim() ? `Unknown location "${location}"` : `${roleKey} needs a location (Vertretung)`,
    };
  const groups = [
    ...config.baseGroups,
    ...(rule.groups ?? []),
    ...(rule.locationGroups && locationKey ? config.locations[locationKey] : []),
    ...(locationKey ? (rule.locations?.[locationKey] ?? []) : []),
  ];
  return { role: roleKey, location: locationKey, groups: [...new Set(groups)] };
}

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/** Maps group names to ids; names that are not ids are looked up by display name. Dynamic groups are skipped. */
export function resolveGroups(
  names: string[],
  tenantGroups: Pick<Group, 'id' | 'displayName' | 'membershipRule'>[],
  config = onboarding,
) {
  const ids: { name: string; id: string }[] = [];
  const warnings: string[] = [];
  for (const name of names) {
    const ref = config.groups[name] ?? name;
    if (GUID.test(ref)) {
      ids.push({ name, id: ref });
      continue;
    }
    const found = tenantGroups.filter((g) => g.displayName.toLowerCase() === ref.toLowerCase());
    if (found.length !== 1) warnings.push(`Group "${ref}" ${found.length ? 'is not unique' : 'was not found'}`);
    else if (found[0].membershipRule) warnings.push(`Group "${ref}" has dynamic membership and fills itself`);
    else ids.push({ name, id: found[0].id });
  }
  return { ids, warnings };
}

// ---------- CSV import ----------

/** Splits CSV text into rows; detects ";" (German Excel) or "," and handles quotes and a BOM. */
export function parseCsv(text: string): string[][] {
  text = text.replace(/^﻿/, '');
  const firstLine = text.split(/\r?\n/, 1)[0] ?? '';
  const sep = (firstLine.match(/;/g)?.length ?? 0) > (firstLine.match(/,/g)?.length ?? 0) ? ';' : ',';
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = '';
  let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) {
      if (c === '"' && text[i + 1] === '"') ((cell += '"'), i++);
      else if (c === '"') quoted = false;
      else cell += c;
    } else if (c === '"') quoted = true;
    else if (c === sep) (row.push(cell), (cell = ''));
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      (row.push(cell), rows.push(row), (row = []), (cell = ''));
    } else cell += c;
  }
  if (cell || row.length) (row.push(cell), rows.push(row));
  return rows.filter((r) => r.some((x) => x.trim()));
}

export interface ImportRow {
  line: number;
  givenName: string;
  surname: string;
  role: string;
  location: string;
  position: string;
  email: string;
}

const COLUMNS: [keyof Omit<ImportRow, 'line'>, RegExp][] = [
  ['givenName', /vorname|firstname|givenname/],
  ['surname', /nachname|familienname|lastname|surname/],
  ['role', /rolle|role|abteilung|department/],
  ['location', /vertretung|standort|location/],
  ['position', /position|jobtitle|funktion/],
  ['email', /mail/],
];

const csvColumns = ['Vorname', 'Nachname', 'Rolle', 'Vertretung', 'Position', 'E-Mail'];

export function onboardingCsvTemplate() {
  const role = onboardingRoles()[0] ?? '';
  const location = onboardingLocations()[0] ?? '';
  const values = ['Max', 'Mustermann', role, location, '', 'max.mustermann@example.org'];
  return toCsv([Object.fromEntries(csvColumns.map((column, i) => [column, values[i]]))], ';') + '\n';
}

/**
 * Reads rows by header name, so a Microsoft Forms export saved as CSV works too. When several headers match
 * (Forms puts the respondent's "E-Mail" before the questions), the last one wins.
 */
export function readImportRows(text: string): ImportRow[] {
  const [header, ...rows] = parseCsv(text);
  if (!header) throw new Error('The file is empty.');
  const keys = header.map(departmentKey);
  const index = Object.fromEntries(
    COLUMNS.map(([field, pattern]) => [field, keys.reduce((found, h, i) => (pattern.test(h) ? i : found), -1)]),
  ) as Record<keyof Omit<ImportRow, 'line'>, number>;
  const missing = (['givenName', 'surname', 'role'] as const).filter((f) => index[f] < 0);
  if (missing.length) throw new Error(`Missing columns: ${missing.join(', ')}. Expected: ${csvColumns.join(';')}`);
  return rows.map((r, i) => ({
    line: i + 2,
    ...(Object.fromEntries(COLUMNS.map(([field]) => [field, (r[index[field]] ?? '').trim()])) as Omit<
      ImportRow,
      'line'
    >),
  }));
}

export interface PlannedUser extends ImportRow {
  displayName: string;
  alias: string;
  upn: string;
  groups: string[];
  errors: string[];
}

/** Checks each row like the flow does (known role, no existing account) and also catches duplicates within the file. */
export function planImport(
  rows: ImportRow[],
  users: Pick<User, 'userPrincipalName' | 'mail'>[],
  domain = onboarding.domain,
  config = onboarding,
): PlannedUser[] {
  const taken = new Set(users.flatMap((u) => [u.userPrincipalName, u.mail ?? ''].map((x) => x.toLowerCase())));
  const seen = new Set<string>();
  return rows.map((row) => {
    const alias = mailAlias(row.givenName, row.surname);
    const upn = `${alias}@${domain}`;
    const { role, location, groups, error } = onboardingGroups(row.role, row.location, config);
    const errors = [
      ...(!aliasPart(row.givenName) || !aliasPart(row.surname) ? ['First and last name are required'] : []),
      ...(error ? [error] : []),
      ...(row.email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(row.email) ? [`Invalid email "${row.email}"`] : []),
      ...(taken.has(upn.toLowerCase()) ? [`${upn} already exists`] : []),
      ...(seen.has(upn.toLowerCase()) ? [`${upn} appears twice in the file`] : []),
    ];
    seen.add(upn.toLowerCase());
    return {
      ...row,
      role: role ?? row.role,
      location: location ?? row.location,
      displayName: `${row.givenName} ${row.surname}`.trim(),
      alias,
      upn,
      groups,
      errors,
    };
  });
}

// ---------- Pipeline ----------

export interface OnboardInput {
  givenName: string;
  surname: string;
  displayName: string;
  alias: string;
  upn: string;
  /** Rolle; stored as department like the flow does. */
  role: string;
  /** Vertretung; stored as office location. */
  location: string;
  /** Position; stored as job title. */
  position: string;
  email: string;
}

export interface OnboardOptions {
  groupIds: { name: string; id: string }[];
  licenses?: string[];
  managerId?: string;
  sendWelcome?: boolean;
  usageLocation?: string;
  extra?: Record<string, unknown>;
  /** Wait before retrying a group add while the new user is not yet visible to Graph. */
  retryDelay?: number;
}

/** Creates the account and runs the follow-up steps; later steps still run when one fails. */
export async function onboardUser(input: OnboardInput, opts: OnboardOptions) {
  const password = generatePassword();
  const created = await createUser({
    accountEnabled: true,
    displayName: input.displayName,
    givenName: input.givenName || null,
    surname: input.surname || null,
    mailNickname: input.alias,
    userPrincipalName: input.upn,
    department: input.role || null,
    jobTitle: input.position || null,
    officeLocation: input.location || null,
    usageLocation: opts.usageLocation ?? onboarding.usageLocation,
    otherMails: input.email ? [input.email] : [],
    passwordProfile: { password, forceChangePasswordNextSignIn: true },
    ...opts.extra,
  });
  const failures: string[] = [];
  const step = async (label: string, fn: () => Promise<unknown>) => {
    try {
      await fn();
    } catch (e) {
      failures.push(`${label}: ${errMsg(e)}`);
    }
  };
  for (const group of opts.groupIds)
    await step(`Group ${group.name}`, async () => {
      // A user created a moment ago can briefly be missing from the directory replica that serves the add.
      for (let attempt = 0; ; attempt++) {
        try {
          return await addGroupMember(group.id, created.id);
        } catch (e) {
          if (!(e instanceof GraphError && e.status === 404) || attempt >= 2) throw e;
          await new Promise((r) => setTimeout(r, opts.retryDelay ?? 2000));
        }
      }
    });
  if (opts.licenses?.length) await step('Licenses', () => assignLicenses(created.id, opts.licenses!, []));
  if (opts.managerId) await step('Manager', () => setManager(created.id, opts.managerId!));
  if (opts.sendWelcome && input.email)
    await step('Welcome email', () =>
      sendWelcomeMail(input.email, input.givenName || input.displayName, input.upn, password, onboarding.welcomeSender),
    );
  return { id: created.id, upn: input.upn, password, failures };
}
