import { departmentKey } from './ranking';
import { mailAlias, onboarding, parseCsv } from './onboarding';
import {
  assignLicenses,
  deleteUser,
  listUserGroups,
  removeGroupMember,
  revokeSessions,
  setManager,
  updateUser,
  userDepartments,
  type Group,
  type User,
} from '../api/graph';
import { removeDistributionGroupMember } from '../api/exchange';
import { errMsg } from '../utils/format';
import { addInactiveMailbox } from './inactiveMail';

/**
 * Offboarding: a department uploads its current member list, everyone else loses the department, and
 * people who are then in no department at all leave the AStA (sign-in blocked, licenses and groups removed).
 */

export interface MemberRow {
  line: number;
  email: string;
  givenName: string;
  surname: string;
  name: string;
}

const COLUMNS: [keyof Omit<MemberRow, 'line'>, RegExp][] = [
  ['email', /mail|upn|benutzername|username|account|login/],
  ['givenName', /vorname|firstname|givenname/],
  ['surname', /nachname|familienname|lastname|surname/],
  ['name', /^(name|anzeigename|displayname|vollstaendigername|fullname)$/],
];

export const MEMBER_CSV_TEMPLATE =
  'Vorname;Nachname;E-Mail\nMax;Mustermann;max.mustermann@asta.hs-heilbronn.de\nErika;Musterfrau;erika.musterfrau@stud.hs-heilbronn.de\n';

const EMAIL = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

/**
 * Reads the current member list by header name (E-Mail/UPN, Vorname, Nachname or Name). A plain list of
 * addresses without a header works too.
 */
export function readMemberRows(text: string): MemberRow[] {
  const rows = parseCsv(text);
  if (!rows.length) throw new Error('The file is empty.');
  const keys = rows[0].map((h) => departmentKey(h).replace(/[^a-z]/g, ''));
  const index = Object.fromEntries(
    COLUMNS.map(([field, pattern]) => [field, keys.reduce((found, h, i) => (pattern.test(h) ? i : found), -1)]),
  ) as Record<keyof Omit<MemberRow, 'line'>, number>;
  const hasHeader = Object.values(index).some((i) => i >= 0);
  if (!hasHeader) {
    if (!rows.every((r) => EMAIL.test(r[0]?.trim() ?? '')))
      throw new Error(`Add a header row. Expected for example: ${MEMBER_CSV_TEMPLATE.split('\n')[0]}`);
    return rows.map((r, i) => ({ line: i + 1, email: r[0].trim(), givenName: '', surname: '', name: '' }));
  }
  if (index.email < 0 && index.name < 0 && (index.givenName < 0 || index.surname < 0))
    throw new Error('Needs an E-Mail column, a Name column, or Vorname and Nachname columns.');
  return rows.slice(1).map((r, i) => ({
    line: i + 2,
    ...(Object.fromEntries(COLUMNS.map(([field]) => [field, (r[index[field]] ?? '').trim()])) as Omit<
      MemberRow,
      'line'
    >),
  }));
}

export type Person = Pick<User, 'id' | 'displayName' | 'userPrincipalName' | 'mail' | 'otherMails' | 'department'>;

export interface MemberMatch {
  row: MemberRow;
  label: string;
  user?: Person;
  /** Why the row did not match exactly one account. */
  problem?: string;
}

const norm = (s?: string | null) => departmentKey(s ?? '');

/** Finds the account for each row: by address (UPN, mail, student address), then vorname.nachname, then name. */
export function matchMembers(rows: MemberRow[], users: Person[], domain = onboarding.domain): MemberMatch[] {
  return rows.map((row) => {
    const name = row.name || `${row.givenName} ${row.surname}`.trim();
    const label = row.email || name || `Line ${row.line}`;
    const one = (found: Person[], what: string): MemberMatch | undefined =>
      found.length === 1
        ? { row, label, user: found[0] }
        : found.length > 1
          ? { row, label, problem: `${found.length} accounts match this ${what}` }
          : undefined;
    const email = row.email.toLowerCase();
    if (email) {
      const hit = one(
        users.filter((u) =>
          [u.userPrincipalName, u.mail ?? '', ...(u.otherMails ?? [])].some((a) => a.toLowerCase() === email),
        ),
        'address',
      );
      if (hit) return hit;
    }
    const [given, sur] =
      row.givenName && row.surname
        ? [row.givenName, row.surname]
        : name.includes(' ')
          ? [name.slice(0, name.lastIndexOf(' ')), name.slice(name.lastIndexOf(' ') + 1)]
          : ['', ''];
    if (given && sur) {
      const upn = `${mailAlias(given, sur)}@${domain}`.toLowerCase();
      const hit = one(
        users.filter((u) => u.userPrincipalName.toLowerCase() === upn),
        'name',
      );
      if (hit) return hit;
    }
    if (name) {
      const hit = one(
        users.filter((u) => norm(u.displayName) === norm(name)),
        'name',
      );
      if (hit) return hit;
    }
    return { row, label, problem: 'No account found' };
  });
}

export interface DepartmentSyncPlan<U extends Person = Person> {
  /** In the list and in the department. */
  keep: U[];
  /** In the list but not yet in the department. */
  add: U[];
  /** In the department but not in the list, with the departments they keep. */
  remove: { user: U; remaining: string[] }[];
  /** Rows without exactly one account. */
  unmatched: MemberMatch[];
}

const inDepartment = (u: Person, department: string) =>
  userDepartments(u).some((d) => departmentKey(d) === departmentKey(department));

/** Compares the uploaded list with the department; people without any remaining department are offboarded. */
export function planDepartmentSync<U extends Person>(
  department: string,
  matches: MemberMatch[],
  users: U[],
): DepartmentSyncPlan<U> {
  const listed = new Set(matches.flatMap((m) => (m.user ? [m.user.id] : [])));
  const members = users.filter((u) => inDepartment(u, department));
  return {
    keep: members.filter((u) => listed.has(u.id)),
    add: users.filter((u) => listed.has(u.id) && !inDepartment(u, department)),
    remove: members
      .filter((u) => !listed.has(u.id))
      .map((user) => ({
        user,
        remaining: userDepartments(user).filter((d) => departmentKey(d) !== departmentKey(department)),
      })),
    unmatched: matches.filter((m) => !m.user),
  };
}

// ---------- Pipeline ----------

export interface OffboardOptions {
  blockSignIn: boolean;
  revokeSessions: boolean;
  removeGroups: boolean;
  removeLicenses: boolean;
  rejectMail: boolean;
  removeManager: boolean;
  clearDepartment: boolean;
  /** Soft delete; the account can be restored for 30 days. Skips the other steps. */
  deleteAccount: boolean;
}

export const defaultOffboardOptions: OffboardOptions = {
  blockSignIn: true,
  revokeSessions: true,
  removeGroups: true,
  removeLicenses: true,
  rejectMail: true,
  removeManager: true,
  clearDepartment: true,
  deleteAccount: false,
};

export const OFFBOARD_STEPS: [keyof OffboardOptions, string][] = [
  ['blockSignIn', 'Block sign-in'],
  ['revokeSessions', 'Sign out of all sessions'],
  ['removeGroups', 'Remove from all groups and Teams'],
  ['removeLicenses', 'Remove all licenses (the mailbox is deleted after 30 days)'],
  ['rejectMail', 'When keeping licenses: reject new mail with the inactive account message and clear forwarding'],
  ['removeManager', 'Remove the manager'],
  ['clearDepartment', 'Clear department and job title'],
  ['deleteAccount', 'Delete the account (restorable for 30 days)'],
];

type Offboardee = Pick<User, 'id' | 'assignedLicenses'> & Partial<Pick<User, 'userPrincipalName'>>;
type MemberGroup = Pick<Group, 'id' | 'groupTypes' | 'membershipRule' | 'mailEnabled'>;

/** Distribution lists and mail-enabled security groups can only be changed in Exchange Online. */
export const isExchangeGroup = (g: MemberGroup) => g.mailEnabled && !g.groupTypes?.includes('Unified');

/** Removes a user from a group through Graph, or through Exchange for mail-enabled groups. */
export function leaveGroup(group: MemberGroup, user: Pick<Offboardee, 'id' | 'userPrincipalName'>) {
  return isExchangeGroup(group)
    ? removeDistributionGroupMember(group.id, user.userPrincipalName ?? user.id)
    : removeGroupMember(group.id, user.id);
}

/** Runs the selected steps; later steps still run when one fails. Returns what failed. */
export async function offboardUser(user: Offboardee, opts: OffboardOptions): Promise<string[]> {
  const failures: string[] = [];
  const step = async (label: string, fn: () => Promise<unknown>) => {
    try {
      await fn();
    } catch (e) {
      failures.push(`${label}: ${errMsg(e)}`);
    }
  };
  if (opts.deleteAccount) {
    await step('Delete', () => deleteUser(user.id));
    return failures;
  }
  if (opts.blockSignIn) await step('Block sign-in', () => updateUser(user.id, { accountEnabled: false }));
  if (opts.revokeSessions) await step('Sign out', () => revokeSessions(user.id));
  if (opts.rejectMail && !opts.removeLicenses) await step('Inactive account mail rule', () => addInactiveMailbox(user));
  if (opts.clearDepartment) await step('Department', () => updateUser(user.id, { department: null, jobTitle: null }));
  if (opts.removeManager)
    await step('Manager', async () => {
      try {
        await setManager(user.id, null);
      } catch (e) {
        // No manager set is fine.
        if (!/404|not found|does not exist/i.test(errMsg(e))) throw e;
      }
    });
  if (opts.removeGroups)
    await step('Groups', async () => {
      const groups = await listUserGroups(user.id);
      // Dynamic groups drop the user by themselves.
      for (const g of groups.filter((x) => !x.membershipRule))
        await step(`Group ${g.displayName}`, () => leaveGroup(g, user));
    });
  const skus = (user.assignedLicenses ?? []).map((l) => l.skuId);
  if (opts.removeLicenses && skus.length) await step('Licenses', () => assignLicenses(user.id, [], skus));
  return failures;
}
