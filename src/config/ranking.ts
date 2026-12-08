import defaults from '../../defaults/ranking.json' with { type: 'json' };
import { userDepartments, userRoles, type User, type UserRole } from '../api/graph';
import { portalRequest, savePortalFile } from './portalClient';

import {
  departmentRule,
  entry,
  parentChain,
  same,
  validateRanking,
  wouldCycle,
  type DepartmentRule,
  type Rank,
  type RankingConfig,
} from './rankingRules';

export { departmentRule, parentChain, validateRanking, wouldCycle };
export type { DepartmentRule, Rank, RankingConfig };

type Person = Pick<User, 'id' | 'userPrincipalName'>;
const key = 'asta.ranking';
const matches = (ref: string | undefined, user: Person | undefined) =>
  !!ref?.trim() && !!user && (user.id === ref.trim() || same(user.userPrincipalName, ref));

const bundled: RankingConfig =
  import.meta.env?.VITE_HOSTED_BUILD === '1'
    ? { roles: { director: 'Director', assistant: 'Assistant', member: 'Member' }, departments: {} }
    : (defaults as RankingConfig);
const bundledValid: boolean = validateRanking(bundled);
if (!bundledValid)
  console.error('defaults/ranking.json is invalid (check manager, functionAccount and parent loops); ignoring it.');
export const defaultRanking: RankingConfig = bundledValid ? bundled : { roles: bundled.roles, departments: {} };

export function cacheRanking(value: unknown): RankingConfig {
  if (!validateRanking(value)) throw new Error('Invalid user_data/ranking.json');
  localStorage.setItem(key, JSON.stringify(value));
  return value;
}

/** Last configuration seen, so the page renders before the file has been fetched. */
export function loadRanking(): RankingConfig {
  try {
    const value: unknown = JSON.parse(localStorage.getItem(key) ?? 'null');
    return validateRanking(value) ? value : defaultRanking;
  } catch {
    return defaultRanking;
  }
}

/** Reads the shared ranking file, when the portal server is available. */
export async function fetchRanking(): Promise<RankingConfig | undefined> {
  try {
    const res = await portalRequest('/api/ranking');
    return res.ok ? cacheRanking(await res.json()) : undefined;
  } catch {
    return undefined;
  }
}

/** Saves to this browser and to the shared ranking file. */
export async function saveRanking(config: RankingConfig): Promise<boolean> {
  localStorage.setItem(key, JSON.stringify(config));
  return savePortalFile('/api/ranking', config);
}

/**
 * Combines `sources` into `target`: the target keeps its own rule values and takes missing ones from the
 * sources in order, ranks are merged, and departments that reported to a source report to the target.
 */
export function mergeDepartments(config: RankingConfig, sources: string[], target: string): RankingConfig {
  const names = [target, ...sources];
  const involved = (name: string) => names.some((n) => same(n, name));
  const rules = names.flatMap((n) => Object.entries(config.departments).filter(([key]) => same(key, n)));
  const merged = Object.assign({}, ...[...rules].reverse().map(([, rule]) => rule)) as DepartmentRule | undefined;
  const departments = Object.fromEntries(
    Object.entries(config.departments)
      .filter(([name]) => !involved(name))
      .map(([name, rule]) => [name, rule.parent && involved(rule.parent) ? { ...rule, parent: target } : rule]),
  );
  if (rules.length && merged) {
    const { parent, ...rest } = merged;
    const next = { ...config, departments: { ...departments, [target]: rest } };
    // The merged department cannot report to itself or to one of its own sub-departments.
    departments[target] = parent && !involved(parent) && !wouldCycle(next, target, parent) ? { ...rest, parent } : rest;
  }
  const ranks = Object.entries(config.assignments ?? {});
  return {
    ...config,
    departments,
    assignments: {
      ...Object.fromEntries(ranks.filter(([name]) => !involved(name))),
      ...(ranks.some(([name]) => involved(name)) && {
        [target]: Object.assign(
          {},
          ...names.flatMap((n) => ranks.filter(([key]) => same(key, n)).map(([, value]) => value)).reverse(),
        ),
      }),
    },
  };
}

export const renameDepartment = (config: RankingConfig, from: string, to: string) =>
  mergeDepartments(config, [from], to);

/** Deletes a department's rule and ranks; its sub-departments move up to its own parent. */
export function removeDepartment(config: RankingConfig, department: string): RankingConfig {
  const parent = departmentRule(config, department).parent;
  const reparent = ({ parent: _old, ...rule }: DepartmentRule): DepartmentRule => (parent ? { ...rule, parent } : rule);
  const departments = Object.fromEntries(
    Object.entries(config.departments)
      .filter(([name]) => !same(name, department))
      .map(([name, rule]) => [name, rule.parent && same(rule.parent, department) ? reparent(rule) : rule]),
  );
  const assignments = Object.fromEntries(
    Object.entries(config.assignments ?? {}).filter(([n]) => !same(n, department)),
  );
  return { ...config, departments, assignments };
}

/** Key that ignores case, spacing, punctuation and umlaut spelling, e.g. "Öffentlichkeits-Arbeit" = "oeffentlichkeitsarbeit". */
export const departmentKey = (name: string) =>
  name
    .toLowerCase()
    .replace(/ä/g, 'ae')
    .replace(/ö/g, 'oe')
    .replace(/ü/g, 'ue')
    .replace(/ß/g, 'ss')
    .normalize('NFKD')
    .replace(/[^a-z0-9]/g, '');

/** Groups of department names that are probably the same department written differently. */
export function similarDepartments(names: string[]): string[][] {
  const groups = new Map<string, string[]>();
  names.forEach((name) => groups.set(departmentKey(name), [...(groups.get(departmentKey(name)) ?? []), name]));
  return [...groups.values()].filter((group) => group.length > 1);
}

export function hierarchyRank(
  config: RankingConfig,
  department: string,
  user: Person | string | undefined,
  title: string,
): Rank {
  const person = typeof user === 'string' ? { id: user, userPrincipalName: '' } : user;
  const rule = entry(config.departments, department);
  if (matches(rule?.director, person)) return 'director';
  if (matches(rule?.assistant, person)) return 'assistant';
  const saved = entry(config.assignments, department);
  const normalized = title.trim().toLowerCase();
  const rank = ((person && saved?.[person.id]) ??
    Object.entries(config.roles).find(([, name]) => name.trim().toLowerCase() === normalized)?.[0] ??
    'member') as Rank;
  // A configured leader replaces anyone else holding that rank.
  return (rank === 'director' && rule?.director) || (rank === 'assistant' && rule?.assistant) ? 'member' : rank;
}

/** Users holding `rank` in `department`; configured leaders count even without the department attribute. */
export function rankHolders(users: User[], config: RankingConfig, department: string, rank: Rank) {
  const rule = entry(config.departments, department);
  const leader = rank === 'director' ? rule?.director : rank === 'assistant' ? rule?.assistant : undefined;
  if (leader) return users.filter((u) => matches(leader, u));
  return users.filter((u) =>
    userRoles(u).some((r) => same(r.department, department) && hierarchyRank(config, r.department, u, r.role) === rank),
  );
}

/**
 * The department a user is the configured director (or else assistant) of. When they lead several, the
 * highest one wins: placing them by a lower one would make them report to someone who reports to them.
 */
const ledDepartment = (config: RankingConfig, user: Person | undefined) =>
  (['director', 'assistant'] as const)
    .map(
      (rank) =>
        Object.entries(config.departments)
          .filter(([, rule]) => matches(rule[rank], user))
          .map(([name]) => name)
          .sort((a, b) => parentChain(config, a).length - parentChain(config, b).length)[0],
    )
    .find(Boolean);

export function suggestManager(
  assignments: UserRole[],
  users: User[],
  config: RankingConfig,
  subjectId?: string,
): { id?: string; message: string } {
  const subject = users.find((u) => u.id === subjectId) ?? subjectId;
  // Leaders are placed by the department they lead, before their other memberships.
  const led = ledDepartment(config, typeof subject === 'string' ? undefined : subject);
  const assignment = led ? { department: led, role: '' } : assignments.find((a) => a.department.trim());
  if (!assignment) return { message: 'Add a department to suggest a manager.' };
  const department = assignment.department.trim();
  const rule = departmentRule(config, department);
  const role = hierarchyRank(config, department, subject, assignment.role);
  let candidates: User[] = [];
  let source = department;
  if (rule.manager === 'function') {
    candidates = users.filter(
      (u) =>
        u.id === rule.functionAccount ||
        u.userPrincipalName.toLowerCase() === rule.functionAccount?.trim().toLowerCase(),
    );
  } else {
    // Members and the assistant report to the director. Only when the department has no director do members
    // report to the assistant; after that, the director of each department above until one is found.
    const levels: [string, Rank][] = [
      ...(role !== 'director' ? [[department, 'director'] as [string, Rank]] : []),
      ...(role === 'member' ? [[department, 'assistant'] as [string, Rank]] : []),
      ...parentChain(config, department).map((d) => [d, 'director'] as [string, Rank]),
    ];
    for (const [level, rank] of levels) {
      candidates = rankHolders(users, config, level, rank).filter((u) => u.id !== subjectId);
      source = level;
      if (candidates.length) break;
    }
    if (role === 'director' && !candidates.length)
      return {
        message: rule.parent
          ? `No director found in the departments above ${department}; choose a manager manually.`
          : `${department} has no parent department, so its director is at the top; choose a manager manually.`,
      };
  }
  if (candidates.length !== 1)
    return {
      message: `Could not uniquely identify a manager for ${source}; found ${candidates.length} candidates.`,
    };
  if (candidates[0].id === subjectId)
    return { message: 'The selected manager is the user; choose a manager manually.' };
  return {
    id: candidates[0].id,
    message: `Suggested manager: ${candidates[0].displayName} (${source}).`,
  };
}

/** Every user whose Microsoft manager differs from the one the hierarchy resolves to. */
export function planManagerSync(users: User[], config: RankingConfig) {
  const changes: { user: User; managerId: string }[] = [];
  let unresolved = 0;
  for (const user of users) {
    const roles = userRoles(user);
    if (!roles.length && !ledDepartment(config, user)) continue;
    const { id } = suggestManager(roles, users, config, user.id);
    if (!id) unresolved++;
    else if (id !== user.manager?.id) changes.push({ user, managerId: id });
  }
  // Never write a manager that leads back to the user: Microsoft counts reports through the loop endlessly.
  const managerOf = new Map(users.map((u) => [u.id, u.manager?.id]));
  changes.forEach((c) => managerOf.set(c.user.id, c.managerId));
  const loops = (start: string) => {
    const seen = new Set<string>();
    for (let id = managerOf.get(start); id; id = managerOf.get(id)) {
      if (id === start) return true;
      if (seen.has(id)) return false;
      seen.add(id);
    }
    return false;
  };
  const safe = changes.filter((c) => !loops(c.user.id));
  return { changes: safe, unresolved: unresolved + changes.length - safe.length };
}

/** People who belong in a department's team: its members plus its configured leaders. */
export function departmentPeople(users: User[], config: RankingConfig, department: string): User[] {
  const people = users.filter((u) => userDepartments(u).some((d) => same(d, department)));
  for (const rank of ['director', 'assistant'] as const)
    for (const u of rankHolders(users, config, department, rank)) if (!people.includes(u)) people.push(u);
  return people;
}

/**
 * Changes that make a team's members match its department. Owners are never removed, and members that
 * are not users of this tenant (guests outside the list, nested groups, devices) are left alone.
 */
export function planTeamSync(
  users: User[],
  config: RankingConfig,
  department: string,
  members: { id: string; displayName?: string; '@odata.type'?: string }[],
  owners: { id: string }[],
) {
  const wanted = departmentPeople(users, config, department);
  const current = new Set(members.map((m) => m.id));
  const known = new Set(users.map((u) => u.id));
  const keep = new Set([...wanted.map((u) => u.id), ...owners.map((o) => o.id)]);
  return {
    add: wanted.filter((u) => !current.has(u.id)),
    remove: members.filter((m) => known.has(m.id) && !keep.has(m.id)),
  };
}
