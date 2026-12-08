export type Rank = 'director' | 'assistant' | 'member';
export interface DepartmentRule {
  manager: 'director' | 'function';
  functionAccount?: string;
  /** Department this one reports to; its director becomes the manager of this department's director. */
  parent?: string;
  /** Leader by UPN or user id; when set, only this person is the director (or assistant). */
  director?: string;
  assistant?: string;
  /** Teams team (Microsoft 365 group id) whose members follow this department; `teamName` is for readers. */
  team?: string;
  teamName?: string;
}
export interface RankingConfig {
  roles: { director: string; assistant: string; member: string };
  departments: Record<string, DepartmentRule>;
  assignments?: Record<string, Record<string, Rank>>;
  extraDepartments?: string[];
}

export const same = (a: string, b: string) => a.trim().toLowerCase() === b.trim().toLowerCase();
export const entry = <T>(record: Record<string, T> | undefined, department: string) =>
  Object.entries(record ?? {}).find(([name]) => same(name, department))?.[1];

export const departmentRule = (config: RankingConfig, department: string): DepartmentRule =>
  entry(config.departments, department) ?? { manager: 'director' };

/** Departments from `department` up to the top, stopping before a cycle. */
export function parentChain(config: RankingConfig, department: string): string[] {
  const chain: string[] = [];
  let parent = departmentRule(config, department).parent;
  while (parent && !same(parent, department) && !chain.some((d) => same(d, parent!))) {
    chain.push(parent);
    parent = departmentRule(config, parent).parent;
  }
  return chain;
}

/** True when making `parent` the parent of `department` would create a loop. */
export const wouldCycle = (config: RankingConfig, department: string, parent: string) =>
  same(department, parent) || parentChain(config, parent).some((d) => same(d, department));

export function validateRanking(value: unknown): value is RankingConfig {
  if (!value || typeof value !== 'object') return false;
  const config = value as RankingConfig;
  if (
    !config.roles ||
    !['director', 'assistant', 'member'].every(
      (key) =>
        typeof config.roles[key as keyof RankingConfig['roles']] === 'string' &&
        config.roles[key as keyof RankingConfig['roles']].trim(),
    )
  )
    return false;
  const roles = Object.values(config.roles);
  if (roles.length !== 3 || new Set(roles.map((v) => v.trim().toLowerCase())).size !== 3) return false;
  if (
    config.extraDepartments !== undefined &&
    (!Array.isArray(config.extraDepartments) ||
      config.extraDepartments.some((name) => typeof name !== 'string' || !name.trim()))
  )
    return false;
  if (!config.departments || typeof config.departments !== 'object' || Array.isArray(config.departments)) return false;
  return (
    Object.values(config.departments).every(
      (entry) =>
        entry &&
        (entry.manager === 'director' || entry.manager === 'function') &&
        (entry.manager !== 'function' ||
          (typeof entry.functionAccount === 'string' && !!entry.functionAccount.trim())) &&
        (entry.parent === undefined || (typeof entry.parent === 'string' && !!entry.parent.trim())) &&
        [entry.director, entry.assistant, entry.team].every(
          (ref) => ref === undefined || (typeof ref === 'string' && !!ref.trim()),
        ),
    ) &&
    Object.entries(config.departments).every(([name, rule]) => !rule.parent || !wouldCycle(config, name, rule.parent))
  );
}
