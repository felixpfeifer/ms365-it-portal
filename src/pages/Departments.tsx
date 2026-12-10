import { useEffect, useMemo, useState } from 'react';
import { useNavigate } from 'react-router-dom';
import {
  Badge,
  Button,
  Checkbox,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Field,
  Input,
  Select,
  Spinner,
  Text,
  Title3,
} from '@fluentui/react-components';
import {
  Add20Regular,
  ArrowClockwise20Regular,
  ArrowMove20Regular,
  ArrowSync20Regular,
  PersonArrowLeft20Regular,
  Building24Regular,
  Delete20Regular,
  Merge20Regular,
  PersonAdd20Regular,
  PersonDelete20Regular,
  Rename20Regular,
  PeopleTeam20Regular,
} from '@fluentui/react-icons';
import {
  addGroupMember,
  createGroup,
  departmentPatch,
  listGroupMembers,
  listGroupOwners,
  listSkus,
  listTeams,
  listUsers,
  removeGroupMember,
  setManager,
  updateUser,
  userDepartments,
  userRoles,
  type User,
} from '../api/graph';
import { useAsync } from '../hooks';
import { DataTable, type Column } from '../components/DataTable';
import OrganisationChart, { DepartmentConnections, HierarchyChart } from '../components/OrganisationChart';
import { ErrorBar, PageHeader } from '../components/Page';
import { useNotify } from '../components/Notify';
import { OffboardDialog, UserPanel } from '../components/UserPanel';
import { MemberSyncDialog } from '../components/MemberSyncDialog';
import { tagColumn } from '../components/UserTags';
import { functionAccountIds, protectionReason } from '../config/tags';
import { errMsg } from '../utils/format';
import {
  departmentKey,
  departmentRule,
  fetchRanking,
  hierarchyRank,
  loadRanking,
  mergeDepartments,
  planManagerSync,
  planTeamSync,
  rankHolders,
  removeDepartment,
  renameDepartment,
  saveRanking,
  similarDepartments,
  wouldCycle,
  type RankingConfig,
} from '../config/ranking';

const NONE = '(no department)';
const STORE = 'asta.departments';

const loadExtra = (): string[] => {
  try {
    const stored: unknown = JSON.parse(localStorage.getItem(STORE) ?? '[]');
    return Array.isArray(stored)
      ? stored.filter((value): value is string => typeof value === 'string' && !!value.trim())
      : [];
  } catch {
    return [];
  }
};

const userCols: Column<User>[] = [
  { key: 'displayName', label: 'Name' },
  { key: 'userPrincipalName', label: 'UPN' },
  { key: 'jobTitle', label: 'Job title', filter: (u) => userRoles(u).map((r) => r.role) },
  { key: 'officeLocation', label: 'Office', filter: true },
  {
    key: 'accountEnabled',
    label: 'Status',
    value: (u) => (u.accountEnabled ? 'Enabled' : 'Disabled'),
    filter: true,
    render: (u) => (u.accountEnabled ? <Badge color="success">Enabled</Badge> : <Badge color="danger">Disabled</Badge>),
  },
  tagColumn(),
];

/** Replaces `sources` with `target` in a user's departments, dropping duplicates that differ only in case. */
function replaceDepartments(user: User, sources: string[], target: string): string[] {
  const out: string[] = [];
  for (const d of userDepartments(user).map((d) => (sources.includes(d) ? target : d)))
    if (!out.some((o) => o.toLowerCase() === d.toLowerCase())) out.push(d);
  return out;
}

/** Runs `fn` for each item, ten at a time, returning the failure count. */
async function inBatches<T>(items: T[], fn: (item: T) => Promise<unknown>): Promise<number> {
  let failed = 0;
  for (let i = 0; i < items.length; i += 10) {
    const res = await Promise.allSettled(items.slice(i, i + 10).map(fn));
    failed += res.filter((r) => r.status === 'rejected').length;
  }
  return failed;
}

/** Updates many users with limited parallelism, returning the failure count. */
async function updateMany(users: User[], department: (user: User) => string[]): Promise<number> {
  let failed = 0;
  for (let i = 0; i < users.length; i += 10) {
    const res = await Promise.allSettled(
      users.slice(i, i + 10).map((user) => updateUser(user.id, departmentPatch(user, department(user)))),
    );
    failed += res.filter((r) => r.status === 'rejected').length;
  }
  return failed;
}

export default function Departments() {
  const notify = useNotify();
  const { data: users, error, loading, reload } = useAsync(() => listUsers(true));
  const [legacyExtra] = useState(loadExtra);
  const [active, setActive] = useState<string | null>(null);
  const [selected, setSelected] = useState<Set<string>>(new Set());
  const [dialog, setDialog] = useState<'new' | 'rename' | 'add' | 'move' | 'combine' | 'remove' | 'sync' | null>(null);
  const [combineInitial, setCombineInitial] = useState<string[]>([]);
  const [chartOpen, setChartOpen] = useState(false);
  const [chartRevision, setChartRevision] = useState(0);
  const [ranking, setRanking] = useState<RankingConfig>(loadRanking);
  const extra = ranking.extraDepartments ?? legacyExtra;
  const [syncing, setSyncing] = useState(false);
  const [fileLoaded, setFileLoaded] = useState(false);
  const [detailId, setDetailId] = useState<string | null>(null);
  const [offboarding, setOffboarding] = useState<User[] | null>(null);
  const navigate = useNavigate();
  const { data: skus } = useAsync(listSkus);
  const skuName = useMemo(() => Object.fromEntries((skus ?? []).map((s) => [s.skuId, s.skuPartNumber])), [skus]);
  const detail = users?.find((u) => u.id === detailId);
  const functionAccounts = useMemo(() => functionAccountIds(ranking), [ranking]);
  const protectionOf = (u: User) => protectionReason(u, functionAccounts);
  const drift = useMemo(() => (users ? planManagerSync(users, ranking).changes.length : 0), [users, ranking]);

  useEffect(() => {
    void fetchRanking().then((config) => {
      if (config) setRanking(config);
      setFileLoaded(true);
    });
  }, []);

  const changeRanking = (next: RankingConfig) => {
    setRanking(next);
    void saveRanking(next).then((saved) => {
      if (!saved) notify('warning', 'Saved in this browser. The shared user_data/ranking.json could not be updated.');
    });
  };

  /**
   * Sets every user's Microsoft manager from the hierarchy and makes linked teams match their departments,
   * using fresh data so earlier edits are included.
   */
  const syncManagers = async (config: RankingConfig = ranking) => {
    setSyncing(true);
    try {
      const fresh = await listUsers(true);
      const { changes, unresolved } = planManagerSync(fresh, config);
      const failed = await inBatches(changes, ({ user, managerId }) => setManager(user.id, managerId));
      if (changes.length)
        notify(
          failed ? 'warning' : 'success',
          `Managers synced: ${changes.length - failed}/${changes.length} updated${unresolved ? `; ${unresolved} users have no resolvable manager` : ''}`,
        );
      for (const [department, rule] of Object.entries(config.departments)) {
        if (!rule.team) continue;
        try {
          const [teamMembers, owners] = await Promise.all([listGroupMembers(rule.team), listGroupOwners(rule.team)]);
          const { add, remove } = planTeamSync(fresh, config, department, teamMembers, owners);
          const failedTeam =
            (await inBatches(add, (u) => addGroupMember(rule.team!, u.id))) +
            (await inBatches(remove, (m) => removeGroupMember(rule.team!, m.id)));
          if (add.length || remove.length)
            notify(
              failedTeam ? 'warning' : 'success',
              `Team ${rule.teamName ?? department}: ${add.length} added, ${remove.length} removed${failedTeam ? `, ${failedTeam} failed` : ''}`,
            );
        } catch (e) {
          notify('error', errMsg(e), `Team sync failed for ${department}`);
        }
      }
    } catch (e) {
      notify('error', errMsg(e), 'Manager sync failed');
    }
    setSyncing(false);
    reload();
  };

  const byDept = useMemo(() => {
    const m = new Map<string, User[]>();
    [...extra, ...Object.keys(ranking.departments)].forEach((d) => m.set(d, []));
    (users ?? []).forEach((u) => {
      const departments = userDepartments(u);
      (departments.length ? departments : [NONE]).forEach((d) => {
        m.set(d, [...(m.get(d) ?? []), u]);
      });
    });
    return new Map(
      [...m.entries()].sort((a, b) => (a[0] === NONE ? 1 : b[0] === NONE ? -1 : a[0].localeCompare(b[0]))),
    );
  }, [users, extra, ranking]);

  const names = [...byDept.keys()].filter((d) => d !== NONE);
  const members = active ? (byDept.get(active) ?? []) : [];

  const run = async (
    label: string,
    targets: User[],
    department: (user: User) => string[],
    config: RankingConfig = ranking,
  ) => {
    const failed = await updateMany(targets, department);
    notify(failed ? 'warning' : 'success', `${label}: ${targets.length - failed}/${targets.length} users updated`);
    setSelected(new Set());
    await syncManagers(config);
  };

  const selectedUsers = members.filter((u) => selected.has(u.id));
  const duplicates = useMemo(() => similarDepartments(names), [byDept]);

  const openCombine = (initial: string[]) => {
    setCombineInitial(initial);
    setDialog('combine');
  };

  const combine = async (sources: string[], target: string) => {
    const from = sources.filter((d) => d !== target);
    const affected = (users ?? []).filter((u) => userDepartments(u).some((d) => from.includes(d)));
    const nextExtra = extra.filter((d) => !from.includes(d));
    if (!affected.length && !names.includes(target)) nextExtra.push(target);
    const next = { ...mergeDepartments(ranking, from, target), extraDepartments: nextExtra };
    changeRanking(next);
    setActive(target);
    await run(`Combined ${from.join(', ')} into ${target}`, affected, (u) => replaceDepartments(u, from, target), next);
  };

  const remove = async (department: string) => {
    const affected = byDept.get(department) ?? [];
    const next = {
      ...removeDepartment(ranking, department),
      extraDepartments: extra.filter((d) => d !== department),
    };
    changeRanking(next);
    setActive(null);
    await run(
      `Removed department ${department}`,
      affected,
      (u) => userDepartments(u).filter((d) => d !== department),
      next,
    );
  };

  const createDynamicGroup = async (dept: string) => {
    const nick = `dept-${dept.toLowerCase().replace(/[^a-z0-9]+/g, '-')}`.slice(0, 60);
    try {
      await createGroup({
        displayName: `Dept - ${dept}`,
        description: `All users in department ${dept} (dynamic)`,
        mailEnabled: false,
        mailNickname: nick,
        securityEnabled: true,
        groupTypes: ['DynamicMembership'],
        membershipRule: `(user.department -eq "${dept.replace(/\\/g, '\\\\').replace(/"/g, '\\"')}")`,
        membershipRuleProcessingState: 'On',
      });
      notify('success', `Dynamic group "Dept - ${dept}" created`);
    } catch (e) {
      notify('error', errMsg(e), 'Group creation failed (dynamic groups require Entra ID P1)');
    }
  };

  return (
    <>
      <PageHeader
        title="Departments"
        subtitle="Departments are based on the user 'department' attribute in Entra ID"
        actions={
          <>
            <Button icon={<ArrowClockwise20Regular />} onClick={reload} disabled={loading}>
              Refresh
            </Button>
            <Button icon={<Merge20Regular />} disabled={names.length < 2} onClick={() => openCombine([])}>
              Combine departments
            </Button>
            <Button appearance="primary" icon={<Add20Regular />} onClick={() => setDialog('new')}>
              New department
            </Button>
          </>
        }
      />
      <ErrorBar error={error} />
      {drift > 0 && (
        <div className="card">
          <Text>
            {drift} users have a Microsoft manager that does not match the department hierarchy (for example after
            changes made outside the portal).
          </Text>{' '}
          <Button appearance="primary" disabled={syncing} onClick={() => syncManagers()}>
            {syncing ? 'Syncing…' : 'Sync managers now'}
          </Button>
        </div>
      )}
      {duplicates.length > 0 && (
        <div className="card">
          <Text>These departments look like the same department written differently:</Text>
          {duplicates.map((group) => (
            <div key={group.join('|')}>
              {group.map((d) => `"${d}" (${byDept.get(d)?.length ?? 0})`).join(' · ')}{' '}
              <Button size="small" icon={<Merge20Regular />} onClick={() => openCombine(group)}>
                Combine
              </Button>
            </div>
          ))}
        </div>
      )}
      {users && <HierarchyChart departments={names} users={users} config={ranking} />}
      <Button
        onClick={() => {
          setChartOpen(!chartOpen);
          if (chartOpen) setChartRevision((value) => value + 1);
        }}
      >
        {chartOpen ? 'Close organisation chart editor' : 'Edit organisation chart'}
      </Button>
      {chartOpen && <OrganisationChart departments={names} users={users ?? []} />}
      {loading && !users && (
        <div className="card loading-panel">
          <Spinner label="Loading departments and users…" />
        </div>
      )}
      <div className="grid grid-tiles">
        {[...byDept.entries()].map(([d, list]) => (
          <div
            key={d}
            className={`tile dept-card ${active === d ? 'active' : ''}`}
            onClick={() => {
              setActive(d);
              setSelected(new Set());
            }}
          >
            <div className="tile-icon">
              <Building24Regular />
            </div>
            <div>
              <div className="tile-value">{list.length}</div>
              <div className="tile-label">{d}</div>
            </div>
          </div>
        ))}
      </div>

      {active && (
        <>
          <div className="page-header">
            <Title3>{active}</Title3>
            <div className="page-actions">
              {active !== NONE && (
                <>
                  <Button icon={<PersonAdd20Regular />} onClick={() => setDialog('add')}>
                    Add users
                  </Button>
                  <Button icon={<ArrowSync20Regular />} disabled={!users} onClick={() => setDialog('sync')}>
                    Update members from CSV
                  </Button>
                  <Button icon={<Rename20Regular />} onClick={() => setDialog('rename')}>
                    Rename
                  </Button>
                  <Button icon={<PeopleTeam20Regular />} onClick={() => createDynamicGroup(active)}>
                    Create dynamic group
                  </Button>
                  <Button icon={<Merge20Regular />} onClick={() => openCombine([active])}>
                    Combine with…
                  </Button>
                  <Button icon={<Delete20Regular />} disabled={loading} onClick={() => setDialog('remove')}>
                    Remove department
                  </Button>
                </>
              )}
            </div>
          </div>
          {active !== NONE && users && (
            <>
              <DepartmentConnections
                key={`${active}-${chartRevision}`}
                department={active}
                departments={names}
                users={users}
                disabled={chartOpen}
                onChanged={() => setChartRevision((value) => value + 1)}
              />
              <DepartmentRanking
                key={`${active}-${fileLoaded}`}
                department={active}
                departments={names}
                members={members}
                users={users}
                config={ranking}
                onConfig={changeRanking}
                onSync={syncManagers}
                syncing={syncing}
              />
              <DepartmentTeam
                key={`team-${active}-${fileLoaded}`}
                department={active}
                users={users}
                config={ranking}
                onConfig={changeRanking}
                onSync={syncManagers}
                syncing={syncing}
              />
            </>
          )}
          <DataTable
            rows={members}
            columns={userCols}
            getId={(u) => u.id}
            selectable
            selected={selected}
            onSelectionChange={setSelected}
            onRowClick={(u) => setDetailId(u.id)}
            searchText={(u) => [u.mail, ...(u.otherMails ?? []), u.department].join(' ')}
            exportName={`department-${active}`}
            toolbar={
              <>
                {active === NONE && (
                  <Button
                    icon={<PersonArrowLeft20Regular />}
                    disabled={!selected.size}
                    onClick={() => setOffboarding(selectedUsers)}
                  >
                    Offboard
                  </Button>
                )}
                <Button icon={<ArrowMove20Regular />} disabled={!selected.size} onClick={() => setDialog('move')}>
                  Move to…
                </Button>
                {active !== NONE && (
                  <Button
                    icon={<PersonDelete20Regular />}
                    disabled={!selected.size}
                    onClick={() =>
                      run(`Removed from ${active}`, selectedUsers, (user) =>
                        userDepartments(user).filter((d) => d !== active),
                      )
                    }
                  >
                    Remove from department
                  </Button>
                )}
              </>
            }
          />
        </>
      )}

      {(dialog === 'new' || dialog === 'rename') && (
        <NameDialog
          title={dialog === 'new' ? 'New department' : `Rename "${active}"`}
          initial={dialog === 'rename' ? (active ?? '') : ''}
          onClose={() => setDialog(null)}
          onSubmit={async (name) => {
            setDialog(null);
            if (dialog === 'new') {
              const next = [...new Set([...extra, name])];
              changeRanking({ ...ranking, extraDepartments: next });
              setActive(name);
            } else if (active) {
              const next = extra.filter((d) => d !== active);
              if (!members.length) next.push(name);
              const renamed = { ...renameDepartment(ranking, active, name), extraDepartments: next };
              changeRanking(renamed);
              await run(`Renamed to ${name}`, members, (user) => replaceDepartments(user, [active], name), renamed);
              setActive(name);
            }
          }}
        />
      )}
      {dialog === 'add' && active && (
        <AddUsersDialog
          users={(users ?? []).filter((u) => !userDepartments(u).includes(active))}
          onClose={() => setDialog(null)}
          onSubmit={(ids) => {
            setDialog(null);
            run(
              `Added to ${active}`,
              (users ?? []).filter((u) => ids.includes(u.id)),
              (user) => [...userDepartments(user), active],
            );
          }}
        />
      )}
      {dialog === 'move' && active && (
        <NameDialog
          title={`Move from "${active}"`}
          initial=""
          options={names.filter((name) => name !== active)}
          onClose={() => setDialog(null)}
          onSubmit={(name) => {
            setDialog(null);
            run(`Moved from ${active} to ${name}`, selectedUsers, (user) => replaceDepartments(user, [active], name));
          }}
        />
      )}
      {dialog === 'combine' && (
        <CombineDialog
          departments={names}
          counts={Object.fromEntries(names.map((d) => [d, byDept.get(d)?.length ?? 0]))}
          suggestions={duplicates}
          initial={combineInitial}
          onClose={() => setDialog(null)}
          onSubmit={(sources, target) => {
            setDialog(null);
            void combine(sources, target);
          }}
        />
      )}
      {dialog === 'sync' && active && users && (
        <MemberSyncDialog
          department={active}
          protectionOf={protectionOf}
          users={users}
          onClose={() => setDialog(null)}
          onDone={({ removed }) => {
            // People who left cannot stay the department's director or assistant.
            const rule = departmentRule(ranking, active);
            const gone = (upn?: string) =>
              !!upn && removed.some((u) => u.userPrincipalName.toLowerCase() === upn.toLowerCase());
            let next = ranking;
            if (gone(rule.director) || gone(rule.assistant)) {
              const key =
                Object.keys(ranking.departments).find((d) => d.toLowerCase() === active.toLowerCase()) ?? active;
              const { director, assistant, ...rest } = rule;
              next = {
                ...ranking,
                departments: {
                  ...ranking.departments,
                  [key]: {
                    ...rest,
                    ...(!gone(director) && director && { director }),
                    ...(!gone(assistant) && assistant && { assistant }),
                  },
                },
              };
              changeRanking(next);
            }
            setSelected(new Set());
            void syncManagers(next);
          }}
        />
      )}
      {offboarding && (
        <OffboardDialog
          users={offboarding}
          protectionOf={protectionOf}
          onClose={() => setOffboarding(null)}
          onDone={() => {
            setOffboarding(null);
            setSelected(new Set());
            reload();
          }}
        />
      )}
      {detail && users && (
        <UserPanel
          user={detail}
          users={users}
          skuName={skuName}
          onClose={() => setDetailId(null)}
          onChanged={reload}
          onEdit={(u) => navigate(`/users?user=${u.id}&edit=1`)}
          onOpenUser={(u) => setDetailId(u.id)}
          protection={protectionOf(detail)}
          extraActions={
            active &&
            active !== NONE &&
            userDepartments(detail).includes(active) && (
              <Button
                icon={<PersonDelete20Regular />}
                onClick={() => {
                  setDetailId(null);
                  void run(`Removed ${detail.displayName} from ${active}`, [detail], (user) =>
                    userDepartments(user).filter((d) => d !== active),
                  );
                }}
              >
                Remove from {active}
              </Button>
            )
          }
        />
      )}
      {dialog === 'remove' && active && (
        <Dialog open onOpenChange={(_, d) => !d.open && setDialog(null)}>
          <DialogSurface>
            <DialogBody>
              <DialogTitle>Remove "{active}"?</DialogTitle>
              <DialogContent>
                <Text>
                  {members.length} users lose this department and its job title. Its leader and manager rules are
                  deleted, and departments that reported to it move up to its parent. Managers are re-synced.
                </Text>
              </DialogContent>
              <DialogActions>
                <Button onClick={() => setDialog(null)}>Cancel</Button>
                <Button
                  appearance="primary"
                  onClick={() => {
                    setDialog(null);
                    void remove(active);
                  }}
                >
                  Remove
                </Button>
              </DialogActions>
            </DialogBody>
          </DialogSurface>
        </Dialog>
      )}
    </>
  );
}

function DepartmentRanking({
  department,
  departments,
  members,
  users,
  config,
  onConfig,
  onSync,
  syncing,
}: {
  department: string;
  departments: string[];
  members: User[];
  users: User[];
  config: RankingConfig;
  onConfig: (next: RankingConfig) => void;
  onSync: (config: RankingConfig) => Promise<void>;
  syncing: boolean;
}) {
  const notify = useNotify();
  const [choices, setChoices] = useState<Record<string, string>>({});
  const [rankChoices, setRankChoices] = useState<Record<string, 'director' | 'assistant' | 'member'>>({});
  const [busy, setBusy] = useState(false);
  const rule = departmentRule(config, department);
  const ruleKey =
    Object.keys(config.departments).find((d) => d.toLowerCase() === department.toLowerCase()) ?? department;
  const [source, setSource] = useState<'director' | 'function'>(rule.manager);
  const [account, setAccount] = useState(rule.functionAccount ?? '');
  const [parent, setParent] = useState(rule.parent ?? '');
  const roleFor = (user: User) =>
    choices[user.id] ?? userRoles(user).find((r) => r.department === department)?.role ?? '';
  const ranks = [config.roles.director, config.roles.assistant, config.roles.member];
  const rankFor = (user: User) =>
    rankChoices[user.id] ??
    hierarchyRank(config, department, user, userRoles(user).find((r) => r.department === department)?.role ?? '');
  const saveRule = async () => {
    if (source === 'function' && !account) {
      notify('error', 'Select a function account first.');
      return;
    }
    const next: RankingConfig = {
      ...config,
      departments: {
        ...config.departments,
        [ruleKey]: {
          manager: source,
          ...(source === 'function' && { functionAccount: account }),
          ...(parent && { parent }),
          ...(rule.director && { director: rule.director }),
          ...(rule.assistant && { assistant: rule.assistant }),
        },
      },
    };
    onConfig(next);
    notify('success', `Manager rule saved for ${department}`);
    await onSync(next);
  };
  const saveRoles = async () => {
    if (Object.values(choices).some((title) => /[,;]/.test(title))) {
      notify('error', 'Job titles cannot contain commas or semicolons.');
      return;
    }
    if (
      ranks
        .slice(0, 2)
        .some((_, index) => members.filter((u) => rankFor(u) === (index === 0 ? 'director' : 'assistant')).length > 1)
    ) {
      notify('error', 'Select at most one director and one assistant for this department.');
      return;
    }
    const changed = members.filter(
      (u) =>
        choices[u.id] !== undefined &&
        roleFor(u) !== (userRoles(u).find((r) => r.department === department)?.role ?? ''),
    );
    setBusy(true);
    const results = await Promise.allSettled(
      changed.map((u) => {
        const roles = userRoles(u).map((r) => (r.department === department ? { ...r, role: roleFor(u) } : r));
        return updateUser(u.id, { jobTitle: roles.map((r) => r.role).join(', ') || null });
      }),
    );
    const failures = results.filter((r) => r.status === 'rejected').length;
    // Leaders are stored by UPN on the department; a leader who is not a member here keeps their place.
    const leader = (rank: 'director' | 'assistant') => {
      const chosen = members.find((u) => rankFor(u) === rank);
      if (chosen) return chosen.userPrincipalName;
      return rankHolders(users, config, department, rank).some((u) => !members.includes(u)) ? rule[rank] : undefined;
    };
    const { director: _director, assistant: _assistant, ...rest } = rule;
    const director = leader('director'),
      assistant = leader('assistant');
    const next: RankingConfig = {
      ...config,
      departments: {
        ...config.departments,
        [ruleKey]: { ...rest, ...(director && { director }), ...(assistant && { assistant }) },
      },
      // Only ranks that differ from the job title need saving, e.g. a "Director" title demoted to member.
      assignments: {
        ...config.assignments,
        [department]: Object.fromEntries(
          members
            .filter(
              (u) =>
                rankFor(u) !==
                hierarchyRank({ ...config, departments: {}, assignments: {} }, department, u, roleFor(u)),
            )
            .map((u) => [u.id, rankFor(u)]),
        ),
      },
    };
    onConfig(next);
    setChoices({});
    setRankChoices({});
    notify(
      failures ? 'warning' : 'success',
      `Roles updated for ${changed.length - failures}/${changed.length} users${failures ? '; retry failed users after refresh' : ''}.`,
    );
    await onSync(next);
    setBusy(false);
  };
  const parentOptions = departments.filter((d) => !wouldCycle(config, department, d));
  return (
    <section className="card">
      <Title3>Department hierarchy</Title3>
      <Text>
        The assistant and the members report to the director (to the assistant only when there is no director), and the
        director reports to the director of the parent department. Saving updates the Microsoft manager of every
        affected user automatically (the first department determines each manager). Leaders, parents and rules are saved
        to user_data/ranking.json.
      </Text>
      <div className="form">
        {(['director', 'assistant', 'member'] as const).map((rank) => (
          <div key={rank}>
            <strong>{config.roles[rank]}</strong>
            <div>
              {(rank !== 'member' && rule[rank]
                ? rankHolders(users, config, department, rank)
                : members.filter((u) => rankFor(u) === rank)
              )
                .map((u) => u.displayName)
                .join(', ') || '—'}
            </div>
            {rank !== 'member' && <div aria-hidden="true">↓</div>}
          </div>
        ))}
        <Field label="Manager source">
          <Select value={source} onChange={(_, d) => setSource(d.value as 'director' | 'function')}>
            <option value="director">Department director</option>
            <option value="function">Function account</option>
          </Select>
        </Field>
        {source === 'function' && (
          <Field label="Function account">
            <Select value={account} onChange={(_, d) => setAccount(d.value)}>
              <option value="">Select account</option>
              {users.map((u) => (
                <option key={u.id} value={u.id}>
                  {u.displayName} ({u.userPrincipalName})
                </option>
              ))}
            </Select>
          </Field>
        )}
        <Field label="Reports to (parent department)" hint="Its director becomes the manager of this director.">
          <Select value={parent} onChange={(_, d) => setParent(d.value)}>
            <option value="">None (top of the organisation)</option>
            {parent && !parentOptions.includes(parent) && <option value={parent}>{parent} (unavailable)</option>}
            {parentOptions.map((d) => (
              <option key={d} value={d}>
                {d}
              </option>
            ))}
          </Select>
        </Field>
        <Button onClick={saveRule} disabled={syncing}>
          Save manager rule
        </Button>
        {members.map((u) => (
          <div key={u.id}>
            <Field label={`${u.displayName} (${u.userPrincipalName}) — hierarchy rank`}>
              <Select
                value={rankFor(u)}
                onChange={(_, d) => {
                  const rank = d.value as 'director' | 'assistant' | 'member';
                  // Choosing a new director or assistant moves the previous one down to member.
                  const previous = rank === 'member' ? [] : members.filter((m) => m.id !== u.id && rankFor(m) === rank);
                  setRankChoices({
                    ...rankChoices,
                    ...Object.fromEntries(previous.map((m) => [m.id, 'member' as const])),
                    [u.id]: rank,
                  });
                }}
              >
                {(['director', 'assistant', 'member'] as const).map((rank) => (
                  <option key={rank} value={rank}>
                    {config.roles[rank]}
                  </option>
                ))}
              </Select>
            </Field>
            <Field label="Job title">
              <Input value={roleFor(u)} onChange={(_, d) => setChoices({ ...choices, [u.id]: d.value })} />
            </Field>
          </div>
        ))}
        <Button
          appearance="primary"
          onClick={saveRoles}
          disabled={busy || (!Object.keys(choices).length && !Object.keys(rankChoices).length)}
        >
          {busy ? 'Saving…' : 'Save role assignments'}
        </Button>
        <Button
          onClick={() => onSync(config)}
          disabled={busy || syncing || !!Object.keys(choices).length || !!Object.keys(rankChoices).length}
        >
          {syncing ? 'Syncing…' : 'Re-sync all Microsoft managers'}
        </Button>
      </div>
    </section>
  );
}

function NameDialog({
  title,
  initial,
  options,
  onClose,
  onSubmit,
}: {
  title: string;
  initial: string;
  options?: string[];
  onClose: () => void;
  onSubmit: (v: string) => void;
}) {
  const [v, setV] = useState(initial);
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>{title}</DialogTitle>
          <DialogContent>
            <Field label="Name">
              <Input
                list={options ? 'department-names' : undefined}
                value={v}
                onChange={(_, d) => setV(d.value)}
                autoFocus
              />
              {options && (
                <datalist id="department-names">
                  {options.map((option) => (
                    <option key={option} value={option} />
                  ))}
                </datalist>
              )}
            </Field>
          </DialogContent>
          <DialogActions>
            <Button onClick={onClose}>Cancel</Button>
            <Button appearance="primary" disabled={!v.trim() || v === initial} onClick={() => onSubmit(v.trim())}>
              OK
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

function AddUsersDialog({
  users,
  onClose,
  onSubmit,
}: {
  users: User[];
  onClose: () => void;
  onSubmit: (ids: string[]) => void;
}) {
  const [sel, setSel] = useState<Set<string>>(new Set());
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface style={{ maxWidth: 900 }}>
        <DialogBody>
          <DialogTitle>Add users</DialogTitle>
          <DialogContent>
            <DataTable
              rows={users}
              columns={[
                { key: 'displayName', label: 'Name' },
                { key: 'userPrincipalName', label: 'UPN' },
                { key: 'department', label: 'Current department' },
              ]}
              getId={(u) => u.id}
              selectable
              selected={sel}
              onSelectionChange={setSel}
              pageSize={15}
            />
          </DialogContent>
          <DialogActions>
            <Text>{sel.size} selected</Text>
            <Button onClick={onClose}>Cancel</Button>
            <Button appearance="primary" disabled={!sel.size} onClick={() => onSubmit([...sel])}>
              Add
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

function CombineDialog({
  departments,
  counts,
  suggestions,
  initial,
  onClose,
  onSubmit,
}: {
  departments: string[];
  counts: Record<string, number>;
  suggestions: string[][];
  initial: string[];
  onClose: () => void;
  onSubmit: (sources: string[], target: string) => void;
}) {
  // The most used spelling is the default name to keep.
  const best = (list: string[]) => [...list].sort((a, b) => (counts[b] ?? 0) - (counts[a] ?? 0))[0] ?? '';
  const [sel, setSel] = useState<Set<string>>(new Set(initial));
  const [target, setTarget] = useState(initial.length > 1 ? best(initial) : '');
  const pick = (group: string[]) => {
    setSel(new Set(group));
    setTarget(best(group));
  };
  const name = target.trim();
  const sources = [...sel].filter((d) => d !== name);
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface style={{ maxWidth: 640 }}>
        <DialogBody>
          <DialogTitle>Combine departments</DialogTitle>
          <DialogContent className="form">
            <Text>
              All users of the selected departments move to the department you keep. Leaders, parents and manager rules
              are merged; the kept department's own values win.
            </Text>
            {suggestions.length > 0 && (
              <div>
                <strong>Suggestions</strong>
                {suggestions.map((group) => (
                  <div key={group.join('|')}>
                    <Button size="small" onClick={() => pick(group)}>
                      {group.join(' + ')}
                    </Button>
                  </div>
                ))}
              </div>
            )}
            <div>
              {departments.map((d) => (
                <Checkbox
                  key={d}
                  label={`${d} (${counts[d] ?? 0})`}
                  checked={sel.has(d)}
                  onChange={(_, data) => {
                    const next = new Set(sel);
                    if (data.checked) next.add(d);
                    else next.delete(d);
                    setSel(next);
                    if (!name && data.checked) setTarget(d);
                  }}
                />
              ))}
            </div>
            <Field label="Keep as" hint="Pick one of the selected names or type the correct spelling.">
              <Input list="combine-names" value={target} onChange={(_, d) => setTarget(d.value)} />
              <datalist id="combine-names">
                {[...sel].map((d) => (
                  <option key={d} value={d} />
                ))}
              </datalist>
            </Field>
          </DialogContent>
          <DialogActions>
            <Button onClick={onClose}>Cancel</Button>
            <Button
              appearance="primary"
              disabled={!name || /[,;]/.test(name) || !sources.length}
              onClick={() => onSubmit([...sel], name)}
            >
              Combine {sel.size} into "{name}"
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

type Team = Awaited<ReturnType<typeof listTeams>>[number];
type TeamPlan = ReturnType<typeof planTeamSync>;

/** Links a department to a Teams team; once linked, every department change updates the team's members. */
function DepartmentTeam({
  department,
  users,
  config,
  onConfig,
  onSync,
  syncing,
}: {
  department: string;
  users: User[];
  config: RankingConfig;
  onConfig: (next: RankingConfig) => void;
  onSync: (config: RankingConfig) => Promise<void>;
  syncing: boolean;
}) {
  const notify = useNotify();
  const rule = departmentRule(config, department);
  const ruleKey =
    Object.keys(config.departments).find((d) => d.toLowerCase() === department.toLowerCase()) ?? department;
  const [teams, setTeams] = useState<Team[] | null>(null);
  const [choice, setChoice] = useState('');
  const [plan, setPlan] = useState<TeamPlan | null>(null);
  const [busy, setBusy] = useState(false);
  const key = departmentKey(department);
  // Teams whose name contains the department name (or the reverse) are listed first as suggestions.
  const suggested = (t: Team) => {
    const name = departmentKey(t.displayName);
    return !!key && (name.includes(key) || key.includes(name));
  };
  const sorted = [...(teams ?? [])].sort(
    (a, b) => Number(suggested(b)) - Number(suggested(a)) || (a.displayName ?? '').localeCompare(b.displayName ?? ''),
  );
  const team = teams?.find((t) => t.id === choice);
  const dynamic = !!team?.groupTypes?.includes('DynamicMembership');

  const lookUp = async () => {
    setBusy(true);
    try {
      const list = await listTeams();
      setTeams(list);
      const best = list.find(suggested);
      if (best) await preview(best.id);
    } catch (e) {
      notify('error', errMsg(e), 'Could not load teams');
    }
    setBusy(false);
  };
  const preview = async (id: string) => {
    setChoice(id);
    setPlan(null);
    if (!id) return;
    try {
      const [members, owners] = await Promise.all([listGroupMembers(id), listGroupOwners(id)]);
      setPlan(planTeamSync(users, config, department, members, owners));
    } catch (e) {
      notify('error', errMsg(e), 'Could not read team members');
    }
  };
  const link = async () => {
    if (!team) return;
    const next: RankingConfig = {
      ...config,
      departments: { ...config.departments, [ruleKey]: { ...rule, team: team.id, teamName: team.displayName } },
    };
    onConfig(next);
    setTeams(null);
    setPlan(null);
    await onSync(next);
  };
  const unlink = () => {
    const { team: _team, teamName: _name, ...rest } = rule;
    onConfig({ ...config, departments: { ...config.departments, [ruleKey]: rest } });
    notify('success', `${department} is no longer linked to a team. Team members were not changed.`);
  };
  const names = (list: { displayName?: string }[]) =>
    list
      .map((u) => u.displayName ?? '?')
      .slice(0, 15)
      .join(', ') + (list.length > 15 ? ` and ${list.length - 15} more` : '');

  return (
    <section className="card">
      <Title3>Teams team</Title3>
      {rule.team ? (
        <>
          <Text>
            Linked to <strong>{rule.teamName ?? rule.team}</strong>. Adding or removing people in this department adds
            or removes them in the team. Team owners are never removed.
          </Text>
          <div className="form-row">
            <Button disabled={syncing} onClick={() => onSync(config)}>
              {syncing ? 'Syncing…' : 'Sync team now'}
            </Button>
            <Button onClick={unlink}>Unlink team</Button>
          </div>
        </>
      ) : (
        <>
          <Text>Link a team so its members follow this department.</Text>
          {!teams ? (
            <Button disabled={busy} onClick={lookUp}>
              {busy ? 'Looking up…' : 'Find team'}
            </Button>
          ) : (
            <Field label="Team">
              <Select value={choice} onChange={(_, d) => void preview(d.value)}>
                <option value="">Select team</option>
                {sorted.map((t) => (
                  <option key={t.id} value={t.id}>
                    {t.displayName}
                    {suggested(t) ? ' (suggested)' : ''}
                  </option>
                ))}
              </Select>
            </Field>
          )}
          {teams && teams.length === 0 && <Text>No teams found in this tenant.</Text>}
          {dynamic && <Text>This team has dynamic membership and cannot be changed by the portal.</Text>}
          {team && plan && !dynamic && (
            <>
              <Text>
                Linking makes the team match this department: <strong>{plan.add.length} added</strong>
                {plan.add.length > 0 && ` (${names(plan.add)})`}, <strong>{plan.remove.length} removed</strong>
                {plan.remove.length > 0 && ` (${names(plan.remove)})`}.
              </Text>
              <Button appearance="primary" disabled={syncing} onClick={link}>
                Link and sync
              </Button>
            </>
          )}
        </>
      )}
    </section>
  );
}
