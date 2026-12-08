import { useEffect, useMemo, useState } from 'react';
import { useSearchParams } from 'react-router-dom';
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
  Menu,
  MenuItem,
  MenuList,
  MenuPopover,
  MenuTrigger,
  Select,
  Switch,
  Text,
} from '@fluentui/react-components';
import {
  Add20Regular,
  ArrowClockwise20Regular,
  ArrowUpload20Regular,
  Building20Regular,
  Delete20Regular,
  Edit20Regular,
  Key20Regular,
  MoreHorizontal20Regular,
  Certificate20Regular,
  PersonProhibited20Regular,
  PersonAvailable20Regular,
  PersonArrowLeft20Regular,
  Info20Regular,
  Tag20Regular,
  LockClosed20Regular,
} from '@fluentui/react-icons';
import {
  assignLicenses,
  deleteUser,
  graphAll,
  listGroups,
  listSkus,
  listUsers,
  setManager,
  updateUser,
  userDepartments,
  userRoles,
  type Group,
  type Sku,
  type User,
} from '../api/graph';
import { useAsync } from '../hooks';
import { DataTable, type Column } from '../components/DataTable';
import { ErrorBar, PageHeader } from '../components/Page';
import { useNotify } from '../components/Notify';
import { OffboardDialog, UserPanel } from '../components/UserPanel';
import { BulkTagDialog, tagColumn } from '../components/UserTags';
import { functionAccountIds, protectionReason } from '../config/tags';
import { download, downloadCsv, downloadJson, errMsg, fmtDate } from '../utils/format';
import {
  defaultRanking,
  fetchRanking,
  loadRanking,
  saveRanking,
  suggestManager,
  validateRanking,
  type RankingConfig,
} from '../config/ranking';
import {
  onboardingCsvTemplate,
  generatePassword,
  mailAlias,
  onboarding,
  onboardingGroups,
  onboardingLocations,
  onboardingRoles,
  onboardUser,
  planImport,
  readImportRows,
  resolveGroups,
  type ImportRow,
} from '../config/onboarding';

export default function Users() {
  const notify = useNotify();
  const { data, error, loading, reload } = useAsync(async () => {
    const [users, skus, domains, groups] = await Promise.all([
      listUsers(true),
      listSkus(),
      graphAll<any>('/domains').then((d) => d.filter((x) => x.isVerified)),
      listGroups(),
    ]);
    return { users, skus, domains, groups };
  });
  const [selected, setSelected] = useState<Set<string>>(new Set());
  const [editing, setEditing] = useState<User | 'new' | null>(null);
  const [importing, setImporting] = useState(false);
  const [licensing, setLicensing] = useState<User | null>(null);
  const [bulkDept, setBulkDept] = useState(false);
  const [pwResult, setPwResult] = useState<{ upn: string; password: string } | null>(null);
  const [ranking, setRanking] = useState<RankingConfig>(loadRanking);
  const [rankingOpen, setRankingOpen] = useState(false);
  const [params, setParams] = useSearchParams();
  const [offboarding, setOffboarding] = useState<User[] | null>(null);
  // The open panel is kept in the URL (?user=<id>), so it survives a reload and other pages can link to it.
  const detailId = params.get('user');
  const detail = data?.users.find((u) => u.id === detailId) ?? null;
  const showUser = (u: User | null) =>
    setParams(
      (p) => {
        if (u) p.set('user', u.id);
        else p.delete('user');
        p.delete('edit');
        return p;
      },
      { replace: true },
    );
  useEffect(() => {
    if (detail && params.get('edit')) {
      setEditing(detail);
      setParams(
        (p) => {
          p.delete('edit');
          return p;
        },
        { replace: true },
      );
    }
  }, [detail, params, setParams]);
  useEffect(() => {
    void fetchRanking().then((config) => config && setRanking(config));
  }, []);

  const [tagging, setTagging] = useState(false);
  const [bulkAction, setBulkAction] = useState<'block' | 'allow' | 'delete' | null>(null);
  const [bulkLicensing, setBulkLicensing] = useState(false);
  const selectedUsers = data?.users.filter((u) => selected.has(u.id)) ?? [];
  const functionAccounts = useMemo(() => functionAccountIds(ranking), [ranking]);
  const protectionOf = (u: User) => protectionReason(u, functionAccounts);
  /** Risky actions on protected accounts go through the details panel, which asks for the UPN. */
  const unlessProtected = (u: User, run: () => void) => (protectionOf(u) ? showUser(u) : run());

  const skuName = useMemo(
    () => Object.fromEntries((data?.skus ?? []).map((s) => [s.skuId, s.skuPartNumber])),
    [data?.skus],
  );

  const act = async (label: string, fn: () => Promise<unknown>) => {
    try {
      await fn();
      notify('success', label);
      reload();
    } catch (e) {
      notify('error', errMsg(e), label + ' failed');
    }
  };

  const resetPassword = async (u: User) => {
    const password = generatePassword();
    try {
      await updateUser(u.id, { passwordProfile: { password, forceChangePasswordNextSignIn: true } });
      setPwResult({ upn: u.userPrincipalName, password });
    } catch (e) {
      notify('error', errMsg(e), 'Password reset failed');
    }
  };

  const columns: Column<User>[] = [
    { key: 'displayName', label: 'Name' },
    { key: 'userPrincipalName', label: 'UPN' },
    { key: 'department', label: 'Department', filter: (u) => userDepartments(u) },
    { key: 'jobTitle', label: 'Job title' },
    { key: 'manager', label: 'Manager', value: (u) => u.manager?.displayName ?? '', filter: true },
    {
      key: 'accountEnabled',
      label: 'Status',
      value: (u) => (u.accountEnabled ? 'Enabled' : 'Disabled'),
      filter: true,
      render: (u) =>
        u.accountEnabled ? <Badge color="success">Enabled</Badge> : <Badge color="danger">Disabled</Badge>,
    },
    { key: 'userType', label: 'Type', filter: true },
    tagColumn(),
    {
      key: 'licenses',
      label: 'Licenses',
      value: (u) => (u.assignedLicenses ?? []).map((l) => skuName[l.skuId] ?? l.skuId).join(', '),
      filter: (u) => (u.assignedLicenses ?? []).map((l) => skuName[l.skuId] ?? l.skuId),
      render: (u) => (
        <div className="chips">
          {(u.assignedLicenses ?? []).map((l) => (
            <Badge key={l.skuId} appearance="tint" size="small">
              {skuName[l.skuId] ?? l.skuId.slice(0, 8)}
            </Badge>
          ))}
        </div>
      ),
    },
    {
      key: 'createdDateTime',
      label: 'Created',
      value: (u) => u.createdDateTime ?? '',
      render: (u) => fmtDate(u.createdDateTime),
    },
    {
      key: 'actions',
      label: '',
      width: 48,
      value: () => '',
      render: (u) => (
        <Menu>
          <MenuTrigger disableButtonEnhancement>
            <Button appearance="subtle" icon={<MoreHorizontal20Regular />} onClick={(e) => e.stopPropagation()} />
          </MenuTrigger>
          <MenuPopover onClick={(e) => e.stopPropagation()}>
            <MenuList>
              <MenuItem icon={<Info20Regular />} onClick={() => showUser(u)}>
                Details
              </MenuItem>
              <MenuItem icon={<Edit20Regular />} onClick={() => setEditing(u)}>
                Edit
              </MenuItem>
              <MenuItem icon={<Certificate20Regular />} onClick={() => setLicensing(u)}>
                Licenses
              </MenuItem>
              <MenuItem icon={<Key20Regular />} onClick={() => unlessProtected(u, () => void resetPassword(u))}>
                Reset password
              </MenuItem>
              <MenuItem
                icon={<PersonArrowLeft20Regular />}
                onClick={() => unlessProtected(u, () => setOffboarding([u]))}
              >
                Offboard
              </MenuItem>
              <MenuItem
                icon={u.accountEnabled ? <PersonProhibited20Regular /> : <PersonAvailable20Regular />}
                onClick={() => {
                  const toggle = () =>
                    void act(`${u.accountEnabled ? 'Disabled' : 'Enabled'} ${u.displayName}`, () =>
                      updateUser(u.id, { accountEnabled: !u.accountEnabled }),
                    );
                  if (u.accountEnabled) unlessProtected(u, toggle);
                  else toggle();
                }}
              >
                {u.accountEnabled ? 'Block sign-in' : 'Allow sign-in'}
              </MenuItem>
              <MenuItem
                icon={protectionOf(u) ? <LockClosed20Regular /> : <Delete20Regular />}
                onClick={() =>
                  unlessProtected(
                    u,
                    () =>
                      void (
                        confirm(`Delete ${u.userPrincipalName}? It can be restored for 30 days.`) &&
                        act(`Deleted ${u.displayName}`, () => deleteUser(u.id))
                      ),
                  )
                }
              >
                Delete
              </MenuItem>
            </MenuList>
          </MenuPopover>
        </Menu>
      ),
    },
  ];

  return (
    <>
      <PageHeader
        title="Users"
        subtitle="Entra ID user accounts"
        actions={
          <>
            <Button icon={<ArrowClockwise20Regular />} onClick={reload} disabled={loading}>
              Refresh
            </Button>
            <Button onClick={() => setRankingOpen(true)}>Manager ranking</Button>
            <Button icon={<ArrowUpload20Regular />} disabled={!data} onClick={() => setImporting(true)}>
              Import CSV
            </Button>
            <Button appearance="primary" icon={<Add20Regular />} onClick={() => setEditing('new')}>
              New user
            </Button>
          </>
        }
      />
      <ErrorBar error={error} />
      <DataTable
        rows={data?.users}
        columns={columns}
        getId={(u) => u.id}
        loading={loading}
        selectable
        selected={selected}
        onSelectionChange={setSelected}
        onRowClick={(u) => showUser(u)}
        exportName="users"
        searchText={(u) => [u.mail, ...(u.otherMails ?? []), u.mobilePhone, u.officeLocation, u.companyName].join(' ')}
        toolbar={
          <>
            <Button icon={<Building20Regular />} disabled={!selected.size} onClick={() => setBulkDept(true)}>
              Set department
            </Button>
            <Button
              icon={<PersonArrowLeft20Regular />}
              disabled={!selected.size}
              onClick={() => setOffboarding(data?.users.filter((u) => selected.has(u.id)) ?? [])}
            >
              Offboard
            </Button>
            <Button icon={<Tag20Regular />} disabled={!selected.size} onClick={() => setTagging(true)}>
              Tags
            </Button>
            <Button icon={<Certificate20Regular />} disabled={!selected.size} onClick={() => setBulkLicensing(true)}>
              Licenses
            </Button>
            <Menu>
              <MenuTrigger disableButtonEnhancement>
                <Button icon={<MoreHorizontal20Regular />} disabled={!selected.size}>
                  More
                </Button>
              </MenuTrigger>
              <MenuPopover>
                <MenuList>
                  <MenuItem icon={<PersonProhibited20Regular />} onClick={() => setBulkAction('block')}>
                    Block sign-in
                  </MenuItem>
                  <MenuItem icon={<PersonAvailable20Regular />} onClick={() => setBulkAction('allow')}>
                    Allow sign-in
                  </MenuItem>
                  <MenuItem icon={<Delete20Regular />} onClick={() => setBulkAction('delete')}>
                    Delete
                  </MenuItem>
                </MenuList>
              </MenuPopover>
            </Menu>
          </>
        }
      />
      {bulkAction && (
        <BulkActionDialog
          {...bulkActions[bulkAction]}
          users={selectedUsers}
          protectionOf={protectionOf}
          onClose={() => setBulkAction(null)}
          onDone={() => {
            if (bulkAction === 'delete') setSelected(new Set());
            setBulkAction(null);
            reload();
          }}
        />
      )}
      {bulkLicensing && data && (
        <BulkLicenseDialog
          users={selectedUsers}
          skus={data.skus}
          onClose={() => setBulkLicensing(false)}
          onDone={() => {
            setBulkLicensing(false);
            reload();
          }}
        />
      )}
      {tagging && data && (
        <BulkTagDialog
          users={selectedUsers}
          onClose={() => setTagging(false)}
          onDone={() => {
            setTagging(false);
            reload();
          }}
        />
      )}
      {detail && data && (
        <UserPanel
          user={detail}
          users={data.users}
          skuName={skuName}
          onClose={() => showUser(null)}
          onChanged={reload}
          onEdit={setEditing}
          onLicenses={setLicensing}
          onOpenUser={showUser}
          protection={protectionOf(detail)}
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

      {editing && data && (
        <UserDialog
          user={editing === 'new' ? undefined : editing}
          users={data.users}
          skus={data.skus}
          groups={data.groups}
          domains={data.domains.map((d: any) => d.id)}
          ranking={ranking}
          onClose={() => setEditing(null)}
          onSaved={(pw) => {
            setEditing(null);
            if (pw) setPwResult(pw);
            reload();
          }}
        />
      )}
      {importing && data && (
        <ImportDialog
          users={data.users}
          skus={data.skus}
          groups={data.groups}
          domains={data.domains.map((d: any) => d.id)}
          ranking={ranking}
          onClose={(created) => {
            setImporting(false);
            if (created) reload();
          }}
        />
      )}
      {licensing && data && (
        <LicenseDialog
          user={licensing}
          skus={data.skus}
          onClose={() => setLicensing(null)}
          onSaved={() => {
            setLicensing(null);
            reload();
          }}
        />
      )}
      {rankingOpen && (
        <RankingDialog
          config={ranking}
          users={data?.users ?? []}
          onClose={() => setRankingOpen(false)}
          onSave={(next) => {
            void saveRanking(next).then((saved) => {
              if (!saved)
                notify('warning', 'Saved in this browser. The shared user_data/ranking.json could not be updated.');
            });
            setRanking(next);
            setRankingOpen(false);
          }}
        />
      )}
      {bulkDept && data && (
        <BulkDepartmentDialog
          ids={[...selected]}
          departments={[...new Set(data.users.flatMap(userDepartments))].sort()}
          onClose={() => setBulkDept(false)}
          onDone={() => {
            setBulkDept(false);
            setSelected(new Set());
            reload();
          }}
        />
      )}
      <Dialog open={!!pwResult} onOpenChange={(_, d) => !d.open && setPwResult(null)}>
        <DialogSurface>
          <DialogBody>
            <DialogTitle>Temporary password</DialogTitle>
            <DialogContent className="form">
              <Text>{pwResult?.upn}</Text>
              <Input readOnly value={pwResult?.password ?? ''} />
              <Text size={200} className="muted">
                The user must change it at next sign-in. It will not be shown again.
              </Text>
            </DialogContent>
            <DialogActions>
              <Button onClick={() => navigator.clipboard.writeText(pwResult?.password ?? '')}>Copy</Button>
              <Button appearance="primary" onClick={() => setPwResult(null)}>
                Done
              </Button>
            </DialogActions>
          </DialogBody>
        </DialogSurface>
      </Dialog>
    </>
  );
}

function RankingDialog({
  config,
  users,
  onClose,
  onSave,
}: {
  config: RankingConfig;
  users: User[];
  onClose: () => void;
  onSave: (config: RankingConfig) => void;
}) {
  const [roles, setRoles] = useState({ ...config.roles });
  const [rules, setRules] = useState(() =>
    Object.entries(config.departments).map(([department, rule]) => ({ department, ...rule })),
  );
  const [error, setError] = useState('');
  const setRule = (index: number, value: Partial<(typeof rules)[number]>) =>
    setRules(rules.map((r, i) => (i === index ? { ...r, ...value } : r)));
  const save = () => {
    const names = rules.map((r) => r.department.trim().toLowerCase());
    const next = {
      ...config,
      roles,
      departments: Object.fromEntries(rules.map(({ department, ...rule }) => [department.trim(), rule])),
    };
    if (names.some((n) => !n || /[,;]/.test(n)) || new Set(names).size !== names.length || !validateRanking(next)) {
      setError('Enter distinct role names and departments, and select a function account where required.');
      return;
    }
    onSave(next);
  };
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface style={{ maxWidth: 720 }}>
        <DialogBody>
          <DialogTitle>Manager ranking configuration</DialogTitle>
          <DialogContent className="form">
            <Text>
              Highest to lowest: director → assistant → member. For multiple departments, the first department
              determines the manager.
            </Text>
            {(['director', 'assistant', 'member'] as const).map((role) => (
              <Field key={role} label={`${role} role name`}>
                <Input value={roles[role]} onChange={(_, d) => setRoles({ ...roles, [role]: d.value })} />
              </Field>
            ))}
            {rules.map((rule, index) => (
              <div key={index}>
                <Field label="Department">
                  <Input value={rule.department} onChange={(_, d) => setRule(index, { department: d.value })} />
                </Field>
                <Field label="Manager source">
                  <Select
                    value={rule.manager}
                    onChange={(_, d) => setRule(index, { manager: d.value as 'director' | 'function' })}
                  >
                    <option value="director">Department director</option>
                    <option value="function">Function account</option>
                  </Select>
                </Field>
                {rule.manager === 'function' && (
                  <Field label="Function account">
                    <Select
                      value={rule.functionAccount ?? ''}
                      onChange={(_, d) => setRule(index, { functionAccount: d.value })}
                    >
                      <option value="">Select account</option>
                      {users.map((u) => (
                        <option key={u.id} value={u.id}>
                          {u.displayName} ({u.userPrincipalName})
                        </option>
                      ))}
                    </Select>
                  </Field>
                )}
                <Button onClick={() => setRules(rules.filter((_, i) => i !== index))}>Remove department</Button>
              </div>
            ))}
            <Button onClick={() => setRules([...rules, { department: '', manager: 'director' }])}>
              Add department rule
            </Button>
            {error && <Text className="error-text">{error}</Text>}
            <Text>Settings are saved to user_data/ranking.json when the portal server is available.</Text>
          </DialogContent>
          <DialogActions>
            <Button onClick={() => downloadJson('ranking-config', config)}>Export saved JSON</Button>
            <Button
              onClick={() => {
                setRoles({ ...defaultRanking.roles });
                setRules([]);
              }}
            >
              Reset
            </Button>
            <Button onClick={onClose}>Cancel</Button>
            <Button appearance="primary" onClick={save}>
              Save
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

interface UserDialogProps {
  user?: User;
  users: User[];
  skus: Sku[];
  groups: Group[];
  domains: string[];
  ranking: RankingConfig;
  onClose: () => void;
  onSaved: (pw?: { upn: string; password: string }) => void;
}

const defaultDomain = (domains: string[]) =>
  domains.includes(onboarding.domain) ? onboarding.domain : (domains[0] ?? '');

function UserDialog({ user, users, skus, groups, domains, ranking, onClose, onSaved }: UserDialogProps) {
  const notify = useNotify();
  const isNew = !user;
  const [f, setF] = useState({
    givenName: user?.givenName ?? '',
    surname: user?.surname ?? '',
    displayName: user?.displayName ?? '',
    alias: user?.userPrincipalName.split('@')[0] ?? '',
    domain: user?.userPrincipalName.split('@')[1] ?? defaultDomain(domains),
    officeLocation: user?.officeLocation ?? '',
    companyName: user?.companyName ?? '',
    mobilePhone: user?.mobilePhone ?? '',
    usageLocation: user?.usageLocation ?? 'DE',
    accountEnabled: user?.accountEnabled ?? true,
    managerId: user?.manager?.id ?? '',
    secondaryMail: user?.otherMails?.[0] ?? '',
  });
  const [roles, setRoles] = useState(() => {
    const existing = user ? userRoles(user) : [];
    return existing.length ? existing : [{ department: '', role: user?.jobTitle ?? '' }];
  });
  const [licenses, setLicenses] = useState<Set<string>>(new Set());
  const [sendWelcome, setSendWelcome] = useState(false);
  const [busy, setBusy] = useState(false);
  const [automaticManager, setAutomaticManager] = useState(true);
  const [aliasEdited, setAliasEdited] = useState(!isNew);
  const [onb, setOnb] = useState({ role: '', location: '' });
  const suggestion = suggestManager(roles, users, ranking, user?.id);
  const managerId = automaticManager && suggestion.id ? suggestion.id : f.managerId;
  const set = (k: keyof typeof f) => (_: unknown, d: { value: string }) => setF({ ...f, [k]: d.value });
  const departments = useMemo(() => [...new Set(users.flatMap(userDepartments))].sort(), [users]);
  // Like the flow, the username follows the name ("vorname.nachname") until it is edited by hand.
  const alias = aliasEdited || !(f.givenName.trim() && f.surname.trim()) ? f.alias : mailAlias(f.givenName, f.surname);
  const onbGroups = onb.role ? onboardingGroups(onb.role, onb.location) : undefined;
  const setOnbRole = (role: string) => {
    // The Rolle becomes the first department unless one was typed in already.
    if (!roles[0].department.trim() || roles[0].department === onb.role)
      setRoles(roles.map((r, i) => (i === 0 ? { ...r, department: role } : r)));
    setOnb({ ...onb, role });
  };

  const save = async () => {
    if (onbGroups?.error) {
      notify('error', onbGroups.error, 'Save failed');
      return;
    }
    if (
      roles.some((r) => /[,;]/.test(r.department) || /[,;]/.test(r.role) || (!r.department.trim() && r.role.trim()))
    ) {
      notify(
        'error',
        'Each role needs a department; department and role names cannot contain commas or semicolons.',
        'Save failed',
      );
      return;
    }
    if (f.secondaryMail && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(f.secondaryMail.trim())) {
      notify('error', 'Enter a valid secondary email address.', 'Save failed');
      return;
    }
    setBusy(true);
    const props = {
      givenName: f.givenName || null,
      surname: f.surname || null,
      displayName: f.displayName || `${f.givenName} ${f.surname}`.trim(),
      jobTitle:
        roles
          .filter((r) => r.department.trim())
          .map((r) => r.role.trim())
          .join(', ') || null,
      department:
        roles
          .map((r) => r.department.trim())
          .filter(Boolean)
          .join(', ') || null,
      officeLocation: f.officeLocation || null,
      companyName: f.companyName || null,
      mobilePhone: f.mobilePhone || null,
      usageLocation: f.usageLocation || null,
      accountEnabled: f.accountEnabled,
      otherMails: f.secondaryMail.trim()
        ? [f.secondaryMail.trim(), ...(user?.otherMails?.slice(1) ?? [])]
        : (user?.otherMails?.slice(1) ?? []),
    };
    let pw: { upn: string; password: string } | undefined;
    try {
      let id = user?.id;
      if (isNew) {
        const upn = `${alias}@${f.domain}`;
        const resolved = resolveGroups(onbGroups?.groups ?? [], groups);
        const result = await onboardUser(
          {
            givenName: f.givenName,
            surname: f.surname,
            displayName: props.displayName,
            alias,
            upn,
            role: props.department ?? '',
            location: onbGroups?.location ?? '',
            position: props.jobTitle ?? '',
            email: f.secondaryMail.trim(),
          },
          {
            groupIds: resolved.ids,
            licenses: [...licenses],
            managerId,
            sendWelcome,
            usageLocation: f.usageLocation || undefined,
            // The dialog's own fields win over the flow defaults (e.g. office location from the Vertretung).
            extra: {
              ...props,
              ...(!props.officeLocation && onbGroups?.location && { officeLocation: onbGroups.location }),
            },
          },
        );
        pw = { upn, password: result.password };
        const failures = [...resolved.warnings, ...result.failures];
        if (failures.length) notify('error', `Account created. ${failures.join('; ')}`, 'Some setup steps failed');
        else notify('success', `Created ${props.displayName}`);
        onSaved(pw);
        return;
      } else {
        await updateUser(id!, props);
      }
      if (managerId !== (user?.manager?.id ?? '')) await setManager(id!, managerId || null);
      notify('success', isNew ? `Created ${props.displayName}` : `Saved ${props.displayName}`);
      onSaved(pw);
    } catch (e) {
      notify('error', errMsg(e), 'Save failed');
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface style={{ maxWidth: 720 }}>
        <DialogBody>
          <DialogTitle>{isNew ? 'New user' : user.displayName}</DialogTitle>
          <DialogContent className="form">
            <div className="form-row">
              <Field label="First name">
                <Input value={f.givenName} onChange={set('givenName')} />
              </Field>
              <Field label="Last name">
                <Input value={f.surname} onChange={set('surname')} />
              </Field>
            </div>
            <Field label="Display name" required>
              <Input
                value={f.displayName}
                placeholder={`${f.givenName} ${f.surname}`.trim()}
                onChange={set('displayName')}
              />
            </Field>
            <div className="form-row">
              <Field label="Username" required>
                <Input
                  value={alias}
                  disabled={!isNew}
                  onChange={(_, d) => {
                    setAliasEdited(true);
                    setF({ ...f, alias: d.value });
                  }}
                />
              </Field>
              <Field label="Domain">
                <Select value={f.domain} disabled={!isNew} onChange={set('domain')}>
                  {domains.map((d) => (
                    <option key={d}>{d}</option>
                  ))}
                </Select>
              </Field>
            </div>
            {isNew && (
              <>
                <div className="form-row">
                  <Field label="Rolle (onboarding groups)">
                    <Select value={onb.role} onChange={(_, d) => setOnbRole(d.value)}>
                      <option value="">— none, no groups —</option>
                      {onboardingRoles().map((r) => (
                        <option key={r}>{r}</option>
                      ))}
                    </Select>
                  </Field>
                  <Field label="Vertretung">
                    <Select value={onb.location} onChange={(_, d) => setOnb({ ...onb, location: d.value })}>
                      <option value="">—</option>
                      {onboardingLocations().map((l) => (
                        <option key={l}>{l}</option>
                      ))}
                    </Select>
                  </Field>
                </div>
                {onbGroups && (
                  <Text size={200} className={onbGroups.error ? 'error-text' : 'muted'}>
                    {onbGroups.error ?? `Groups: ${onbGroups.groups.join(', ')}`}
                  </Text>
                )}
              </>
            )}
            <datalist id="user-departments">
              {departments.map((d) => (
                <option key={d} value={d} />
              ))}
            </datalist>
            {roles.map((assignment, index) => (
              <div className="form-row" key={index}>
                <Field label="Department">
                  <Input
                    list="user-departments"
                    value={assignment.department}
                    onChange={(_, d) =>
                      setRoles(roles.map((r, i) => (i === index ? { ...r, department: d.value } : r)))
                    }
                  />
                </Field>
                <Field label="Role / job title">
                  <Input
                    value={assignment.role}
                    onChange={(_, d) => setRoles(roles.map((r, i) => (i === index ? { ...r, role: d.value } : r)))}
                  />
                </Field>
                {roles.length > 1 && (
                  <Button onClick={() => setRoles(roles.filter((_, i) => i !== index))}>Remove</Button>
                )}
              </div>
            ))}
            <Button onClick={() => setRoles([...roles, { department: '', role: '' }])}>Add department and role</Button>
            <Field label="Student or secondary email" hint="Stored as an alternate email address, not a mailbox alias.">
              <Input type="email" value={f.secondaryMail} onChange={set('secondaryMail')} />
            </Field>
            {isNew && (
              <Checkbox
                label="Send the welcome email with the temporary password to the secondary address"
                checked={sendWelcome}
                disabled={!f.secondaryMail.trim()}
                onChange={(_, d) => setSendWelcome(d.checked === true)}
              />
            )}
            <div className="form-row">
              <Field label="Office">
                <Input value={f.officeLocation} onChange={set('officeLocation')} />
              </Field>
              <Field label="Company">
                <Input value={f.companyName} onChange={set('companyName')} />
              </Field>
            </div>
            <div className="form-row">
              <Field label="Mobile phone">
                <Input value={f.mobilePhone} onChange={set('mobilePhone')} />
              </Field>
              <Field label="Usage location (ISO country, needed for licenses)">
                <Input value={f.usageLocation} maxLength={2} onChange={set('usageLocation')} />
              </Field>
            </div>
            <Field label="Manager">
              <Select
                value={managerId}
                onChange={(_, d) => {
                  setAutomaticManager(false);
                  setF({ ...f, managerId: d.value });
                }}
              >
                <option value="">— none —</option>
                {users
                  .filter((u) => u.id !== user?.id)
                  .sort((a, b) => (a.displayName ?? '').localeCompare(b.displayName ?? ''))
                  .map((u) => (
                    <option key={u.id} value={u.id}>
                      {u.displayName} ({u.userPrincipalName})
                    </option>
                  ))}
              </Select>
            </Field>
            <Checkbox
              label="Automatically choose manager from the first department"
              checked={automaticManager}
              onChange={(_, d) => setAutomaticManager(d.checked === true)}
            />
            {automaticManager && <Text>{suggestion.message} If unresolved, the current manual selection is kept.</Text>}
            <Switch
              label="Sign-in allowed"
              checked={f.accountEnabled}
              onChange={(_, d) => setF({ ...f, accountEnabled: d.checked })}
            />
            {isNew && (
              <Field label="Licenses (a license with Exchange Online creates the user's mailbox)">
                {skus.map((s) => (
                  <Checkbox
                    key={s.skuId}
                    label={`${s.skuPartNumber} (${s.prepaidUnits.enabled - s.consumedUnits} free)`}
                    checked={licenses.has(s.skuId)}
                    onChange={(_, d) => {
                      const n = new Set(licenses);
                      d.checked ? n.add(s.skuId) : n.delete(s.skuId);
                      setLicenses(n);
                    }}
                  />
                ))}
              </Field>
            )}
          </DialogContent>
          <DialogActions>
            <Button onClick={onClose}>Cancel</Button>
            <Button
              appearance="primary"
              disabled={busy || (isNew && (!alias || (sendWelcome && !f.secondaryMail.trim())))}
              onClick={save}
            >
              {busy ? 'Saving…' : 'Save'}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

function LicenseDialog({
  user,
  skus,
  onClose,
  onSaved,
}: {
  user: User;
  skus: Sku[];
  onClose: () => void;
  onSaved: () => void;
}) {
  const notify = useNotify();
  const initial = new Set((user.assignedLicenses ?? []).map((l) => l.skuId));
  const [sel, setSel] = useState(new Set(initial));
  const [busy, setBusy] = useState(false);

  const save = async () => {
    setBusy(true);
    try {
      if (!user.usageLocation) await updateUser(user.id, { usageLocation: 'DE' });
      await assignLicenses(
        user.id,
        [...sel].filter((s) => !initial.has(s)),
        [...initial].filter((s) => !sel.has(s)),
      );
      notify('success', `Licenses updated for ${user.displayName}`);
      onSaved();
    } catch (e) {
      notify('error', errMsg(e), 'License update failed');
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>Licenses – {user.displayName}</DialogTitle>
          <DialogContent className="form">
            {skus.map((s) => (
              <Checkbox
                key={s.skuId}
                label={`${s.skuPartNumber} (${s.consumedUnits}/${s.prepaidUnits.enabled} used)`}
                checked={sel.has(s.skuId)}
                onChange={(_, d) => {
                  const n = new Set(sel);
                  d.checked ? n.add(s.skuId) : n.delete(s.skuId);
                  setSel(n);
                }}
              />
            ))}
          </DialogContent>
          <DialogActions>
            <Button onClick={onClose}>Cancel</Button>
            <Button appearance="primary" disabled={busy} onClick={save}>
              Apply
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

interface BulkAction {
  title: string;
  verb: string;
  /** Whether the action changes this user at all (blocking an already blocked account does not). */
  applies: (u: User) => boolean;
  /** Protected accounts are skipped; they need the UPN typed in, one at a time, in the details panel. */
  guarded: boolean;
  note?: string;
  run: (u: User) => Promise<unknown>;
}

const bulkActions: Record<'block' | 'allow' | 'delete', BulkAction> = {
  block: {
    title: 'Block sign-in',
    verb: 'Blocked',
    applies: (u) => !!u.accountEnabled,
    guarded: true,
    run: (u) => updateUser(u.id, { accountEnabled: false }),
  },
  allow: {
    title: 'Allow sign-in',
    verb: 'Allowed sign-in for',
    applies: (u) => !u.accountEnabled,
    guarded: false,
    run: (u) => updateUser(u.id, { accountEnabled: true }),
  },
  delete: {
    title: 'Delete',
    verb: 'Deleted',
    applies: () => true,
    guarded: true,
    note: 'Deleted accounts can be restored for 30 days.',
    run: (u) => deleteUser(u.id),
  },
};

/** Runs one action on every selected user it applies to, skipping protected accounts for risky actions. */
function BulkActionDialog({
  title,
  verb,
  applies,
  guarded,
  note,
  run,
  users,
  protectionOf,
  onClose,
  onDone,
}: BulkAction & {
  users: User[];
  protectionOf: (u: User) => string | undefined;
  onClose: () => void;
  onDone: () => void;
}) {
  const notify = useNotify();
  const [busy, setBusy] = useState(false);
  const relevant = users.filter(applies);
  const skipped = guarded ? relevant.filter((u) => protectionOf(u)) : [];
  const targets = relevant.filter((u) => !skipped.includes(u));
  const apply = async () => {
    setBusy(true);
    const results = await Promise.allSettled(targets.map(run));
    const failed = targets.filter((_, i) => results[i].status === 'rejected');
    if (failed.length)
      notify(
        'warning',
        `Failed for ${failed.map((u) => u.displayName).join(', ')}`,
        `${verb} ${targets.length - failed.length} of ${targets.length} users`,
      );
    else notify('success', `${verb} ${targets.length} users`);
    setBusy(false);
    onDone();
  };
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && !busy && onClose()}>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>
            {title}: {targets.length} of {users.length} selected users
          </DialogTitle>
          <DialogContent className="form">
            {targets.length > 0 && <Text>{targets.map((u) => u.userPrincipalName).join(', ')}</Text>}
            {relevant.length < users.length && (
              <Text className="muted">{users.length - relevant.length} selected users already have this state.</Text>
            )}
            {skipped.length > 0 && (
              <Text className="error-text">
                Skipped because they are protected:{' '}
                {skipped.map((u) => `${u.displayName} (${protectionOf(u)})`).join(', ')}. Do these one at a time from
                their details panel.
              </Text>
            )}
            {note && <Text>{note}</Text>}
          </DialogContent>
          <DialogActions>
            <Button disabled={busy} onClick={onClose}>
              Cancel
            </Button>
            <Button appearance="primary" disabled={busy || !targets.length} onClick={apply}>
              {busy ? 'Working…' : `${title} (${targets.length})`}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

/** Adds or removes licenses on several users; licenses not changed here stay as they are. */
function BulkLicenseDialog({
  users,
  skus,
  onClose,
  onDone,
}: {
  users: User[];
  skus: Sku[];
  onClose: () => void;
  onDone: () => void;
}) {
  const notify = useNotify();
  const [changes, setChanges] = useState<Record<string, 'add' | 'remove'>>({});
  const [busy, setBusy] = useState(false);
  const has = (u: User, skuId: string) => (u.assignedLicenses ?? []).some((l) => l.skuId === skuId);
  const count = (skuId: string) => users.filter((u) => has(u, skuId)).length;
  const plan = users
    .map((u) => ({
      user: u,
      add: Object.keys(changes).filter((s) => changes[s] === 'add' && !has(u, s)),
      remove: Object.keys(changes).filter((s) => changes[s] === 'remove' && has(u, s)),
    }))
    .filter((p) => p.add.length || p.remove.length);
  const short = skus.filter(
    (s) => changes[s.skuId] === 'add' && s.prepaidUnits.enabled - s.consumedUnits < users.length - count(s.skuId),
  );
  const apply = async () => {
    setBusy(true);
    const results = await Promise.allSettled(
      plan.map(async ({ user, add, remove }) => {
        if (add.length && !user.usageLocation) await updateUser(user.id, { usageLocation: 'DE' });
        await assignLicenses(user.id, add, remove);
      }),
    );
    const failed = plan.filter((_, i) => results[i].status === 'rejected');
    if (failed.length)
      notify(
        'warning',
        `Failed for ${failed.map((p) => p.user.displayName).join(', ')}`,
        `Licenses updated for ${plan.length - failed.length} of ${plan.length} users`,
      );
    else notify('success', `Licenses updated for ${plan.length} users`);
    setBusy(false);
    onDone();
  };
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && !busy && onClose()}>
      <DialogSurface style={{ maxWidth: 640 }}>
        <DialogBody>
          <DialogTitle>Licenses for {users.length} users</DialogTitle>
          <DialogContent className="form">
            <table className="import-table">
              <thead>
                <tr>
                  <th>License</th>
                  <th>Free</th>
                  <th>Selected users with it</th>
                  <th>Change</th>
                </tr>
              </thead>
              <tbody>
                {skus.map((s) => {
                  const n = count(s.skuId);
                  return (
                    <tr key={s.skuId}>
                      <td>{s.skuPartNumber}</td>
                      <td>{s.prepaidUnits.enabled - s.consumedUnits}</td>
                      <td>{n === users.length ? 'all' : n === 0 ? 'none' : `${n} of ${users.length}`}</td>
                      <td>
                        <Select
                          size="small"
                          value={changes[s.skuId] ?? 'keep'}
                          disabled={busy}
                          onChange={(_, d) => {
                            const next = { ...changes };
                            if (d.value === 'add' || d.value === 'remove') next[s.skuId] = d.value;
                            else delete next[s.skuId];
                            setChanges(next);
                          }}
                        >
                          <option value="keep">Keep as is</option>
                          <option value="add" disabled={n === users.length}>
                            Add to all
                          </option>
                          <option value="remove" disabled={n === 0}>
                            Remove from all
                          </option>
                        </Select>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
            {short.length > 0 && (
              <Text className="error-text">
                Not enough free licenses of {short.map((s) => s.skuPartNumber).join(', ')}.
              </Text>
            )}
            <Text>
              {plan.length} of {users.length} selected users will change.
            </Text>
          </DialogContent>
          <DialogActions>
            <Button disabled={busy} onClick={onClose}>
              Cancel
            </Button>
            <Button appearance="primary" disabled={busy || !plan.length || short.length > 0} onClick={apply}>
              {busy ? 'Saving…' : 'Apply'}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

export function BulkDepartmentDialog({
  ids,
  departments,
  onClose,
  onDone,
}: {
  ids: string[];
  departments: string[];
  onClose: () => void;
  onDone: () => void;
}) {
  const notify = useNotify();
  const [dept, setDept] = useState('');
  const [busy, setBusy] = useState(false);

  const apply = async () => {
    setBusy(true);
    const results = await Promise.allSettled(ids.map((id) => updateUser(id, { department: dept || null })));
    const failed = results.filter((r) => r.status === 'rejected').length;
    notify(failed ? 'warning' : 'success', `Department set for ${ids.length - failed} of ${ids.length} users`);
    setBusy(false);
    onDone();
  };

  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>Set department for {ids.length} users</DialogTitle>
          <DialogContent>
            <Field label="Department (leave empty to clear)">
              <Input list="bulk-departments" value={dept} onChange={(_, d) => setDept(d.value)} />
              <datalist id="bulk-departments">
                {departments.map((d) => (
                  <option key={d} value={d} />
                ))}
              </datalist>
            </Field>
          </DialogContent>
          <DialogActions>
            <Button onClick={onClose}>Cancel</Button>
            <Button appearance="primary" disabled={busy} onClick={apply}>
              Apply
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

interface ImportResult {
  line: number;
  name: string;
  upn: string;
  password: string;
  status: string;
}

/** Bulk version of the onboarding flow: the preview replaces the approval, then every ready row is created in turn. */
function ImportDialog({
  users,
  skus,
  groups,
  domains,
  ranking,
  onClose,
}: {
  users: User[];
  skus: Sku[];
  groups: Group[];
  domains: string[];
  ranking: RankingConfig;
  onClose: (created: boolean) => void;
}) {
  const notify = useNotify();
  const [rows, setRows] = useState<ImportRow[]>([]);
  const [fileError, setFileError] = useState('');
  const [domain, setDomain] = useState(defaultDomain(domains));
  const [licenses, setLicenses] = useState<Set<string>>(new Set());
  const [sendWelcome, setSendWelcome] = useState(true);
  const [automaticManager, setAutomaticManager] = useState(true);
  const [progress, setProgress] = useState<number | null>(null);
  const [results, setResults] = useState<ImportResult[]>([]);
  const plan = useMemo(() => planImport(rows, users, domain), [rows, users, domain]);
  const ready = useMemo(() => plan.filter((p) => !p.errors.length), [plan]);
  const groupWarnings = useMemo(
    () => resolveGroups([...new Set(ready.flatMap((p) => p.groups))], groups).warnings,
    [ready, groups],
  );
  const short = skus.filter((s) => licenses.has(s.skuId) && s.prepaidUnits.enabled - s.consumedUnits < ready.length);

  const load = async (file?: File) => {
    if (!file) return;
    try {
      setRows(readImportRows(await file.text()));
      setFileError('');
      setResults([]);
    } catch (e) {
      setRows([]);
      setFileError(errMsg(e));
    }
  };

  const run = async () => {
    const out: ImportResult[] = [];
    for (const [i, p] of ready.entries()) {
      setProgress(i);
      const resolved = resolveGroups(p.groups, groups);
      const manager = automaticManager
        ? suggestManager([{ department: p.role, role: p.position }], users, ranking).id
        : undefined;
      try {
        const r = await onboardUser(p, {
          groupIds: resolved.ids,
          licenses: [...licenses],
          managerId: manager,
          sendWelcome: sendWelcome && !!p.email,
        });
        const issues = [...resolved.warnings, ...r.failures];
        out.push({
          line: p.line,
          name: p.displayName,
          upn: p.upn,
          password: r.password,
          status: issues.join('; ') || 'Created',
        });
      } catch (e) {
        out.push({ line: p.line, name: p.displayName, upn: p.upn, password: '', status: `Not created: ${errMsg(e)}` });
      }
      setResults([...out]);
    }
    setProgress(null);
    const created = out.filter((r) => r.password).length;
    notify(created === ready.length ? 'success' : 'warning', `Created ${created} of ${ready.length} accounts`);
  };

  const running = progress !== null;
  const done = results.length > 0 && !running;
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && !running && onClose(done)}>
      <DialogSurface style={{ maxWidth: 1100 }}>
        <DialogBody>
          <DialogTitle>Import new members from CSV</DialogTitle>
          <DialogContent className="form">
            {!done && (
              <>
                <Text>
                  Columns: Vorname, Nachname, Rolle, Vertretung, Position, E-Mail (separated by ; or ,). A Microsoft
                  Forms export saved as CSV works too. Each account gets vorname.nachname@{domain}, the base groups and
                  the groups of its Rolle and Vertretung.
                </Text>
                <div className="form-row">
                  <Field label="CSV file">
                    <input
                      type="file"
                      accept=".csv,text/csv"
                      disabled={running}
                      onChange={(e) => void load(e.target.files?.[0])}
                    />
                  </Field>
                  <Field label="Domain">
                    <Select value={domain} disabled={running} onChange={(_, d) => setDomain(d.value)}>
                      {domains.map((d) => (
                        <option key={d}>{d}</option>
                      ))}
                    </Select>
                  </Field>
                </div>
                <Button onClick={() => download('new-members.csv', onboardingCsvTemplate(), 'text/csv;charset=utf-8')}>
                  Download template
                </Button>
                {fileError && <Text className="error-text">{fileError}</Text>}
              </>
            )}
            {(done ? results.length : plan.length) > 0 && (
              <div className="table-scroll" style={{ maxHeight: 360 }}>
                <table className="import-table">
                  <thead>
                    <tr>
                      <th>Line</th>
                      <th>Name</th>
                      <th>Account</th>
                      {done ? (
                        <th>Result</th>
                      ) : (
                        <>
                          <th>Rolle</th>
                          <th>Vertretung</th>
                          <th>Position</th>
                          <th>E-Mail</th>
                          <th>Groups</th>
                          <th>Check</th>
                        </>
                      )}
                    </tr>
                  </thead>
                  <tbody>
                    {done
                      ? results.map((r) => (
                          <tr key={r.line}>
                            <td>{r.line}</td>
                            <td>{r.name}</td>
                            <td>{r.upn}</td>
                            <td className={r.status === 'Created' ? undefined : 'error-text'}>{r.status}</td>
                          </tr>
                        ))
                      : plan.map((p) => (
                          <tr key={p.line}>
                            <td>{p.line}</td>
                            <td>{p.displayName}</td>
                            <td>{p.upn}</td>
                            <td>{p.role}</td>
                            <td>{p.location}</td>
                            <td>{p.position}</td>
                            <td>{p.email}</td>
                            <td>{p.groups.join(', ')}</td>
                            <td className={p.errors.length ? 'error-text' : undefined}>
                              {p.errors.join('; ') || 'Ready'}
                            </td>
                          </tr>
                        ))}
                  </tbody>
                </table>
              </div>
            )}
            {!done && plan.length > 0 && (
              <>
                <Text>
                  {ready.length} of {plan.length} rows ready; rows with problems are skipped.
                </Text>
                {groupWarnings.map((w) => (
                  <Text key={w} size={200} className="muted">
                    {w}; add it manually if needed.
                  </Text>
                ))}
                <Field label="Licenses for every new account">
                  {skus.map((s) => (
                    <Checkbox
                      key={s.skuId}
                      label={`${s.skuPartNumber} (${s.prepaidUnits.enabled - s.consumedUnits} free)`}
                      checked={licenses.has(s.skuId)}
                      disabled={running}
                      onChange={(_, d) => {
                        const n = new Set(licenses);
                        d.checked ? n.add(s.skuId) : n.delete(s.skuId);
                        setLicenses(n);
                      }}
                    />
                  ))}
                </Field>
                {short.length > 0 && (
                  <Text className="error-text">
                    Not enough free licenses of {short.map((s) => s.skuPartNumber).join(', ')} for {ready.length}{' '}
                    accounts.
                  </Text>
                )}
                <Checkbox
                  label="Send the welcome email with the temporary password to the E-Mail column"
                  checked={sendWelcome}
                  disabled={running}
                  onChange={(_, d) => setSendWelcome(d.checked === true)}
                />
                <Checkbox
                  label="Set the manager from the manager ranking (Rolle as department)"
                  checked={automaticManager}
                  disabled={running}
                  onChange={(_, d) => setAutomaticManager(d.checked === true)}
                />
              </>
            )}
            {running && (
              <Text>
                Creating {(progress ?? 0) + 1} of {ready.length}…
              </Text>
            )}
            {done && (
              <Text>
                Download the results now: they contain the temporary passwords, which are not shown again. Accounts
                whose welcome email failed still need their password handed over.
              </Text>
            )}
          </DialogContent>
          <DialogActions>
            {done ? (
              <>
                <Button
                  onClick={() =>
                    downloadCsv(
                      'new-members-passwords',
                      results.map(({ name, upn, password, status }) => ({ name, upn, password, status })),
                    )
                  }
                >
                  Download results (with passwords)
                </Button>
                <Button appearance="primary" onClick={() => onClose(true)}>
                  Done
                </Button>
              </>
            ) : (
              <>
                <Button disabled={running} onClick={() => onClose(false)}>
                  Cancel
                </Button>
                <Button appearance="primary" disabled={running || !ready.length || short.length > 0} onClick={run}>
                  {running ? 'Creating…' : `Create ${ready.length} accounts`}
                </Button>
              </>
            )}
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
