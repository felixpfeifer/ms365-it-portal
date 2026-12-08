import { useState } from 'react';
import {
  Badge,
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Field,
  Input,
  Radio,
  RadioGroup,
  Select,
  Spinner,
  Textarea,
} from '@fluentui/react-components';
import { Add20Regular, ArrowClockwise20Regular, Delete20Regular, PersonAdd20Regular } from '@fluentui/react-icons';
import {
  addGroupMember,
  createGroup,
  deleteGroup,
  graphAll,
  groupKind,
  listGroupMembers,
  listGroups,
  listUsers,
  removeGroupMember,
  type Group,
  type User,
} from '../api/graph';
import { addDistributionGroupMember, createDistributionGroup, removeDistributionGroupMember } from '../api/exchange';
import { useAsync } from '../hooks';
import { DataTable, type Column } from '../components/DataTable';
import { ErrorBar, PageHeader } from '../components/Page';
import { useNotify } from '../components/Notify';
import { errMsg, fmtDate } from '../utils/format';

const KIND_COLOR: Record<string, 'brand' | 'success' | 'warning' | 'informative'> = {
  'Microsoft 365': 'brand',
  Security: 'success',
  Distribution: 'warning',
  'Mail-enabled security': 'informative',
};

export default function Groups() {
  const notify = useNotify();
  const { data, error, loading, reload } = useAsync(async () => {
    const [groups, users] = await Promise.all([listGroups(), listUsers()]);
    return { groups, users };
  });
  const [open, setOpen] = useState<Group | null>(null);
  const [creating, setCreating] = useState(false);

  const columns: Column<Group>[] = [
    { key: 'displayName', label: 'Name' },
    {
      key: 'kind',
      label: 'Type',
      value: groupKind,
      render: (g) => (
        <Badge color={KIND_COLOR[groupKind(g)]} appearance="tint">
          {groupKind(g)}
        </Badge>
      ),
    },
    {
      key: 'membership',
      label: 'Membership',
      value: (g) => (g.groupTypes.includes('DynamicMembership') ? 'Dynamic' : 'Assigned'),
    },
    { key: 'mail', label: 'Email' },
    { key: 'visibility', label: 'Visibility' },
    { key: 'description', label: 'Description' },
    { key: 'createdDateTime', label: 'Created', render: (g) => fmtDate(g.createdDateTime) },
  ];

  return (
    <>
      <PageHeader
        title="Groups"
        subtitle="Microsoft 365, security and distribution groups"
        actions={
          <>
            <Button icon={<ArrowClockwise20Regular />} onClick={reload} disabled={loading}>
              Refresh
            </Button>
            <Button appearance="primary" icon={<Add20Regular />} onClick={() => setCreating(true)}>
              New group
            </Button>
          </>
        }
      />
      <ErrorBar error={error} />
      <DataTable
        rows={data?.groups}
        columns={columns}
        getId={(g) => g.id}
        loading={loading}
        onRowClick={setOpen}
        exportName="groups"
      />
      {open && data && (
        <MembersDialog
          group={open}
          users={data.users}
          onClose={() => setOpen(null)}
          onDeleted={() => {
            setOpen(null);
            reload();
          }}
        />
      )}
      {creating && (
        <CreateGroupDialog
          onClose={() => setCreating(false)}
          onCreated={() => {
            setCreating(false);
            notify('success', 'Group created – it may take a minute to appear');
            setTimeout(reload, 3000);
          }}
        />
      )}
    </>
  );
}

function CreateGroupDialog({ onClose, onCreated }: { onClose: () => void; onCreated: () => void }) {
  const notify = useNotify();
  const [type, setType] = useState('m365');
  const [name, setName] = useState('');
  const [alias, setAlias] = useState('');
  const [domain, setDomain] = useState('');
  const [desc, setDesc] = useState('');
  const [visibility, setVisibility] = useState('Private');
  const [busy, setBusy] = useState(false);
  const { data: domains } = useAsync(() =>
    graphAll<any>('/domains').then((d) => d.filter((x) => x.isVerified).map((x) => x.id as string)),
  );

  const nick =
    alias ||
    name
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '-')
      .replace(/^-|-$/g, '');

  const save = async () => {
    setBusy(true);
    try {
      if (type === 'dl') {
        await createDistributionGroup(name, nick, `${nick}@${domain || domains?.[0]}`);
      } else {
        await createGroup({
          displayName: name,
          description: desc || undefined,
          mailNickname: nick,
          mailEnabled: type === 'm365',
          securityEnabled: type === 'security',
          groupTypes: type === 'm365' ? ['Unified'] : [],
          ...(type === 'm365' ? { visibility } : {}),
        });
      }
      onCreated();
    } catch (e) {
      notify('error', errMsg(e), 'Create group failed');
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>New group</DialogTitle>
          <DialogContent className="form">
            <Field label="Type">
              <RadioGroup value={type} onChange={(_, d) => setType(d.value)}>
                <Radio value="m365" label="Microsoft 365 (shared mailbox, calendar, Teams-ready)" />
                <Radio value="security" label="Security group" />
                <Radio value="dl" label="Distribution list (Exchange)" />
              </RadioGroup>
            </Field>
            <Field label="Name" required>
              <Input value={name} onChange={(_, d) => setName(d.value)} />
            </Field>
            <div className="form-row">
              <Field label="Alias / mail nickname">
                <Input value={alias} placeholder={nick} onChange={(_, d) => setAlias(d.value)} />
              </Field>
              {type === 'dl' ? (
                <Field label="Domain">
                  <Select value={domain} onChange={(_, d) => setDomain(d.value)}>
                    {domains?.map((d) => (
                      <option key={d}>{d}</option>
                    ))}
                  </Select>
                </Field>
              ) : type === 'm365' ? (
                <Field label="Privacy">
                  <Select value={visibility} onChange={(_, d) => setVisibility(d.value)}>
                    <option>Private</option>
                    <option>Public</option>
                  </Select>
                </Field>
              ) : (
                <div />
              )}
            </div>
            {type !== 'dl' && (
              <Field label="Description">
                <Textarea value={desc} onChange={(_, d) => setDesc(d.value)} />
              </Field>
            )}
          </DialogContent>
          <DialogActions>
            <Button onClick={onClose}>Cancel</Button>
            <Button appearance="primary" disabled={!name || busy} onClick={save}>
              Create
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

function MembersDialog({
  group,
  users,
  onClose,
  onDeleted,
}: {
  group: Group;
  users: User[];
  onClose: () => void;
  onDeleted: () => void;
}) {
  const notify = useNotify();
  const dynamic = group.groupTypes.includes('DynamicMembership');
  const exchangeManaged = group.mailEnabled && !group.groupTypes.includes('Unified');
  const { data: members, loading, reload, error } = useAsync(() => listGroupMembers(group.id), [group.id]);
  const [sel, setSel] = useState<Set<string>>(new Set());
  const [toAdd, setToAdd] = useState('');

  const add = async () => {
    const user = users.find((candidate) => candidate.userPrincipalName === toAdd);
    if (!user) {
      notify('error', 'Select a user from the filtered suggestions', 'Add member failed');
      return;
    }
    try {
      if (exchangeManaged) {
        await addDistributionGroupMember(group.mail ?? group.id, user.userPrincipalName);
      } else {
        await addGroupMember(group.id, user.id);
      }
      setToAdd('');
      notify('success', `${user.displayName} added to ${group.displayName}`);
      reload();
      if (exchangeManaged) setTimeout(reload, 3000);
    } catch (e) {
      notify('error', errMsg(e), 'Add member failed');
    }
  };
  const remove = async () => {
    const selectedMembers = (members ?? []).filter((member) => sel.has(member.id));
    const res = await Promise.allSettled(
      selectedMembers.map((member) =>
        exchangeManaged
          ? removeDistributionGroupMember(group.mail ?? group.id, member.userPrincipalName ?? member.mail)
          : removeGroupMember(group.id, member.id),
      ),
    );
    const failed = res.filter((r) => r.status === 'rejected').length;
    if (failed) notify('warning', `${failed} removals failed`);
    setSel(new Set());
    reload();
  };
  const del = async () => {
    if (!confirm(`Delete group "${group.displayName}"?`)) return;
    try {
      await deleteGroup(group.id);
      notify('success', `Deleted ${group.displayName}`);
      onDeleted();
    } catch (e) {
      notify('error', errMsg(e), 'Delete failed');
    }
  };

  const memberIds = new Set(members?.map((m) => m.id));

  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface style={{ maxWidth: 900 }}>
        <DialogBody>
          <DialogTitle>{group.displayName}</DialogTitle>
          <DialogContent className="form">
            {group.membershipRule && <code>{group.membershipRule}</code>}
            {error && <ErrorBar error={error} />}
            {!dynamic && (
              <div style={{ display: 'flex', gap: 8 }}>
                <Input
                  list={`group-member-options-${group.id}`}
                  value={toAdd}
                  onChange={(_, d) => setToAdd(d.value)}
                  placeholder="Filter users by name or UPN…"
                  style={{ flex: 1 }}
                />
                <datalist id={`group-member-options-${group.id}`}>
                  {users
                    .filter((u) => !memberIds.has(u.id))
                    .map((u) => (
                      <option key={u.id} value={u.userPrincipalName}>
                        {u.displayName}
                      </option>
                    ))}
                </datalist>
                <Button icon={<PersonAdd20Regular />} disabled={!toAdd} onClick={add}>
                  Add
                </Button>
              </div>
            )}
            {loading && !members ? (
              <Spinner />
            ) : (
              <DataTable
                rows={members}
                columns={[
                  { key: 'displayName', label: 'Name' },
                  { key: 'userPrincipalName', label: 'UPN' },
                  { key: 'type', label: 'Type', value: (m: any) => m['@odata.type']?.split('.').pop() },
                ]}
                getId={(m: any) => m.id}
                selectable={!dynamic}
                selected={sel}
                onSelectionChange={setSel}
                exportName={`members-${group.displayName}`}
                pageSize={15}
                toolbar={
                  !dynamic && (
                    <Button icon={<Delete20Regular />} disabled={!sel.size} onClick={remove}>
                      Remove
                    </Button>
                  )
                }
              />
            )}
          </DialogContent>
          <DialogActions>
            <Button icon={<Delete20Regular />} onClick={del}>
              Delete group
            </Button>
            <Button appearance="primary" onClick={onClose}>
              Close
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
