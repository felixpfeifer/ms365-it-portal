import { useMemo, useState } from 'react';
import {
  Badge,
  Button,
  Combobox,
  Option,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Field,
  Input,
  MessageBar,
  MessageBarBody,
  Radio,
  RadioGroup,
  Select,
  Spinner,
  Switch,
  Text,
  Textarea,
} from '@fluentui/react-components';
import { Add20Regular, ArrowClockwise20Regular, Delete20Regular, PersonAdd20Regular } from '@fluentui/react-icons';
import {
  addFullAccess,
  addSendAs,
  convertMailbox,
  createSharedMailbox,
  getMailboxPermissions,
  listMailboxes,
  removeFullAccess,
  removeMailbox,
  setForwarding,
  type Mailbox,
} from '../api/exchange';
import { graphAll, listUsers, report } from '../api/graph';
import { useAsync } from '../hooks';
import { DataTable, type Column } from '../components/DataTable';
import { ErrorBar, PageHeader } from '../components/Page';
import { useNotify } from '../components/Notify';
import { errMsg, fmtDate, formatBytes } from '../utils/format';
import { getInactiveMailRule, INACTIVE_MAIL_MESSAGE, saveInactiveMailRule } from '../config/inactiveMail';

type Row = Mailbox & { size?: number; items?: number; lastActivity?: string };

const TYPE_COLOR: Record<string, 'brand' | 'success' | 'warning' | 'informative'> = {
  UserMailbox: 'brand',
  SharedMailbox: 'success',
  RoomMailbox: 'warning',
  EquipmentMailbox: 'informative',
};

export default function Mailboxes() {
  const [filter, setFilter] = useState('');
  const [open, setOpen] = useState<Row | null>(null);
  const [creating, setCreating] = useState(false);
  const [inactiveRule, setInactiveRule] = useState(false);
  const { data, error, loading, reload } = useAsync(async () => {
    const [mailboxes, usage] = await Promise.all([
      listMailboxes(),
      report<any>('getMailboxUsageDetail').catch(() => []),
    ]);
    const byUpn = new Map(usage.map((u: any) => [String(u.userPrincipalName).toLowerCase(), u]));
    return mailboxes.map<Row>((m) => {
      const u: any = byUpn.get(m.UserPrincipalName?.toLowerCase());
      return { ...m, size: u?.storageUsedInBytes, items: u?.itemCount, lastActivity: u?.lastActivityDate };
    });
  });

  const rows = useMemo(() => (data ?? []).filter((m) => !filter || m.RecipientTypeDetails === filter), [data, filter]);

  const columns: Column<Row>[] = [
    { key: 'DisplayName', label: 'Name' },
    { key: 'PrimarySmtpAddress', label: 'Email' },
    {
      key: 'RecipientTypeDetails',
      label: 'Type',
      render: (m) => (
        <Badge appearance="tint" color={TYPE_COLOR[m.RecipientTypeDetails] ?? 'informative'}>
          {m.RecipientTypeDetails}
        </Badge>
      ),
    },
    {
      key: 'size',
      label: 'Size',
      value: (m) => m.size ?? 0,
      render: (m) => (m.size !== undefined ? formatBytes(m.size) : ''),
    },
    { key: 'items', label: 'Items', value: (m) => m.items ?? 0, render: (m) => m.items?.toLocaleString() ?? '' },
    { key: 'lastActivity', label: 'Last activity' },
    { key: 'ArchiveStatus', label: 'Archive' },
    {
      key: 'ForwardingSmtpAddress',
      label: 'Forwarding',
      value: (m) => m.ForwardingAddress || m.ForwardingSmtpAddress || '',
    },
    { key: 'WhenCreated', label: 'Created', render: (m) => fmtDate(m.WhenCreated) },
  ];

  return (
    <>
      <PageHeader
        title="Mailboxes"
        subtitle="Exchange Online mailboxes – user mailboxes are created by assigning an Exchange license on the Users page"
        actions={
          <>
            <Button icon={<ArrowClockwise20Regular />} onClick={reload} disabled={loading}>
              Refresh
            </Button>
            <Button appearance="primary" icon={<Add20Regular />} onClick={() => setCreating(true)}>
              New mailbox
            </Button>
            <Button onClick={() => setInactiveRule(true)}>Inactive account mail rule</Button>
          </>
        }
      />
      <ErrorBar
        error={error}
        title="Exchange Online request failed – check the Exchange.Manage permission and that you hold the Exchange Administrator role"
      />
      <DataTable
        rows={rows}
        columns={columns}
        getId={(m) => m.Guid}
        loading={loading}
        onRowClick={setOpen}
        exportName="mailboxes"
        toolbar={
          <Select value={filter} onChange={(_, d) => setFilter(d.value)}>
            <option value="">All types</option>
            {Object.keys(TYPE_COLOR).map((t) => (
              <option key={t}>{t}</option>
            ))}
          </Select>
        }
      />
      {creating && (
        <CreateMailboxDialog
          onClose={() => setCreating(false)}
          onCreated={() => {
            setCreating(false);
            reload();
          }}
        />
      )}
      {inactiveRule && <InactiveMailDialog onClose={() => setInactiveRule(false)} />}
      {open && (
        <MailboxDialog
          mailbox={open}
          mailboxes={data ?? []}
          onClose={() => setOpen(null)}
          onChanged={() => {
            setOpen(null);
            reload();
          }}
        />
      )}
    </>
  );
}

function InactiveMailDialog({ onClose }: { onClose: () => void }) {
  const [addresses, setAddresses] = useState<string | null>(null);
  const [message, setMessage] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [saveError, setSaveError] = useState('');
  const notify = useNotify();
  const { data, loading, error } = useAsync(async () => {
    const [users, mailboxes, rule] = await Promise.all([listUsers(), listMailboxes(), getInactiveMailRule()]);
    const disabled = users.filter((u) => u.accountEnabled === false);
    const found = disabled.flatMap((u) => {
      const mailbox = mailboxes.find(
        (m) =>
          m.ExternalDirectoryObjectId === u.id ||
          m.UserPrincipalName?.toLowerCase() === u.userPrincipalName.toLowerCase(),
      );
      return [mailbox?.PrimarySmtpAddress || u.mail || u.userPrincipalName];
    });
    const saved = (rule?.RecipientAddressMatchesPatterns ?? []).map((p) => {
      if (!p.startsWith('^') || !p.endsWith('$'))
        throw new Error('This rule was edited outside the portal. Review it in Exchange admin center.');
      return p.slice(1, -1).replace(/\\(.)/g, '$1');
    });
    return {
      addresses: [...new Set([...saved, ...found])].join('\n'),
      message: rule?.RejectMessageReasonText || INACTIVE_MAIL_MESSAGE,
    };
  });
  const save = async () => {
    setBusy(true);
    setSaveError('');
    try {
      await saveInactiveMailRule(addresses ?? data?.addresses ?? '', message ?? data?.message ?? '');
      notify('success', 'Inactive account mail rule saved. Exchange changes can take up to 30 minutes.');
      onClose();
    } catch (e) {
      setSaveError(errMsg(e));
    } finally {
      setBusy(false);
    }
  };
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && !busy && onClose()}>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>Inactive account mail rule</DialogTitle>
          <DialogContent className="form">
            <Text>
              Reject new mail with the message below and clear mailbox forwarding for the listed accounts. Existing
              messages and mailbox access are unaffected.
            </Text>
            <Text>
              Disabled users and previously saved addresses are included. Review the list: shared and service accounts
              can also have sign-in disabled. Remove reactivated addresses manually. Reapply after account changes; this
              list does not update automatically.
            </Text>
            <Text>
              Use primary mailbox addresses. Deleted or unlicensed mailboxes may return Microsoft's standard
              address-not-found response instead. Exchange changes can take up to 30 minutes.
            </Text>
            {loading && <Spinner />}
            <ErrorBar error={error || saveError} />
            <Field label="Inactive email addresses (one per line)">
              <Textarea
                rows={8}
                value={addresses ?? data?.addresses ?? ''}
                disabled={loading || busy || !!error}
                onChange={(_, d) => setAddresses(d.value)}
              />
            </Field>
            <Field label="Rejection message">
              <Textarea
                rows={4}
                maxLength={1024}
                value={message ?? data?.message ?? INACTIVE_MAIL_MESSAGE}
                disabled={loading || busy || !!error}
                onChange={(_, d) => setMessage(d.value)}
              />
            </Field>
          </DialogContent>
          <DialogActions>
            <Button disabled={busy} onClick={onClose}>
              Cancel
            </Button>
            <Button appearance="primary" disabled={loading || busy || !!error || !data} onClick={save}>
              {busy ? 'Applying…' : 'Apply rule and clear forwarding'}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

function CreateMailboxDialog({ onClose, onCreated }: { onClose: () => void; onCreated: () => void }) {
  const notify = useNotify();
  const { data: domains } = useAsync(() =>
    graphAll<any>('/domains').then((d) => d.filter((x) => x.isVerified).map((x) => x.id as string)),
  );
  const [kind, setKind] = useState<'Shared' | 'Room' | 'Equipment'>('Shared');
  const [name, setName] = useState('');
  const [alias, setAlias] = useState('');
  const [domain, setDomain] = useState('');
  const [busy, setBusy] = useState(false);
  const nick =
    alias ||
    name
      .toLowerCase()
      .replace(/[^a-z0-9]+/g, '.')
      .replace(/^\.|\.$/g, '');

  const save = async () => {
    setBusy(true);
    try {
      await createSharedMailbox(name, nick, `${nick}@${domain || domains?.[0]}`, kind);
      notify('success', `${kind} mailbox ${name} created`);
      onCreated();
    } catch (e) {
      notify('error', errMsg(e), 'Create mailbox failed');
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>New mailbox</DialogTitle>
          <DialogContent className="form">
            <MessageBar intent="info">
              <MessageBarBody>
                For a personal user mailbox, create the user on the Users page and assign a license that includes
                Exchange Online.
              </MessageBarBody>
            </MessageBar>
            <Field label="Type">
              <RadioGroup value={kind} onChange={(_, d) => setKind(d.value as typeof kind)} layout="horizontal">
                <Radio value="Shared" label="Shared" />
                <Radio value="Room" label="Room" />
                <Radio value="Equipment" label="Equipment" />
              </RadioGroup>
            </Field>
            <Field label="Display name" required>
              <Input value={name} onChange={(_, d) => setName(d.value)} />
            </Field>
            <div className="form-row">
              <Field label="Alias">
                <Input value={alias} placeholder={nick} onChange={(_, d) => setAlias(d.value)} />
              </Field>
              <Field label="Domain">
                <Select value={domain} onChange={(_, d) => setDomain(d.value)}>
                  {domains?.map((d) => (
                    <option key={d}>{d}</option>
                  ))}
                </Select>
              </Field>
            </div>
            <Text size={200} className="muted">
              Address: {nick}@{domain || domains?.[0]}
            </Text>
          </DialogContent>
          <DialogActions>
            <Button onClick={onClose}>Cancel</Button>
            <Button appearance="primary" disabled={!name || busy} onClick={save}>
              {busy ? 'Creating…' : 'Create'}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

function MailboxDialog({
  mailbox,
  mailboxes,
  onClose,
  onChanged,
}: {
  mailbox: Row;
  mailboxes: Row[];
  onClose: () => void;
  onChanged: () => void;
}) {
  const notify = useNotify();
  const id = mailbox.PrimarySmtpAddress;
  const {
    data: perms,
    loading,
    reload,
    error,
  } = useAsync(
    () =>
      getMailboxPermissions(id).then((p) =>
        p.filter((x) => !x.IsInherited && !x.Deny && !String(x.User).startsWith('NT AUTHORITY')),
      ),
    [id],
  );
  const [user, setUser] = useState('');
  const { data: users, loading: usersLoading, error: usersError } = useAsync(() => listUsers());
  const [userQuery, setUserQuery] = useState('');
  const [grantBusy, setGrantBusy] = useState(false);
  const matchingUsers = (users ?? [])
    .filter((candidate) => !!candidate.userPrincipalName)
    .filter((candidate) =>
      [candidate.displayName, candidate.userPrincipalName, candidate.mail].some((value) =>
        value?.toLowerCase().includes(userQuery.toLowerCase()),
      ),
    )
    .sort((a, b) => (a.displayName || a.userPrincipalName).localeCompare(b.displayName || b.userPrincipalName));
  const [sendAs, setSendAs] = useState(true);
  const [fwd, setFwd] = useState(
    (mailbox.ForwardingAddress || mailbox.ForwardingSmtpAddress)?.replace(/^smtp:/i, '') ?? '',
  );

  const run = async (label: string, fn: () => Promise<unknown>, close = false) => {
    try {
      await fn();
      notify('success', label);
      close ? onChanged() : reload();
    } catch (e) {
      notify('error', errMsg(e), `${label} failed`);
    }
  };

  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onClose()}>
      <DialogSurface style={{ maxWidth: 820 }}>
        <DialogBody>
          <DialogTitle>{mailbox.DisplayName}</DialogTitle>
          <DialogContent className="form">
            <Text>
              {mailbox.PrimarySmtpAddress} · {mailbox.RecipientTypeDetails}
              {mailbox.size !== undefined && ` · ${formatBytes(mailbox.size)}`}
            </Text>
            <h3>Full access</h3>
            {error && <ErrorBar error={error} />}
            {usersError && <ErrorBar error={usersError} title="Could not load users for autocomplete" />}
            <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
              <Combobox
                aria-label="User to grant mailbox access"
                placeholder={usersLoading ? 'Loading users…' : 'Search users by name or email'}
                value={userQuery}
                selectedOptions={user ? [user] : []}
                disabled={grantBusy}
                onChange={(e) => {
                  setUserQuery(e.target.value);
                  setUser('');
                }}
                onOptionSelect={(_, d) => {
                  setUser(d.optionValue ?? '');
                  // Clearing a selection while typing must preserve the new search text.
                  if (d.optionValue) setUserQuery(d.optionText ?? '');
                }}
                style={{ flex: 1 }}
              >
                {matchingUsers.map((candidate) => (
                  <Option
                    key={candidate.id}
                    value={candidate.userPrincipalName}
                    text={
                      candidate.displayName
                        ? `${candidate.displayName} (${candidate.userPrincipalName})`
                        : candidate.userPrincipalName
                    }
                  >
                    {candidate.displayName
                      ? `${candidate.displayName} (${candidate.userPrincipalName})`
                      : candidate.userPrincipalName}
                  </Option>
                ))}
                {!usersLoading && !matchingUsers.length && <Option disabled>No users found</Option>}
              </Combobox>
              <Switch label="Also Send As" checked={sendAs} onChange={(_, d) => setSendAs(d.checked)} />
              <Button
                icon={<PersonAdd20Regular />}
                disabled={!user || grantBusy}
                onClick={() =>
                  run(`Granted access to ${user}`, async () => {
                    setGrantBusy(true);
                    try {
                      await addFullAccess(id, user);
                      if (sendAs) {
                        try {
                          await addSendAs(id, user);
                        } catch (e) {
                          throw new Error(`Full Access was granted, but Send As failed: ${errMsg(e)}`);
                        }
                      }
                      setUser('');
                      setUserQuery('');
                    } finally {
                      setGrantBusy(false);
                    }
                  })
                }
              >
                Grant
              </Button>
            </div>
            {loading && !perms ? (
              <Spinner size="tiny" />
            ) : (
              <DataTable
                rows={perms}
                columns={[
                  { key: 'User', label: 'User' },
                  { key: 'AccessRights', label: 'Rights', value: (p) => p.AccessRights.join(', ') },
                  {
                    key: 'x',
                    label: '',
                    value: () => '',
                    render: (p) => (
                      <Button
                        size="small"
                        icon={<Delete20Regular />}
                        onClick={() => run(`Removed ${p.User}`, () => removeFullAccess(id, p.User))}
                      />
                    ),
                  },
                ]}
                getId={(p) => p.User}
                pageSize={10}
              />
            )}
            <h3>Forwarding</h3>
            <div style={{ display: 'flex', gap: 8 }}>
              <Input
                list={`forwarding-options-${mailbox.Guid}`}
                placeholder="Filter by name/email or enter an external address…"
                value={fwd}
                onChange={(_, d) => setFwd(d.value)}
                style={{ flex: 1 }}
              />
              <datalist id={`forwarding-options-${mailbox.Guid}`}>
                {mailboxes
                  .filter((candidate) => candidate.Guid !== mailbox.Guid)
                  .sort((a, b) => (a.DisplayName ?? '').localeCompare(b.DisplayName ?? ''))
                  .map((candidate) => (
                    <option key={candidate.Guid} value={candidate.PrimarySmtpAddress}>
                      {candidate.DisplayName}
                    </option>
                  ))}
              </datalist>
              <Button
                onClick={() => {
                  const address = fwd.trim();
                  const target = mailboxes.find((candidate) =>
                    [
                      candidate.PrimarySmtpAddress,
                      ...(candidate.EmailAddresses ?? []).map((email) => email.replace(/^smtp:/i, '')),
                    ].some((email) => email?.toLowerCase() === address.toLowerCase()),
                  );
                  const existingInternal = !!mailbox.ForwardingAddress && address === mailbox.ForwardingAddress;
                  run(
                    'Forwarding updated',
                    () =>
                      setForwarding(id, target?.PrimarySmtpAddress || address || null, !!target || existingInternal),
                    true,
                  );
                }}
              >
                Save
              </Button>
            </div>
            <h3>Type</h3>
            <div style={{ display: 'flex', gap: 8 }}>
              {mailbox.RecipientTypeDetails === 'UserMailbox' && (
                <Button onClick={() => run('Converted to shared', () => convertMailbox(id, 'Shared'), true)}>
                  Convert to shared
                </Button>
              )}
              {mailbox.RecipientTypeDetails === 'SharedMailbox' && (
                <Button onClick={() => run('Converted to user mailbox', () => convertMailbox(id, 'Regular'), true)}>
                  Convert to user mailbox
                </Button>
              )}
            </div>
          </DialogContent>
          <DialogActions>
            {mailbox.RecipientTypeDetails !== 'UserMailbox' && (
              <Button
                icon={<Delete20Regular />}
                onClick={() =>
                  confirm(`Delete mailbox ${id}?`) && run('Mailbox deleted', () => removeMailbox(id), true)
                }
              >
                Delete mailbox
              </Button>
            )}
            <Button appearance="primary" onClick={onClose}>
              Close
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
