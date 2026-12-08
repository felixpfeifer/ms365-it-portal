import { useEffect, useState, type ReactNode } from 'react';
import {
  Avatar,
  Badge,
  Button,
  Checkbox,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  DrawerBody,
  Field,
  DrawerHeader,
  DrawerHeaderTitle,
  Input,
  OverlayDrawer,
  Spinner,
  Text,
  useRestoreFocusTarget,
} from '@fluentui/react-components';
import {
  Certificate20Regular,
  Copy20Regular,
  Delete20Regular,
  Dismiss20Regular,
  Dismiss16Regular,
  Edit20Regular,
  Key20Regular,
  PersonArrowLeft20Regular,
  PersonAvailable20Regular,
  PersonProhibited20Regular,
  LockClosed16Regular,
  ShieldLock20Regular,
} from '@fluentui/react-icons';
import { deleteUser, listUserGroups, updateUser, userRoles, type User } from '../api/graph';
import { generatePassword } from '../config/onboarding';
import {
  defaultOffboardOptions,
  leaveGroup as removeFromGroup,
  OFFBOARD_STEPS,
  offboardUser,
  type OffboardOptions,
} from '../config/offboarding';
import { tagConfig, tagDef, tagPatch, userTags } from '../config/tags';
import { useNotify } from './Notify';
import { UserMailboxAccess } from './UserMailboxAccess';
import { UserTeamsAccess } from './UserTeamsAccess';
import { errMsg, fmtDate } from '../utils/format';

type UserGroup = Awaited<ReturnType<typeof listUserGroups>>[number];

interface Props {
  user: User;
  users: User[];
  skuName: Record<string, string>;
  onClose: () => void;
  /** Called after any change so the page can reload. */
  onChanged: () => void;
  onEdit?: (user: User) => void;
  onLicenses?: (user: User) => void;
  /** Opens another user's panel, e.g. the manager. */
  onOpenUser?: (user: User) => void;
  /** Department-specific buttons such as "Remove from department". */
  extraActions?: ReactNode;
  /** Why the account is protected (from its tags); risky actions then need the UPN typed in. */
  protection?: string;
}

/** Side panel with everything about one account and the common actions. */
export function UserPanel({
  user,
  users,
  skuName,
  onClose,
  onChanged,
  onEdit,
  onLicenses,
  onOpenUser,
  extraActions,
  protection,
}: Props) {
  const notify = useNotify();
  // Controlled sibling dialogs need a focus target inside this drawer when they close.
  const restoreFocusTarget = useRestoreFocusTarget();
  const [groups, setGroups] = useState<UserGroup[] | null>(null);
  const [groupError, setGroupError] = useState('');
  const [groupRevision, setGroupRevision] = useState(0);
  const [password, setPassword] = useState('');
  const [offboarding, setOffboarding] = useState(false);
  const [busy, setBusy] = useState(false);
  const [guard, setGuard] = useState<{ label: string; run: () => void } | null>(null);
  /** Runs `run` directly, or after typing the UPN when the account is protected. */
  const guarded = (label: string, run: () => void, plainConfirm?: string) => {
    if (protection) setGuard({ label, run });
    else if (!plainConfirm || confirm(plainConfirm)) run();
  };

  useEffect(() => {
    let active = true;
    setGroups(null);
    setGroupError('');
    listUserGroups(user.id)
      .then((g) => {
        if (active) setGroups(g.sort((a, b) => (a.displayName ?? '').localeCompare(b.displayName ?? '')));
      })
      .catch((e) => {
        if (active) setGroupError(errMsg(e));
      });
    return () => {
      active = false;
    };
  }, [user.id, groupRevision]);

  useEffect(() => setPassword(''), [user.id]);

  const act = async (label: string, fn: () => Promise<unknown>) => {
    setBusy(true);
    try {
      await fn();
      notify('success', label);
      onChanged();
    } catch (e) {
      notify('error', errMsg(e), `${label} failed`);
    }
    setBusy(false);
  };

  const resetPassword = async () => {
    const pw = generatePassword();
    setBusy(true);
    try {
      await updateUser(user.id, { passwordProfile: { password: pw, forceChangePasswordNextSignIn: true } });
      setPassword(pw);
    } catch (e) {
      notify('error', errMsg(e), 'Password reset failed');
    }
    setBusy(false);
  };

  const leaveGroup = async (g: UserGroup) => {
    try {
      await removeFromGroup(g, user);
      setGroups((list) => list?.filter((x) => x.id !== g.id) ?? null);
      notify('success', `Removed from ${g.displayName}`);
    } catch (e) {
      notify('error', errMsg(e), `Could not remove from ${g.displayName}`);
    }
  };

  const manager = users.find((u) => u.id === user.manager?.id);
  const reports = users.filter((u) => u.manager?.id === user.id);
  const roles = userRoles(user);
  const person = (u: User) =>
    onOpenUser ? (
      <Button key={u.id} size="small" appearance="transparent" onClick={() => onOpenUser(u)}>
        {u.displayName}
      </Button>
    ) : (
      <span key={u.id}>{u.displayName}</span>
    );
  const fields: [string, ReactNode][] = [
    ['UPN', user.userPrincipalName],
    ['Mail', user.mail],
    ['Secondary email', user.otherMails?.join(', ')],
    ['Mobile', user.mobilePhone],
    ['Office', user.officeLocation],
    ['Company', user.companyName],
    ['Usage location', user.usageLocation],
    ['Type', user.userType],
    ['Created', fmtDate(user.createdDateTime)],
    ['Last sign-in', fmtDate(user.signInActivity?.lastSignInDateTime)],
  ];

  return (
    <>
      <OverlayDrawer open position="end" size="medium" onOpenChange={(_, d) => !d.open && onClose()}>
        <DrawerHeader>
          <DrawerHeaderTitle
            action={<Button appearance="subtle" aria-label="Close" icon={<Dismiss20Regular />} onClick={onClose} />}
          >
            <div className="user-panel__title">
              <Avatar name={user.displayName} size={40} />
              <div>
                <div>{user.displayName}</div>
                <Text size={200} className="muted">
                  {roles.map((r) => (r.role ? `${r.role} · ${r.department}` : r.department)).join(' | ') ||
                    'No department'}
                </Text>
              </div>
            </div>
          </DrawerHeaderTitle>
        </DrawerHeader>
        <DrawerBody>
          <div className="user-panel">
            <div className="chips">
              {user.accountEnabled ? (
                <Badge color="success">Sign-in allowed</Badge>
              ) : (
                <Badge color="danger">Sign-in blocked</Badge>
              )}
              {!roles.length && <Badge color="warning">No department</Badge>}
              {userTags(user).map((t) => {
                const def = tagDef(t);
                return (
                  <Badge
                    key={t}
                    color={def.color ?? 'informative'}
                    icon={def.protected ? <LockClosed16Regular /> : undefined}
                  >
                    {def.label}
                  </Badge>
                );
              })}
            </div>
            {protection && (
              <div className="card user-panel__protected">
                <ShieldLock20Regular />
                <Text>
                  Protected ({protection}). Deleting, offboarding, blocking sign-in and resetting the password ask you
                  to type the account name, and bulk offboarding skips it.
                </Text>
              </div>
            )}
            <div className="user-panel__actions">
              {onEdit && (
                <Button {...restoreFocusTarget} icon={<Edit20Regular />} onClick={() => onEdit(user)}>
                  Edit
                </Button>
              )}
              {onLicenses && (
                <Button {...restoreFocusTarget} icon={<Certificate20Regular />} onClick={() => onLicenses(user)}>
                  Licenses
                </Button>
              )}
              <Button
                {...restoreFocusTarget}
                icon={<Key20Regular />}
                disabled={busy}
                disabledFocusable={busy}
                onClick={() => guarded('Reset the password', () => void resetPassword())}
              >
                Reset password
              </Button>
              <Button
                {...restoreFocusTarget}
                icon={user.accountEnabled ? <PersonProhibited20Regular /> : <PersonAvailable20Regular />}
                disabled={busy}
                disabledFocusable={busy}
                onClick={() => {
                  const toggle = () =>
                    void act(`${user.accountEnabled ? 'Blocked' : 'Allowed'} sign-in for ${user.displayName}`, () =>
                      updateUser(user.id, { accountEnabled: !user.accountEnabled }),
                    );
                  if (user.accountEnabled) guarded('Block sign-in', toggle);
                  else toggle();
                }}
              >
                {user.accountEnabled ? 'Block sign-in' : 'Allow sign-in'}
              </Button>
              {extraActions}
              <Button
                {...restoreFocusTarget}
                icon={<PersonArrowLeft20Regular />}
                disabled={busy}
                disabledFocusable={busy}
                onClick={() => guarded('Offboard', () => setOffboarding(true))}
              >
                Offboard
              </Button>
              <Button
                {...restoreFocusTarget}
                icon={<Delete20Regular />}
                disabled={busy}
                disabledFocusable={busy}
                onClick={() =>
                  guarded(
                    'Delete',
                    () =>
                      void act(`Deleted ${user.displayName}`, async () => {
                        await deleteUser(user.id);
                        onClose();
                      }),
                    `Delete ${user.userPrincipalName}? It can be restored for 30 days.`,
                  )
                }
              >
                Delete
              </Button>
            </div>
            {password && (
              <div className="card user-panel__password">
                <Text weight="semibold">Temporary password (shown once, must be changed at next sign-in)</Text>
                <div className="form-row">
                  <Input readOnly value={password} />
                  <Button icon={<Copy20Regular />} onClick={() => navigator.clipboard.writeText(password)}>
                    Copy
                  </Button>
                </div>
              </div>
            )}

            <section>
              <h4>Profile</h4>
              <dl className="user-panel__fields">
                {fields
                  .filter(([, v]) => v)
                  .map(([k, v]) => (
                    <div key={k}>
                      <dt>{k}</dt>
                      <dd>{v}</dd>
                    </div>
                  ))}
              </dl>
            </section>

            <TagEditor
              key={`tags:${user.id}:${userTags(user).join(';')}`}
              user={user}
              disabled={busy}
              onSave={(tags, removesProtection) => {
                const save = () =>
                  void act(`Tags saved for ${user.displayName}`, () => updateUser(user.id, tagPatch(tags)));
                if (removesProtection) guarded('Remove the protected tag', save);
                else save();
              }}
            />

            <section>
              <h4>Departments and roles</h4>
              {roles.length ? (
                <dl className="user-panel__fields">
                  {roles.map((r) => (
                    <div key={r.department}>
                      <dt>{r.department}</dt>
                      <dd>{r.role || '—'}</dd>
                    </div>
                  ))}
                </dl>
              ) : (
                <Text className="muted">In no department. Offboard the account if the person has left.</Text>
              )}
            </section>

            <section>
              <h4>Reporting line</h4>
              <dl className="user-panel__fields">
                <div>
                  <dt>Manager</dt>
                  <dd>{manager ? person(manager) : (user.manager?.displayName ?? '—')}</dd>
                </div>
                <div>
                  <dt>Direct reports ({reports.length})</dt>
                  <dd className="chips">{reports.length ? reports.map(person) : '—'}</dd>
                </div>
              </dl>
            </section>

            <section>
              <h4>Licenses</h4>
              <div className="chips">
                {(user.assignedLicenses ?? []).length
                  ? user.assignedLicenses!.map((l) => (
                      <Badge key={l.skuId} appearance="tint">
                        {skuName[l.skuId] ?? l.skuId.slice(0, 8)}
                      </Badge>
                    ))
                  : '—'}
              </div>
            </section>

            <UserMailboxAccess key={`mailbox-access:${user.id}`} upn={user.userPrincipalName} />
            <UserTeamsAccess
              key={`teams-access:${user.id}`}
              user={user}
              groupIds={groups?.map(({ id }) => id) ?? []}
              onTeamChanged={() => setGroupRevision((n) => n + 1)}
            />

            <section>
              <h4>Groups and Teams {groups && `(${groups.length})`}</h4>
              {groupError && <Text className="error-text">{groupError}</Text>}
              {!groups && !groupError && <Spinner size="tiny" />}
              {groups && !groups.length && <Text className="muted">—</Text>}
              <div className="chips">
                {groups?.map((g) => {
                  // Dynamic groups fill themselves and cannot be changed.
                  const dynamic = !!g.membershipRule || g.groupTypes?.includes('DynamicMembership');
                  const team = g.resourceProvisioningOptions?.includes('Team');
                  return (
                    <Badge
                      key={g.id}
                      appearance="outline"
                      color={g.groupTypes?.includes('Unified') ? 'brand' : 'informative'}
                      icon={
                        dynamic || team ? undefined : (
                          <Dismiss16Regular
                            className="user-panel__chip-remove"
                            aria-label={`Remove from ${g.displayName}`}
                            onClick={() =>
                              confirm(`Remove ${user.displayName} from ${g.displayName}?`) && leaveGroup(g)
                            }
                          />
                        )
                      }
                      iconPosition="after"
                    >
                      {g.displayName}
                      {dynamic ? ' (dynamic)' : ''}
                    </Badge>
                  );
                })}
              </div>
            </section>
          </div>
        </DrawerBody>
      </OverlayDrawer>
      {guard && (
        <ProtectedConfirm
          user={user}
          reason={protection ?? ''}
          action={guard.label}
          onCancel={() => setGuard(null)}
          onConfirm={() => {
            setGuard(null);
            guard.run();
          }}
        />
      )}
      {offboarding && (
        <OffboardDialog
          users={[user]}
          allowProtected
          onClose={() => setOffboarding(false)}
          onDone={() => {
            setOffboarding(false);
            onChanged();
            onClose();
          }}
        />
      )}
    </>
  );
}

export function OffboardOptionsFields({
  options,
  onChange,
  disabled,
}: {
  options: OffboardOptions;
  onChange: (o: OffboardOptions) => void;
  disabled?: boolean;
}) {
  return (
    <div>
      {OFFBOARD_STEPS.map(([key, label]) => (
        <div key={key}>
          <Checkbox
            label={label}
            checked={options[key]}
            disabled={
              disabled ||
              (options.deleteAccount && key !== 'deleteAccount') ||
              (key === 'rejectMail' && options.removeLicenses)
            }
            onChange={(_, d) => onChange({ ...options, [key]: d.checked === true })}
          />
        </div>
      ))}
    </div>
  );
}

/** Offboards one or more users with the chosen steps. */
export function OffboardDialog({
  users: all,
  onClose,
  onDone,
  protectionOf = () => undefined,
  allowProtected,
}: {
  users: User[];
  onClose: () => void;
  onDone: () => void;
  /** Protected users are skipped unless `allowProtected` (set after the UPN was typed in). */
  protectionOf?: (user: User) => string | undefined;
  allowProtected?: boolean;
}) {
  const notify = useNotify();
  const skipped = allowProtected ? [] : all.filter((u) => protectionOf(u));
  const users = all.filter((u) => !skipped.includes(u));
  const [options, setOptions] = useState<OffboardOptions>(defaultOffboardOptions);
  const [busy, setBusy] = useState(false);
  const run = async () => {
    setBusy(true);
    const problems: string[] = [];
    for (const u of users) {
      const failures = await offboardUser(u, options);
      if (failures.length) problems.push(`${u.displayName}: ${failures.join('; ')}`);
    }
    setBusy(false);
    if (problems.length) notify('warning', problems.join('\n'), 'Offboarding finished with problems');
    else notify('success', `Offboarded ${users.map((u) => u.displayName).join(', ')}`);
    onDone();
  };
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && !busy && onClose()}>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>Offboard {users.length === 1 ? users[0].displayName : `${users.length} users`}</DialogTitle>
          <DialogContent className="form">
            <Text>The account stays in the tenant unless you delete it, so it can be reactivated later.</Text>
            {skipped.length > 0 && (
              <Text className="error-text">
                Skipped because they are protected:{' '}
                {skipped.map((u) => `${u.displayName} (${protectionOf(u)})`).join(', ')}. Offboard them one at a time
                from their details panel.
              </Text>
            )}
            <OffboardOptionsFields options={options} onChange={setOptions} disabled={busy} />
          </DialogContent>
          <DialogActions>
            <Button disabled={busy} onClick={onClose}>
              Cancel
            </Button>
            <Button
              appearance="primary"
              disabled={busy || !users.length || !Object.values(options).some(Boolean)}
              onClick={run}
            >
              {busy ? 'Offboarding…' : 'Offboard'}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

/** Asks for the account name before a risky action on a protected account. */
function ProtectedConfirm({
  user,
  reason,
  action,
  onCancel,
  onConfirm,
}: {
  user: User;
  reason: string;
  action: string;
  onCancel: () => void;
  onConfirm: () => void;
}) {
  const [typed, setTyped] = useState('');
  const ok = typed.trim().toLowerCase() === user.userPrincipalName.toLowerCase();
  return (
    <Dialog open onOpenChange={(_, d) => !d.open && onCancel()}>
      <DialogSurface>
        <DialogBody>
          <DialogTitle>
            {action}: {user.displayName}?
          </DialogTitle>
          <DialogContent className="form">
            <Text>
              This account is protected ({reason}). A printer, a function mailbox or staff may depend on it, and
              changing it can break things for others.
            </Text>
            <Field label={`Type ${user.userPrincipalName} to confirm`}>
              <Input value={typed} onChange={(_, d) => setTyped(d.value)} autoFocus />
            </Field>
          </DialogContent>
          <DialogActions>
            <Button onClick={onCancel}>Cancel</Button>
            <Button appearance="primary" disabled={!ok} onClick={onConfirm}>
              {action}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

/** Tick the configured tags or add a custom one; saved to the account in Entra ID. */
function TagEditor({
  user,
  onSave,
  disabled,
}: {
  user: User;
  onSave: (tags: string[], removesProtection: boolean) => void;
  disabled?: boolean;
}) {
  const initial = userTags(user);
  const [tags, setTags] = useState(initial);
  const [custom, setCustom] = useState('');
  const has = (id: string) => tags.some((t) => t.toLowerCase() === id.toLowerCase());
  const toggle = (id: string, on: boolean) =>
    setTags(on ? [...tags, id] : tags.filter((t) => t.toLowerCase() !== id.toLowerCase()));
  const extra = tags.filter((t) => !tagConfig.tags.some((d) => d.id === tagDef(t).id));
  const changed = tags.join(';') !== initial.join(';');
  const removesProtection = initial.some((t) => tagDef(t).protected && !has(t));
  const addCustom = () => {
    const value = custom.trim().replace(/[;,]/g, ' ');
    if (value && !has(tagDef(value).id)) setTags([...tags, tagDef(value).id]);
    setCustom('');
  };
  return (
    <section>
      <h4>Tags</h4>
      <div className="user-panel__tags">
        {tagConfig.tags.map((t) => (
          <Checkbox
            key={t.id}
            checked={has(t.id)}
            disabled={disabled}
            onChange={(_, d) => toggle(t.id, d.checked === true)}
            label={
              <span>
                {t.label} {t.protected && <LockClosed16Regular aria-label="protected" />}
                {t.description && (
                  <Text size={200} className="muted">
                    {' '}
                    {t.description}
                  </Text>
                )}
              </span>
            }
          />
        ))}
      </div>
      {extra.length > 0 && (
        <div className="chips">
          {extra.map((t) => (
            <Badge
              key={t}
              appearance="outline"
              icon={
                <Dismiss16Regular
                  className="user-panel__chip-remove"
                  aria-label={`Remove tag ${t}`}
                  onClick={() => toggle(t, false)}
                />
              }
              iconPosition="after"
            >
              {t}
            </Badge>
          ))}
        </div>
      )}
      <div className="user-panel__tag-add">
        <Input
          size="small"
          placeholder="Custom tag"
          value={custom}
          disabled={disabled}
          onChange={(_, d) => setCustom(d.value)}
          onKeyDown={(e) => e.key === 'Enter' && addCustom()}
        />
        <Button size="small" disabled={disabled || !custom.trim()} onClick={addCustom}>
          Add
        </Button>
        <Button
          size="small"
          appearance="primary"
          disabled={disabled || !changed}
          onClick={() => onSave(tags, removesProtection)}
        >
          Save tags
        </Button>
      </div>
      <Text size={200} className="muted">
        Stored on the account in {tagConfig.attribute}. The tag list and which tags protect an account are set in
        user_data/tags.json.
      </Text>
    </section>
  );
}
