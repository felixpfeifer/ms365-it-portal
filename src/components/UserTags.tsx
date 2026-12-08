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
  Input,
  Select,
  Text,
} from '@fluentui/react-components';
import { LockClosed16Regular } from '@fluentui/react-icons';
import { updateUser, type User } from '../api/graph';
import { applyTagChanges, tagConfig, tagDef, tagPatch, userTags, type TagChanges } from '../config/tags';
import type { Column } from './DataTable';
import { useNotify } from './Notify';

export function TagBadges({ user }: { user: User }) {
  return (
    <div className="chips">
      {userTags(user).map((t) => {
        const def = tagDef(t);
        return (
          <Badge
            key={t}
            size="small"
            color={def.color ?? 'informative'}
            icon={def.protected ? <LockClosed16Regular /> : undefined}
          >
            {def.label}
          </Badge>
        );
      })}
    </div>
  );
}

/** Table column that shows the tags and filters by them. */
export const tagColumn = (): Column<User> => ({
  key: 'tags',
  label: 'Tags',
  value: (u) =>
    userTags(u)
      .map((t) => tagDef(t).label)
      .join(', '),
  filter: (u) => userTags(u).map((t) => tagDef(t).label),
  render: (u) => <TagBadges user={u} />,
});

/**
 * Changes several tags on several users at once: each tag is kept as it is, added to all of them or removed from all
 * of them. Protected tags can only be removed one account at a time in the details panel.
 */
export function BulkTagDialog({ users, onClose, onDone }: { users: User[]; onClose: () => void; onDone: () => void }) {
  const notify = useNotify();
  const [changes, setChanges] = useState<TagChanges>({});
  const [custom, setCustom] = useState<string[]>([]);
  const [newTag, setNewTag] = useState('');
  const [busy, setBusy] = useState(false);
  const same = (a: string, b: string) => tagDef(a).id.toLowerCase() === tagDef(b).id.toLowerCase();
  // Configured tags first, then custom tags already on a selected account or typed in here.
  const rows = tagConfig.tags.map((t) => t.id);
  for (const t of [...users.flatMap((u) => userTags(u)), ...custom]) if (!rows.some((r) => same(r, t))) rows.push(t);
  const count = (id: string) => users.filter((u) => userTags(u).some((t) => same(t, id))).length;
  const planned = users
    .map((u) => ({ user: u, next: applyTagChanges(userTags(u), changes) }))
    .filter(({ user, next }) => next.join(';') !== userTags(user).join(';'));
  const setChange = (id: string, value: string) => {
    const next = { ...changes };
    if (value === 'add' || value === 'remove') next[id] = value;
    else delete next[id];
    setChanges(next);
  };
  const addCustom = () => {
    const value = newTag.trim().replace(/[;,]/g, ' ');
    if (value && !rows.some((r) => same(r, value))) setCustom([...custom, value]);
    if (value) setChange(rows.find((r) => same(r, value)) ?? value, 'add');
    setNewTag('');
  };

  const apply = async () => {
    setBusy(true);
    const results = await Promise.allSettled(planned.map(({ user, next }) => updateUser(user.id, tagPatch(next))));
    const failed = results.filter((r) => r.status === 'rejected').length;
    notify(failed ? 'warning' : 'success', `Tags updated for ${planned.length - failed} of ${planned.length} users`);
    setBusy(false);
    onDone();
  };

  return (
    <Dialog open onOpenChange={(_, d) => !d.open && !busy && onClose()}>
      <DialogSurface style={{ maxWidth: 640 }}>
        <DialogBody>
          <DialogTitle>Tags for {users.length} users</DialogTitle>
          <DialogContent className="form">
            <table className="import-table">
              <thead>
                <tr>
                  <th>Tag</th>
                  <th>Selected users with it</th>
                  <th>Change</th>
                </tr>
              </thead>
              <tbody>
                {rows.map((id) => {
                  const def = tagDef(id);
                  const n = count(id);
                  return (
                    <tr key={id}>
                      <td>
                        {def.label} {def.protected && <LockClosed16Regular aria-label="protected" />}
                      </td>
                      <td>{n === users.length ? 'all' : n === 0 ? 'none' : `${n} of ${users.length}`}</td>
                      <td>
                        <Select
                          size="small"
                          value={changes[id] ?? 'keep'}
                          disabled={busy}
                          onChange={(_, d) => setChange(id, d.value)}
                        >
                          <option value="keep">Keep as is</option>
                          <option value="add" disabled={n === users.length}>
                            Add to all
                          </option>
                          <option value="remove" disabled={n === 0 || !!def.protected}>
                            Remove from all{def.protected ? ' (one by one only)' : ''}
                          </option>
                        </Select>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
            <div className="form-row">
              <Input
                placeholder="Custom tag"
                value={newTag}
                disabled={busy}
                onChange={(_, d) => setNewTag(d.value)}
                onKeyDown={(e) => e.key === 'Enter' && addCustom()}
              />
              <Button disabled={busy || !newTag.trim()} onClick={addCustom}>
                Add to all
              </Button>
            </div>
            <Text>
              {planned.length} of {users.length} selected users will change. Protected tags protect accounts, so they
              can only be removed one account at a time in the details panel.
            </Text>
          </DialogContent>
          <DialogActions>
            <Button disabled={busy} onClick={onClose}>
              Cancel
            </Button>
            <Button appearance="primary" disabled={busy || !planned.length} onClick={apply}>
              {busy ? 'Saving…' : 'Apply'}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}
