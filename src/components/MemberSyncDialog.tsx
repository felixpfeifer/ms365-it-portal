import { useMemo, useState } from 'react';
import {
  Button,
  Checkbox,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
  Field,
  Text,
} from '@fluentui/react-components';
import { departmentPatch, updateUser, userDepartments, type User } from '../api/graph';
import { currentAccount } from '../auth/msal';
import { departmentKey } from '../config/ranking';
import {
  defaultOffboardOptions,
  matchMembers,
  MEMBER_CSV_TEMPLATE,
  offboardUser,
  planDepartmentSync,
  readMemberRows,
  type MemberRow,
  type OffboardOptions,
} from '../config/offboarding';
import { OffboardOptionsFields } from './UserPanel';
import { useNotify } from './Notify';
import { download, downloadCsv, errMsg } from '../utils/format';

interface Result {
  name: string;
  upn: string;
  action: string;
  status: string;
}

export interface SyncOutcome {
  /** Users who left the department (offboarded or not). */
  removed: User[];
}

/**
 * Offboarding pipeline for one department: upload the current members, everyone else loses the department,
 * and people who are then in no department are offboarded from the AStA.
 */
export function MemberSyncDialog({
  department,
  users,
  onClose,
  onDone,
  protectionOf = () => undefined,
}: {
  department: string;
  users: User[];
  /** Protected accounts (function accounts, printers, staff) stay by default and are never offboarded here. */
  protectionOf?: (user: User) => string | undefined;
  onClose: () => void;
  onDone: (outcome: SyncOutcome) => void;
}) {
  const notify = useNotify();
  const [rows, setRows] = useState<MemberRow[]>([]);
  const [fileName, setFileName] = useState('');
  const [fileError, setFileError] = useState('');
  const [excluded, setExcluded] = useState<Set<string>>(new Set());
  // A printer or function account is never on a member list, so it stays unless ticked by hand.
  const [addMissing, setAddMissing] = useState(true);
  const [offboard, setOffboard] = useState(true);
  const [options, setOptions] = useState<OffboardOptions>(defaultOffboardOptions);
  const [progress, setProgress] = useState<string | null>(null);
  const [results, setResults] = useState<Result[]>([]);
  const me = (() => {
    try {
      return currentAccount().username.toLowerCase();
    } catch {
      return '';
    }
  })();

  const matches = useMemo(() => matchMembers(rows, users), [rows, users]);
  const plan = useMemo(() => planDepartmentSync(department, matches, users), [department, matches, users]);
  const protectedIds = useMemo(
    () => new Set(plan.remove.filter((r) => protectionOf(r.user)).map((r) => r.user.id)),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [plan],
  );
  const removing = plan.remove.filter((r) => !excluded.has(r.user.id));
  const leaving = removing.filter((r) => !r.remaining.length && !protectedIds.has(r.user.id));
  const members = plan.keep.length + plan.remove.length;
  // A file that matches few current members is probably incomplete or for another department.
  const suspicious = rows.length > 0 && members > 0 && plan.keep.length < members / 2;

  const load = async (file?: File) => {
    if (!file) return;
    setFileName(file.name);
    setResults([]);
    setExcluded(new Set());
    try {
      const read = readMemberRows(await file.text());
      setRows(read);
      setFileError('');
      const fresh = planDepartmentSync(department, matchMembers(read, users), users);
      setExcluded(new Set(fresh.remove.filter((r) => protectionOf(r.user)).map((r) => r.user.id)));
    } catch (e) {
      setRows([]);
      setFileError(errMsg(e));
    }
  };

  const run = async () => {
    const out: Result[] = [];
    const push = (u: User, action: string, status: string) => {
      out.push({ name: u.displayName, upn: u.userPrincipalName, action, status });
      setResults([...out]);
    };
    if (addMissing)
      for (const u of plan.add) {
        setProgress(`Adding ${u.displayName}…`);
        try {
          await updateUser(u.id, departmentPatch(u, [...userDepartments(u), department]));
          push(u, `Added to ${department}`, 'Done');
        } catch (e) {
          push(u, `Added to ${department}`, errMsg(e));
        }
      }
    const removed: User[] = [];
    for (const { user: u, remaining } of removing) {
      setProgress(`Removing ${u.displayName}…`);
      const next = userDepartments(u).filter((d) => departmentKey(d) !== departmentKey(department));
      try {
        await updateUser(u.id, departmentPatch(u, next));
        removed.push(u);
      } catch (e) {
        push(u, `Remove from ${department}`, errMsg(e));
        continue;
      }
      if (remaining.length) {
        push(u, `Removed, stays in ${remaining.join(', ')}`, 'Done');
      } else if (protectedIds.has(u.id)) {
        push(u, 'Removed, now in no department', `Not offboarded: protected (${protectionOf(u)})`);
      } else if (!offboard) {
        push(u, 'Removed, now in no department', 'Done');
      } else if (u.userPrincipalName.toLowerCase() === me) {
        push(u, 'Removed, not offboarded', 'Skipped: this is your own account');
      } else {
        setProgress(`Offboarding ${u.displayName}…`);
        const failures = await offboardUser(u, options);
        push(u, 'Removed and offboarded', failures.join('; ') || 'Done');
      }
    }
    setProgress(null);
    const problems = out.filter((r) => r.status !== 'Done').length;
    notify(problems ? 'warning' : 'success', `${department}: ${out.length - problems}/${out.length} changes done`);
    onDone({ removed });
  };

  const running = progress !== null;
  const done = results.length > 0 && !running;

  return (
    <Dialog open onOpenChange={(_, d) => !d.open && !running && onClose()}>
      <DialogSurface style={{ maxWidth: 1000 }}>
        <DialogBody>
          <DialogTitle>Update members of {department} from CSV</DialogTitle>
          <DialogContent className="form">
            {!done && (
              <>
                <Text>
                  Upload the complete list of current members (columns E-Mail, or Vorname and Nachname, or Name; a plain
                  list of addresses works too). Everyone in {department} who is not in the list loses the department.
                  People who then belong to no department are offboarded from the AStA.
                </Text>
                <div className="form-row">
                  <Field label="CSV file" validationMessage={fileError || undefined}>
                    <input
                      type="file"
                      accept=".csv,.txt,text/csv"
                      disabled={running}
                      onChange={(e) => void load(e.target.files?.[0])}
                    />
                  </Field>
                  <Button
                    onClick={() => download('current-members.csv', MEMBER_CSV_TEMPLATE, 'text/csv;charset=utf-8')}
                  >
                    Download template
                  </Button>
                </div>
              </>
            )}

            {rows.length > 0 && !done && (
              <>
                <div className="offboard-summary">
                  <Summary value={plan.keep.length} label="stay" />
                  <Summary value={plan.add.length} label="listed but not in the department" />
                  <Summary value={removing.length} label={`leave ${department}`} />
                  <Summary value={offboard ? leaving.length : 0} label="offboarded (no other department)" />
                  <Summary value={plan.unmatched.length} label="rows without an account" />
                </div>
                {suspicious && (
                  <Text className="error-text">
                    Only {plan.keep.length} of {members} current members are in {fileName}. Check that it is the
                    complete list for {department}.
                  </Text>
                )}

                {plan.remove.length > 0 && (
                  <>
                    <strong>Leaving {department} (untick to keep someone)</strong>
                    <div className="table-scroll" style={{ maxHeight: 260 }}>
                      <table className="import-table">
                        <thead>
                          <tr>
                            <th />
                            <th>Name</th>
                            <th>Account</th>
                            <th>Afterwards</th>
                          </tr>
                        </thead>
                        <tbody>
                          {plan.remove.map(({ user: u, remaining }) => (
                            <tr key={u.id}>
                              <td>
                                <Checkbox
                                  checked={!excluded.has(u.id)}
                                  disabled={running}
                                  onChange={(_, d) => {
                                    const next = new Set(excluded);
                                    if (d.checked) next.delete(u.id);
                                    else next.add(u.id);
                                    setExcluded(next);
                                  }}
                                />
                              </td>
                              <td>{u.displayName}</td>
                              <td>{u.userPrincipalName}</td>
                              <td
                                className={
                                  remaining.length || !offboard || protectedIds.has(u.id) ? undefined : 'error-text'
                                }
                              >
                                {protectedIds.has(u.id) && excluded.has(u.id)
                                  ? `Protected (${protectionOf(u)}), stays`
                                  : remaining.length
                                    ? `Stays in ${remaining.join(', ')}`
                                    : protectedIds.has(u.id)
                                      ? `In no department, protected so not offboarded`
                                      : offboard
                                        ? 'Offboarded from the AStA'
                                        : 'In no department'}
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </>
                )}

                {plan.unmatched.length > 0 && (
                  <>
                    <strong>Rows without exactly one account (ignored)</strong>
                    <div className="table-scroll" style={{ maxHeight: 160 }}>
                      <table className="import-table">
                        <tbody>
                          {plan.unmatched.map((m) => (
                            <tr key={m.row.line}>
                              <td>Line {m.row.line}</td>
                              <td>{m.label}</td>
                              <td className="error-text">{m.problem}</td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </>
                )}

                {plan.add.length > 0 && (
                  <Checkbox
                    label={`Also add the ${plan.add.length} listed people who are missing from ${department} (${plan.add
                      .slice(0, 5)
                      .map((u) => u.displayName)
                      .join(', ')}${plan.add.length > 5 ? ', …' : ''})`}
                    checked={addMissing}
                    disabled={running}
                    onChange={(_, d) => setAddMissing(d.checked === true)}
                  />
                )}
                <Checkbox
                  label="Offboard people who are left without any department"
                  checked={offboard}
                  disabled={running}
                  onChange={(_, d) => setOffboard(d.checked === true)}
                />
                {offboard && leaving.length > 0 && (
                  <OffboardOptionsFields options={options} onChange={setOptions} disabled={running} />
                )}
                {!offboard && (
                  <Text size={200} className="muted">
                    They stay active and show up under "(no department)" for offboarding later.
                  </Text>
                )}
              </>
            )}

            {running && <Text>{progress}</Text>}
            {results.length > 0 && (
              <div className="table-scroll" style={{ maxHeight: 360 }}>
                <table className="import-table">
                  <thead>
                    <tr>
                      <th>Name</th>
                      <th>Account</th>
                      <th>Action</th>
                      <th>Result</th>
                    </tr>
                  </thead>
                  <tbody>
                    {results.map((r) => (
                      <tr key={r.upn + r.action}>
                        <td>{r.name}</td>
                        <td>{r.upn}</td>
                        <td>{r.action}</td>
                        <td className={r.status === 'Done' ? undefined : 'error-text'}>{r.status}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </DialogContent>
          <DialogActions>
            {done ? (
              <>
                <Button
                  onClick={() =>
                    downloadCsv(
                      `offboarding-${department}`,
                      results.map((r) => ({ ...r })),
                    )
                  }
                >
                  Download report
                </Button>
                <Button appearance="primary" onClick={onClose}>
                  Done
                </Button>
              </>
            ) : (
              <>
                <Button disabled={running} onClick={onClose}>
                  Cancel
                </Button>
                <Button
                  appearance="primary"
                  disabled={running || !rows.length || (!removing.length && !(addMissing && plan.add.length))}
                  onClick={run}
                >
                  {running
                    ? 'Working…'
                    : `Apply: ${removing.length} leave${offboard && leaving.length ? `, ${leaving.length} offboarded` : ''}${addMissing && plan.add.length ? `, ${plan.add.length} added` : ''}`}
                </Button>
              </>
            )}
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );
}

const Summary = ({ value, label }: { value: number; label: string }) => (
  <div className="tile">
    <div>
      <div className="tile-value">{value}</div>
      <div className="tile-label">{label}</div>
    </div>
  </div>
);
