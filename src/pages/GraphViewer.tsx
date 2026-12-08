import { useEffect, useMemo, useRef, useState } from 'react';
import ForceGraph2D from 'react-force-graph-2d';
import { Badge, Button, Input, Select, Spinner, Switch, Text } from '@fluentui/react-components';
import { ArrowClockwise20Regular, Search20Regular, ZoomFit20Regular } from '@fluentui/react-icons';
import {
  graphBatchGet,
  groupKind,
  listGroups,
  listUsers,
  userRoles,
  type Group,
  type User,
  type UserRole,
} from '../api/graph';
import { useAsync } from '../hooks';
import { ErrorBar, PageHeader } from '../components/Page';

type Kind = 'tenant' | 'department' | 'user' | 'guest' | 'disabled' | 'group';
interface GNode {
  id: string;
  name: string;
  kind: Kind;
  detail?: Record<string, unknown>;
  roles?: UserRole[];
  x?: number;
  y?: number;
}
interface GLink {
  source: string | GNode;
  target: string | GNode;
  kind: 'dept' | 'manager' | 'member';
  role?: string;
}

const COLORS: Record<Kind, string> = {
  tenant: '#3a1c71',
  department: '#ca5010',
  user: '#0f6cbd',
  guest: '#8764b8',
  disabled: '#a19f9d',
  group: '#13a10e',
};
const SIZE: Record<Kind, number> = { tenant: 14, department: 8, group: 6, user: 2, guest: 2, disabled: 2 };
const MAX_GROUPS = 200;

const idOf = (v: string | GNode) => (typeof v === 'string' ? v : v.id);

function roleColor(role = ''): string {
  const r = role.toLowerCase();
  if (/stel|stv|vertret/.test(r)) return '#ca5010';
  if (r.includes('vorsitz') || r.includes('leitung')) return '#d13438';
  if (r.includes('mitglied')) return '#0f6cbd';
  return r ? '#8764b8' : '#8a8886';
}

export default function GraphViewer() {
  const [mode, setMode] = useState<'departments' | 'org' | 'groups'>('departments');
  const [showManagers, setShowManagers] = useState(true);
  const [roleFilter, setRoleFilter] = useState('');
  const [query, setQuery] = useState('');
  const [selected, setSelected] = useState<GNode | null>(null);
  const fg = useRef<any>(undefined);
  const box = useRef<HTMLDivElement>(null);
  const [size, setSize] = useState({ w: 800, h: 600 });

  useEffect(() => {
    if (!box.current) return;
    const ro = new ResizeObserver(([e]) => setSize({ w: e.contentRect.width, h: e.contentRect.height }));
    ro.observe(box.current);
    return () => ro.disconnect();
  }, []);

  const { data, error, loading, reload } = useAsync(async () => {
    const users = await listUsers(true);
    let groups: Group[] = [];
    let members: Record<string, string[]> = {};
    if (mode === 'groups') {
      groups = (await listGroups()).slice(0, MAX_GROUPS);
      const res = await graphBatchGet(groups.map((g) => `/groups/${g.id}/members?$select=id&$top=999`));
      members = Object.fromEntries(
        groups.map((g) => [
          g.id,
          (res[`/groups/${g.id}/members?$select=id&$top=999`]?.value ?? []).map((m: any) => m.id),
        ]),
      );
    }
    return { users, groups, members };
  }, [mode]);

  const graphData = useMemo(() => {
    if (!data) return { nodes: [] as GNode[], links: [] as GLink[] };
    const nodes: GNode[] = [];
    const links: GLink[] = [];
    const userKind = (u: User): Kind => (!u.accountEnabled ? 'disabled' : u.userType === 'Guest' ? 'guest' : 'user');
    const userIds = new Set(data.users.map((u) => u.id));

    const pushUsers = (filter: (u: User) => boolean = () => true) =>
      data.users.filter(filter).forEach((u) =>
        nodes.push({
          id: u.id,
          name: u.displayName,
          kind: userKind(u),
          detail: { UPN: u.userPrincipalName, Manager: u.manager?.displayName, Office: u.officeLocation },
          roles: userRoles(u),
        }),
      );

    if (mode === 'departments') {
      nodes.push({ id: 'tenant', name: 'Tenant', kind: 'tenant' });
      const deptMembers = new Map<string, { user: User; role: string }[]>();
      data.users.forEach((u) => {
        const roles = userRoles(u);
        (roles.length ? roles : [{ department: '(none)', role: u.jobTitle ?? '' }])
          .filter((r) => !roleFilter || r.role === roleFilter)
          .forEach((r) =>
            deptMembers.set(r.department, [...(deptMembers.get(r.department) ?? []), { user: u, role: r.role }]),
          );
      });
      const inGraph = new Set<string>();
      deptMembers.forEach((list, d) => {
        const leads = list
          .filter((m) => /vorsitz|leitung/i.test(m.role))
          .map((m) => `${m.user.displayName} (${m.role})`);
        nodes.push({
          id: `dept:${d}`,
          name: d,
          kind: 'department',
          detail: { Members: list.length, Leads: leads.join(', ') },
        });
        links.push({ source: 'tenant', target: `dept:${d}`, kind: 'dept' });
        list.forEach((m) => {
          inGraph.add(m.user.id);
          links.push({ source: `dept:${d}`, target: m.user.id, kind: 'dept', role: m.role });
        });
      });
      pushUsers((u) => inGraph.has(u.id));
    }

    if (mode === 'org') {
      const inChain = new Set<string>();
      data.users.forEach((u) => {
        if (u.manager && userIds.has(u.manager.id)) {
          inChain.add(u.id);
          inChain.add(u.manager.id);
        }
      });
      pushUsers((u) => inChain.has(u.id));
    }

    if (mode === 'groups') {
      const used = new Set<string>();
      data.groups.forEach((g) => {
        nodes.push({
          id: g.id,
          name: g.displayName,
          kind: 'group',
          detail: { Type: groupKind(g), Mail: g.mail, Members: data.members[g.id]?.length },
        });
        (data.members[g.id] ?? []).forEach((m) => {
          if (userIds.has(m)) {
            used.add(m);
            links.push({ source: g.id, target: m, kind: 'member' });
          }
        });
      });
      pushUsers((u) => used.has(u.id));
    }

    if (showManagers || mode === 'org') {
      const present = new Set(nodes.map((n) => n.id));
      data.users.forEach((u) => {
        if (u.manager && present.has(u.id) && present.has(u.manager.id))
          links.push({ source: u.manager.id, target: u.id, kind: 'manager' });
      });
    }
    return { nodes, links };
  }, [data, mode, showManagers, roleFilter]);

  const allRoles = useMemo(
    () => [...new Set((data?.users ?? []).flatMap((u) => userRoles(u).map((r) => r.role)).filter(Boolean))].sort(),
    [data],
  );

  const neighbours = useMemo(() => {
    if (!selected) return [];
    const rel = new Map<string, string | undefined>();
    graphData.links.forEach((l) => {
      if (idOf(l.source) === selected.id)
        rel.set(idOf(l.target), l.role ?? (l.kind === 'manager' ? 'reports to me' : undefined));
      if (idOf(l.target) === selected.id)
        rel.set(idOf(l.source), l.role ?? (l.kind === 'manager' ? 'manager' : undefined));
    });
    return graphData.nodes.filter((n) => rel.has(n.id)).map((n) => ({ node: n, role: rel.get(n.id) }));
  }, [selected, graphData]);
  const highlight = useMemo(() => new Set([selected?.id, ...neighbours.map((n) => n.node.id)]), [selected, neighbours]);
  const touchesSelected = (l: any) => !!selected && (idOf(l.source) === selected.id || idOf(l.target) === selected.id);

  const focus = (n: GNode) => {
    setSelected(n);
    if (n.x !== undefined && n.y !== undefined) {
      fg.current?.centerAt(n.x, n.y, 600);
      fg.current?.zoom(4, 600);
    }
  };

  const search = () => {
    const q = query.toLowerCase();
    const hit = graphData.nodes.find(
      (n) =>
        n.name.toLowerCase().includes(q) ||
        String(n.detail?.UPN ?? '')
          .toLowerCase()
          .includes(q),
    );
    if (hit) focus(hit);
  };

  return (
    <>
      <PageHeader
        title="Graph viewer"
        subtitle={`${graphData.nodes.length} nodes · ${graphData.links.length} relationships`}
        actions={
          <>
            <Select
              value={mode}
              onChange={(_, d) => {
                setSelected(null);
                setMode(d.value as typeof mode);
              }}
            >
              <option value="departments">Departments & people</option>
              <option value="org">Org chart (managers)</option>
              <option value="groups">Group memberships</option>
            </Select>
            {mode === 'departments' && (
              <Select
                style={{ maxWidth: 220 }}
                value={roleFilter}
                onChange={(_, d) => {
                  setSelected(null);
                  setRoleFilter(d.value);
                }}
              >
                <option value="">All roles</option>
                {allRoles.map((r) => (
                  <option key={r}>{r}</option>
                ))}
              </Select>
            )}
            {mode !== 'org' && (
              <Switch label="Manager links" checked={showManagers} onChange={(_, d) => setShowManagers(d.checked)} />
            )}
            <Button icon={<ZoomFit20Regular />} onClick={() => fg.current?.zoomToFit(600, 40)}>
              Fit
            </Button>
            <Button icon={<ArrowClockwise20Regular />} onClick={reload} disabled={loading}>
              Refresh
            </Button>
          </>
        }
      />
      <ErrorBar error={error} />
      <div className="graph-layout">
        <div className="graph-canvas" ref={box}>
          {loading && <Spinner style={{ position: 'absolute', inset: 0 }} label="Building graph…" />}
          <ForceGraph2D
            ref={fg}
            width={size.w}
            height={size.h}
            graphData={graphData as any}
            nodeId="id"
            nodeVal={(n: any) => SIZE[n.kind as Kind]}
            nodeLabel={(n: any) => `${n.name} (${n.kind})`}
            nodeColor={(n: any) => (selected && !highlight.has(n.id) ? '#c8c6c455' : COLORS[n.kind as Kind])}
            linkColor={(l: any) =>
              selected && !touchesSelected(l)
                ? '#c8c6c422'
                : l.kind === 'manager'
                  ? '#ca5010aa'
                  : l.role
                    ? roleColor(l.role) + 'cc'
                    : '#8a888688'
            }
            linkWidth={(l: any) => (/vorsitz/i.test(l.role ?? '') ? 2 : 1)}
            linkLabel={(l: any) => l.role ?? ''}
            linkCanvasObjectMode={() => 'after'}
            linkCanvasObject={(l: any, ctx, scale) => {
              if (!l.role || (scale < 3 && !touchesSelected(l))) return;
              const fs = 9 / scale;
              ctx.font = `${fs}px Segoe UI, sans-serif`;
              ctx.textAlign = 'center';
              ctx.fillStyle = roleColor(l.role);
              ctx.fillText(l.role, (l.source.x + l.target.x) / 2, (l.source.y + l.target.y) / 2 - fs / 3);
            }}
            linkDirectionalArrowLength={(l: any) => (l.kind === 'manager' ? 3 : 0)}
            linkDirectionalArrowRelPos={1}
            nodeCanvasObjectMode={() => 'after'}
            nodeCanvasObject={(n: any, ctx, scale) => {
              if (
                scale < 1.5 &&
                n.kind !== 'department' &&
                n.kind !== 'tenant' &&
                n.kind !== 'group' &&
                n.id !== selected?.id
              )
                return;
              const fs = 11 / scale;
              ctx.font = `${fs}px Segoe UI, sans-serif`;
              ctx.textAlign = 'center';
              ctx.fillStyle = document.body.dataset.theme === 'dark' ? '#e1dfdd' : '#323130';
              ctx.fillText(n.name, n.x, n.y + Math.sqrt(SIZE[n.kind as Kind]) * 4 + fs);
            }}
            onNodeClick={(n: any) => focus(n)}
            onBackgroundClick={() => setSelected(null)}
            cooldownTicks={200}
          />
        </div>
        <aside className="graph-side">
          <div className="card">
            <Input
              contentBefore={<Search20Regular />}
              placeholder="Find person, group, department…"
              value={query}
              onChange={(_, d) => setQuery(d.value)}
              onKeyDown={(e) => e.key === 'Enter' && search()}
            />
            <div className="legend" style={{ marginTop: 12 }}>
              {(Object.keys(COLORS) as Kind[]).map((k) => (
                <span key={k} style={{ ['--c' as any]: COLORS[k] }}>
                  {k}
                </span>
              ))}
            </div>
            {mode === 'departments' && (
              <div className="legend" style={{ marginTop: 8 }}>
                {['Vorsitz', 'Stelv. Vorsitz', 'Mitglied', 'other'].map((r) => (
                  <span key={r} style={{ ['--c' as any]: roleColor(r === 'other' ? 'x' : r) }}>
                    {r}
                  </span>
                ))}
              </div>
            )}
          </div>
          {selected ? (
            <div className="card">
              <h3>{selected.name}</h3>
              <Badge style={{ background: COLORS[selected.kind] }}>{selected.kind}</Badge>
              <table className="kv" style={{ marginTop: 8 }}>
                <tbody>
                  {Object.entries(selected.detail ?? {})
                    .filter(([, v]) => v !== undefined && v !== null && v !== '')
                    .map(([k, v]) => (
                      <tr key={k}>
                        <td className="muted">{k}</td>
                        <td>{String(v)}</td>
                      </tr>
                    ))}
                </tbody>
              </table>
              {!!selected.roles?.length && (
                <>
                  <h3 style={{ marginTop: 12 }}>Roles</h3>
                  <table className="kv">
                    <tbody>
                      {selected.roles.map((r) => (
                        <tr key={r.department}>
                          <td>
                            <Button
                              size="small"
                              appearance="transparent"
                              onClick={() => {
                                const d = graphData.nodes.find((n) => n.id === `dept:${r.department}`);
                                if (d) focus(d);
                              }}
                            >
                              {r.department}
                            </Button>
                          </td>
                          <td>
                            <Badge style={{ background: roleColor(r.role) }}>{r.role || '—'}</Badge>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </>
              )}
              <h3 style={{ marginTop: 12 }}>Connected ({neighbours.length})</h3>
              {neighbours.slice(0, 200).map(({ node: n, role }) => (
                <div key={n.id} style={{ display: 'flex', alignItems: 'center', gap: 4 }}>
                  <Button size="small" appearance="transparent" onClick={() => focus(n)}>
                    <span style={{ color: COLORS[n.kind] }}>●</span>&nbsp;{n.name}
                  </Button>
                  {role && (
                    <Badge size="small" appearance="tint" style={{ color: roleColor(role) }}>
                      {role}
                    </Badge>
                  )}
                </div>
              ))}
            </div>
          ) : (
            <div className="card">
              <Text className="muted">Click a node to see details and relationships. Scroll to zoom, drag to pan.</Text>
              {mode === 'groups' && (
                <Text size={200} className="muted">
                  <br />
                  Showing up to {MAX_GROUPS} groups.
                </Text>
              )}
            </div>
          )}
        </aside>
      </div>
    </>
  );
}
