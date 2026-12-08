import { useCallback, useEffect, useMemo, useRef, useState, type ReactElement } from 'react';
import ForceGraph2D, { type ForceGraphMethods, type GraphData, type NodeObject } from 'react-force-graph-2d';
import { Button, Field, Input, Select, Text, Textarea, Title3, Tooltip } from '@fluentui/react-components';
import {
  ArrowDownloadRegular,
  ArrowMaximizeRegular,
  ArrowMinimizeRegular,
  ArrowResetRegular,
  ScaleFitRegular,
  SearchRegular,
  ZoomInRegular,
  ZoomOutRegular,
} from '@fluentui/react-icons';
import { userDepartments, userRoles, type User } from '../api/graph';
import { chartStorageKey, isChart, type Chart, type ChartNode } from '../config/chart';
import { savePortalFile } from '../config/portalClient';
import { departmentRule, hierarchyRank, loadRanking, rankHolders, type RankingConfig } from '../config/ranking';
import { download } from '../utils/format';
import { useNotify } from './Notify';

const font = 'Segoe UI, system-ui, sans-serif';
const palette = () =>
  document.body.dataset.theme === 'dark'
    ? {
        bg: '#1f1f1f',
        box: '#292929',
        text: '#e0e0e0',
        muted: '#adadad',
        accent: '#479ef5',
        link: '#5c5c5c',
        shadow: 'rgba(0,0,0,.5)',
        ring: '#f7c948',
      }
    : {
        bg: '#fafafa',
        box: '#ffffff',
        text: '#242424',
        muted: '#616161',
        accent: '#0f6cbd',
        link: '#b3b3b3',
        shadow: 'rgba(0,0,0,.14)',
        ring: '#e8a317',
      };

type Highlight = 'normal' | 'dim' | 'focus';
type Layout = 'td' | 'lr' | 'radialout' | 'free';
const layouts: { value: Layout; label: string }[] = [
  { value: 'td', label: 'Top → down' },
  { value: 'lr', label: 'Left → right' },
  { value: 'radialout', label: 'Radial' },
  { value: 'free', label: 'Free' },
];

/** Measures the box for a node; also used as the pointer/hover area. */
function boxSize(lines: string[], ctx: CanvasRenderingContext2D) {
  ctx.font = `600 5px ${font}`;
  const title = ctx.measureText(lines[0] ?? '').width;
  ctx.font = `4px ${font}`;
  const rest = Math.max(0, ...lines.slice(1).map((line) => ctx.measureText(line).width));
  return { width: Math.max(title, rest, 30) + 10, height: 10 + (lines.length - 1) * 5.5 + (lines.length > 1 ? 3 : 0) };
}

function drawBox(node: NodeObject, ctx: CanvasRenderingContext2D, highlight: Highlight) {
  const lines = node.lines as string[];
  const colors = palette();
  const { width, height } = boxSize(lines, ctx);
  const x = (node.x ?? 0) - width / 2,
    y = (node.y ?? 0) - height / 2;
  ctx.save();
  ctx.globalAlpha = highlight === 'dim' ? 0.25 : 1;
  ctx.save();
  ctx.shadowColor = colors.shadow;
  ctx.shadowBlur = highlight === 'focus' ? 8 : 4;
  ctx.shadowOffsetY = 1;
  ctx.fillStyle = colors.box;
  ctx.beginPath();
  ctx.roundRect(x, y, width, height, 2.5);
  ctx.fill();
  ctx.restore();
  // Coloured header band carrying the department name.
  ctx.save();
  ctx.beginPath();
  ctx.roundRect(x, y, width, height, 2.5);
  ctx.clip();
  ctx.fillStyle = colors.accent;
  ctx.fillRect(x, y, width, 9);
  ctx.restore();
  if (highlight === 'focus') {
    ctx.strokeStyle = colors.ring;
    ctx.lineWidth = 1.2;
    ctx.beginPath();
    ctx.roundRect(x - 1, y - 1, width + 2, height + 2, 3);
    ctx.stroke();
  }
  ctx.textAlign = 'center';
  ctx.textBaseline = 'middle';
  ctx.fillStyle = '#ffffff';
  ctx.font = `600 5px ${font}`;
  ctx.fillText(lines[0] ?? '', x + width / 2, y + 4.7);
  ctx.font = `4px ${font}`;
  lines.slice(1).forEach((line, i) => {
    const last = i === lines.length - 2 && line.endsWith(' members');
    ctx.fillStyle = last ? colors.muted : colors.text;
    ctx.fillText(line, x + width / 2, y + 13 + i * 5.5);
  });
  ctx.restore();
}

function paintArea(node: NodeObject, color: string, ctx: CanvasRenderingContext2D) {
  const { width, height } = boxSize(node.lines as string[], ctx);
  ctx.fillStyle = color;
  ctx.fillRect((node.x ?? 0) - width / 2, (node.y ?? 0) - height / 2, width, height);
}

/** Tracks the rendered width of an element so the canvas can fill its container. */
function useWidth() {
  const [width, setWidth] = useState(0);
  const observer = useRef<ResizeObserver | null>(null);
  const ref = useCallback((el: HTMLDivElement | null) => {
    observer.current?.disconnect();
    if (!el) return;
    observer.current = new ResizeObserver(([entry]) => setWidth(Math.floor(entry.contentRect.width)));
    observer.current.observe(el);
  }, []);
  return [ref, width] as const;
}

const endId = (end: unknown) => String(typeof end === 'object' && end ? (end as NodeObject).id : end);

/** Interactive canvas viewer: zoom, fit, search, click-to-highlight, layouts, fullscreen and PNG export. */
function OrgGraph({ graphData, label, tree }: { graphData: GraphData; label: string; tree?: boolean }) {
  const [measure, width] = useWidth();
  const wrapper = useRef<HTMLDivElement | null>(null);
  const graph = useRef<ForceGraphMethods | undefined>(undefined);
  const fitted = useRef(false);
  const [layout, setLayout] = useState<Layout>(tree ? 'td' : 'free');
  const [selected, setSelected] = useState<string | null>(null);
  const [query, setQuery] = useState('');
  const [fullscreen, setFullscreen] = useState(false);
  const [screenHeight, setScreenHeight] = useState(window.innerHeight);

  const neighbours = useMemo(() => {
    const map = new Map<string, Set<string>>();
    const add = (a: string, b: string) => map.set(a, (map.get(a) ?? new Set()).add(b));
    graphData.links.forEach((link) => {
      const a = endId(link.source),
        b = endId(link.target);
      add(a, b);
      add(b, a);
    });
    return map;
  }, [graphData]);

  const matches = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return null;
    return new Set(
      graphData.nodes
        .filter((n) => (n.lines as string[]).some((line) => line.toLowerCase().includes(q)))
        .map((n) => String(n.id)),
    );
  }, [graphData, query]);

  const highlight = (id: string): Highlight => {
    if (selected) return id === selected ? 'focus' : neighbours.get(selected)?.has(id) ? 'normal' : 'dim';
    if (matches) return matches.has(id) ? 'focus' : 'dim';
    return 'normal';
  };
  const linkActive = (link: { source?: unknown; target?: unknown }) => {
    if (!selected) return !matches;
    return endId(link.source) === selected || endId(link.target) === selected;
  };

  useEffect(() => {
    const onChange = () => setFullscreen(document.fullscreenElement === wrapper.current);
    const onResize = () => setScreenHeight(window.innerHeight);
    document.addEventListener('fullscreenchange', onChange);
    window.addEventListener('resize', onResize);
    return () => {
      document.removeEventListener('fullscreenchange', onChange);
      window.removeEventListener('resize', onResize);
    };
  }, []);

  const ready = width > 0;
  useEffect(() => {
    // Spread boxes apart so labels do not overlap.
    if (ready) graph.current?.d3Force('charge')?.strength(-400);
  }, [ready]);

  const fit = () => graph.current?.zoomToFit(400, 30);
  const zoomBy = (factor: number) => {
    const current = graph.current?.zoom() ?? 1;
    graph.current?.zoom(current * factor, 300);
  };
  const reset = () => {
    graphData.nodes.forEach((n) => {
      n.fx = undefined;
      n.fy = undefined;
    });
    setSelected(null);
    setQuery('');
    fitted.current = false;
    graph.current?.d3ReheatSimulation();
  };
  const focusFirstMatch = () => {
    const node = graphData.nodes.find((n) => matches?.has(String(n.id)));
    if (!node || node.x === undefined || node.y === undefined) return;
    graph.current?.centerAt(node.x, node.y, 600);
    graph.current?.zoom(4, 600);
  };
  const toggleFullscreen = () => {
    if (document.fullscreenElement) void document.exitFullscreen();
    else void wrapper.current?.requestFullscreen();
  };
  const exportPng = () => {
    const canvas = wrapper.current?.querySelector('canvas');
    if (!canvas) return;
    const a = document.createElement('a');
    a.href = canvas.toDataURL('image/png');
    a.download = `${label.toLowerCase().replace(/\s+/g, '-')}.png`;
    a.click();
  };

  const chromeHeight = 80; // toolbar + hint row
  const height = fullscreen ? screenHeight - chromeHeight : Math.min(640, Math.max(380, graphData.nodes.length * 45));
  const colors = palette();
  const tool = (tip: string, icon: ReactElement, onClick: () => void) => (
    <Tooltip content={tip} relationship="label">
      <Button appearance="subtle" icon={icon} onClick={onClick} />
    </Tooltip>
  );

  return (
    <div
      ref={(el) => {
        wrapper.current = el;
        measure(el);
      }}
      className={`org-graph${fullscreen ? ' org-graph--fullscreen' : ''}`}
      aria-label={label}
    >
      <div className="org-graph__toolbar">
        <Input
          size="small"
          contentBefore={<SearchRegular />}
          placeholder="Find department or person"
          value={query}
          onChange={(_, d) => {
            setQuery(d.value);
            setSelected(null);
          }}
          onKeyDown={(e) => e.key === 'Enter' && focusFirstMatch()}
        />
        {matches && (
          <Text size={200}>
            {matches.size} match{matches.size === 1 ? '' : 'es'}
          </Text>
        )}
        {tree && (
          <Select
            size="small"
            aria-label="Layout"
            value={layout}
            onChange={(_, d) => {
              setLayout(d.value as Layout);
              fitted.current = false;
            }}
          >
            {layouts.map((l) => (
              <option key={l.value} value={l.value}>
                {l.label}
              </option>
            ))}
          </Select>
        )}
        <span className="org-graph__spacer" />
        {tool('Zoom in', <ZoomInRegular />, () => zoomBy(1.4))}
        {tool('Zoom out', <ZoomOutRegular />, () => zoomBy(1 / 1.4))}
        {tool('Fit to view', <ScaleFitRegular />, fit)}
        {tool('Reset layout', <ArrowResetRegular />, reset)}
        {tool('Download PNG', <ArrowDownloadRegular />, exportPng)}
        {tool(
          fullscreen ? 'Exit fullscreen' : 'Fullscreen',
          fullscreen ? <ArrowMinimizeRegular /> : <ArrowMaximizeRegular />,
          toggleFullscreen,
        )}
      </div>
      {ready && (
        <ForceGraph2D
          ref={graph}
          width={width}
          height={height}
          backgroundColor={colors.bg}
          graphData={graphData}
          dagMode={layout === 'free' ? undefined : layout}
          dagLevelDistance={layout === 'radialout' ? 90 : 70}
          onDagError={() => setLayout('free')}
          cooldownTicks={120}
          onEngineStop={() => {
            if (fitted.current) return;
            fitted.current = true;
            fit();
          }}
          nodeLabel={(node) => (node.lines as string[]).join(' — ')}
          nodeCanvasObject={(node, ctx) => drawBox(node, ctx, highlight(String(node.id)))}
          nodePointerAreaPaint={paintArea}
          onNodeClick={(node) => setSelected((current) => (current === String(node.id) ? null : String(node.id)))}
          onBackgroundClick={() => setSelected(null)}
          onNodeDragEnd={(node) => {
            // Pin dragged boxes where they were dropped; "Reset layout" releases them.
            node.fx = node.x;
            node.fy = node.y;
          }}
          linkColor={(link) => (linkActive(link) ? (selected ? colors.accent : colors.link) : `${colors.link}40`)}
          linkWidth={(link) => (selected && linkActive(link) ? 2 : 1.2)}
          linkDirectionalArrowLength={4}
          linkDirectionalArrowRelPos={1}
          linkDirectionalArrowColor={(link) =>
            linkActive(link) ? (selected ? colors.accent : colors.link) : `${colors.link}40`
          }
          linkDirectionalParticles={(link) => (selected && linkActive(link) ? 2 : 0)}
          linkDirectionalParticleWidth={2}
          linkDirectionalParticleColor={() => colors.accent}
        />
      )}
      <div className="org-graph__hint">
        Scroll to zoom · drag the background to pan · drag a box to pin it · click a box to highlight its connections
      </div>
    </div>
  );
}

/** Department tree built from each department's parent; updates whenever ranks or parents change. */
export function HierarchyChart({
  departments,
  users,
  config,
}: {
  departments: string[];
  users: User[];
  config: RankingConfig;
}) {
  const graphData = useMemo(() => {
    const parentOf = (d: string) => departmentRule(config, d).parent;
    const listed = [...departments, ...Object.keys(config.departments)];
    const all = [
      ...new Map(
        [...listed, ...listed.map(parentOf).filter((p): p is string => !!p)].map((d) => [d.toLowerCase(), d]),
      ).values(),
    ];
    const lines = (d: string) => [
      d,
      ...rankHolders(users, config, d, 'director').map((u) => u.displayName),
      ...rankHolders(users, config, d, 'assistant').map((u) => `stv. ${u.displayName}`),
      `${users.filter((u) => userDepartments(u).some((x) => x.toLowerCase() === d.toLowerCase())).length} members`,
    ];
    return {
      nodes: all.map((d) => ({ id: d.toLowerCase(), lines: lines(d) })),
      links: all.flatMap((d) => {
        const parent = parentOf(d);
        return parent ? [{ source: parent.toLowerCase(), target: d.toLowerCase() }] : [];
      }),
    };
  }, [departments, users, config]);
  return (
    <section className="card">
      <Title3>Organisation hierarchy</Title3>
      <Text>Generated from each department's leader and parent department.</Text>
      <OrgGraph graphData={graphData} label="Organisation hierarchy" tree />
    </section>
  );
}

function loadChart(): Chart {
  try {
    const value: unknown = JSON.parse(localStorage.getItem(chartStorageKey) ?? 'null');
    if (isChart(value)) return value;
  } catch {
    /* Start with an empty chart if saved data is invalid. */
  }
  return { nodes: [], edges: [] };
}

function useSaveChart() {
  const notify = useNotify();
  return (chart: Chart) => {
    localStorage.setItem(chartStorageKey, JSON.stringify(chart));
    void savePortalFile('/api/chart', chart).then((saved) => {
      if (!saved) notify('warning', 'Saved in this browser. The shared organisation chart could not be updated.');
    });
  };
}

export function DepartmentConnections({
  department,
  departments,
  users,
  disabled,
  onChanged,
}: {
  department: string;
  departments: string[];
  users: User[];
  disabled: boolean;
  onChanged: () => void;
}) {
  const [chart, setChart] = useState<Chart>(loadChart);
  const saveChart = useSaveChart();
  const [target, setTarget] = useState('');
  const [direction, setDirection] = useState('out');
  const nodes = chart.nodes.filter((n) => n.department.toLowerCase() === department.toLowerCase());
  const nodeIds = new Set(nodes.map((n) => n.id));
  const connections = chart.edges
    .map((edge, index) => ({ edge, index }))
    .filter(({ edge }) => nodeIds.has(edge.from) || nodeIds.has(edge.to));
  const name = (id: string) => {
    const node = chart.nodes.find((n) => n.id === id);
    return node?.label || node?.department || users.find((u) => u.id === node?.person)?.displayName || 'Unnamed box';
  };
  const save = (next: Chart) => {
    saveChart(next);
    setChart(next);
    onChanged();
  };
  const add = () => {
    const next: Chart = { nodes: [...chart.nodes], edges: [...chart.edges] };
    const current = nodes[0] ?? { id: crypto.randomUUID(), label: '', department, person: '' };
    if (!nodes.length) next.nodes.push(current);
    let other = target.startsWith('node:') ? next.nodes.find((n) => n.id === target.slice(5)) : undefined;
    if (!other && target.startsWith('department:')) {
      const selected = target.slice(11);
      other = { id: crypto.randomUUID(), label: '', department: selected, person: '' };
      next.nodes.push(other);
    }
    if (!other || other.id === current.id) return;
    const from = direction === 'in' ? other.id : current.id;
    const to = direction === 'in' ? current.id : other.id;
    if (next.edges.some((edge) => edge.from === from && edge.to === to && edge.both === (direction === 'both'))) return;
    next.edges.push({ from, to, both: direction === 'both' });
    save(next);
    setTarget('');
  };
  return (
    <section className="card">
      <Title3>Department connections</Title3>
      <Text>
        Connections appear in the organisation chart and are saved in this browser. They do not update Microsoft
        managers.
      </Text>
      {disabled && <Text>Close the chart editor before changing connections here.</Text>}
      {connections.length === 0 && <Text>No connections yet.</Text>}
      {connections.map(({ edge, index }) => (
        <div key={index}>
          {name(edge.from)} {edge.both ? '↔' : '→'} {name(edge.to)}{' '}
          <Button
            disabled={disabled}
            onClick={() => save({ ...chart, edges: chart.edges.filter((_, i) => i !== index) })}
          >
            Remove
          </Button>
        </div>
      ))}
      <div className="form-row">
        <Field label="Connect to">
          <Select value={target} disabled={disabled} onChange={(_, d) => setTarget(d.value)}>
            <option value="">Select department or chart box</option>
            {chart.nodes
              .filter((n) => !nodeIds.has(n.id))
              .map((n) => (
                <option key={n.id} value={`node:${n.id}`}>
                  {name(n.id)} (chart box)
                </option>
              ))}
            {departments
              .filter((d) => d !== department && !chart.nodes.some((n) => n.department === d))
              .map((d) => (
                <option key={d} value={`department:${d}`}>
                  {d} (department)
                </option>
              ))}
          </Select>
        </Field>
        <Field label="Direction">
          <Select value={direction} disabled={disabled} onChange={(_, d) => setDirection(d.value)}>
            <option value="out">This department → selected box</option>
            <option value="in">Selected box → this department</option>
            <option value="both">Two-way ↔</option>
          </Select>
        </Field>
      </div>
      <Button disabled={disabled || !target} onClick={add}>
        Add connection
      </Button>
    </section>
  );
}

export default function OrganisationChart({ departments, users }: { departments: string[]; users: User[] }) {
  const [chart, setChart] = useState<Chart>(loadChart);
  const saveChart = useSaveChart();
  const [from, setFrom] = useState('');
  const [to, setTo] = useState('');
  const [both, setBoth] = useState(false);
  const [saved, setSaved] = useState(true);
  const config = loadRanking();
  const change = (next: Chart) => {
    setChart(next);
    setSaved(false);
  };
  const update = (id: string, values: Partial<ChartNode>) =>
    change({ ...chart, nodes: chart.nodes.map((n) => (n.id === id ? { ...n, ...values } : n)) });
  const nodeLabel = (node: ChartNode) => {
    const lines = [node.label || node.department || users.find((u) => u.id === node.person)?.displayName || 'Untitled'];
    if (node.person) {
      const person = users.find((u) => u.id === node.person);
      if (person && person.displayName !== lines[0]) lines.push(person.displayName);
      if (!person) lines.push('(user no longer available)');
    }
    if (node.department) {
      const members = users.flatMap((user) =>
        userRoles(user)
          .filter((r) => r.department.toLowerCase() === node.department.toLowerCase())
          .map((role) => ({ user, rank: hierarchyRank(config, node.department, user, role.role) })),
      );
      members.filter((m) => m.rank === 'director').forEach((m) => lines.push(m.user.displayName));
      members.filter((m) => m.rank === 'assistant').forEach((m) => lines.push(`stv. ${m.user.displayName}`));
    }
    return lines;
  };
  // Numeric identifiers keep user-supplied labels out of Mermaid syntax.
  const escape = (value: string) =>
    value
      .replace(/&/g, '&amp;')
      .replace(/"/g, '&quot;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/[\r\n]+/g, ' ');
  const mermaid = [
    'flowchart TD',
    ...chart.nodes.map((node, i) => `    n${i}["${nodeLabel(node).map(escape).join('<br/>')}"]`),
    ...chart.edges.flatMap((edge) => {
      const a = chart.nodes.findIndex((n) => n.id === edge.from),
        b = chart.nodes.findIndex((n) => n.id === edge.to);
      return a < 0 || b < 0 ? [] : [`    n${a} ${edge.both ? '<-->' : '-->'} n${b}`];
    }),
  ].join('\n');
  return (
    <section className="card">
      <Title3>Organisation chart editor</Title3>
      <Text>
        Add departments, people or grouping boxes, then connect them. Department boxes show their saved director and
        assistant. The chart is saved in this browser and does not change Microsoft managers.
      </Text>
      {chart.nodes.length > 0 && (
        <OrgGraph
          label="Organisation chart preview"
          graphData={{
            nodes: chart.nodes.map((node) => ({ id: node.id, lines: nodeLabel(node) })),
            links: chart.edges.flatMap((edge) => [
              { source: edge.from, target: edge.to },
              ...(edge.both ? [{ source: edge.to, target: edge.from }] : []),
            ]),
          }}
        />
      )}
      <div className="form">
        {chart.nodes.map((node, index) => (
          <div key={node.id} className="card">
            <strong>Box {index + 1}</strong>
            <Field label="Label">
              <Input
                value={node.label}
                placeholder="Optional when using a department or person"
                onChange={(_, d) => update(node.id, { label: d.value })}
              />
            </Field>
            <Field label="Department (optional)">
              <Select value={node.department} onChange={(_, d) => update(node.id, { department: d.value, person: '' })}>
                <option value="">No department</option>
                {node.department && !departments.includes(node.department) && (
                  <option value={node.department}>{node.department} (unavailable)</option>
                )}
                {departments.map((department) => (
                  <option key={department} value={department}>
                    {department}
                  </option>
                ))}
              </Select>
            </Field>
            <Field label="Person (optional)">
              <Select value={node.person} onChange={(_, d) => update(node.id, { person: d.value, department: '' })}>
                <option value="">No person</option>
                {node.person && !users.some((u) => u.id === node.person) && (
                  <option value={node.person}>User no longer available</option>
                )}
                {users.map((user) => (
                  <option key={user.id} value={user.id}>
                    {user.displayName} ({user.userPrincipalName})
                  </option>
                ))}
              </Select>
            </Field>
            <Button
              onClick={() =>
                change({
                  nodes: chart.nodes.filter((n) => n.id !== node.id),
                  edges: chart.edges.filter((e) => e.from !== node.id && e.to !== node.id),
                })
              }
            >
              Remove box
            </Button>
          </div>
        ))}
        <Button
          onClick={() =>
            change({
              ...chart,
              nodes: [...chart.nodes, { id: crypto.randomUUID(), label: '', department: '', person: '' }],
            })
          }
        >
          Add box
        </Button>
        <Title3>Connections</Title3>
        {chart.edges.map((edge, i) => (
          <div key={`${edge.from}-${edge.to}-${i}`}>
            {
              nodeLabel(
                chart.nodes.find((n) => n.id === edge.from) ?? {
                  id: '',
                  label: 'Missing box',
                  department: '',
                  person: '',
                },
              )[0]
            }{' '}
            {edge.both ? '↔' : '→'}{' '}
            {
              nodeLabel(
                chart.nodes.find((n) => n.id === edge.to) ?? {
                  id: '',
                  label: 'Missing box',
                  department: '',
                  person: '',
                },
              )[0]
            }{' '}
            <Button onClick={() => change({ ...chart, edges: chart.edges.filter((_, j) => i !== j) })}>Remove</Button>
          </div>
        ))}
        <div className="form-row">
          <Field label="From">
            <Select value={from} onChange={(_, d) => setFrom(d.value)}>
              <option value="">Select box</option>
              {chart.nodes.map((n, i) => (
                <option key={n.id} value={n.id}>
                  {i + 1}: {nodeLabel(n)[0]}
                </option>
              ))}
            </Select>
          </Field>
          <Field label="To">
            <Select value={to} onChange={(_, d) => setTo(d.value)}>
              <option value="">Select box</option>
              {chart.nodes.map((n, i) => (
                <option key={n.id} value={n.id}>
                  {i + 1}: {nodeLabel(n)[0]}
                </option>
              ))}
            </Select>
          </Field>
          <Field label="Connection">
            <Select value={both ? 'both' : 'one'} onChange={(_, d) => setBoth(d.value === 'both')}>
              <option value="one">One-way →</option>
              <option value="both">Two-way ↔</option>
            </Select>
          </Field>
        </div>
        <Button
          disabled={
            !from ||
            !to ||
            from === to ||
            !chart.nodes.some((n) => n.id === from) ||
            !chart.nodes.some((n) => n.id === to) ||
            chart.edges.some((e) => e.from === from && e.to === to)
          }
          onClick={() => change({ ...chart, edges: [...chart.edges, { from, to, both }] })}
        >
          Add connection
        </Button>
        <Button
          appearance="primary"
          disabled={saved}
          onClick={() => {
            saveChart(chart);
            setSaved(true);
          }}
        >
          Save chart
        </Button>
        <Field label="Generated Mermaid chart" hint="Copy this into a Mermaid renderer, or download it as a .mmd file.">
          <Textarea value={mermaid} readOnly rows={12} />
        </Field>
        <Button onClick={() => download('organisation-chart.mmd', mermaid, 'text/plain;charset=utf-8')}>
          Download Mermaid
        </Button>
      </div>
    </section>
  );
}
