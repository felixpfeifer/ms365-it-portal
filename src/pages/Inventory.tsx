import { useMemo, useState } from 'react';
import { Badge, Button, Checkbox, ProgressBar, Spinner, Text, Title3 } from '@fluentui/react-components';
import {
  ArrowDownload20Regular,
  Play20Regular,
  Eye20Regular,
  CheckmarkCircle20Filled,
  ErrorCircle20Filled,
} from '@fluentui/react-icons';
import { INVENTORY_STEPS, runInventory, type StepResult } from '../api/inventory';
import { DataTable, type Column } from '../components/DataTable';
import { PageHeader } from '../components/Page';
import { downloadCsv, downloadJson } from '../utils/format';

// Kept outside the component so results survive navigation.
let cache: Record<string, StepResult> = {};
let cacheTime: string | null = null;

const SOURCES = ['Entra ID', 'Exchange Online', 'Reports'] as const;

function flatten(row: any): Record<string, unknown> {
  if (row === null || typeof row !== 'object') return { value: row };
  return Object.fromEntries(
    Object.entries(row)
      .filter(([k]) => !k.startsWith('@odata'))
      .map(([k, v]) => [
        k,
        Array.isArray(v) ? v.map((x) => (typeof x === 'object' ? JSON.stringify(x) : x)).join('; ') : v,
      ]),
  );
}

export default function Inventory() {
  const [results, setResults] = useState<Record<string, StepResult>>(cache);
  const [enabled, setEnabled] = useState<Set<string>>(new Set(INVENTORY_STEPS.map((s) => s.key)));
  const [running, setRunning] = useState(false);
  const [view, setView] = useState<string | null>(null);

  const start = async () => {
    setRunning(true);
    cache = { ...cache };
    await runInventory([...enabled], (key, r) => {
      cache = { ...cache, [key]: r };
      setResults(cache);
    });
    cacheTime = new Date().toISOString();
    setRunning(false);
  };

  const done = Object.values(results).filter((r) => r.status === 'done' || r.status === 'error').length;
  const total = Object.keys(results).length;

  const exportAll = () =>
    downloadJson(`tenant-inventory-${new Date().toISOString().slice(0, 10)}`, {
      generated: cacheTime,
      ...Object.fromEntries(
        Object.entries(results).map(([k, r]) => [k, r.status === 'done' ? r.data : { error: r.error }]),
      ),
    });

  const viewRows = useMemo(() => {
    if (!view) return [];
    const d = results[view]?.data;
    return (Array.isArray(d) ? d : [d]).map((r, i) => ({ ...flatten(r), __row: i }));
  }, [view, results]);

  const viewCols: Column<Record<string, unknown>>[] = useMemo(() => {
    const keys = new Set<string>();
    viewRows.slice(0, 50).forEach((r) => Object.keys(r).forEach((k) => k !== '__row' && keys.add(k)));
    return [...keys].slice(0, 12).map((k) => ({
      key: k,
      label: k,
      value: (r) => {
        const v = r[k];
        return typeof v === 'object' && v !== null ? JSON.stringify(v) : (v as any);
      },
    }));
  }, [viewRows]);

  return (
    <>
      <PageHeader
        title="Tenant inventory"
        subtitle={
          cacheTime
            ? `Last run ${new Date(cacheTime).toLocaleString()}`
            : 'Collect everything readable from Entra ID, Exchange Online and usage reports'
        }
        actions={
          <>
            <Button icon={<ArrowDownload20Regular />} disabled={!total || running} onClick={exportAll}>
              Export JSON
            </Button>
            <Button
              appearance="primary"
              icon={running ? <Spinner size="tiny" /> : <Play20Regular />}
              disabled={running || !enabled.size}
              onClick={start}
            >
              {running ? 'Collecting…' : 'Run inventory'}
            </Button>
          </>
        }
      />
      {running && <ProgressBar value={total ? done / total : 0} style={{ marginBottom: 16 }} />}
      <div className="grid grid-2" style={{ gridTemplateColumns: 'repeat(auto-fit, minmax(340px, 1fr))' }}>
        {SOURCES.map((src) => (
          <div className="card" key={src}>
            <h3>{src}</h3>
            {INVENTORY_STEPS.filter((s) => s.source === src).map((s) => {
              const r = results[s.key];
              return (
                <div className="step" key={s.key}>
                  <Checkbox
                    checked={enabled.has(s.key)}
                    disabled={running}
                    onChange={(_, d) => {
                      const n = new Set(enabled);
                      d.checked ? n.add(s.key) : n.delete(s.key);
                      setEnabled(n);
                    }}
                  />
                  <Text style={{ flex: 1 }}>{s.label}</Text>
                  {r?.status === 'running' && <Spinner size="extra-tiny" />}
                  {r?.status === 'pending' && <Badge appearance="outline">queued</Badge>}
                  {r?.status === 'done' && (
                    <>
                      <CheckmarkCircle20Filled color="var(--colorPaletteGreenForeground1)" />
                      <Badge appearance="tint">{r.count}</Badge>
                      <Button size="small" appearance="subtle" icon={<Eye20Regular />} onClick={() => setView(s.key)} />
                    </>
                  )}
                  {r?.status === 'error' && (
                    <span title={r.error}>
                      <ErrorCircle20Filled color="var(--colorPaletteRedForeground1)" />
                    </span>
                  )}
                </div>
              );
            })}
          </div>
        ))}
      </div>
      {Object.entries(results).some(([, r]) => r.status === 'error') && (
        <div className="card" style={{ marginTop: 16 }}>
          <h3>Errors</h3>
          {Object.entries(results)
            .filter(([, r]) => r.status === 'error')
            .map(([k, r]) => (
              <div key={k}>
                <Text weight="semibold">{INVENTORY_STEPS.find((s) => s.key === k)?.label}: </Text>
                <Text>{r.error}</Text>
              </div>
            ))}
        </div>
      )}
      {view && (
        <div style={{ marginTop: 24 }}>
          <div className="page-header">
            <Title3>{INVENTORY_STEPS.find((s) => s.key === view)?.label}</Title3>
            <div className="page-actions">
              <Button
                icon={<ArrowDownload20Regular />}
                onClick={() =>
                  downloadCsv(
                    view,
                    viewRows.map(({ __row, ...r }) => r),
                  )
                }
              >
                Full CSV
              </Button>
              <Button icon={<ArrowDownload20Regular />} onClick={() => downloadJson(view, results[view]?.data)}>
                JSON
              </Button>
              <Button onClick={() => setView(null)}>Close</Button>
            </div>
          </div>
          <DataTable rows={viewRows} columns={viewCols} getId={(r) => String(r.__row)} exportName={view} />
        </div>
      )}
    </>
  );
}
