import { useState } from 'react';
import { Badge, Button, Field, Input, Select, Spinner, Text, Textarea } from '@fluentui/react-components';
import { Play20Regular, Copy20Regular, ArrowDownload20Regular } from '@fluentui/react-icons';
import { graph, GraphError, type GraphVersion } from '../api/graph';
import { PageHeader } from '../components/Page';
import { downloadJson, errMsg } from '../utils/format';

const SAMPLES = [
  '/me',
  '/organization',
  '/users?$top=10&$select=displayName,userPrincipalName,department',
  '/users?$filter=accountEnabled eq false&$select=displayName,userPrincipalName',
  '/groups?$top=10',
  '/subscribedSkus',
  '/domains',
  '/directoryRoles?$expand=members',
  '/identity/conditionalAccess/policies',
  '/auditLogs/directoryAudits?$top=20',
  '/auditLogs/signIns?$top=20',
  '/devices?$top=10',
];

type Method = 'GET' | 'POST' | 'PATCH' | 'DELETE';

export default function Explorer() {
  const [method, setMethod] = useState<Method>('GET');
  const [version, setVersion] = useState<GraphVersion>('v1.0');
  const [path, setPath] = useState('/me');
  const [body, setBody] = useState('');
  const [busy, setBusy] = useState(false);
  const [result, setResult] = useState<{ ok: boolean; status: string; ms: number; data: unknown } | null>(null);

  const run = async () => {
    if (method !== 'GET' && !confirm(`Send ${method} ${path}? This changes data in your tenant.`)) return;
    setBusy(true);
    const t = performance.now();
    try {
      const parsed = body.trim() && method !== 'GET' && method !== 'DELETE' ? JSON.parse(body) : undefined;
      const data = await graph(path, {
        method,
        version,
        body: parsed,
        headers: /\$count|\$search|\$filter/.test(path) ? { ConsistencyLevel: 'eventual' } : undefined,
      });
      setResult({ ok: true, status: 'OK', ms: performance.now() - t, data });
    } catch (e) {
      setResult({
        ok: false,
        status: e instanceof GraphError ? String(e.status) : 'Error',
        ms: performance.now() - t,
        data: { error: errMsg(e) },
      });
    } finally {
      setBusy(false);
    }
  };

  const json = result ? JSON.stringify(result.data, null, 2) : '';

  return (
    <>
      <PageHeader title="Graph explorer" subtitle="Run any Microsoft Graph request with your signed-in account" />
      <div className="card form">
        <div style={{ display: 'flex', gap: 8 }}>
          <Select value={method} onChange={(_, d) => setMethod(d.value as Method)} style={{ width: 110 }}>
            {['GET', 'POST', 'PATCH', 'DELETE'].map((m) => (
              <option key={m}>{m}</option>
            ))}
          </Select>
          <Select value={version} onChange={(_, d) => setVersion(d.value as GraphVersion)} style={{ width: 100 }}>
            <option>v1.0</option>
            <option>beta</option>
          </Select>
          <Input
            style={{ flex: 1, fontFamily: 'monospace' }}
            value={path}
            onChange={(_, d) => setPath(d.value)}
            onKeyDown={(e) => e.key === 'Enter' && run()}
            contentBefore={
              <Text size={200} className="muted">
                graph.microsoft.com/{version}
              </Text>
            }
          />
          <Button
            appearance="primary"
            icon={busy ? <Spinner size="tiny" /> : <Play20Regular />}
            disabled={busy}
            onClick={run}
          >
            Run
          </Button>
        </div>
        <div className="chips">
          {SAMPLES.map((s) => (
            <Badge
              key={s}
              appearance="outline"
              style={{ cursor: 'pointer' }}
              onClick={() => {
                setMethod('GET');
                setPath(s);
              }}
            >
              {s}
            </Badge>
          ))}
        </div>
        {method !== 'GET' && method !== 'DELETE' && (
          <Field label="Request body (JSON)">
            <Textarea value={body} onChange={(_, d) => setBody(d.value)} rows={6} style={{ fontFamily: 'monospace' }} />
          </Field>
        )}
      </div>
      {result && (
        <div className="card" style={{ marginTop: 16 }}>
          <div style={{ display: 'flex', gap: 8, alignItems: 'center', marginBottom: 8 }}>
            <Badge color={result.ok ? 'success' : 'danger'}>{result.status}</Badge>
            <Text size={200} className="muted">
              {Math.round(result.ms)} ms
            </Text>
            <div className="spacer" />
            <Button size="small" icon={<Copy20Regular />} onClick={() => navigator.clipboard.writeText(json)}>
              Copy
            </Button>
            <Button
              size="small"
              icon={<ArrowDownload20Regular />}
              onClick={() => downloadJson('graph-response', result.data)}
            >
              Download
            </Button>
          </div>
          <pre className="json">{json}</pre>
        </div>
      )}
    </>
  );
}
