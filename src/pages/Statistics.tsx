import type { ReactNode } from 'react';
import { Button, Spinner, Text } from '@fluentui/react-components';
import { ArrowClockwise20Regular } from '@fluentui/react-icons';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Cell,
  Legend,
  Line,
  LineChart,
  Pie,
  PieChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import { listSkus, listUsersWithSignIn, report, userDepartments } from '../api/graph';
import { useAsync } from '../hooks';
import { ErrorBar, PageHeader } from '../components/Page';
import { formatBytes } from '../utils/format';

export const PALETTE = [
  '#0f6cbd',
  '#13a10e',
  '#ca5010',
  '#8764b8',
  '#c239b3',
  '#00b7c3',
  '#ffb900',
  '#d13438',
  '#498205',
  '#038387',
];
const DAY = 86400000;

function Chart({ title, children, empty }: { title: string; children: ReactNode; empty?: boolean }) {
  return (
    <div className="card">
      <h3>{title}</h3>
      {empty ? (
        <Text italic className="muted">
          No data available
        </Text>
      ) : (
        <div style={{ height: 280 }}>
          <ResponsiveContainer>{children as any}</ResponsiveContainer>
        </div>
      )}
    </div>
  );
}

export default function Statistics() {
  const { data, error, loading, reload } = useAsync(async () => {
    const [users, skus, mailUsage, emailCounts, services] = await Promise.all([
      listUsersWithSignIn(),
      listSkus(),
      report<any>('getMailboxUsageDetail').catch(() => []),
      report<any>('getEmailActivityCounts').catch(() => []),
      report<any>('getOffice365ServicesUserCounts').catch(() => []),
    ]);

    const deptMap = new Map<string, number>();
    users.forEach((u) => {
      const departments = userDepartments(u);
      (departments.length ? departments : ['(none)']).forEach((department) => {
        deptMap.set(department, (deptMap.get(department) ?? 0) + 1);
      });
    });
    const departments = [...deptMap.entries()]
      .map(([name, count]) => ({ name, count }))
      .sort((a, b) => b.count - a.count)
      .slice(0, 20);

    const members = users.filter((u) => u.userType !== 'Guest');
    const accountState = [
      { name: 'Enabled members', value: members.filter((u) => u.accountEnabled).length },
      { name: 'Disabled members', value: members.filter((u) => !u.accountEnabled).length },
      { name: 'Guests', value: users.length - members.length },
    ];

    const months = new Map<string, number>();
    const now = new Date();
    for (let i = 23; i >= 0; i--) {
      const d = new Date(now.getFullYear(), now.getMonth() - i, 1);
      months.set(d.toISOString().slice(0, 7), 0);
    }
    users.forEach((u) => {
      const m = u.createdDateTime?.slice(0, 7);
      if (m && months.has(m)) months.set(m, months.get(m)! + 1);
    });
    const growth = [...months.entries()].map(([month, created]) => ({ month, created }));

    const hasSignIn = users.some((u) => u.signInActivity !== undefined);
    const buckets = { '< 30 days': 0, '30–90 days': 0, '> 90 days': 0, Never: 0 };
    users.forEach((u) => {
      const t = u.signInActivity?.lastSignInDateTime;
      if (!t) return buckets.Never++;
      const age = (Date.now() - new Date(t).getTime()) / DAY;
      if (age < 30) buckets['< 30 days']++;
      else if (age < 90) buckets['30–90 days']++;
      else buckets['> 90 days']++;
    });
    const signIns = hasSignIn ? Object.entries(buckets).map(([name, value]) => ({ name, value })) : [];

    const licenses = skus
      .filter((s) => s.prepaidUnits.enabled > 0)
      .map((s) => ({
        name: s.skuPartNumber,
        assigned: s.consumedUnits,
        free: Math.max(0, s.prepaidUnits.enabled - s.consumedUnits),
      }));

    const topMailboxes = mailUsage
      .map((m: any) => ({ name: m.displayName, size: Number(m.storageUsedInBytes ?? 0) }))
      .sort((a: any, b: any) => b.size - a.size)
      .slice(0, 10);
    const totalStorage = mailUsage.reduce((s: number, m: any) => s + Number(m.storageUsedInBytes ?? 0), 0);

    const email = emailCounts
      .map((e: any) => ({
        date: String(e.reportDate ?? e.ReportDate ?? e['Report Date'] ?? ''),
        send: e.send ?? e.Send ?? 0,
        receive: e.receive ?? e.Receive ?? 0,
        read: e.read ?? e.Read ?? 0,
      }))
      .filter((e: any) => e.date)
      .sort((a: any, b: any) => a.date.localeCompare(b.date));

    const svc = services[0] ?? {};
    const serviceUsage = Object.keys(svc)
      .filter((k) => k.endsWith('Active'))
      .map((k) => ({
        name: k.replace(/Active$/, ''),
        active: svc[k],
        inactive: svc[k.replace(/Active$/, 'Inactive')] ?? 0,
      }));

    return {
      departments,
      accountState,
      growth,
      signIns,
      licenses,
      topMailboxes,
      totalStorage,
      mailboxCount: mailUsage.length,
      email,
      serviceUsage,
    };
  });

  return (
    <>
      <PageHeader
        title="Statistics"
        subtitle={
          data ? `${data.mailboxCount} mailboxes · ${formatBytes(data.totalStorage)} total mailbox storage` : undefined
        }
        actions={
          <Button icon={<ArrowClockwise20Regular />} onClick={reload} disabled={loading}>
            Refresh
          </Button>
        }
      />
      <ErrorBar error={error} />
      {loading && !data && <Spinner label="Crunching numbers…" />}
      {data && (
        <div className="grid grid-2">
          <Chart title="Users by department (top 20)" empty={!data.departments.length}>
            <BarChart data={data.departments} layout="vertical" margin={{ left: 40 }}>
              <CartesianGrid strokeDasharray="3 3" opacity={0.3} />
              <XAxis type="number" allowDecimals={false} />
              <YAxis type="category" dataKey="name" width={140} tick={{ fontSize: 11 }} />
              <Tooltip />
              <Bar dataKey="count" fill={PALETTE[0]} radius={[0, 4, 4, 0]} />
            </BarChart>
          </Chart>
          <Chart title="Accounts">
            <PieChart>
              <Pie data={data.accountState} dataKey="value" nameKey="name" innerRadius={60} outerRadius={100} label>
                {data.accountState.map((_, i) => (
                  <Cell key={i} fill={[PALETTE[1], PALETTE[7], PALETTE[3]][i]} />
                ))}
              </Pie>
              <Tooltip />
              <Legend />
            </PieChart>
          </Chart>
          <Chart title="New accounts per month (24 months)">
            <BarChart data={data.growth}>
              <CartesianGrid strokeDasharray="3 3" opacity={0.3} />
              <XAxis dataKey="month" tick={{ fontSize: 11 }} />
              <YAxis allowDecimals={false} />
              <Tooltip />
              <Bar dataKey="created" fill={PALETTE[5]} radius={[4, 4, 0, 0]} />
            </BarChart>
          </Chart>
          <Chart title="Last sign-in (requires Entra ID P1)" empty={!data.signIns.length}>
            <PieChart>
              <Pie data={data.signIns} dataKey="value" nameKey="name" outerRadius={100} label>
                {data.signIns.map((_, i) => (
                  <Cell key={i} fill={[PALETTE[1], PALETTE[6], PALETTE[2], PALETTE[7]][i]} />
                ))}
              </Pie>
              <Tooltip />
              <Legend />
            </PieChart>
          </Chart>
          <Chart title="License usage" empty={!data.licenses.length}>
            <BarChart data={data.licenses}>
              <CartesianGrid strokeDasharray="3 3" opacity={0.3} />
              <XAxis dataKey="name" tick={{ fontSize: 10 }} interval={0} angle={-20} textAnchor="end" height={60} />
              <YAxis allowDecimals={false} />
              <Tooltip />
              <Legend />
              <Bar dataKey="assigned" stackId="a" fill={PALETTE[0]} />
              <Bar dataKey="free" stackId="a" fill={PALETTE[1]} />
            </BarChart>
          </Chart>
          <Chart title="Largest mailboxes" empty={!data.topMailboxes.length}>
            <BarChart data={data.topMailboxes} layout="vertical" margin={{ left: 40 }}>
              <CartesianGrid strokeDasharray="3 3" opacity={0.3} />
              <XAxis type="number" tickFormatter={(v) => formatBytes(v)} />
              <YAxis type="category" dataKey="name" width={140} tick={{ fontSize: 11 }} />
              <Tooltip formatter={(v) => formatBytes(Number(v))} />
              <Bar dataKey="size" fill={PALETTE[3]} radius={[0, 4, 4, 0]} />
            </BarChart>
          </Chart>
          <Chart title="Email activity (30 days)" empty={!data.email.length}>
            <LineChart data={data.email}>
              <CartesianGrid strokeDasharray="3 3" opacity={0.3} />
              <XAxis dataKey="date" tick={{ fontSize: 11 }} />
              <YAxis />
              <Tooltip />
              <Legend />
              <Line type="monotone" dataKey="send" stroke={PALETTE[0]} dot={false} />
              <Line type="monotone" dataKey="receive" stroke={PALETTE[1]} dot={false} />
              <Line type="monotone" dataKey="read" stroke={PALETTE[2]} dot={false} />
            </LineChart>
          </Chart>
          <Chart title="Active users per service (30 days)" empty={!data.serviceUsage.length}>
            <BarChart data={data.serviceUsage}>
              <CartesianGrid strokeDasharray="3 3" opacity={0.3} />
              <XAxis dataKey="name" tick={{ fontSize: 11 }} />
              <YAxis allowDecimals={false} />
              <Tooltip />
              <Legend />
              <Bar dataKey="active" stackId="s" fill={PALETTE[1]} />
              <Bar dataKey="inactive" stackId="s" fill={PALETTE[7]} />
            </BarChart>
          </Chart>
        </div>
      )}
    </>
  );
}
