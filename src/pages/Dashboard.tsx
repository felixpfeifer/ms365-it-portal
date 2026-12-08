import { Badge, Button, ProgressBar, Spinner, Text } from '@fluentui/react-components';
import {
  People24Regular,
  PersonAvailable24Regular,
  PersonProhibited24Regular,
  PeopleTeam24Regular,
  Laptop24Regular,
  AppGeneric24Regular,
  ArrowClockwise20Regular,
} from '@fluentui/react-icons';
import { useNavigate } from 'react-router-dom';
import { graph, graphAll, listSkus } from '../api/graph';
import { useAsync } from '../hooks';
import { ErrorBar, PageHeader, StatTile } from '../components/Page';
import { fmtDate } from '../utils/format';

const count = (path: string) =>
  graph<number>(`${path}/$count`, { headers: { ConsistencyLevel: 'eventual' } }).catch(() => NaN);

const countFiltered = (resource: string, filter: string) =>
  graph<number>(`/${resource}/$count?$filter=${encodeURIComponent(filter)}`, {
    headers: { ConsistencyLevel: 'eventual' },
  }).catch(() => NaN);

export default function Dashboard() {
  const nav = useNavigate();
  const { data, error, loading, reload } = useAsync(async () => {
    const [org, users, guests, disabled, groups, devices, apps, skus, roles] = await Promise.all([
      graph<{ value: any[] }>('/organization').then((r) => r.value[0]),
      count('/users'),
      countFiltered('users', "userType eq 'Guest'"),
      countFiltered('users', 'accountEnabled eq false'),
      count('/groups'),
      count('/devices'),
      count('/applications'),
      listSkus(),
      graphAll<any>('/me/memberOf/microsoft.graph.directoryRole?$select=displayName').catch(() => []),
    ]);
    return { org, users, guests, disabled, groups, devices, apps, skus, roles };
  });

  const n = (v?: number) => (v === undefined ? '…' : Number.isNaN(v) ? '–' : v.toLocaleString());

  return (
    <>
      <PageHeader
        title="Dashboard"
        subtitle={data?.org?.displayName}
        actions={
          <Button icon={<ArrowClockwise20Regular />} onClick={reload} disabled={loading}>
            Refresh
          </Button>
        }
      />
      <ErrorBar error={error} />
      {loading && !data && <Spinner label="Loading tenant overview…" />}
      {data && (
        <>
          <div className="grid grid-tiles">
            <StatTile icon={<People24Regular />} label="Users" value={n(data.users)} />
            <StatTile icon={<PersonAvailable24Regular />} label="Guests" value={n(data.guests)} />
            <StatTile icon={<PersonProhibited24Regular />} label="Disabled accounts" value={n(data.disabled)} />
            <StatTile icon={<PeopleTeam24Regular />} label="Groups" value={n(data.groups)} />
            <StatTile icon={<Laptop24Regular />} label="Devices" value={n(data.devices)} />
            <StatTile icon={<AppGeneric24Regular />} label="App registrations" value={n(data.apps)} />
          </div>
          <div className="grid grid-2">
            <div className="card">
              <h3>Tenant</h3>
              <table className="kv">
                <tbody>
                  <tr>
                    <td className="muted">Name</td>
                    <td>{data.org.displayName}</td>
                  </tr>
                  <tr>
                    <td className="muted">Tenant ID</td>
                    <td>{data.org.id}</td>
                  </tr>
                  <tr>
                    <td className="muted">Created</td>
                    <td>{fmtDate(data.org.createdDateTime)}</td>
                  </tr>
                  <tr>
                    <td className="muted">Country</td>
                    <td>{data.org.countryLetterCode}</td>
                  </tr>
                  <tr>
                    <td className="muted">Domains</td>
                    <td>
                      <div className="chips">
                        {data.org.verifiedDomains?.map((d: any) => (
                          <Badge key={d.name} appearance={d.isDefault ? 'filled' : 'outline'}>
                            {d.name}
                          </Badge>
                        ))}
                      </div>
                    </td>
                  </tr>
                  <tr>
                    <td className="muted">Your roles</td>
                    <td>
                      <div className="chips">
                        {data.roles.length ? (
                          data.roles.map((r: any) => (
                            <Badge key={r.displayName} color="informative">
                              {r.displayName}
                            </Badge>
                          ))
                        ) : (
                          <Text italic>No directory roles</Text>
                        )}
                      </div>
                    </td>
                  </tr>
                </tbody>
              </table>
            </div>
            <div className="card">
              <h3>
                License usage{' '}
                <Button size="small" appearance="transparent" onClick={() => nav('/licenses')}>
                  Manage
                </Button>
              </h3>
              {data.skus
                .filter((s) => s.prepaidUnits.enabled > 0)
                .map((s) => (
                  <div key={s.skuId} style={{ marginBottom: 10 }}>
                    <div style={{ display: 'flex', justifyContent: 'space-between' }}>
                      <Text size={200}>{s.skuPartNumber}</Text>
                      <Text size={200}>
                        {s.consumedUnits} / {s.prepaidUnits.enabled}
                      </Text>
                    </div>
                    <ProgressBar
                      value={s.consumedUnits / s.prepaidUnits.enabled}
                      color={s.consumedUnits >= s.prepaidUnits.enabled ? 'error' : 'brand'}
                    />
                  </div>
                ))}
            </div>
          </div>
        </>
      )}
    </>
  );
}
