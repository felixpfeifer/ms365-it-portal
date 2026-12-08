import { Badge, Button } from '@fluentui/react-components';
import { ArrowClockwise20Regular } from '@fluentui/react-icons';
import { graphAll } from '../api/graph';
import { useAsync } from '../hooks';
import { DataTable } from '../components/DataTable';
import { ErrorBar, PageHeader } from '../components/Page';
import { fmtDate } from '../utils/format';

export default function Devices() {
  const { data, error, loading, reload } = useAsync(() =>
    graphAll<any>(
      '/devices?$select=id,displayName,operatingSystem,operatingSystemVersion,trustType,isCompliant,isManaged,accountEnabled,approximateLastSignInDateTime,registrationDateTime,manufacturer,model&$top=999',
    ),
  );

  return (
    <>
      <PageHeader
        title="Devices"
        subtitle="Devices registered or joined in Entra ID"
        actions={
          <Button icon={<ArrowClockwise20Regular />} onClick={reload} disabled={loading}>
            Refresh
          </Button>
        }
      />
      <ErrorBar error={error} />
      <DataTable
        rows={data}
        getId={(d) => d.id}
        loading={loading}
        exportName="devices"
        columns={[
          { key: 'displayName', label: 'Name' },
          { key: 'operatingSystem', label: 'OS' },
          { key: 'operatingSystemVersion', label: 'Version' },
          { key: 'manufacturer', label: 'Manufacturer' },
          { key: 'model', label: 'Model' },
          {
            key: 'trustType',
            label: 'Join type',
            value: (d) =>
              (({ AzureAd: 'Entra joined', ServerAd: 'Hybrid joined', Workplace: 'Registered' }) as any)[d.trustType] ??
              d.trustType,
          },
          {
            key: 'isCompliant',
            label: 'Compliant',
            render: (d) =>
              d.isCompliant == null ? (
                ''
              ) : d.isCompliant ? (
                <Badge color="success">Yes</Badge>
              ) : (
                <Badge color="danger">No</Badge>
              ),
          },
          {
            key: 'isManaged',
            label: 'Managed',
            value: (d) => (d.isManaged ? 'Yes' : d.isManaged === false ? 'No' : ''),
          },
          { key: 'accountEnabled', label: 'Enabled', value: (d) => (d.accountEnabled ? 'Yes' : 'No') },
          {
            key: 'approximateLastSignInDateTime',
            label: 'Last sign-in',
            render: (d) => fmtDate(d.approximateLastSignInDateTime),
          },
        ]}
      />
    </>
  );
}
