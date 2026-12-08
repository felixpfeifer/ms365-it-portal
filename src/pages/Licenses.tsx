import { useState } from 'react';
import { Badge, Button, ProgressBar, Text } from '@fluentui/react-components';
import { ArrowClockwise20Regular } from '@fluentui/react-icons';
import { listSkus, type Sku } from '../api/graph';
import { useAsync } from '../hooks';
import { DataTable } from '../components/DataTable';
import { ErrorBar, PageHeader } from '../components/Page';

export default function Licenses() {
  const { data, error, loading, reload } = useAsync(listSkus);
  const [open, setOpen] = useState<Sku | null>(null);

  return (
    <>
      <PageHeader
        title="Licenses"
        subtitle="Subscribed SKUs – assign licenses per user on the Users page"
        actions={
          <Button icon={<ArrowClockwise20Regular />} onClick={reload} disabled={loading}>
            Refresh
          </Button>
        }
      />
      <ErrorBar error={error} />
      <DataTable
        rows={data}
        getId={(s) => s.skuId}
        loading={loading}
        onRowClick={setOpen}
        exportName="licenses"
        columns={[
          { key: 'skuPartNumber', label: 'SKU' },
          { key: 'capabilityStatus', label: 'Status' },
          { key: 'enabled', label: 'Purchased', value: (s) => s.prepaidUnits.enabled },
          { key: 'consumedUnits', label: 'Assigned' },
          { key: 'free', label: 'Available', value: (s) => s.prepaidUnits.enabled - s.consumedUnits },
          {
            key: 'usage',
            label: 'Usage',
            value: (s) => (s.prepaidUnits.enabled ? s.consumedUnits / s.prepaidUnits.enabled : 0),
            render: (s) =>
              s.prepaidUnits.enabled ? (
                <ProgressBar
                  style={{ minWidth: 120 }}
                  value={Math.min(1, s.consumedUnits / s.prepaidUnits.enabled)}
                  color={s.consumedUnits >= s.prepaidUnits.enabled ? 'error' : 'brand'}
                />
              ) : null,
          },
          { key: 'plans', label: 'Service plans', value: (s) => s.servicePlans.length },
        ]}
      />
      {open && (
        <div className="card" style={{ marginTop: 16 }}>
          <h3>{open.skuPartNumber} – service plans</h3>
          <div className="chips">
            {open.servicePlans.map((p) => (
              <Badge
                key={p.servicePlanId}
                appearance="outline"
                color={p.provisioningStatus === 'Success' ? 'brand' : 'subtle'}
              >
                {p.servicePlanName}
              </Badge>
            ))}
          </div>
          <Text size={200} className="muted">
            Plans containing EXCHANGE provision a mailbox when assigned.
          </Text>
        </div>
      )}
    </>
  );
}
