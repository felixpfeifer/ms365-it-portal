import { graph, graphAll, listUsersWithSignIn, report, USER_SELECT } from './graph';
import { exo } from './exchange';

export interface InventoryStep {
  key: string;
  label: string;
  source: 'Entra ID' | 'Exchange Online' | 'Reports';
  run: () => Promise<unknown>;
}

const all =
  (path: string, version: 'v1.0' | 'beta' = 'v1.0') =>
  () =>
    graphAll(path, { version });

export const INVENTORY_STEPS: InventoryStep[] = [
  { key: 'organization', label: 'Organization', source: 'Entra ID', run: all('/organization') },
  { key: 'domains', label: 'Domains', source: 'Entra ID', run: all('/domains') },
  { key: 'users', label: 'Users', source: 'Entra ID', run: listUsersWithSignIn },
  {
    key: 'guests',
    label: 'Guest users',
    source: 'Entra ID',
    run: () =>
      graphAll(`/users?$filter=userType eq 'Guest'&$select=${USER_SELECT}&$count=true&$top=999`, {
        headers: { ConsistencyLevel: 'eventual' },
      }),
  },
  {
    key: 'deletedUsers',
    label: 'Deleted users',
    source: 'Entra ID',
    run: all('/directory/deletedItems/microsoft.graph.user'),
  },
  { key: 'groups', label: 'Groups', source: 'Entra ID', run: all('/groups?$top=999') },
  { key: 'devices', label: 'Devices', source: 'Entra ID', run: all('/devices?$top=999') },
  { key: 'applications', label: 'App registrations', source: 'Entra ID', run: all('/applications?$top=999') },
  { key: 'servicePrincipals', label: 'Enterprise apps', source: 'Entra ID', run: all('/servicePrincipals?$top=999') },
  {
    key: 'directoryRoles',
    label: 'Admin roles & members',
    source: 'Entra ID',
    run: async () => {
      const roles = await graphAll<any>('/directoryRoles');
      return Promise.all(
        roles.map(async (r) => ({
          ...r,
          members: await graphAll(`/directoryRoles/${r.id}/members?$select=id,displayName,userPrincipalName`),
        })),
      );
    },
  },
  { key: 'subscribedSkus', label: 'Licenses (SKUs)', source: 'Entra ID', run: all('/subscribedSkus') },
  {
    key: 'administrativeUnits',
    label: 'Administrative units',
    source: 'Entra ID',
    run: all('/directory/administrativeUnits'),
  },
  {
    key: 'conditionalAccess',
    label: 'Conditional Access policies',
    source: 'Entra ID',
    run: all('/identity/conditionalAccess/policies'),
  },
  {
    key: 'authMethodsPolicy',
    label: 'Authentication methods policy',
    source: 'Entra ID',
    run: () => graph('/policies/authenticationMethodsPolicy'),
  },
  {
    key: 'securityDefaults',
    label: 'Security defaults',
    source: 'Entra ID',
    run: () => graph('/policies/identitySecurityDefaultsEnforcementPolicy'),
  },
  {
    key: 'mailboxes',
    label: 'Mailboxes',
    source: 'Exchange Online',
    run: () => exo('Get-Mailbox', { ResultSize: 'Unlimited' }),
  },
  {
    key: 'distributionGroups',
    label: 'Distribution groups',
    source: 'Exchange Online',
    run: () => exo('Get-DistributionGroup', { ResultSize: 'Unlimited' }),
  },
  {
    key: 'acceptedDomains',
    label: 'Accepted domains',
    source: 'Exchange Online',
    run: () => exo('Get-AcceptedDomain'),
  },
  { key: 'transportRules', label: 'Mail flow rules', source: 'Exchange Online', run: () => exo('Get-TransportRule') },
  {
    key: 'inboundConnectors',
    label: 'Inbound connectors',
    source: 'Exchange Online',
    run: () => exo('Get-InboundConnector'),
  },
  {
    key: 'outboundConnectors',
    label: 'Outbound connectors',
    source: 'Exchange Online',
    run: () => exo('Get-OutboundConnector'),
  },
  { key: 'remoteDomains', label: 'Remote domains', source: 'Exchange Online', run: () => exo('Get-RemoteDomain') },
  { key: 'mailboxUsage', label: 'Mailbox usage (30d)', source: 'Reports', run: () => report('getMailboxUsageDetail') },
  {
    key: 'emailActivity',
    label: 'Email activity (30d)',
    source: 'Reports',
    run: () => report('getEmailActivityUserDetail'),
  },
  {
    key: 'activeUsers',
    label: 'M365 active users (30d)',
    source: 'Reports',
    run: () => report('getOffice365ActiveUserDetail'),
  },
];

export interface StepResult {
  status: 'pending' | 'running' | 'done' | 'error';
  data?: unknown;
  error?: string;
  count?: number;
}

export async function runInventory(
  keys: string[],
  onUpdate: (key: string, r: StepResult) => void,
  concurrency = 4,
): Promise<void> {
  const queue = INVENTORY_STEPS.filter((s) => keys.includes(s.key));
  queue.forEach((s) => onUpdate(s.key, { status: 'pending' }));
  const worker = async () => {
    for (let step = queue.shift(); step; step = queue.shift()) {
      onUpdate(step.key, { status: 'running' });
      try {
        const data = await step.run();
        onUpdate(step.key, { status: 'done', data, count: Array.isArray(data) ? data.length : 1 });
      } catch (e) {
        onUpdate(step.key, { status: 'error', error: (e as Error).message });
      }
    }
  };
  await Promise.all(Array.from({ length: concurrency }, worker));
}
