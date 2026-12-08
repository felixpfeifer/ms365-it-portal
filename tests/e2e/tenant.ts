/** A small fictional tenant that the browser tests serve instead of Microsoft Graph and Exchange Online. */

const SKU_E3 = '05e9a617-0261-4cee-bb44-138d3ef5d965';
const SKU_A1 = '94763226-9b3c-4e75-a931-5c89701abe66';

export const account = { username: 'admin@example.org', tenantId: '11111111-2222-3333-4444-555555555555' };

export const organization = {
  id: account.tenantId,
  displayName: 'Example Student Union',
  createdDateTime: '2021-03-01T09:00:00Z',
  countryLetterCode: 'DE',
  verifiedDomains: [
    { name: 'example.org', isDefault: true },
    { name: 'example.onmicrosoft.com', isDefault: false },
  ],
};

const user = (id: string, displayName: string, upn: string, extra: Record<string, unknown> = {}) => ({
  id,
  displayName,
  userPrincipalName: `${upn}@example.org`,
  mail: `${upn}@example.org`,
  otherMails: [],
  givenName: displayName.split(' ')[0],
  surname: displayName.split(' ').slice(1).join(' '),
  jobTitle: null,
  department: null,
  accountEnabled: true,
  userType: 'Member',
  createdDateTime: '2024-10-01T08:00:00Z',
  assignedLicenses: [{ skuId: SKU_A1, disabledPlans: [] }],
  onPremisesExtensionAttributes: {},
  manager: null,
  ...extra,
});

export const users = [
  user('u-admin', 'Alex Admin', 'admin', { department: 'IT', jobTitle: 'Leitung' }),
  user('u-mia', 'Mia Schneider', 'mia.schneider', { department: 'IT', jobTitle: 'Mitglied' }),
  user('u-jonas', 'Jonas Weber', 'jonas.weber', { department: 'Finanzen', jobTitle: 'Leitung' }),
  user('u-lea', 'Lea Fischer', 'lea.fischer', { department: 'Finanzen, Kultur', jobTitle: 'Mitglied, Leitung' }),
  user('u-old', 'Former Member', 'former.member', { accountEnabled: false, assignedLicenses: [] }),
  user('u-guest', 'Gast Partner', 'gast_partner.de#EXT#', { userType: 'Guest', assignedLicenses: [] }),
];

export const groups = [
  {
    id: 'g-all',
    displayName: 'Alle Benutzer',
    description: 'Everyone',
    mail: 'alle@example.org',
    mailEnabled: true,
    securityEnabled: false,
    groupTypes: ['Unified'],
    membershipRule: null,
    createdDateTime: '2021-03-01T09:00:00Z',
    visibility: 'Private',
  },
  {
    id: 'g-it',
    displayName: 'IT Admins',
    description: null,
    mail: null,
    mailEnabled: false,
    securityEnabled: true,
    groupTypes: [],
    membershipRule: null,
    createdDateTime: '2022-05-10T09:00:00Z',
    visibility: null,
  },
];

export const skus = [
  {
    skuId: SKU_E3,
    skuPartNumber: 'ENTERPRISEPACK',
    consumedUnits: 5,
    capabilityStatus: 'Enabled',
    prepaidUnits: { enabled: 5, suspended: 0, warning: 0 },
    servicePlans: [
      { servicePlanId: 'p-exo', servicePlanName: 'EXCHANGE_S_ENTERPRISE', provisioningStatus: 'Success' },
      { servicePlanId: 'p-teams', servicePlanName: 'TEAMS1', provisioningStatus: 'Success' },
    ],
  },
  {
    skuId: SKU_A1,
    skuPartNumber: 'STANDARDWOFFPACK_STUDENT',
    consumedUnits: 4,
    capabilityStatus: 'Enabled',
    prepaidUnits: { enabled: 500, suspended: 0, warning: 0 },
    servicePlans: [
      { servicePlanId: 'p-exo-a1', servicePlanName: 'EXCHANGE_S_STANDARD', provisioningStatus: 'Success' },
    ],
  },
];

export const devices = [
  {
    id: 'd-1',
    displayName: 'IT-LAPTOP-01',
    operatingSystem: 'Windows',
    operatingSystemVersion: '10.0.26100',
    trustType: 'AzureAd',
    isCompliant: true,
    isManaged: true,
    accountEnabled: true,
    approximateLastSignInDateTime: '2026-10-30T12:00:00Z',
    manufacturer: 'Lenovo',
    model: 'ThinkPad T14',
  },
  {
    id: 'd-2',
    displayName: 'Mia-iPhone',
    operatingSystem: 'iOS',
    operatingSystemVersion: '19.1',
    trustType: 'Workplace',
    isCompliant: false,
    isManaged: false,
    accountEnabled: true,
    approximateLastSignInDateTime: '2026-11-01T08:30:00Z',
    manufacturer: 'Apple',
    model: 'iPhone',
  },
];

export const domains = [
  { id: 'example.org', isVerified: true, isDefault: true },
  { id: 'example.onmicrosoft.com', isVerified: true, isDefault: false },
];

export const directoryRoles = [{ displayName: 'User Administrator' }, { displayName: 'Exchange Administrator' }];

export const mailboxes = [
  {
    Guid: 'mb-shared',
    DisplayName: 'IT Shared',
    Alias: 'it',
    PrimarySmtpAddress: 'it@example.org',
    UserPrincipalName: 'it@example.org',
    RecipientTypeDetails: 'SharedMailbox',
    EmailAddresses: ['SMTP:it@example.org'],
  },
  {
    Guid: 'mb-mia',
    ExternalDirectoryObjectId: 'u-mia',
    DisplayName: 'Mia Schneider',
    Alias: 'mia.schneider',
    PrimarySmtpAddress: 'mia.schneider@example.org',
    UserPrincipalName: 'mia.schneider@example.org',
    RecipientTypeDetails: 'UserMailbox',
    EmailAddresses: ['SMTP:mia.schneider@example.org'],
  },
];
