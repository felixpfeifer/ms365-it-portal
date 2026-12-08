import { authHeaders, authMode, GRAPH_SCOPES } from '../auth/msal';

const BASE = 'https://graph.microsoft.com';

export type GraphVersion = 'v1.0' | 'beta';

export class GraphError extends Error {
  constructor(
    public status: number,
    message: string,
    public code?: string,
  ) {
    super(message);
  }
}

interface RequestOptions {
  method?: 'GET' | 'POST' | 'PATCH' | 'PUT' | 'DELETE';
  body?: unknown;
  version?: GraphVersion;
  headers?: Record<string, string>;
  scopes?: string[];
}

function buildUrl(path: string, version: GraphVersion): string {
  if (path.startsWith(`${BASE}/`)) return path;
  if (!path.startsWith('/')) path = `/${path}`;
  return `${BASE}/${version}${path}`;
}

export async function graph<T = any>(path: string, opts: RequestOptions = {}): Promise<T> {
  const auth = await authHeaders(opts.scopes ?? GRAPH_SCOPES);
  const url = buildUrl(path, opts.version ?? 'v1.0');
  if (!url.startsWith(`${BASE}/`)) throw new Error('Only Microsoft Graph URLs are allowed');
  const res = await fetch(authMode === 'azcli' ? url.replace(BASE, '/graph') : url, {
    method: opts.method ?? 'GET',
    headers: {
      ...auth,
      ...(opts.body !== undefined ? { 'Content-Type': 'application/json' } : {}),
      ...opts.headers,
    },
    body: opts.body !== undefined ? JSON.stringify(opts.body) : undefined,
  });
  if (res.status === 204) return undefined as T;
  const text = await res.text();
  const data = text ? safeJson(text) : undefined;
  if (!res.ok) {
    const err = (data as any)?.error;
    throw new GraphError(res.status, err?.message ?? `${res.status} ${res.statusText}`, err?.code);
  }
  return data as T;
}

function safeJson(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return text;
  }
}

/** Follows @odata.nextLink until all pages are loaded. */
export async function graphAll<T = any>(
  path: string,
  opts: Omit<RequestOptions, 'method' | 'body'> = {},
  max = 50000,
): Promise<T[]> {
  const out: T[] = [];
  let next: string | undefined = path;
  while (next && out.length < max) {
    const page: { value: T[]; '@odata.nextLink'?: string } = await graph(next, opts);
    out.push(...(page.value ?? []));
    next = page['@odata.nextLink'];
  }
  return out;
}

/** Runs up to 20 GET requests per JSON batch call. */
export async function graphBatchGet(paths: string[], version: GraphVersion = 'v1.0'): Promise<Record<string, any>> {
  const results: Record<string, any> = {};
  for (let i = 0; i < paths.length; i += 20) {
    const chunk = paths.slice(i, i + 20);
    const res = await graph<{ responses: { id: string; status: number; body: any }[] }>('/$batch', {
      method: 'POST',
      version,
      body: { requests: chunk.map((url, idx) => ({ id: String(i + idx), method: 'GET', url })) },
    });
    for (const r of res.responses) results[paths[Number(r.id)]] = r.status < 300 ? r.body : { error: r.body?.error };
  }
  return results;
}

// ---------- Domain types ----------

export interface User {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string | null;
  otherMails?: string[];
  givenName?: string | null;
  surname?: string | null;
  jobTitle?: string | null;
  department?: string | null;
  officeLocation?: string | null;
  companyName?: string | null;
  mobilePhone?: string | null;
  usageLocation?: string | null;
  accountEnabled?: boolean;
  userType?: string | null;
  createdDateTime?: string | null;
  assignedLicenses?: { skuId: string; disabledPlans: string[] }[];
  manager?: { id: string; displayName?: string } | null;
  signInActivity?: { lastSignInDateTime?: string | null } | null;
  /** extensionAttribute1 to extensionAttribute15; the portal keeps user tags in one of them. */
  onPremisesExtensionAttributes?: Record<string, string | null> | null;
}

export interface Group {
  id: string;
  displayName: string;
  description?: string | null;
  mail?: string | null;
  mailEnabled: boolean;
  securityEnabled: boolean;
  groupTypes: string[];
  membershipRule?: string | null;
  createdDateTime?: string | null;
  visibility?: string | null;
  resourceProvisioningOptions?: string[];
}

export interface Sku {
  skuId: string;
  skuPartNumber: string;
  consumedUnits: number;
  capabilityStatus: string;
  prepaidUnits: { enabled: number; suspended: number; warning: number };
  servicePlans: { servicePlanId: string; servicePlanName: string; provisioningStatus: string }[];
}

export const USER_SELECT =
  'id,displayName,userPrincipalName,mail,otherMails,givenName,surname,jobTitle,department,officeLocation,companyName,mobilePhone,usageLocation,accountEnabled,userType,createdDateTime,assignedLicenses,onPremisesExtensionAttributes';

export function groupKind(g: Group): string {
  if (g.groupTypes.includes('Unified')) return 'Microsoft 365';
  if (g.mailEnabled && g.securityEnabled) return 'Mail-enabled security';
  if (g.mailEnabled) return 'Distribution';
  return 'Security';
}

export interface UserRole {
  department: string;
  role: string;
}

export function userDepartments(u: Pick<User, 'department'>): string[] {
  return (u.department ?? '')
    .split(/[,;]/)
    .map((x) => x.trim())
    .filter(Boolean);
}

/** Pairs comma-separated department and jobTitle by position, e.g. "IT, StuPa" + "Vorsitz, Mitglied". */
export function userRoles(u: Pick<User, 'department' | 'jobTitle'>): UserRole[] {
  const split = (s?: string | null) => (s ?? '').split(/[,;]/).map((x) => x.trim());
  const depts = userDepartments(u);
  const titles = split(u.jobTitle);
  return depts.map((department, i) => ({
    department,
    role: titles.length === 1 ? titles[0] : (titles[i] ?? ''),
  }));
}

/**
 * The department and jobTitle values for a new department list, keeping each remaining department's role.
 * When only the order or names change (same count), roles stay in their position.
 */
export function departmentPatch(user: Pick<User, 'department' | 'jobTitle'>, next: string[]) {
  const previous = userRoles(user);
  const roles = next.map((name, index) => {
    const match = previous.find((r) => r.department === name);
    return match?.role ?? (next.length === previous.length ? previous[index]?.role : '') ?? '';
  });
  return { department: next.join(', ') || null, jobTitle: roles.join(', ') || null };
}

// ---------- Users ----------

export const listUsers = (withManager = false) =>
  graphAll<User>(
    `/users?$select=${USER_SELECT}&$top=999${withManager ? '&$expand=manager($select=id,displayName)' : ''}`,
  );

export async function listUsersWithSignIn(): Promise<User[]> {
  try {
    return await graphAll<User>(`/users?$select=${USER_SELECT},signInActivity&$top=999`);
  } catch {
    // signInActivity needs Entra ID P1/P2; fall back silently.
    return listUsers();
  }
}

export const createUser = (body: Record<string, unknown>) => graph<User>('/users', { method: 'POST', body });
/**
 * The onboarding mail from the Power Automate flow, including the temporary password.
 * With `sender`, it goes out from that mailbox; the signed-in admin needs Send As or Full Access on it.
 */
export const sendWelcomeMail = (address: string, name: string, upn: string, password: string, sender?: string) =>
  graph(sender ? `/users/${encodeURIComponent(sender)}/sendMail` : '/me/sendMail', {
    method: 'POST',
    body: {
      message: {
        subject: 'Dein Teams-Account',
        body: {
          contentType: 'Text',
          content: [
            `Hallo ${name},`,
            '',
            'dein Teams-Account wurde erstellt.',
            '',
            `E-Mail: ${upn}`,
            `Temporäres Passwort: ${password}`,
            '',
            'Bitte führe die folgenden Schritte vollständig durch:',
            '',
            '1. Melde dich mit den oben genannten Anmeldedaten auf der Microsoft-Website oder direkt in Microsoft Teams an.',
            '2. Richte die erforderlichen Sicherheitsinformationen ein. Lade dazu die Microsoft Authenticator-App auf dein Smartphone herunter und scanne den angezeigten QR-Code.',
            '3. Gib als Wiederherstellungs-E-Mail-Adresse deine studentische E-Mail-Adresse an.',
            '4. Ändere anschließend das temporäre Passwort. Wähle ein sicheres Passwort und bewahre es am besten in einem Passwortmanager auf.',
            '5. Öffne in Microsoft Teams das Team „General“ und gehe zum Kanal „Allgemein“. Dort findest du das Formular für die verpflichtende Datenschutzschulung. Bitte arbeite die Schulung vollständig durch und sende das Formular ab.',
            '',
            'Bitte antworte anschließend kurz auf diese E-Mail und bestätige uns, dass',
            '- die Anmeldung bei deinem Teams-Account funktioniert hat,',
            '- die Kontoeinrichtung vollständig abgeschlossen ist und',
            '- du die Datenschutzschulung absolviert hast.',
            '',
            'Sollten bei der Anmeldung oder Einrichtung Probleme auftreten, antworte bitte ebenfalls auf diese E-Mail und beschreibe kurz, an welcher Stelle du nicht weiterkommst.',
            '',
            'Willkommen im Team!',
            '',
            'Viele Grüße',
            'AStA IT',
          ].join('\n'),
        },
        toRecipients: [{ emailAddress: { address } }],
      },
      saveToSentItems: true,
    },
  });
export const updateUser = (id: string, body: Record<string, unknown>) =>
  graph(`/users/${id}`, { method: 'PATCH', body });
export const deleteUser = (id: string) => graph(`/users/${id}`, { method: 'DELETE' });
export const setManager = (id: string, managerId: string | null) =>
  managerId
    ? graph(`/users/${id}/manager/$ref`, {
        method: 'PUT',
        body: { '@odata.id': `${BASE}/v1.0/users/${managerId}` },
      })
    : graph(`/users/${id}/manager/$ref`, { method: 'DELETE' });
/** Signs the user out everywhere by invalidating refresh tokens and session cookies. */
export const revokeSessions = (id: string) => graph(`/users/${id}/revokeSignInSessions`, { method: 'POST' });
/** Groups (including Teams) the user is a direct member of. */
export const listUserGroups = (id: string) =>
  graphAll<
    Pick<
      Group,
      | 'id'
      | 'displayName'
      | 'groupTypes'
      | 'membershipRule'
      | 'mailEnabled'
      | 'securityEnabled'
      | 'resourceProvisioningOptions'
    >
  >(
    `/users/${id}/memberOf/microsoft.graph.group?$select=id,displayName,groupTypes,membershipRule,mailEnabled,securityEnabled,resourceProvisioningOptions&$top=999`,
  );
export const assignLicenses = (id: string, add: string[], remove: string[]) =>
  graph(`/users/${id}/assignLicense`, {
    method: 'POST',
    body: { addLicenses: add.map((skuId) => ({ skuId, disabledPlans: [] })), removeLicenses: remove },
  });

// ---------- Groups ----------

export const listGroups = () =>
  graphAll<Group>(
    '/groups?$select=id,displayName,description,mail,mailEnabled,securityEnabled,groupTypes,membershipRule,createdDateTime,visibility&$top=999',
  );
/** Microsoft 365 groups that have a Team. */
export const listTeams = () =>
  graphAll<Pick<Group, 'id' | 'displayName' | 'description' | 'groupTypes' | 'membershipRule'>>(
    "/groups?$filter=resourceProvisioningOptions/Any(x:x eq 'Team')&$select=id,displayName,description,groupTypes,membershipRule&$top=999",
  );
export const listGroupOwners = (id: string) => graphAll<{ id: string }>(`/groups/${id}/owners?$select=id&$top=999`);
export const listGroupMembers = (id: string) =>
  graphAll<any>(`/groups/${id}/members?$select=id,displayName,userPrincipalName,mail&$top=999`);
export const addGroupMember = (groupId: string, memberId: string) =>
  graph(`/groups/${groupId}/members/$ref`, {
    method: 'POST',
    body: { '@odata.id': `${BASE}/v1.0/directoryObjects/${memberId}` },
  });
export const removeGroupMember = (groupId: string, memberId: string) =>
  graph(`/groups/${groupId}/members/${memberId}/$ref`, { method: 'DELETE' });
export const createGroup = (body: Record<string, unknown>) => graph<Group>('/groups', { method: 'POST', body });
export const deleteGroup = (id: string) => graph(`/groups/${id}`, { method: 'DELETE' });

// ---------- Licenses / org ----------

export const listSkus = () => graphAll<Sku>('/subscribedSkus');
export const getOrganization = () => graph<{ value: any[] }>('/organization').then((r) => r.value[0]);

// ---------- Reports (beta returns JSON instead of CSV) ----------

export function report<T = any>(name: string, period = 'D30'): Promise<T[]> {
  return graphAll<T>(`/reports/${name}(period='${period}')?$format=application/json`, { version: 'beta' });
}
