import { PublicClientApplication, InteractionRequiredAuthError } from '@azure/msal-browser';
import { portal } from '../config/portal';

export let authMode: 'msal' | 'azcli' = 'azcli';
let msal: PublicClientApplication;

export interface Account {
  name?: string;
  username: string;
  tenantId: string;
}

let azAccount: Account | null = null;

async function loadAzAccount(): Promise<Account> {
  const res = await fetch('/api/az/account', { headers: { 'X-Portal': '1' } });
  const data = await res.json().catch(() => ({}));
  if (!res.ok) throw new Error(data?.error?.message ?? `Azure CLI check failed (${res.status})`);
  azAccount = { username: data.username, tenantId: data.tenantId, name: data.username };
  return azAccount;
}

export const GRAPH_SCOPES = [
  'User.ReadWrite.All',
  'Group.ReadWrite.All',
  'GroupMember.ReadWrite.All',
  'Directory.Read.All',
  'Device.Read.All',
  'Application.Read.All',
  'Policy.Read.All',
  'Reports.Read.All',
  'AuditLog.Read.All',
  'RoleManagement.Read.Directory',
  'Organization.Read.All',
  'Domain.Read.All',
  'User-PasswordProfile.ReadWrite.All',
  'Mail.Send',
  'Mail.Send.Shared',
];

export const EXO_SCOPES = ['https://outlook.office365.com/Exchange.Manage'];

export function configureAuth() {
  const { clientId, tenantId } = portal;
  if (!clientId || !tenantId || /^0{8}-/.test(clientId)) return;
  authMode = 'msal';
  msal = new PublicClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
      redirectUri: `${window.location.origin}/redirect.html`,
      postLogoutRedirectUri: window.location.origin,
    },
    cache: { cacheLocation: 'sessionStorage' },
  });
}

export async function initAuth(): Promise<Account | null> {
  if (authMode === 'azcli') return loadAzAccount();
  await msal.initialize();
  const accounts = msal.getAllAccounts();
  if (accounts.length) msal.setActiveAccount(accounts[0]);
  return msal.getActiveAccount();
}

export async function signIn(): Promise<Account> {
  if (authMode === 'azcli') return loadAzAccount();
  const res = await msal.loginPopup({ scopes: GRAPH_SCOPES, extraScopesToConsent: EXO_SCOPES });
  msal.setActiveAccount(res.account);
  return res.account;
}

export async function signOut(): Promise<void> {
  if (authMode === 'azcli') {
    azAccount = null;
    return;
  }
  await msal.logoutPopup({ account: msal.getActiveAccount() ?? undefined });
}

export function currentAccount(): Account {
  const acc = authMode === 'azcli' ? azAccount : msal.getActiveAccount();
  if (!acc) throw new Error('Not signed in');
  return acc;
}

/** Headers for API calls; in az mode the local proxy injects the token. */
export async function authHeaders(scopes: string[]): Promise<Record<string, string>> {
  if (authMode === 'azcli') return { 'X-Portal': '1' };
  return { Authorization: `Bearer ${await getToken(scopes)}` };
}

export async function getToken(scopes: string[]): Promise<string> {
  const account = msal.getActiveAccount();
  if (!account) throw new Error('Not signed in');
  try {
    return (await msal.acquireTokenSilent({ scopes, account })).accessToken;
  } catch (e) {
    if (e instanceof InteractionRequiredAuthError) {
      return (await msal.acquireTokenPopup({ scopes, account })).accessToken;
    }
    throw e;
  }
}
