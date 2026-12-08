import { authHeaders, currentAccount, EXO_SCOPES } from '../auth/msal';

/**
 * Calls Exchange Online cmdlets through the REST "InvokeCommand" endpoint used by
 * the ExchangeOnlineManagement v3 module. Requests go through the local /exo proxy.
 */
export async function exo<T = any>(cmdlet: string, parameters: Record<string, unknown> = {}): Promise<T[]> {
  const account = currentAccount();
  const auth = await authHeaders(EXO_SCOPES);
  const body = JSON.stringify({ CmdletInput: { CmdletName: cmdlet, Parameters: parameters } });
  const out: T[] = [];
  let url: string | undefined = `/exo/adminapi/beta/${account.tenantId}/InvokeCommand`;

  while (url) {
    const res: Response = await fetch(url, {
      method: 'POST',
      headers: {
        ...auth,
        // The local /exo proxy rejects requests without this header, also in MSAL mode.
        'X-Portal': '1',
        'Content-Type': 'application/json',
        'X-ResponseFormat': 'json',
        'X-AnchorMailbox': `UPN:${account.username}`,
        Prefer: 'odata.maxpagesize=1000',
      },
      body,
    });
    const text = await res.text();
    let data: any;
    try {
      data = text ? JSON.parse(text) : {};
    } catch {
      data = { error: { message: text } };
    }
    if (!res.ok) {
      const msg = data?.error?.details?.[0]?.message ?? data?.error?.message ?? `${res.status} ${res.statusText}`;
      throw new Error(`${cmdlet}: ${msg}`);
    }
    out.push(...(data.value ?? []));
    const next: string | undefined = data['@odata.nextLink'];
    url = next ? next.replace(/^https:\/\/outlook\.office365\.com/, '/exo') : undefined;
  }
  return out;
}

export interface Mailbox {
  Guid: string;
  ExternalDirectoryObjectId?: string;
  DisplayName: string;
  Alias: string;
  PrimarySmtpAddress: string;
  UserPrincipalName: string;
  RecipientTypeDetails: string;
  EmailAddresses: string[];
  WhenCreated?: string;
  HiddenFromAddressListsEnabled?: boolean;
  ArchiveStatus?: string;
  LitigationHoldEnabled?: boolean;
  ProhibitSendReceiveQuota?: string;
  ForwardingSmtpAddress?: string | null;
  ForwardingAddress?: string | null;
}

export const listMailboxes = () => exo<Mailbox>('Get-Mailbox', { ResultSize: 'Unlimited' });

export const createSharedMailbox = (
  name: string,
  alias: string,
  primarySmtpAddress: string,
  kind: 'Shared' | 'Room' | 'Equipment',
) =>
  exo('New-Mailbox', {
    [kind]: true,
    Name: name,
    DisplayName: name,
    Alias: alias,
    PrimarySmtpAddress: primarySmtpAddress,
  });

export const removeMailbox = (identity: string) => exo('Remove-Mailbox', { Identity: identity, Confirm: false });

export const convertMailbox = (identity: string, type: 'Shared' | 'Regular' | 'Room' | 'Equipment') =>
  exo('Set-Mailbox', { Identity: identity, Type: type });

export const getMailboxPermissions = (identity: string) =>
  exo<{ User: string; AccessRights: string[]; IsInherited: boolean; Deny: boolean }>('Get-MailboxPermission', {
    Identity: identity,
  });

/** Direct grants only; group-derived access and folder permissions are not expanded. */
export async function getUserMailboxAccess(userPrincipalName: string) {
  if (!userPrincipalName.trim()) throw new Error('A user principal name is required');
  const mailboxes = await listMailboxes();
  const access: { mailbox: Mailbox; rights: string[] }[] = [];
  const errors: string[] = [];
  let next = 0;
  // Keep Exchange requests bounded for larger tenants.
  await Promise.all(
    Array.from({ length: 4 }, async () => {
      while (next < mailboxes.length) {
        const mailbox = mailboxes[next++];
        if (mailbox.UserPrincipalName?.toLowerCase() === userPrincipalName.toLowerCase()) continue;
        const identity = mailbox.PrimarySmtpAddress;
        const results = await Promise.allSettled([
          exo<{ AccessRights: string[]; Deny: boolean; IsInherited: boolean }>('Get-MailboxPermission', {
            Identity: identity,
            User: userPrincipalName,
          }),
          exo<{ AccessRights: string[]; AccessControlType: string; IsInherited: boolean }>('Get-RecipientPermission', {
            Identity: identity,
            Trustee: userPrincipalName,
          }),
        ]);
        const rights = new Set<string>();
        const [full, send] = results;
        if (full.status === 'fulfilled') {
          for (const p of full.value)
            if (!p.Deny && !p.IsInherited) {
              for (const right of p.AccessRights) if (right === 'FullAccess') rights.add('Full Access');
            }
        } else errors.push(`${identity} (Full Access): ${String(full.reason)}`);
        if (send.status === 'fulfilled') {
          for (const p of send.value)
            if (p.AccessControlType === 'Allow' && !p.IsInherited && p.AccessRights.includes('SendAs'))
              rights.add('Send As');
        } else errors.push(`${identity} (Send As): ${String(send.reason)}`);
        if (rights.size) access.push({ mailbox, rights: [...rights] });
      }
    }),
  );
  access.sort((a, b) => a.mailbox.DisplayName.localeCompare(b.mailbox.DisplayName));
  return { access, errors };
}

export const addFullAccess = (identity: string, user: string, autoMapping = true) =>
  exo('Add-MailboxPermission', {
    Identity: identity,
    User: user,
    AccessRights: ['FullAccess'],
    AutoMapping: autoMapping,
  });

export const removeFullAccess = (identity: string, user: string) =>
  exo('Remove-MailboxPermission', { Identity: identity, User: user, AccessRights: ['FullAccess'], Confirm: false });

export const addSendAs = (identity: string, trustee: string) =>
  exo('Add-RecipientPermission', { Identity: identity, Trustee: trustee, AccessRights: ['SendAs'], Confirm: false });

export const setForwarding = (identity: string, address: string | null, internal = false) =>
  exo('Set-Mailbox', {
    Identity: identity,
    ForwardingAddress: address && internal ? address : null,
    ForwardingSmtpAddress: address && !internal ? `smtp:${address}` : null,
    DeliverToMailboxAndForward: true,
  });

export const createDistributionGroup = (name: string, alias: string, primarySmtpAddress: string) =>
  exo('New-DistributionGroup', { Name: name, Alias: alias, PrimarySmtpAddress: primarySmtpAddress });

export const addDistributionGroupMember = (identity: string, member: string) =>
  exo('Add-DistributionGroupMember', {
    Identity: identity,
    Member: member,
    BypassSecurityGroupManagerCheck: true,
  });

export const removeDistributionGroupMember = (identity: string, member: string) =>
  exo('Remove-DistributionGroupMember', {
    Identity: identity,
    Member: member,
    BypassSecurityGroupManagerCheck: true,
    Confirm: false,
  });
