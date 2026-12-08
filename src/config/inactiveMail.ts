import { exo, listMailboxes, setForwarding, type Mailbox } from '../api/exchange';

export const INACTIVE_MAIL_RULE = 'AStA IT Portal - inactive accounts';
export const INACTIVE_MAIL_MESSAGE =
  'Thank you for your message. This email address is no longer in use, so your message cannot be read or forwarded here. Please send your message to it@asta.hs-heilbronn.de so we can help you. ' +
  'Vielen Dank für Ihre Nachricht. Diese E-Mail-Adresse wird nicht mehr genutzt. Ihre Nachricht kann hier daher nicht gelesen oder weitergeleitet werden. Bitte senden Sie Ihre Nachricht an it@asta.hs-heilbronn.de, damit wir Ihnen weiterhelfen können.';

export interface InactiveMailRule {
  Name: string;
  State: string;
  RecipientAddressMatchesPatterns?: string[];
  RejectMessageReasonText?: string;
}

export async function getInactiveMailRule() {
  // Enumerate so an absent rule is distinct from a permissions or network failure.
  return (await exo<InactiveMailRule>('Get-TransportRule')).find((r) => r.Name === INACTIVE_MAIL_RULE);
}

export function inactiveMailAddresses(text: string) {
  const addresses = [
    ...new Set(
      text
        .split(/[\s,;]+/)
        .filter(Boolean)
        .map((a) => a.toLowerCase()),
    ),
  ];
  if (!addresses.length || addresses.some((a) => !/^[^\s@<>]+@[^\s@<>]+\.[^\s@<>]+$/.test(a)))
    throw new Error('Enter at least one valid email address.');
  return addresses;
}

export async function saveInactiveMailRule(text: string, message: string) {
  const addresses = inactiveMailAddresses(text);
  if (!message.trim() || message.trim().length > 1024) throw new Error('Enter a message of 1–1024 characters.');
  const existing = await getInactiveMailRule();
  const mailboxes = await listMailboxes();
  await applyInactiveMailRule(addresses, message, existing, mailboxes);
}

/** Append one offboarded mailbox without replacing existing recipients or custom text. */
export async function addInactiveMailbox(user: { id: string; userPrincipalName?: string }) {
  const mailboxes = await listMailboxes();
  const mailbox = mailboxes.find(
    (m) =>
      m.ExternalDirectoryObjectId === user.id ||
      (!!user.userPrincipalName && m.UserPrincipalName?.toLowerCase() === user.userPrincipalName.toLowerCase()),
  );
  if (!mailbox) throw new Error('No mailbox found for this user; the inactive mail rule was not changed.');
  const addresses = inactiveMailAddresses(mailbox.PrimarySmtpAddress);
  const existing = await getInactiveMailRule();
  await applyInactiveMailRule(
    addresses,
    existing?.RejectMessageReasonText || INACTIVE_MAIL_MESSAGE,
    existing,
    [mailbox],
    true,
  );
}

async function applyInactiveMailRule(
  addresses: string[],
  message: string,
  existing: InactiveMailRule | undefined,
  mailboxes: Mailbox[],
  append = false,
) {
  const parameters = {
    RecipientAddressMatchesPatterns: [
      ...new Set([
        ...(append ? (existing?.RecipientAddressMatchesPatterns ?? []) : []),
        ...addresses.map((a) => `^${a.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`),
      ]),
    ],
    RecipientAddressType: 'Resolved',
    RejectMessageReasonText: message.trim(),
    Mode: 'Enforce',
    Priority: 0,
    StopRuleProcessing: true,
  };
  // Install the rejection first; report forwarding failures without claiming success.
  await exo(existing ? 'Set-TransportRule' : 'New-TransportRule', {
    [existing ? 'Identity' : 'Name']: INACTIVE_MAIL_RULE,
    ...parameters,
  });
  if (existing?.State === 'Disabled') await exo('Enable-TransportRule', { Identity: INACTIVE_MAIL_RULE });
  const failures: string[] = [];
  for (const mailbox of mailboxes) {
    const aliases = [
      mailbox.PrimarySmtpAddress,
      ...(mailbox.EmailAddresses ?? []).filter((a) => /^smtp:/i.test(a)).map((a) => a.slice(5)),
    ];
    if (!aliases.some((a) => addresses.includes(a.toLowerCase()))) continue;
    try {
      await setForwarding(mailbox.PrimarySmtpAddress, null);
    } catch (error) {
      failures.push(`${mailbox.PrimarySmtpAddress}: ${error instanceof Error ? error.message : String(error)}`);
    }
  }
  if (failures.length) throw new Error(`Rule saved, but clearing forwarding failed: ${failures.join('; ')}`);
}
