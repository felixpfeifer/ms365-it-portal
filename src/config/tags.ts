import defaults from '../../defaults/tags.json' with { type: 'json' };
import type { RankingConfig } from './ranking';
import type { User } from '../api/graph';

/**
 * User tags such as "Function account" or "Hiwi". They are stored on the account in Entra ID, in one of the
 * free extension attributes (e.g. extensionAttribute10 = "function;device"), so every admin sees the same tags
 * and dynamic groups can use them. Protected tags make delete, offboard, block and password reset ask for the UPN.
 */

export type TagColor = 'brand' | 'danger' | 'important' | 'informative' | 'severe' | 'subtle' | 'success' | 'warning';

export interface TagDef {
  id: string;
  label: string;
  color?: TagColor;
  protected?: boolean;
  description?: string;
}

export interface TagConfig {
  /** onPremisesExtensionAttributes key, extensionAttribute1 to extensionAttribute15. */
  attribute: string;
  tags: TagDef[];
}

export let tagConfig: TagConfig =
  import.meta.env?.VITE_HOSTED_BUILD === '1'
    ? { attribute: 'extensionAttribute10', tags: [] }
    : (defaults as TagConfig);

export function configureTags(value: unknown) {
  const config = value as Partial<TagConfig> | null;
  if (
    !config ||
    typeof config.attribute !== 'string' ||
    !/^extensionAttribute(?:[1-9]|1[0-5])$/.test(config.attribute) ||
    !Array.isArray(config.tags) ||
    !config.tags.every((tag) => tag && typeof tag.id === 'string' && typeof tag.label === 'string')
  )
    throw new Error('Invalid user_data/tags.json');
  tagConfig = config as TagConfig;
}

type Tagged = Pick<User, 'onPremisesExtensionAttributes'>;

const same = (a: string, b: string) => a.trim().toLowerCase() === b.trim().toLowerCase();

/** The definition for a stored tag, matched by id or label; unknown tags are shown as typed. */
export const tagDef = (tag: string, config = tagConfig): TagDef =>
  config.tags.find((t) => same(t.id, tag) || same(t.label, tag)) ?? { id: tag.trim(), label: tag.trim() };

/** Tag ids of a user, in the stored order and without duplicates. */
export function userTags(user: Tagged, config = tagConfig): string[] {
  const raw = user.onPremisesExtensionAttributes?.[config.attribute] ?? '';
  const out: string[] = [];
  for (const part of raw.split(/[;,]/)) {
    const id = part.trim() && tagDef(part, config).id;
    if (id && !out.some((o) => same(o, id))) out.push(id);
  }
  return out;
}

/** PATCH body that stores the tags; an empty list clears the attribute. */
export const tagPatch = (tags: string[], config = tagConfig) => ({
  onPremisesExtensionAttributes: {
    [config.attribute]:
      tags
        .map((t) => t.trim())
        .filter(Boolean)
        .join(';') || null,
  },
});

/** Per tag id: add it to every selected account or remove it from all of them; tags not listed stay as they are. */
export type TagChanges = Record<string, 'add' | 'remove'>;

/** A user's tags after a bulk change, keeping the stored order and any tags the change does not touch. */
export function applyTagChanges(current: string[], changes: TagChanges, config = tagConfig): string[] {
  const key = (t: string) => tagDef(t, config).id.toLowerCase();
  const removed = new Set(
    Object.keys(changes)
      .filter((t) => changes[t] === 'remove')
      .map(key),
  );
  const next = current.filter((t) => !removed.has(key(t)));
  for (const t of Object.keys(changes))
    if (changes[t] === 'add' && !next.some((n) => key(n) === key(t))) next.push(tagDef(t, config).id);
  return next;
}

/** Ids of function accounts configured as department managers; they count as protected too. */
export const functionAccountIds = (ranking?: Pick<RankingConfig, 'departments'>) =>
  new Set(
    Object.values(ranking?.departments ?? {}).flatMap((rule) => (rule.functionAccount ? [rule.functionAccount] : [])),
  );

/** Why the account is protected (e.g. "Function account, Admin"), or undefined when it is not. */
export function protectionReason(
  user: Tagged & Pick<User, 'id'>,
  functionAccounts: Set<string> = new Set(),
  config = tagConfig,
): string | undefined {
  const labels = userTags(user, config)
    .map((t) => tagDef(t, config))
    .filter((t) => t.protected)
    .map((t) => t.label);
  if (functionAccounts.has(user.id) && !labels.includes(tagDef('function', config).label))
    labels.push('Manager function account');
  return labels.length ? labels.join(', ') : undefined;
}
