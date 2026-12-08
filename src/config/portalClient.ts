import { authHeaders, GRAPH_SCOPES } from '../auth/msal';
import { portal } from './portal';

export async function portalRequest(path: string, init?: RequestInit): Promise<Response> {
  const auth = portal.hosted ? await authHeaders(GRAPH_SCOPES) : {};
  return fetch(path, {
    ...init,
    headers: { 'X-Portal': '1', 'Content-Type': 'application/json', ...auth },
  });
}

const pending = new Map<string, Promise<boolean>>();

export function savePortalFile(path: string, value: unknown): Promise<boolean> {
  const body = JSON.stringify(value);
  const write = async () => {
    try {
      return (await portalRequest(path, { method: 'PUT', body })).ok;
    } catch {
      return false;
    }
  };
  const previous = pending.get(path);
  const next = previous ? previous.then(write) : write();
  pending.set(path, next);
  void next.then(() => {
    if (pending.get(path) === next) pending.delete(path);
  });
  return next;
}
