import { execFile } from 'node:child_process';
import type { IncomingMessage, ServerResponse } from 'node:http';
import type { Plugin } from 'vite';

/**
 * Local backend for "az login" mode: the browser calls /graph/* and /exo/*, and this
 * middleware forwards the request with a token from the Azure CLI. Tokens never reach
 * the browser. Requests that already carry an Authorization header (MSAL mode) are
 * forwarded unchanged.
 */

export const TARGETS = { graph: 'https://graph.microsoft.com', exo: 'https://outlook.office365.com' } as const;
type Target = keyof typeof TARGETS;

const FORWARD_HEADERS = ['content-type', 'accept', 'consistencylevel', 'prefer', 'x-anchormailbox', 'x-responseformat'];
const tokenCache = new Map<Target, { token: string; exp: number }>();

function az(args: string[]): Promise<any> {
  // Azure CLI installs az.cmd on Windows, which must be launched through cmd.exe.
  // Only fixed, shell-safe arguments are accepted when constructing this command.
  const cliArgs = [...args, '-o', 'json'];
  if (process.platform === 'win32' && cliArgs.some((arg) => !/^[\w.:/=-]+$/.test(arg))) {
    return Promise.reject(new Error('Invalid Azure CLI argument'));
  }
  const command = process.platform === 'win32' ? process.env.ComSpec || 'cmd.exe' : 'az';
  const commandArgs = process.platform === 'win32' ? ['/d', '/s', '/c', `az.cmd ${cliArgs.join(' ')}`] : cliArgs;
  return new Promise((resolve, reject) =>
    execFile(command, commandArgs, { timeout: 60_000, maxBuffer: 4 << 20 }, (err, stdout, stderr) => {
      if (err) {
        if (
          err.code === 'ENOENT' ||
          (process.platform === 'win32' && err.code === 1 && /not recognized/i.test(stderr))
        ) {
          return reject(new Error('Azure CLI was not found. Install it and restart the portal, then run az login.'));
        }
        return reject(new Error(stderr.trim() || err.message));
      }
      try {
        resolve(JSON.parse(stdout));
      } catch (e) {
        reject(e);
      }
    }),
  );
}

async function getToken(target: Target): Promise<string> {
  const hit = tokenCache.get(target);
  if (hit && hit.exp - 120_000 > Date.now()) return hit.token;
  const r = await az(['account', 'get-access-token', '--resource', TARGETS[target]]);
  const exp = r.expires_on ? Number(r.expires_on) * 1000 : Date.parse(r.expiresOn);
  tokenCache.set(target, { token: r.accessToken, exp });
  return r.accessToken;
}

export class BodyTooLarge extends Error {}

export async function readBody(req: IncomingMessage, limit = Infinity): Promise<Buffer | undefined> {
  if (req.method === 'GET' || req.method === 'HEAD') return undefined;
  const chunks: Buffer[] = [];
  let length = 0;
  for await (const chunk of req.iterator({ destroyOnReturn: false })) {
    length += chunk.length;
    if (length > limit) {
      req.resume();
      throw new BodyTooLarge();
    }
    chunks.push(chunk);
  }
  return length ? Buffer.concat(chunks, length) : undefined;
}

export function proxyHeaders(req: IncomingMessage): Record<string, string> {
  const headers: Record<string, string> = {};
  for (const name of FORWARD_HEADERS) {
    const value = req.headers[name];
    if (typeof value === 'string') headers[name] = value;
  }
  return headers;
}

export async function sendUpstream(res: ServerResponse, upstream: Response) {
  res.statusCode = upstream.status;
  const ct = upstream.headers.get('content-type');
  if (ct) res.setHeader('Content-Type', ct);
  res.end(Buffer.from(await upstream.arrayBuffer()));
}

export function send(res: ServerResponse, status: number, body: unknown) {
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json');
  res.end(JSON.stringify(body));
}

// Blocks DNS-rebinding and cross-site requests: only same-host calls with the custom header pass.
export function allowed(req: IncomingMessage): boolean {
  let host = '';
  try {
    host = new URL(`http://${req.headers.host ?? ''}`).hostname;
  } catch {
    return false;
  }
  return ['localhost', '127.0.0.1', '[::1]'].includes(host) && req.headers['x-portal'] === '1';
}

async function handle(req: IncomingMessage, res: ServerResponse, next: () => void) {
  const url = req.url ?? '';
  const m = url.match(/^\/(graph|exo)(\/.*)$/);
  if (!m && url !== '/api/az/account') return next();
  if (!allowed(req)) return send(res, 403, { error: { message: 'Forbidden' } });

  try {
    if (!m) {
      const a = await az(['account', 'show']);
      return send(res, 200, { username: a.user?.name, tenantId: a.tenantId, type: a.user?.type });
    }

    const target = m[1] as Target;
    const headers = proxyHeaders(req);
    headers.authorization =
      typeof req.headers.authorization === 'string' ? req.headers.authorization : `Bearer ${await getToken(target)}`;

    const body = await readBody(req);
    const ownToken = typeof req.headers.authorization !== 'string';
    const call = () =>
      fetch(TARGETS[target] + m[2], {
        method: req.method,
        headers,
        body: body ? new Uint8Array(body) : undefined,
        redirect: 'follow',
      });
    let upstream = await call();
    if (upstream.status === 401 && ownToken) {
      // Token revoked mid-session (e.g. Continuous Access Evaluation after a network change):
      // drop the cached token and retry once with a fresh one.
      tokenCache.delete(target);
      headers.authorization = `Bearer ${await getToken(target)}`;
      upstream = await call();
      if (upstream.status === 401) {
        const challenge = upstream.headers.get('www-authenticate') ?? '';
        const cae = /claims=|InteractionRequired|insufficient_claims/i.test(challenge);
        return send(res, 401, {
          error: {
            code: 'AzCliNotLoggedIn',
            message: cae
              ? 'Microsoft rejected the session (Conditional Access / network change). Run "az login" again from your current network, then retry.'
              : 'Azure CLI session is no longer valid. Run "az login" again, then retry.',
          },
        });
      }
    }
    await sendUpstream(res, upstream);
  } catch (e) {
    const msg = (e as Error).message;
    const notLoggedIn = /az login|No subscription|Please run/i.test(msg);
    send(res, notLoggedIn ? 401 : 502, {
      error: { code: notLoggedIn ? 'AzCliNotLoggedIn' : 'ProxyError', message: msg },
    });
  }
}

export function azCliAuth(): Plugin {
  return {
    name: 'az-cli-auth',
    configureServer(server) {
      server.middlewares.use((req, res, next) => void handle(req, res, next));
    },
    configurePreviewServer(server) {
      server.middlewares.use((req, res, next) => void handle(req, res, next));
    },
  };
}
