import { readFile } from 'node:fs/promises';
import { createServer, type IncomingMessage, type ServerResponse } from 'node:http';
import { extname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { BodyTooLarge, proxyHeaders, readBody, send, sendUpstream, TARGETS } from './azCliAuth.ts';
import { branding } from './branding.ts';
import { initializeData, portalFiles } from './portalFiles.ts';

const root = fileURLToPath(new URL('../', import.meta.url));
const env = process.env;
const dataDir = resolve(root, env.PORTAL_DATA_DIR || 'user_data');

function requiredId(name: string) {
  const value = env[name]?.trim().toLowerCase() ?? '';
  if (!/^[\da-f]{8}-(?:[\da-f]{4}-){3}[\da-f]{12}$/.test(value) || !/[1-9a-f]/.test(value)) {
    throw new Error(`${name} must be a nonzero Microsoft Entra ID`);
  }
  return value;
}

requiredId('VITE_CLIENT_ID');
const tenantId = requiredId('VITE_TENANT_ID');
const groupId = requiredId('PORTAL_ADMIN_GROUP_ID');
const dist = resolve(root, 'dist');
const index = await readFile(resolve(dist, 'index.html'));
await initializeData(dataDir, resolve(root, 'defaults'));

function bearer(req: IncomingMessage) {
  const value = req.headers.authorization;
  return value && /^Bearer [^\s]+$/i.test(value) ? value : undefined;
}

async function authorize(req: IncomingMessage) {
  const authorization = bearer(req);
  if (!authorization) return 401;
  try {
    const response = await fetch(`${TARGETS.graph}/v1.0/me/checkMemberGroups`, {
      method: 'POST',
      headers: { authorization, 'Content-Type': 'application/json' },
      body: JSON.stringify({ groupIds: [groupId] }),
      redirect: 'error',
      signal: AbortSignal.timeout(10_000),
    });
    if (response.status === 401 || response.status === 403) return response.status;
    if (!response.ok) return 502;
    const { value } = await response.json();
    return Array.isArray(value) && value.some((id) => typeof id === 'string' && id.toLowerCase() === groupId)
      ? 200
      : 403;
  } catch {
    return 502;
  }
}

async function exchange(req: IncomingMessage, res: ServerResponse) {
  if (req.method !== 'POST') return send(res, 405, { error: { message: 'Method not allowed' } });
  const authorization = bearer(req);
  if (!authorization) return send(res, 401, { error: { message: 'An Exchange Online access token is required' } });
  const url = new URL(TARGETS.exo + req.url!.slice('/exo'.length));
  if (!url.pathname.toLowerCase().startsWith(`/adminapi/beta/${tenantId}/`)) {
    return send(res, 404, { error: { message: 'Exchange route unavailable' } });
  }
  try {
    const body = await readBody(req, 4 << 20);
    const upstream = await fetch(url, {
      method: 'POST',
      headers: { ...proxyHeaders(req), authorization },
      body: body && new Uint8Array(body),
      redirect: 'error',
      signal: AbortSignal.timeout(60_000),
    });
    await sendUpstream(res, upstream);
  } catch (error) {
    if (error instanceof BodyTooLarge) return send(res, 413, { error: { message: 'Exchange request is too large' } });
    send(res, 502, { error: { message: 'The Exchange Online request failed' } });
  }
}

const mime = new Map([
  ['.html', 'text/html; charset=utf-8'],
  ['.js', 'text/javascript; charset=utf-8'],
  ['.css', 'text/css; charset=utf-8'],
]);

async function serve(req: IncomingMessage, res: ServerResponse) {
  const path = new URL(req.url ?? '/', 'http://localhost').pathname;
  if (path === '/healthz') return send(res, 200, { status: 'ok' });
  if (path.startsWith('/exo/') && req.url?.startsWith('/exo/')) return exchange(req, res);
  if (req.method !== 'GET' && req.method !== 'HEAD')
    return send(res, 405, { error: { message: 'Method not allowed' } });
  // Only serve the built entry points and Vite assets. Route navigation uses the SPA entry point.
  const asset = /^\/assets\/[\w.-]+\.(?:js|css)$/.test(path);
  const entry = path === '/redirect.html' || path === '/index.html';
  if (!asset && !entry && !/^\/(?:[\w-]+\/)*[\w-]*$/.test(path)) {
    return send(res, 404, { error: { message: 'Not found' } });
  }
  if (path.startsWith('/api/') || path.startsWith('/graph/') || path.toLowerCase().startsWith('/user_data/')) {
    return send(res, 404, { error: { message: 'Not found' } });
  }
  try {
    const file = asset || entry ? await readFile(resolve(dist, path.slice(1))) : index;
    res.setHeader('Content-Type', mime.get(asset ? extname(path) : '.html')!);
    res.setHeader('Cache-Control', asset ? 'public, max-age=31536000, immutable' : 'no-cache');
    res.setHeader('Content-Length', file.byteLength);
    res.end(req.method === 'HEAD' ? undefined : file);
  } catch {
    send(res, 404, { error: { message: 'Not found' } });
  }
}

const publicSettings = branding(env, dataDir, true);
const files = portalFiles(dataDir, authorize);
const server = createServer((req, res) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  void publicSettings(req, res, () => {
    void files(req, res, () => {
      void serve(req, res).catch(() => send(res, 400, { error: { message: 'Invalid request' } }));
    });
  });
});
const port = Number(env.PORT ?? 8080);
server.listen(port, '0.0.0.0', () => console.log(`Portal listening on port ${port}`));
