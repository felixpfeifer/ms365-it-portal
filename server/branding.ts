import { createReadStream } from 'node:fs';
import { pipeline } from 'node:stream/promises';
import type { IncomingMessage, ServerResponse } from 'node:http';
import { extname, resolve } from 'node:path';
import { send } from './azCliAuth.ts';

const imageTypes = new Map([
  ['.png', 'image/png'],
  ['.jpg', 'image/jpeg'],
  ['.jpeg', 'image/jpeg'],
  ['.gif', 'image/gif'],
  ['.webp', 'image/webp'],
  ['.ico', 'image/x-icon'],
  ['.svg', 'image/svg+xml'],
]);

export function branding(env: Record<string, string | undefined>, dataDir: string, hosted: boolean) {
  const icon = env.VITE_PORTAL_ICON?.trim() ?? '';
  const localIcon = !/[/\\:]/.test(icon) ? imageTypes.get(extname(icon).toLowerCase()) : undefined;
  const config = {
    name: env.VITE_PORTAL_NAME?.trim() || 'AStA IT Portal',
    icon: localIcon ? '/api/portal-icon' : /^https:\/\//i.test(icon) ? icon : undefined,
    clientId: env.VITE_CLIENT_ID?.trim(),
    tenantId: env.VITE_TENANT_ID?.trim(),
    hosted,
  };
  return async (req: IncomingMessage, res: ServerResponse, next: () => void) => {
    if (req.url !== '/api/portal' && req.url !== '/api/portal-icon') return next();
    res.setHeader('Cache-Control', 'no-store');
    if (req.method !== 'GET' && req.method !== 'HEAD')
      return send(res, 405, { error: { message: 'Method not allowed' } });
    if (req.url === '/api/portal') return send(res, 200, config);
    if (!localIcon) return send(res, 404, { error: { message: 'No local portal icon configured' } });

    const file = createReadStream(resolve(dataDir, icon));
    try {
      await new Promise<void>((ready, reject) => {
        file.once('open', () => ready());
        file.once('error', reject);
      });
    } catch {
      return send(res, 404, { error: { message: 'Portal icon unavailable' } });
    }
    res.setHeader('Content-Type', localIcon);
    res.setHeader('Content-Security-Policy', "default-src 'none'; sandbox");
    res.setHeader('X-Content-Type-Options', 'nosniff');
    if (req.method === 'HEAD') {
      file.destroy();
      return res.end();
    }
    await pipeline(file, res).catch(() => undefined);
  };
}
