import { randomUUID } from 'node:crypto';
import { COPYFILE_EXCL } from 'node:constants';
import { copyFile, mkdir, readFile, rename, rm, writeFile } from 'node:fs/promises';
import type { IncomingMessage, ServerResponse } from 'node:http';
import { join } from 'node:path';
import { isChart } from '../src/config/chart.ts';
import { validateRanking } from '../src/config/rankingRules.ts';
import { BodyTooLarge, readBody, send } from './azCliAuth.ts';

const MAX_BYTES = 1 << 20;

export async function initializeData(dataDir: string, defaults: string) {
  await mkdir(dataDir, { recursive: true });
  await Promise.all(
    ['ranking.json', 'onboarding.json', 'tags.json'].map(async (name) => {
      try {
        await copyFile(join(defaults, name), join(dataDir, name), COPYFILE_EXCL);
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
      }
    }),
  );
}

async function readJson(file: string, optional = false): Promise<unknown> {
  try {
    return JSON.parse(await readFile(file, 'utf8'));
  } catch (error) {
    if (optional && (error as NodeJS.ErrnoException).code === 'ENOENT') return undefined;
    throw error;
  }
}

async function writeJson(file: string, value: unknown) {
  const tmp = `${file}.${randomUUID()}.tmp`;
  try {
    await writeFile(tmp, `${JSON.stringify(value, null, 2)}\n`, { flag: 'wx' });
    await rename(tmp, file);
  } finally {
    await rm(tmp, { force: true });
  }
}

type Authorize = (req: IncomingMessage) => number | Promise<number>;

export function portalFiles(dataDir: string, authorize: Authorize) {
  const ranking = join(dataDir, 'ranking.json');
  const chart = join(dataDir, 'organisation-chart.json');
  return async (req: IncomingMessage, res: ServerResponse, next: () => void) => {
    const route = req.url;
    if (route !== '/api/settings' && route !== '/api/ranking' && route !== '/api/chart') return next();
    res.setHeader('Cache-Control', 'no-store');
    const get = req.method === 'GET';
    const put = req.method === 'PUT' && route !== '/api/settings';
    if (!get && !put) return send(res, 405, { error: { message: 'Method not allowed' } });

    try {
      const status = await authorize(req);
      if (status !== 200) {
        const message =
          status === 401
            ? 'A valid Microsoft sign-in is required'
            : status === 403
              ? 'Access requires membership in the portal’s Entra group'
              : 'Unable to verify portal access with Microsoft';
        return send(res, status, { error: { message } });
      }
      if (route === '/api/settings') {
        const [onboarding, tags, rankingConfig, organisationChart] = await Promise.all([
          readJson(join(dataDir, 'onboarding.json')),
          readJson(join(dataDir, 'tags.json')),
          readJson(ranking),
          readJson(chart, true),
        ]);
        return send(res, 200, { onboarding, tags, ranking: rankingConfig, organisationChart });
      }
      const file = route === '/api/ranking' ? ranking : chart;
      const validate = route === '/api/ranking' ? validateRanking : isChart;
      if (get) {
        const value = await readJson(file, route === '/api/chart');
        if (value === undefined) return send(res, 404, { error: { message: 'No organisation chart saved yet' } });
        if (!validate(value)) throw new Error('Invalid stored data');
        return send(res, 200, value);
      }

      const body = await readBody(req, MAX_BYTES);
      let value: unknown;
      try {
        value = JSON.parse(body?.toString('utf8') ?? '');
      } catch {
        return send(res, 400, { error: { message: 'Invalid JSON' } });
      }
      if (!validate(value)) return send(res, 400, { error: { message: 'Invalid portal data' } });
      await writeJson(file, value);
      send(res, 200, value);
    } catch (error) {
      if (error instanceof BodyTooLarge) return send(res, 413, { error: { message: 'Portal data is too large' } });
      console.error('Portal data request failed', error);
      send(res, 500, { error: { message: 'Unable to access portal data' } });
    }
  };
}
