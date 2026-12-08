import assert from 'node:assert/strict';
import { once } from 'node:events';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { initializeData, portalFiles } from '../server/portalFiles.ts';

test('shared portal files require access and survive reseeding', async (t) => {
  const dataDir = await mkdtemp(join(tmpdir(), 'portal-files-'));
  t.after(() => rm(dataDir, { recursive: true, force: true }));
  const defaults = fileURLToPath(new URL('../defaults/', import.meta.url));
  await initializeData(dataDir, defaults);

  const middleware = portalFiles(dataDir, (req) => (req.headers.authorization === 'Bearer fixture' ? 200 : 401));
  const server = createServer((req, res) => void middleware(req, res, () => res.writeHead(404).end()));
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => new Promise((resolve) => server.close(resolve)));
  const url = `http://127.0.0.1:${server.address().port}`;
  const headers = { Authorization: 'Bearer fixture' };

  assert.equal((await fetch(`${url}/api/settings`)).status, 401);
  assert.equal((await fetch(`${url}/api/ranking`, { method: 'PUT', body: '{}' })).status, 401);
  const settings = await (await fetch(`${url}/api/settings`, { headers })).json();
  assert.equal(settings.onboarding.domain, '');
  assert.equal(settings.tags.attribute, 'extensionAttribute10');

  const ranking = { ...settings.ranking, extraDepartments: ['Operations'] };
  const chart = { nodes: [{ id: 'ops', label: '', department: 'Operations', person: '' }], edges: [] };
  for (const [route, value] of [
    ['ranking', ranking],
    ['chart', chart],
  ]) {
    const response = await fetch(`${url}/api/${route}`, { method: 'PUT', headers, body: JSON.stringify(value) });
    assert.equal(response.status, 200);
  }
  const malformed = await fetch(`${url}/api/ranking`, { method: 'PUT', headers, body: '{' });
  assert.equal(malformed.status, 400);
  await initializeData(dataDir, defaults);
  assert.deepEqual(JSON.parse(await readFile(join(dataDir, 'ranking.json'), 'utf8')), ranking);

  const reloaded = await (await fetch(`${url}/api/settings`, { headers })).json();
  assert.deepEqual(reloaded.ranking, ranking);
  assert.deepEqual(reloaded.organisationChart, chart);
});
