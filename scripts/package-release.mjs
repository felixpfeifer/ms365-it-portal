import { spawnSync } from 'node:child_process';
import { mkdirSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../', import.meta.url));
const version = process.argv[2] ?? 'preview';
if (version !== 'preview' && !/^v\d+\.\d+\.\d+(?:-[0-9A-Za-z]+(?:[.-][0-9A-Za-z]+)*)?$/.test(version)) {
  throw new Error('Use a version tag such as v1.2.0 or v1.2.0-rc.1');
}

function run(command, args, env = process.env) {
  const result = spawnSync(command, args, { cwd: root, env, stdio: 'inherit' });
  if (result.error) throw result.error;
  if (result.status !== 0) process.exit(result.status ?? 1);
}

run(process.execPath, ['--run', 'build'], {
  ...process.env,
  VITE_HOSTED_BUILD: '1',
  VITE_CLIENT_ID: '',
  VITE_TENANT_ID: '',
  VITE_PORTAL_NAME: '',
  VITE_PORTAL_ICON: '',
});

const output = join(root, 'release');
mkdirSync(output, { recursive: true });
const archive = join(output, `asta-it-portal-${version}.tar.gz`);
run('tar', [
  '-czf',
  archive,
  'dist',
  'server/azCliAuth.ts',
  'server/branding.ts',
  'server/index.ts',
  'server/portalFiles.ts',
  'src/config/chart.ts',
  'src/config/rankingRules.ts',
  'defaults/onboarding.json',
  'defaults/ranking.json',
  'defaults/tags.json',
  'package.json',
  '.env.example',
  'README.md',
  'LICENSE',
]);
console.log(`Built ${archive}`);
