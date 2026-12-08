import { chmodSync } from 'node:fs';
import { execFileSync } from 'node:child_process';

for (const hook of ['pre-commit', 'commit-msg', 'pre-push']) chmodSync(`.githooks/${hook}`, 0o755);
execFileSync('git', ['config', '--local', 'core.hooksPath', '.githooks'], { stdio: 'inherit' });
console.log(
  'Git hooks installed: pre-commit (format, lint, tests), commit-msg (Conventional Commits) and pre-push (branch names).',
);
