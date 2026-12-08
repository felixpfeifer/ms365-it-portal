// Checks that a commit message or pull request title follows Conventional Commits.
// Usage: node scripts/check-commit-msg.mjs "<message>"   or   --file <path>   (git commit-msg hook)
import { readFileSync } from 'node:fs';
import { TYPES } from './conventional.mjs';

const PATTERN = new RegExp(`^(${TYPES.join('|')})(\\([\\w./-]+\\))?!?: \\S.*`);
// Messages Git writes itself.
const GENERATED = /^(Merge |Revert "|fixup! |squash! |amend! )/;

const [flag, value] = process.argv.slice(2);
const text = flag === '--file' ? readFileSync(value, 'utf8') : (flag ?? '');
const subject = text.split(/\r?\n/).find((line) => line.trim() && !line.startsWith('#')) ?? '';

if (!GENERATED.test(subject) && !PATTERN.test(subject)) {
  console.error(`Not a Conventional Commit: "${subject}"`);
  console.error(`Use "<type>(<optional scope>): <summary>", where type is one of: ${TYPES.join(', ')}.`);
  console.error('Example: "feat(users): add bulk export". Add "!" after the type for breaking changes.');
  process.exit(1);
}
