// Checks that a branch name follows the same types as Conventional Commits.
// Allowed:  <type>/<summary>        e.g. feat/bulk-export, fix/12-login-loop   (created by hand)
//           <issue>-<type>-<summary> e.g. 12-feat-bulk-export                   (created from an issue
//                                     titled "feat: bulk export", branch name template "%{id}-%{title}")
//           main, renovate/..., dependabot/...  (default branch and dependency updates)
// Usage: node scripts/check-branch-name.mjs "<branch>"
import { TYPES } from './conventional.mjs';

const types = TYPES.join('|');
const slug = '[a-z0-9][a-z0-9._-]*';
const PATTERN = new RegExp(`^((${types})/${slug}|\\d+-(${types})-${slug}|main|renovate/.+|dependabot/.+)$`);

const branch = process.argv[2] ?? '';
if (!PATTERN.test(branch)) {
  console.error(`Branch name does not follow the convention: "${branch}"`);
  console.error(
    `Use "<type>/<summary>" (e.g. feat/bulk-export) or create it from an issue titled "<type>: <summary>".`,
  );
  console.error(`Types: ${TYPES.join(', ')}. Use lowercase letters, digits, ".", "_" and "-".`);
  process.exit(1);
}
