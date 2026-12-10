# Contributing

Thanks for helping improve the portal. Bug reports, ideas and pull requests are all welcome.

## Setup

Requirements: Node.js 24 (as in CI) and npm.

```bash
npm ci
npm run hooks:install   # once per clone
npm run dev             # http://localhost:5173
```

See the [README](README.md) for signing in with the Azure CLI or an app registration.

## Before you open a pull request

```bash
npm run format          # or: npm run format:check
npm run lint
npm test
npm run build
npm run test:e2e        # first run: npx playwright install chromium
```

The browser tests use a fictional tenant (`tests/e2e/tenant.ts`) and never touch a real Microsoft 365 tenant. Add or update tests for the behaviour you change.

## Conventions

The git hooks enforce these; CI repeats the checks.

- **Commits** follow [Conventional Commits](https://www.conventionalcommits.org/): `feat(users): bulk export`, `fix: login loop`. Releases and `CHANGELOG.md` are built from them, so use `feat` for features, `fix` for bug fixes, and `!` for breaking changes.
- **Branches** are named `<type>/<summary>`, for example `feat/bulk-export` or `fix/12-login-loop`.
- Allowed types: `feat`, `fix`, `perf`, `refactor`, `docs`, `test`, `build`, `ci`, `chore`, `style`, `revert`.

## Pull requests

- Keep each pull request focused on one change.
- Fill in the pull request template, and add screenshots for UI changes.
- Never include real tenant data, tokens, or `.env` files. Use `example.org` addresses in tests and examples.

## Reporting bugs and security issues

Open a bug report with the issue template. Report security problems privately as described in [SECURITY.md](SECURITY.md).

By contributing, you agree that your contributions are licensed under the [AGPL-3.0](LICENSE).
