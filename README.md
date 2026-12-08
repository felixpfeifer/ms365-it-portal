# AStA IT Portal

[![pipeline](https://gitlab.com/global-dynamics/asta/asta-it-portal/badges/main/pipeline.svg)](https://gitlab.com/global-dynamics/asta/asta-it-portal/-/pipelines)
[![coverage](https://gitlab.com/global-dynamics/asta/asta-it-portal/badges/main/coverage.svg)](https://gitlab.com/global-dynamics/asta/asta-it-portal/-/jobs)
[![release](https://gitlab.com/global-dynamics/asta/asta-it-portal/-/badges/release.svg)](https://gitlab.com/global-dynamics/asta/asta-it-portal/-/releases)

One web UI for Entra ID, Exchange Online, and Microsoft 365. It uses delegated sign-in, so every action runs as **your** admin account and is limited by your own roles.

| Page           | What it does                                                                                                                         |
| -------------- | ------------------------------------------------------------------------------------------------------------------------------------ |
| Dashboard      | Tenant info, counts, your admin roles, license usage                                                                                 |
| Users          | Manage accounts, licenses, department assignments, and Microsoft Teams and channel memberships                                       |
| Departments    | Departments based on the `department` attribute: rename, add/move/remove users, create a dynamic group                               |
| Groups         | Microsoft 365, security, and distribution groups: create, delete, manage members                                                     |
| Mailboxes      | User, shared, room, and equipment mailboxes: create, delete, Full Access and Send As permissions, forwarding, convert, mailbox size  |
| Licenses       | SKUs, assigned and available units, service plans                                                                                    |
| Devices        | Entra-registered and joined devices                                                                                                  |
| Inventory      | Full tenant export (users, guests, groups, devices, apps, roles, CA policies, mailboxes, mail flow, connectors, reports) to JSON/CSV |
| Statistics     | Charts: departments, accounts, growth, sign-in age, licenses, mailbox storage, email activity, service usage                         |
| Graph viewer   | Interactive relationship graph: departments → people, org chart, group memberships                                                   |
| Graph explorer | Raw Microsoft Graph requests                                                                                                         |

## Quick start (Azure CLI login – default)

```bash
az login --allow-no-subscriptions
npm install
npm run dev                  # http://localhost:5173
```

When `.env.local` has no client ID, the portal uses your `az login` session. The local Vite server gets the tokens with `az account get-access-token` and adds them to Graph and Exchange requests itself. The browser never receives a token. The server only listens on localhost and rejects requests that don't send the portal's own header.

The Azure CLI token does not include `Reports.Read.All`. Because of that, usage reports (mailbox sizes, email activity) may be empty in this mode. If you need them, use the app registration below.

## 1. App registration (optional, alternative to az login)

In the Entra admin center, go to **App registrations → New registration**:

1. Set **Supported account types** to _Single tenant_.
2. Under **Redirect URI**, choose platform **Single-page application** and enter `http://localhost:5173/redirect.html`.
3. Under **API permissions → Add → Microsoft Graph → Delegated**, add:
   `User.ReadWrite.All, Group.ReadWrite.All, GroupMember.ReadWrite.All, Directory.Read.All, Device.Read.All, Application.Read.All, Policy.Read.All, Reports.Read.All, AuditLog.Read.All, RoleManagement.Read.Directory, Organization.Read.All, Domain.Read.All, User-PasswordProfile.ReadWrite.All, Mail.Send, Mail.Send.Shared`
4. Under **API permissions → Add → APIs my organization uses → Office 365 Exchange Online → Delegated**, add `Exchange.Manage`.
5. Click **Grant admin consent**.

### Teams and channel access

Add these **Microsoft Graph → Delegated** permissions to the same Entra app registration and grant admin consent. The portal requests them when you open **Manage Teams access**. Use the app registration for this feature.

- `TeamMember.Read.All` and `TeamMember.ReadWriteNonOwnerRole.All` for standard team memberships. [Microsoft Graph team membership](https://learn.microsoft.com/en-us/graph/api/team-list-members?view=graph-rest-1.0)
- `Channel.ReadBasic.All` and `ChannelMember.ReadWrite.All` for channels and their direct memberships. [Microsoft Graph channel membership](https://learn.microsoft.com/en-us/graph/api/channel-post-members?view=graph-rest-1.0)

Open a user account and choose **Teams and channels → Manage Teams access**. Select a team to add or remove the account, then select a channel hosted by that team to manage its direct membership. Standard channels inherit team access. Private channels require membership in the parent team. Shared channels can grant direct access to eligible accounts outside the team. The portal displays inherited access and owner roles as read-only. [Microsoft Teams channel types](https://learn.microsoft.com/en-us/microsoftteams/teams-channels-overview)

## 2. Run

```bash
cp .env.example .env.local   # set VITE_CLIENT_ID and VITE_TENANT_ID
npm install
npm run dev                  # http://localhost:5173
```

To build a production version and serve it locally with the Exchange proxy, run `npm run build && npm run preview`.

## Docker deployment

1. Use the single-tenant SPA registration above and add your deployed URL with `/redirect.html` as a SPA redirect URI. For local Docker testing, add `http://localhost:8080/redirect.html`. Use HTTPS for a deployed address.
2. Copy `.env.example` to `.env`. Set `VITE_CLIENT_ID` and `VITE_TENANT_ID` to the application and directory IDs. Set `PORTAL_ADMIN_GROUP_ID` to the object ID of the Entra group whose members should have access to the shared portal files. The server verifies membership through [Microsoft Graph](https://learn.microsoft.com/en-us/graph/api/directoryobject-checkmembergroups?view=graph-rest-1.0).
3. Set `VITE_PORTAL_NAME` for the sign-in screen, sidebar and browser title. Set `VITE_PORTAL_ICON` to an HTTPS image URL or put your organisation's icon in `user_data` and set the variable to its filename, for example `logo.png`. The icon also serves as the favicon.
4. Create the data directory and start the service with [Docker Compose](https://docs.docker.com/compose/gettingstarted/).

```bash
mkdir -p user_data
docker compose up -d --build
```

By default the host listens at `http://localhost:8080`. Point your HTTPS reverse proxy at `http://127.0.0.1:8080` for a remote deployment. Set `PORTAL_PORT` to change the host port or `PORTAL_BIND_ADDRESS` to bind a different host address. On Linux, if the data directory owner has a UID or GID other than 1000, set `PORTAL_UID` and `PORTAL_GID` to match. The container runs the production UI and Exchange proxy using delegated Microsoft sign-in.

The server seeds missing configuration files on startup. The `./user_data` bind mount keeps existing files across container rebuilds and replacements.

| File                      | Contents                                                  |
| ------------------------- | --------------------------------------------------------- |
| `ranking.json`            | Department hierarchy, manager rules and empty departments |
| `onboarding.json`         | Account defaults, welcome sender and group mappings       |
| `tags.json`               | User tag definitions and protection settings              |
| `organisation-chart.json` | Custom chart and connections, created on first save       |

Back up `user_data` with the deployment. If you have tenant settings from an older checkout, copy its `src/config` JSON files into `user_data` before the first start. Fresh installations use the templates in `defaults/`. Set the onboarding groups, roles and department hierarchy in `user_data` for your tenant. Local development uses the same folder and reads branding from `.env.local` when present. Apply Docker environment changes by running `docker compose up -d` again.

## GitHub releases

The **GitHub Release** workflow builds a preview archive when run manually on a branch. A pushed version tag such as `v1.2.0` builds a versioned archive and attaches it to a draft release. Review and publish the draft from GitHub Releases. [GitHub release documentation](https://docs.github.com/en/repositories/releasing-projects-on-github/managing-releases-in-a-repository)

To build the same archive locally, run `npm ci` and `npm run build:release`. The output is `release/asta-it-portal-preview.tar.gz`. Pass a version tag with `npm run build:release -- v1.2.0` to name a versioned archive.

Extract the deployment archive into a new directory, copy `.env.example` to `.env`, and fill in the Entra settings from the Docker deployment section. Copy in your existing `user_data` if you are upgrading. Start the server with Node.js 24.

```bash
node --env-file=.env server/index.ts
```

## Notes

- **Exchange Online** is called through the REST `InvokeCommand` endpoint used by the ExchangeOnlineManagement v3 PowerShell module. The Vite and Docker servers proxy requests through `/exo` because the endpoint blocks browser CORS.
- The optional welcome email contains the sign-in name and the temporary password. It goes to the secondary address and uses the signed-in administrator by default. To send from a particular mailbox, set `welcomeSender` in `user_data/onboarding.json`. Sending from another mailbox requires delegated `Mail.Send.Shared` and **Send As** (or Full Access) for the administrator on that mailbox: `Add-RecipientPermission account.service@example.org -AccessRights SendAs -Trustee <admin UPN>`. Azure CLI tokens do not include the Mail permissions and fail with "Access is denied"; use the app registration. The secondary address is stored in `otherMails`, not as a mailbox alias.
- On the Users page, **Manager ranking** configures the director, assistant and member role names and each department's manager source. Settings are stored in `user_data/ranking.json` and can be exported as JSON. When saving a user, the first department's rule suggests a manager. Missing or ambiguous matches leave the manual selection in place.
- Each department in `user_data/ranking.json` may set `parent` (the department it reports to), `director` and `assistant` (UPN or user ID). Members report to the assistant, the assistant to the director, and the director to the director of the parent department. Saving ranks, rules or memberships on the Departments page updates the Microsoft manager of every affected user, and the page shows the generated hierarchy chart.
- **User mailboxes** are created by assigning a license that includes Exchange Online. **Shared, room, and equipment mailboxes** are created on the Mailboxes page.
- **Sign-in activity** and **dynamic groups** require Entra ID P1.
- If report data shows hashed names, turn off _Display concealed user, group, and site names_ in M365 admin → Settings → Org settings → Reports.
- Tokens are kept in `sessionStorage` and are removed when the browser tab is closed.

## Tests

On **Mailboxes → Inactive account mail rule**, review the addresses of disabled accounts and apply a tenant-wide rejection rule with a custom message. Previously saved addresses are retained; remove reactivated accounts manually. Shared and service accounts can also have sign-in disabled, so review the list before applying it. Applying the rule clears both mailbox forwarding destinations on matching mailboxes. The list is a snapshot: reopen and apply it after account changes. Existing mail and mailbox permissions are unaffected. Deleted or unlicensed mailboxes may receive Microsoft's standard address-not-found response instead. Changes can take up to 30 minutes. The portal manages the Exchange transport rule named `AStA IT Portal - inactive accounts`; Exchange Administrator permissions are required. See [Microsoft's mail flow rule documentation](https://learn.microsoft.com/en-us/exchange/security-and-compliance/mail-flow-rules/mail-flow-rules).

Use Node.js 24. None of the tests need Azure CLI, credentials or a tenant.

| Command                 | What it runs                                                                                    |
| ----------------------- | ----------------------------------------------------------------------------------------------- |
| `npm test`              | Offline unit tests (`tests/`): Graph and Exchange requests, paging, errors, onboarding, ranking |
| `npm run test:coverage` | The same with a coverage report in `coverage/index.html`                                        |
| `npm run test:e2e`      | Browser tests (`tests/e2e/`) with Playwright using a fictional tenant                           |

The browser tests use the fake tenant in `tests/e2e/tenant.ts` and an isolated data directory under `test-results/`. Any request that would change the tenant fails the test. Run `npx playwright install chromium` once before the first run. The tests build into `dist-e2e/` in Azure CLI mode, even if `.env.local` sets an app registration.

## Development checks

Playwright runs the suite twice: against the production build and against development React, where warnings
about duplicate keys, invalid hooks, and controlled inputs also fail tests. Every test checks for uncaught
browser errors and page crashes. Coverage includes mailbox autocomplete and grants, repeated user edits and
tag saves, protected accounts, group membership changes, table pagination/filtering/CSV export, late responses
after switching users, invalid saved preferences, and recovery from API failures.

Run `npm run test:e2e` locally; GitHub Actions and GitLab CI run it on pushes and merge requests. The tenant is
fictional: these tests never grant real access or modify Microsoft accounts. Ports 4173 and 4174 must be free
so tests use fresh builds. For a faster production-only run, use `npm run test:e2e -- --project=chromium`.
Failed tests save screenshots and traces in `test-results/`, with an HTML report in `playwright-report/`.
Open the report with `npx playwright show-report` or inspect a trace with
`npx playwright show-trace <path-to-trace.zip>`. These checks cover simulated tenant responses; they do not
replace checking live Microsoft API permissions and tenant-specific data.

After `npm ci`, run `npm run hooks:install` once in each clone. It sets the repository's local `core.hooksPath` to `.githooks`:

- **pre-commit** checks formatting, lint and unit tests.
- **commit-msg** requires [Conventional Commits](https://www.conventionalcommits.org/) (`feat(users): …`, `fix: …`), because releases are built from them.

Run `npm run format` to apply formatting, or `npm run format:check`, `npm run lint` and `npm test` separately. The linter disables `no-unused-expressions` to accommodate existing conditional expressions.

## CI/CD on GitLab

`.gitlab-ci.yml` runs on every push and merge request:

| Job                        | Shown in the merge request as                                             |
| -------------------------- | ------------------------------------------------------------------------- |
| `format`, `lint`           | Pass/fail; lint findings in the Code Quality widget                       |
| `unit-tests`               | Test report, coverage percentage, and covered/uncovered lines in the diff |
| `e2e`                      | Test report; the Playwright HTML report, screenshots and traces as files  |
| `audit`                    | Fails on npm advisories of high severity or above                         |
| `sast`, `secret_detection` | GitLab's code scan and leaked-secret scan                                 |
| `build`                    | Production build in `dist/`                                               |
| `commit-style`             | Checks that the MR title is a Conventional Commit (used as squash commit) |

One-time setup in the GitLab project:

1. **Merge requests:** under _Settings → Merge requests_, enable _Pipelines must succeed_ and set _Squash commits_ to _Encourage_ or _Require_. Protect `main` under _Settings → Repository_.
2. **Badges:** under _Settings → General → Badges_, add a pipeline badge (`%{gitlab_server}/%{project_path}/badges/%{default_branch}/pipeline.svg`) and a coverage badge (`…/coverage.svg`), linking to `%{gitlab_server}/%{project_path}/-/pipelines`.
3. **Releases:** create a project access token (_Settings → Access tokens_) with role _Maintainer_ and scopes `api` and `write_repository`, and allow that role to push to `main`. Save it as the masked, protected CI/CD variable `GITLAB_TOKEN`. Every push to `main` then runs `release`: semantic-release picks the next version from the commits since the last tag (`fix` → patch, `feat` → minor, `!` → major), updates `CHANGELOG.md` and `package.json`, tags `vX.Y.Z` and creates a GitLab release. Without the variable, the job is skipped. Without an existing tag the first release is `1.0.0`; tag the current commit `v0.1.0` first to continue from there.
4. **Dependency updates:** create a second project access token (role _Developer_ or higher, scopes `api`, `read_repository`, `write_repository`) and save it as `RENOVATE_TOKEN`. Then add a pipeline schedule (_Build → Pipeline schedules_), for example weekly, with the variable `SCHEDULE_TASK=renovate`. Renovate opens grouped update merge requests according to `renovate.json`; the code checks are skipped in that scheduled pipeline. Optionally add a read-only GitHub token as `GITHUB_COM_TOKEN` so the merge requests include release notes.

CI jobs need runners: on gitlab.com the shared runners work out of the box (CI minutes apply); on a self-managed instance, ask the administrator or register a project runner. Security scanning results appear in more detail on GitLab Ultimate; on other tiers they are available as job artifacts.
