# Security policy

This portal signs in with delegated Microsoft 365 admin rights, so a vulnerability can expose tenant data or allow unwanted changes. Please report security problems privately.

## Supported versions

Only the latest release receives security fixes.

## Reporting a vulnerability

**Do not open a public issue.** Use GitHub's private reporting instead:

1. Open the [Security tab](https://github.com/felixpfeifer/ms365-it-portal/security) of this repository.
2. Select **Report a vulnerability** and describe the problem, the affected version, and steps to reproduce it.

You should receive a first response within 7 days. Once a fix is released, the advisory is published and you are credited unless you ask not to be.

## Scope

In scope: the web app (`src/`), the server and Exchange proxy (`server/`), the Docker image, and the release archive.

Out of scope: vulnerabilities in Microsoft Graph, Exchange Online or Entra ID themselves, and problems that need an already compromised admin account or machine.

## Good practice for operators

- Never commit `.env` or `.env.local`; only `.env.example` belongs in the repository.
- Restrict the portal to the admin group set in `PORTAL_ADMIN_GROUP_ID`, and bind the server to `127.0.0.1` behind a reverse proxy with HTTPS.
- Grant the app registration only the delegated permissions listed in the README.
