import { test as base, expect, type Route } from '@playwright/test';
import * as tenant from './tenant';

/**
 * Serves the fake tenant for every request the portal makes to its local server (/api/az/account, /graph,
 * /exo), so the tests need no Azure CLI, credentials or network. Requests to change shared portal files
 * or the tenant are recorded and fail the test, unless
 * the test expects it and clears `writes` itself.
 */

interface Fixtures {
  browserErrors: void;
  /** Whether `az login` has a session; false shows the sign-in screen. */
  signedIn: boolean;
  /** Requests that would change the tenant, as "METHOD path". */
  writes: string[];
}

const json = (route: Route, body: unknown, status = 200) => route.fulfill({ status, json: body });

function graphResponse(path: string, search: URLSearchParams): unknown {
  const list = (value: unknown[]) => ({ value });
  const filter = search.get('$filter') ?? '';

  if (path.endsWith('/$count')) {
    const resource = path.split('/')[1];
    if (resource === 'users') {
      if (filter.includes("userType eq 'Guest'")) return tenant.users.filter((u) => u.userType === 'Guest').length;
      if (filter.includes('accountEnabled eq false')) return tenant.users.filter((u) => !u.accountEnabled).length;
      return tenant.users.length;
    }
    return { groups: tenant.groups.length, devices: tenant.devices.length, applications: 3 }[resource] ?? 0;
  }
  if (path === '/organization') return list([tenant.organization]);
  if (path === '/subscribedSkus') return list(tenant.skus);
  if (path === '/domains') return list(tenant.domains);
  if (path === '/users') return list(tenant.users);
  if (path === '/groups') return list(filter ? [] : tenant.groups);
  if (path === '/devices') return list(tenant.devices);
  if (path.startsWith('/me/memberOf')) return list(tenant.directoryRoles);
  return list([]);
}

export const test = base.extend<Fixtures>({
  browserErrors: [
    async ({ page }, use) => {
      const errors: string[] = [];
      page.on('pageerror', (error) => errors.push(error.stack ?? error.message));
      page.on('crash', () => errors.push('Browser page crashed'));
      page.on('console', (message) => {
        // Development React warnings catch invalid reconciliation before it corrupts the UI.
        // Expected HTTP failures are asserted by individual tests instead.
        if (
          /Each child.*unique.*key|same key|Cannot update a component|Maximum update depth|Invalid hook call|hydration|changing.*(uncontrolled|controlled)/i.test(
            message.text(),
          )
        ) {
          errors.push(message.text());
        }
      });
      await use();
      expect(errors, 'uncaught browser errors').toEqual([]);
    },
    { auto: true },
  ],
  signedIn: [true, { option: true }],
  writes: [
    async ({ page, signedIn }, use) => {
      const writes: string[] = [];

      await page.route('**/api/az/account', (route) =>
        signedIn
          ? json(route, { ...tenant.account, type: 'user' })
          : json(route, { error: { code: 'AzCliNotLoggedIn', message: 'Please run "az login".' } }, 401),
      );

      // 404 makes the portal fall back to the ranking defaults bundled with the app.
      await page.route('**/api/ranking', (route) => {
        if (route.request().method() !== 'GET') writes.push(`${route.request().method()} /api/ranking`);
        return json(route, { error: { message: 'Not available in tests' } }, 404);
      });
      await page.route('**/api/chart', (route) => {
        if (route.request().method() !== 'GET') writes.push(`${route.request().method()} /api/chart`);
        return json(route, { error: { message: 'Not available in tests' } }, 404);
      });

      await page.route(
        (url) => /^\/(graph|exo)\//.test(url.pathname),
        (route) => {
          const request = route.request();
          const url = new URL(request.url());
          const method = request.method();

          if (url.pathname.startsWith('/exo/')) {
            const cmdlet: string = request.postDataJSON()?.CmdletInput?.CmdletName ?? '';
            if (!cmdlet.startsWith('Get-')) writes.push(`EXO ${cmdlet}`);
            return json(route, { value: cmdlet === 'Get-Mailbox' ? tenant.mailboxes : [] });
          }

          const path = url.pathname.replace(/^\/graph\/(v1\.0|beta)/, '');
          if (path === '/$batch') {
            const requests: { id: string; url: string }[] = request.postDataJSON().requests;
            return json(route, { responses: requests.map((r) => ({ id: r.id, status: 200, body: { value: [] } })) });
          }
          if (method !== 'GET') {
            writes.push(`${method} ${path}`);
            return route.fulfill({ status: 204 });
          }
          const body = graphResponse(path, url.searchParams);
          return typeof body === 'number'
            ? route.fulfill({ status: 200, contentType: 'text/plain', body: String(body) })
            : json(route, body);
        },
      );

      await use(writes);
      expect(writes, 'the portal changed the tenant without being asked').toEqual([]);
    },
    { auto: true },
  ],
});

export { expect };
