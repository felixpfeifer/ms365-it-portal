interface PortalConfig {
  name: string;
  icon?: string;
  clientId?: string;
  tenantId?: string;
  hosted: boolean;
}

export let portal: PortalConfig = {
  name: import.meta.env?.VITE_PORTAL_NAME?.trim() || 'AStA IT Portal',
  icon: /^https:\/\//i.test(import.meta.env?.VITE_PORTAL_ICON ?? '') ? import.meta.env.VITE_PORTAL_ICON : undefined,
  clientId: import.meta.env?.VITE_CLIENT_ID,
  tenantId: import.meta.env?.VITE_TENANT_ID,
  hosted: import.meta.env?.VITE_HOSTED_BUILD === '1',
};

export async function loadPortal() {
  try {
    const response = await fetch('/api/portal', { signal: AbortSignal.timeout(5_000) });
    if (response.ok && response.headers.get('Content-Type')?.includes('application/json')) {
      portal = { ...portal, ...(await response.json()) };
    } else if (portal.hosted) {
      throw new Error('Unable to load the portal configuration');
    }
  } catch (error) {
    if (portal.hosted) throw error;
  }
  document.title = portal.name;
  if (portal.icon) {
    const favicon = document.createElement('link');
    favicon.rel = 'icon';
    favicon.href = portal.icon;
    favicon.referrerPolicy = 'no-referrer';
    document.head.append(favicon);
  }
}
