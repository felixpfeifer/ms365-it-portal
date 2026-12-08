export async function resolve(specifier, context, nextResolve) {
  if (specifier === '../auth/msal' && context.parentURL?.includes('/src/api/')) {
    return {
      url:
        'data:text/javascript,' +
        encodeURIComponent(
          `export const authMode = 'azcli'; export const GRAPH_SCOPES = []; export const EXO_SCOPES = []; export const authHeaders = async () => ({ 'X-Portal': '1' }); export const currentAccount = () => ({ tenantId: 'tenant', username: 'admin@example.com' });`,
        ),
      shortCircuit: true,
    };
  }
  if (specifier.startsWith('.') && !/\.[a-z]+$/i.test(specifier)) {
    return nextResolve(specifier + '.ts', context);
  }
  return nextResolve(specifier, context);
}
