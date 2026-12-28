export function normalizePath(path: string): string {
  const trimmed = (path || '/').trim();
  if (!trimmed || trimmed === '/') return '/';
  const withLead = trimmed.startsWith('/') ? trimmed : `/${trimmed}`;
  const stripped = withLead.replace(/\/+$/, '');
  return stripped || '/';
}

/**
 * Segment-safe active route check:
 * - '/' matches only '/'
 * - '/tools/image' matches '/tools/image' and '/tools/image/sub', NEVER '/tools/image-merge'
 */
export function isRouteActive(currentPath: string, targetHref: string): boolean {
  const current = normalizePath(currentPath);
  const target = normalizePath(targetHref);
  if (target === '/') return current === '/';
  return current === target || current.startsWith(`${target}/`);
}

export function getNormalizedBasePath(): string {
  const raw = (process.env.NEXT_PUBLIC_BASE_PATH || '').trim();
  if (!raw || raw === '/') return '';
  const withLead = raw.startsWith('/') ? raw : `/${raw}`;
  return withLead.replace(/\/+$/, '');
}