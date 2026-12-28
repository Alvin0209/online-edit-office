/** Small, side-effect-free security helpers shared by API bootstrap and tests. */

const UUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

export function parseCorsOrigins(raw: string): Set<string> {
  return new Set(
    raw
      .split(',')
      .map((origin) => origin.trim())
      .filter(Boolean),
  );
}

export function isAllowedCorsOrigin(origin: string | undefined, allowed: ReadonlySet<string>): boolean {
  return !origin || allowed.has('*') || allowed.has(origin);
}

export function resolveCorsOriginHeader(
  origin: string | undefined,
  allowed: ReadonlySet<string>,
): string | undefined {
  if (!origin) return '*';
  return isAllowedCorsOrigin(origin, allowed) ? origin : undefined;
}

export function resolveInternalControlSecret(
  collabSecret: string | undefined,
  legacySecret: string | undefined,
): string {
  return collabSecret?.trim() || legacySecret?.trim() || '';
}

export function toPublicWorkspaceEvent(event: { type: string; ts: number }): {
  type: string;
  ts: number;
} {
  return { type: event.type, ts: event.ts };
}

export function resolveUserIdHeader(
  userIdHeader: string | undefined,
  allowImplicitUser: boolean,
): string | null | undefined {
  const normalized = typeof userIdHeader === 'string' ? userIdHeader.trim() : '';
  if (normalized) return UUID_RE.test(normalized) ? normalized : undefined;
  return allowImplicitUser ? null : undefined;
}
