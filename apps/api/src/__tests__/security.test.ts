import { describe, expect, it } from 'vitest';
import {
  isAllowedCorsOrigin,
  parseCorsOrigins,
  resolveCorsOriginHeader,
  resolveInternalControlSecret,
  resolveUserIdHeader,
  toPublicWorkspaceEvent,
} from '../security.js';

describe('API security bootstrap helpers', () => {
  it('parses a comma-separated CORS allowlist and rejects unconfigured origins', () => {
    const allowed = parseCorsOrigins(' https://office.example , http://localhost:4120, ');
    expect(isAllowedCorsOrigin(undefined, allowed)).toBe(true);
    expect(isAllowedCorsOrigin('https://office.example', allowed)).toBe(true);
    expect(isAllowedCorsOrigin('https://evil.example', allowed)).toBe(false);
  });

  it('supports an explicit wildcard only when configured', () => {
    expect(isAllowedCorsOrigin('https://any.example', parseCorsOrigins('*'))).toBe(true);
    expect(isAllowedCorsOrigin('https://any.example', parseCorsOrigins(''))).toBe(false);
  });

  it('does not reflect an unconfigured origin from manual SSE/MCP responses', () => {
    const allowed = parseCorsOrigins('https://office.example');
    expect(resolveCorsOriginHeader(undefined, allowed)).toBe('*');
    expect(resolveCorsOriginHeader('https://office.example', allowed)).toBe('https://office.example');
    expect(resolveCorsOriginHeader('https://evil.example', allowed)).toBeUndefined();
  });

  it('never silently selects the seed user unless the development escape hatch is enabled', () => {
    expect(resolveUserIdHeader(undefined, false)).toBeUndefined();
    expect(resolveUserIdHeader('  11111111-1111-4111-8111-111111111111  ', false)).toBe(
      '11111111-1111-4111-8111-111111111111',
    );
    expect(resolveUserIdHeader('not-a-uuid', false)).toBeUndefined();
    expect(resolveUserIdHeader('not-a-uuid', true)).toBeUndefined();
    expect(resolveUserIdHeader(undefined, true)).toBeNull();
  });

  it('prefers the current internal secret while accepting the documented legacy name', () => {
    expect(resolveInternalControlSecret(' current ', 'legacy')).toBe('current');
    expect(resolveInternalControlSecret(undefined, ' legacy ')).toBe('legacy');
    expect(resolveInternalControlSecret(undefined, undefined)).toBe('');
  });

  it('strips sensitive workspace metadata from the public refresh hint', () => {
    expect(
      toPublicWorkspaceEvent({
        type: 'doc.moved',
        ts: 123,
        actorId: 'user-id',
        docId: 'doc-id',
        docTitles: ['秘密合同'],
      }),
    ).toEqual({ type: 'doc.moved', ts: 123 });
  });
});
