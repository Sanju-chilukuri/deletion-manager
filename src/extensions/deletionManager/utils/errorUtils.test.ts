import { toFriendlyError } from './errorUtils';

function mockResponse(status: number, headers: Record<string, string> = {}): unknown {
  return {
    status,
    headers: { get: (name: string) => headers[name] ?? null }
  };
}

describe('toFriendlyError', () => {
  it('maps 403 to a permission message', async () => {
    expect((await toFriendlyError(mockResponse(403))).message).toMatch(/permission/i);
  });

  it('maps 404 to a moved-or-deleted message', async () => {
    expect((await toFriendlyError(mockResponse(404))).message).toMatch(/moved or deleted/i);
  });

  it('maps 429 to a throttling message and surfaces Retry-After', async () => {
    const result = await toFriendlyError(mockResponse(429, { 'Retry-After': '30' }));
    expect(result.message).toMatch(/throttling/i);
    expect(result.retryAfterSeconds).toEqual(30);
  });

  it('maps 5xx to a temporary-unavailable message', async () => {
    expect((await toFriendlyError(mockResponse(503))).message).toMatch(/temporarily unavailable/i);
  });

  it('falls back to a generic message for a non-Response error', async () => {
    expect((await toFriendlyError(new Error('network down'))).message).toMatch(/could not be submitted/i);
  });
});
