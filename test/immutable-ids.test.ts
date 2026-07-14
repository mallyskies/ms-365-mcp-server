import { describe, expect, it } from 'vitest';

describe('GraphClient immutable id header', () => {
  it('sends Prefer: IdType="ImmutableId" by default on every request', async () => {
    const { default: GraphClient } = await import('../src/graph-client.js');

    let capturedHeaders: Record<string, string> | undefined;
    const originalFetch = global.fetch;
    global.fetch = (async (_url: unknown, init?: { headers?: Record<string, string> }) => {
      capturedHeaders = init?.headers;
      return new Response(JSON.stringify({ id: 'some-id' }), {
        status: 200,
        headers: { 'content-type': 'application/json' },
      });
    }) as typeof fetch;

    try {
      const mockAuth = { getToken: async () => 'fake-token' };
      const mockSecrets = { clientId: 'x', tenantId: 'common', cloudType: 'global' };
      const client = new GraphClient(
        mockAuth as Parameters<typeof GraphClient>[0],
        mockSecrets as Parameters<typeof GraphClient>[1],
        'json'
      );

      await client.makeRequest('/me/messages/some-id/move', {
        method: 'POST',
        body: JSON.stringify({ destinationId: 'inbox' }),
      });

      expect(capturedHeaders).toBeDefined();
      expect(capturedHeaders?.['Prefer']).toBe('IdType="ImmutableId"');
    } finally {
      global.fetch = originalFetch;
    }
  });

  it('combines with, rather than overwrites, a Prefer header a caller already set', async () => {
    // graph-tools.ts sets its own Prefer header for outlook.timezone /
    // outlook.body-content-type on some endpoints, passed through
    // options.headers. Without combining, that would silently clobber the
    // immutable-id default for exactly the read calls most likely to feed a
    // later action (list a message, then act on it).
    const { default: GraphClient } = await import('../src/graph-client.js');

    let capturedHeaders: Record<string, string> | undefined;
    const originalFetch = global.fetch;
    global.fetch = (async (_url: unknown, init?: { headers?: Record<string, string> }) => {
      capturedHeaders = init?.headers;
      return new Response(JSON.stringify({ value: [] }), {
        status: 200,
        headers: { 'content-type': 'application/json' },
      });
    }) as typeof fetch;

    try {
      const mockAuth = { getToken: async () => 'fake-token' };
      const mockSecrets = { clientId: 'x', tenantId: 'common', cloudType: 'global' };
      const client = new GraphClient(
        mockAuth as Parameters<typeof GraphClient>[0],
        mockSecrets as Parameters<typeof GraphClient>[1],
        'json'
      );

      await client.makeRequest('/me/messages', {
        headers: { Prefer: 'outlook.body-content-type="text"' },
      });

      expect(capturedHeaders?.['Prefer']).toBe(
        'outlook.body-content-type="text", IdType="ImmutableId"'
      );
    } finally {
      global.fetch = originalFetch;
    }
  });
});
