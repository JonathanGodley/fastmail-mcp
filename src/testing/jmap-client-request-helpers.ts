// Shared by most of the jmap-client-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { mock } from 'node:test';
import { JmapClient } from '../jmap-client.js';
import type { JmapRequest } from '../jmap-protocol.js';

// ---------- helpers ----------

export const ACCOUNT_ID = 'acct-123';

/**
 * Install a stub over the client's single outbound seam and hand back the mock.
 *
 * The implementation parameter is declared with the request even where a caller's
 * stub ignores it. node:test types the mock it returns from the real method AND the
 * implementation, so an implementation taking no arguments records its arguments as
 * a union with the empty tuple — and every assertion that reads the request back is
 * then reading something the compiler must treat as possibly undefined.
 */
export function stubRequests(client: JmapClient, impl: (request: JmapRequest) => Promise<any>) {
  return mock.method(client, 'makeRequest', impl);
}

/** A mock installed over `makeRequest`, as the read helpers see it. */
export type RequestMock = ReturnType<typeof stubRequests>;

export function stubMakeRequest(client: JmapClient, response: any) {
  stubRequests(client, async () => response);
}
