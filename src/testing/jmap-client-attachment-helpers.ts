// Shared by jmap-client-download-attachment.test.ts and jmap-client-download-urls.test.ts.
// Test-only, and in src/testing/ for the reasons given in mock-calls.ts.

import { JmapClient } from '../jmap-client.js';
import { stubRequests } from './jmap-client-request-helpers.js';

// The message shape these tests read: a text body, an html body, an embedded image the
// server routed into the body lists only, and one genuinely attached file.
export const TEXT_PART = { partId: '1', type: 'text/plain', size: 12 };
const HTML_PART = { partId: '2', type: 'text/html', size: 40 };
export const EMBEDDED_IMAGE = {
  partId: '3', type: 'image/png', size: 2048, blobId: 'blob-logo', cid: 'logo@example.com',
};
export const ATTACHED_FILE = {
  partId: '4', type: 'application/pdf', size: 900, blobId: 'blob-pdf', name: 'report.pdf',
};

export function stubEmail(client: JmapClient, email: any) {
  return stubRequests(client, async () => ({
    methodResponses: [['Email/get', { list: email ? [email] : [] }, 'getEmail']],
  }));
}

export function mixedShapeEmail() {
  return {
    id: 'e1',
    attachments: [ATTACHED_FILE],
    textBody: [TEXT_PART, EMBEDDED_IMAGE],
    htmlBody: [HTML_PART, EMBEDDED_IMAGE],
  };
}
