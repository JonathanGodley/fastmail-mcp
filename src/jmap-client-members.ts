// Each area module picks what it uses of the client from here, so that none of them imports the class.

import type { FileHandle } from 'node:fs/promises';
import type { FastmailAuth } from './auth.js';
import type { buildBodyParts } from './body-format.js';
import type { AttachmentInfo } from './jmap-attachment-refs.js';
import type { FilteredQuery } from './jmap-email-filters.js';
import type { LabelRemovalOutcome } from './jmap-label-rules.js';
import type { JmapRequest, JmapResponse, JmapSession, QueryResult } from './jmap-protocol.js';

export interface JmapClientMembers {
  auth: FastmailAuth;
  session: JmapSession | null;
  now: () => number;
  getMethodResult(response: JmapResponse, index: number): any;
  describeSetError(entry: { type: string; description?: string }): string;
  throwSingleSetError(entry: { type: string; description?: string }, action: string): never;
  throwBulkSetError(
    rawNotUpdated: Record<string, { type: string; description?: string } | null>,
    total: number,
    successCount: number,
    action: string,
    trailingNote?: string,
  ): never;
  getListResult(response: JmapResponse, index: number): any[];
  readListResultIfPresent(response: JmapResponse, index: number): any[];
  getQueryResult(response: JmapResponse, queryIndex: number, listIndex: number): QueryResult;
  getSession(): Promise<JmapSession>;
  makeRequest(request: JmapRequest): Promise<JmapResponse>;
  refuseTrashedDraftEdit(filing: any, mailboxes: any[]): void;
  findByExactRole(mailboxes: any[], role: string): any;
  assertSingleUpdated(result: any, id: string, action: string): void;
  setErrorFor(notUpdated: any, id: string): any;
  resolveMailboxId(input?: string, mailboxes?: any[]): Promise<string | undefined>;
  getMailboxes(): Promise<any[]>;
  readMailboxesWithState(): Promise<{ mailboxes: any[]; state?: string }>;
  getIdentities(): Promise<any[]>;
  bodyValueForType(parts: any[] | undefined, mimeType: string, bodyValues: Record<string, any>): string | undefined;
  shapeBodies(textBody?: string, htmlBody?: string): ReturnType<typeof buildBodyParts>;
  readDraftBody(emailId: string): Promise<any>;
  readDraftParts(emailId: string): Promise<any[]>;
  resolveMailboxIdList(inputs: string[], mailboxList?: any[]): Promise<string[]>;
  applyLabelRemoval(emailIds: string[], mailboxIds: string[], callId: string): Promise<LabelRemovalOutcome>;
  getAttachmentInfo(emailId: string, attachmentId: string): Promise<AttachmentInfo>;
  downloadUrlFor(info: AttachmentInfo): Promise<string>;
  safeWritePath(savePath: string, downloadDir?: string): Promise<string>;
  safeReadPath(inputPath: string, attachDir: string | undefined): Promise<{ handle: FileHandle; size: number }>;
  uploadBlob(data: Buffer, contentType: string): Promise<{ blobId: string; type: string; size: number }>;
  fetchAttachmentBuffer(emailId: string, attachmentId: string): Promise<{ buffer: Buffer; url: string } & AttachmentInfo>;
  runFilteredQuery(opts: FilteredQuery): Promise<QueryResult>;
  fillMissingHtmlValues(accountId: string, emails: any[]): Promise<void>;
}
