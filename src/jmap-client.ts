import type { FileHandle } from 'fs/promises';
import type { FastmailAuth } from './auth.js';
import type { AttachmentSpec } from './coerce.js';
import type { ArchiveResult } from './jmap-archive-rules.js';
import { archiveEmails } from './jmap-archive.js';
import { downloadAttachment, downloadAttachmentToFile, downloadUrlFor, fetchAttachmentBuffer, getAttachmentInfo, getEmailAttachments } from './jmap-attachment-downloads.js';
import type { EmailAttachmentsResult } from './jmap-attachment-downloads.js';
import type { AttachmentInfo } from './jmap-attachment-refs.js';
import { MAX_ATTACHMENT_BYTES, MAX_TOTAL_ATTACHMENT_BYTES, uploadAttachments, uploadBlob } from './jmap-attachment-uploads.js';
import type { UploadAttachmentsOptions } from './jmap-attachment-uploads.js';
import { createDraft } from './jmap-create-draft.js';
import type { NewDraftFields } from './jmap-create-draft.js';
import { readDraftBody, readDraftParts, refuseTrashedDraftEdit } from './jmap-draft-edit.js';
import type { UpdateDraftFields, UpdateDraftOptions, UpdateDraftResult } from './jmap-draft-edit.js';
import { bodyValueForType, shapeBodies } from './jmap-draft-parts.js';
import type { AttachmentPart } from './jmap-draft-parts.js';
import { addKeywords, bulkDelete, bulkMarkRead, bulkMove, bulkPinEmails, deleteEmail, markEmailRead, moveEmail, pinEmail } from './jmap-email-changes.js';
import type { EmailListOptions, EmailSearchFilters, FilteredQuery } from './jmap-email-filters.js';
import { fillMissingHtmlValues, getEmailById, getEmailSummaries, getThread } from './jmap-email-read.js';
import { getEmails, runFilteredQuery, searchEmails } from './jmap-email-search.js';
import { DEFAULT_DOWNLOADS_DIR, safeReadPath, safeWritePath, validateSavePath } from './jmap-file-paths.js';
import { getDefaultIdentity, getIdentities } from './jmap-identities.js';
import type { LabelRemovalOutcome, LabelRemovalResult } from './jmap-label-rules.js';
import { addLabels, applyLabelRemoval, bulkAddLabels, bulkRemoveLabels, removeLabels } from './jmap-labels.js';
import { findByExactRole, resolveMailboxId, resolveMailboxIdList } from './jmap-mailbox-resolve.js';
import { createMailbox, deleteMailbox, getAccountSummary, getMailboxes, getMailboxStats, readMailboxesWithState } from './jmap-mailboxes.js';
import { memoAccess } from './jmap-memo-access.js';
import { getListResult, getMethodResult, getQueryResult, readListResultIfPresent } from './jmap-method-results.js';
import type { JmapRequest, JmapResponse, JmapSession, QueryResult } from './jmap-protocol.js';
import { sendDraft } from './jmap-send-draft.js';
import type { SendDraftOutcome } from './jmap-send-draft.js';
import { getSession, makeRequest } from './jmap-session.js';
import { CALLER_FIXABLE_SET_ERROR_TYPES, describeSetError, isCallerFixableSetError, nameEmailIds, throwBulkSetError, throwSingleSetError } from './jmap-set-errors.js';
import { assertSingleUpdated, countAcknowledged, setErrorFor, withUnaccountedFailures } from './jmap-set-results.js';
import { findEmailIdsByMessageId, getEmailMessageId } from './jmap-source-references.js';
import { updateDraft } from './jmap-update-draft.js';
import type { MemoAccess } from './memo.js';

export class JmapClient {
  auth: FastmailAuth;
  session: JmapSession | null = null;

  // `now`: the clock a relative date bound counts from.
  constructor(auth: FastmailAuth, readonly now: () => number = Date.now) {
    this.auth = auth;
  }

  getMethodResult(response: JmapResponse, index: number): any {
    return getMethodResult(response, index);
  }

  describeSetError(entry: { type: string; description?: string }): string {
    return describeSetError(entry);
  }

  private static readonly CALLER_FIXABLE_SET_ERROR_TYPES: ReadonlySet<string> = CALLER_FIXABLE_SET_ERROR_TYPES;

  private static isCallerFixableSetError(type: string): boolean {
    return isCallerFixableSetError(type);
  }

  throwSingleSetError(entry: { type: string; description?: string }, action: string): never {
    return throwSingleSetError(this, entry, action);
  }

  throwBulkSetError(
    rawNotUpdated: Record<string, { type: string; description?: string } | null>,
    total: number,
    successCount: number,
    action: string,
    trailingNote?: string,
  ): never {
    return throwBulkSetError(this, rawNotUpdated, total, successCount, action, trailingNote);
  }

  private static countAcknowledged(submittedIds: string[], updated: any, notUpdated: Record<string, any>): number {
    return countAcknowledged(submittedIds, updated, notUpdated);
  }

  private static withUnaccountedFailures(submittedIds: string[], updated: any, serverNotUpdated: any): Record<string, any> {
    return withUnaccountedFailures(submittedIds, updated, serverNotUpdated);
  }

  getListResult(response: JmapResponse, index: number): any[] {
    return getListResult(this, response, index);
  }

  readListResultIfPresent(response: JmapResponse, index: number): any[] {
    return readListResultIfPresent(this, response, index);
  }

  getQueryResult(response: JmapResponse, queryIndex: number, listIndex: number): QueryResult {
    return getQueryResult(this, response, queryIndex, listIndex);
  }

  async getSession(): Promise<JmapSession> {
    return getSession(this);
  }

  async memoAccess(): Promise<MemoAccess> {
    return memoAccess(this);
  }

  async makeRequest(request: JmapRequest): Promise<JmapResponse> {
    return makeRequest(this, request);
  }

  refuseTrashedDraftEdit(filing: any, mailboxes: any[]): void {
    refuseTrashedDraftEdit(this, filing, mailboxes);
  }

  findByExactRole(mailboxes: any[], role: string): any | undefined {
    return findByExactRole(mailboxes, role);
  }

  assertSingleUpdated(result: any, id: string, action: string): void {
    assertSingleUpdated(this, result, id, action);
  }

  setErrorFor(notUpdated: any, id: string): any | undefined {
    return setErrorFor(notUpdated, id);
  }

  async resolveMailboxId(input?: string, mailboxes?: any[]): Promise<string | undefined> {
    return resolveMailboxId(this, input, mailboxes);
  }

  async getMailboxes(): Promise<any[]> {
    return getMailboxes(this);
  }

  async readMailboxesWithState(): Promise<{ mailboxes: any[]; state?: string }> {
    return readMailboxesWithState(this);
  }

  async createMailbox(input: { name: string; parent?: string }): Promise<{ mailbox: any; created: any; path?: string }> {
    return createMailbox(this, input);
  }

  async deleteMailbox(input: string): Promise<{ deleted: string; deletedMailbox?: any; warning?: string }> {
    return deleteMailbox(this, input);
  }

  async getEmails(opts?: EmailListOptions): Promise<QueryResult> {
    return getEmails(this, opts);
  }

  async getEmailById(id: string): Promise<any> {
    return getEmailById(this, id);
  }

  async getIdentities(): Promise<any[]> {
    return getIdentities(this);
  }

  async getDefaultIdentity(): Promise<any> {
    return getDefaultIdentity(this);
  }

  async createDraft(email: NewDraftFields): Promise<string> {
    return createDraft(this, email);
  }

  bodyValueForType(parts: any[] | undefined, mimeType: string, bodyValues: Record<string, any>): string | undefined {
    return bodyValueForType(parts, mimeType, bodyValues);
  }

  shapeBodies(textBody?: string, htmlBody?: string) {
    return shapeBodies(textBody, htmlBody);
  }

  async updateDraft(emailId: string, updates: UpdateDraftFields, options?: UpdateDraftOptions): Promise<UpdateDraftResult> {
    return updateDraft(this, emailId, updates, options);
  }

  async readDraftBody(emailId: string): Promise<any> {
    return readDraftBody(this, emailId);
  }

  async readDraftParts(emailId: string): Promise<any[]> {
    return readDraftParts(this, emailId);
  }

  async sendDraft(emailId: string): Promise<SendDraftOutcome> {
    return sendDraft(this, emailId);
  }

  async findEmailIdsByMessageId(messageId: string): Promise<string[]> {
    return findEmailIdsByMessageId(this, messageId);
  }

  async getEmailMessageId(emailId: string): Promise<string[] | null> {
    return getEmailMessageId(this, emailId);
  }

  async getEmailSummaries(ids: string[]): Promise<any[]> {
    return getEmailSummaries(this, ids);
  }

  async markEmailRead(emailId: string, read?: boolean): Promise<void> {
    return markEmailRead(this, emailId, read);
  }

  async addKeywords(emailId: string, keywords: string[]): Promise<void> {
    return addKeywords(this, emailId, keywords);
  }

  async pinEmail(emailId: string, pinned?: boolean): Promise<void> {
    return pinEmail(this, emailId, pinned);
  }

  async deleteEmail(emailId: string): Promise<void> {
    return deleteEmail(this, emailId);
  }

  async moveEmail(emailId: string, target: string): Promise<void> {
    return moveEmail(this, emailId, target);
  }

  async archiveEmails(emailIds: string[]): Promise<ArchiveResult> {
    return archiveEmails(this, emailIds);
  }

  async resolveMailboxIdList(inputs: string[], mailboxList?: any[]): Promise<string[]> {
    return resolveMailboxIdList(this, inputs, mailboxList);
  }

  async addLabels(emailId: string, mailboxIds: string[]): Promise<void> {
    return addLabels(this, emailId, mailboxIds);
  }

  private static nameEmailIds(list: string[]): string {
    return nameEmailIds(list);
  }

  async applyLabelRemoval(emailIds: string[], mailboxIds: string[], callId: string): Promise<LabelRemovalOutcome> {
    return applyLabelRemoval(this, emailIds, mailboxIds, callId);
  }

  async removeLabels(emailId: string, mailboxIds: string[]): Promise<LabelRemovalResult> {
    return removeLabels(this, emailId, mailboxIds);
  }

  async bulkAddLabels(emailIds: string[], mailboxIds: string[]): Promise<void> {
    return bulkAddLabels(this, emailIds, mailboxIds);
  }

  async bulkRemoveLabels(emailIds: string[], mailboxIds: string[]): Promise<LabelRemovalResult> {
    return bulkRemoveLabels(this, emailIds, mailboxIds);
  }

  async getEmailAttachments(emailId: string): Promise<EmailAttachmentsResult> {
    return getEmailAttachments(this, emailId);
  }

  async getAttachmentInfo(emailId: string, attachmentId: string): Promise<AttachmentInfo> {
    return getAttachmentInfo(this, emailId, attachmentId);
  }

  async downloadUrlFor(info: AttachmentInfo): Promise<string> {
    return downloadUrlFor(this, info);
  }

  async downloadAttachment(emailId: string, attachmentId: string): Promise<string> {
    return downloadAttachment(this, emailId, attachmentId);
  }

  static readonly DEFAULT_DOWNLOADS_DIR = DEFAULT_DOWNLOADS_DIR;

  static validateSavePath(savePath: string, downloadDir?: string): string {
    return validateSavePath(savePath, downloadDir);
  }

  static async safeWritePath(savePath: string, downloadDir?: string): Promise<string> {
    return safeWritePath(savePath, downloadDir);
  }

  // Goes through the class, as safeReadPath does too, so that a stub on the static takes effect.
  async safeWritePath(savePath: string, downloadDir?: string): Promise<string> {
    return JmapClient.safeWritePath(savePath, downloadDir);
  }

  static readonly MAX_ATTACHMENT_BYTES = MAX_ATTACHMENT_BYTES;

  static readonly MAX_TOTAL_ATTACHMENT_BYTES = MAX_TOTAL_ATTACHMENT_BYTES;

  static async safeReadPath(inputPath: string, attachDir: string | undefined): Promise<{ handle: FileHandle; size: number }> {
    return safeReadPath(inputPath, attachDir);
  }

  async safeReadPath(inputPath: string, attachDir: string | undefined): Promise<{ handle: FileHandle; size: number }> {
    return JmapClient.safeReadPath(inputPath, attachDir);
  }

  async uploadBlob(data: Buffer, contentType: string): Promise<{ blobId: string; type: string; size: number }> {
    return uploadBlob(this, data, contentType);
  }

  async uploadAttachments(
    specs: AttachmentSpec[],
    attachDir: string | undefined,
    allowBlobAttach: boolean,
    options?: UploadAttachmentsOptions,
  ): Promise<AttachmentPart[]> {
    return uploadAttachments(this, specs, attachDir, allowBlobAttach, options);
  }

  async fetchAttachmentBuffer(emailId: string, attachmentId: string): Promise<{ buffer: Buffer; url: string } & AttachmentInfo> {
    return fetchAttachmentBuffer(this, emailId, attachmentId);
  }

  async downloadAttachmentToFile(
    emailId: string,
    attachmentId: string,
    savePath: string,
    downloadDir?: string,
  ): Promise<{ url: string; bytesWritten: number; savedPath: string; replaced: boolean }> {
    return downloadAttachmentToFile(this, emailId, attachmentId, savePath, downloadDir);
  }

  async runFilteredQuery(opts: FilteredQuery): Promise<QueryResult> {
    return runFilteredQuery(this, opts);
  }

  async searchEmails(filters: EmailSearchFilters): Promise<QueryResult> {
    return searchEmails(this, filters);
  }

  async getThread(
    threadId: string,
    includeDrafts?: boolean,
    includeBodies?: boolean,
    fetchMissingHtml?: boolean,
  ): Promise<{ emails: any[]; hiddenDraftCount: number }> {
    return getThread(this, threadId, includeDrafts, includeBodies, fetchMissingHtml);
  }

  async fillMissingHtmlValues(accountId: string, emails: any[]): Promise<void> {
    return fillMissingHtmlValues(this, accountId, emails);
  }

  async getMailboxStats(mailbox?: string): Promise<any> {
    return getMailboxStats(this, mailbox);
  }

  async getAccountSummary(): Promise<any> {
    return getAccountSummary(this);
  }

  async bulkMarkRead(emailIds: string[], read?: boolean): Promise<void> {
    return bulkMarkRead(this, emailIds, read);
  }

  async bulkPinEmails(emailIds: string[], pinned?: boolean): Promise<void> {
    return bulkPinEmails(this, emailIds, pinned);
  }

  async bulkMove(emailIds: string[], target: string): Promise<void> {
    return bulkMove(this, emailIds, target);
  }

  async bulkDelete(emailIds: string[]): Promise<void> {
    return bulkDelete(this, emailIds);
  }
}
