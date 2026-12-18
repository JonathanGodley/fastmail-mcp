import { coerceBool, InvalidInputError, toolJson } from './coerce.js';
import { BODY_TEXT_UNAVAILABLE, NO_PLAIN_TEXT_BODY, bodyTextUnavailableReason, htmlValueMissing, simplifyEmail } from './email-formatter.js';
import type { SimplifiedEmail } from './email-formatter.js';
import { parseEmailFields, projectCompactEmail, projectEmail } from './field-projection.js';
import { assertStripQuotedNotRaw } from './quote-strip.js';
import { attachMemos, wantsMemo } from './memo.js';
import type { MemoAccess } from './memo.js';

// The client surface get_thread needs. JmapClient satisfies it structurally.
export interface ThreadClient {
  getThread(
    threadId: string,
    includeDrafts?: boolean,
    includeBodies?: boolean,
    fetchMissingHtml?: boolean,
  ): Promise<{ emails: any[]; hiddenDraftCount: number }>;
  memoAccess(): Promise<MemoAccess>;
}

// Total plain-text body bytes one get_thread response may carry (#74), roughly 25k tokens.
// It ERRORS rather than truncates: a silently shortened body is indistinguishable from a
// short message.
export const THREAD_BODY_BYTE_CAP = 100_000;

const LARGEST_LISTED = 3;

function byteLength(s: string): number {
  return Buffer.byteLength(s, 'utf8');
}

// Per-message body byte counts, largest first, for the cap check and its error message.
function bodyByteEntries(sizes: Array<{ id: string; bytes: number }>) {
  return [...sizes].sort((a, b) => b.bytes - a.bytes);
}

// The remedy has to be one the caller can actually run from where they are: on the raw
// path "retry with stripQuoted:true" would be rejected by assertStripQuotedNotRaw, so the
// raw case gets its own wording.
function overCapRemedy(mode: { stripQuoted: boolean; raw: boolean }): string {
  if (mode.raw) {
    return 'raw returns JMAP unmodified and cannot be stripped, so drop raw and retry with stripQuoted:true, or fetch the messages individually with get_email.';
  }
  if (mode.stripQuoted) {
    return 'Quoted history was already stripped, so fetch these messages individually with get_email (run get_thread without includeBodies for the id list).';
  }
  return 'Retry with stripQuoted:true to drop the repeated quoted history, or fetch the messages individually with get_email.';
}

export function assertThreadBodiesWithinCap(
  sizes: Array<{ id: string; bytes: number }>,
  mode: { stripQuoted: boolean; raw: boolean },
): void {
  const total = sizes.reduce((sum, s) => sum + s.bytes, 0);
  if (total <= THREAD_BODY_BYTE_CAP) return;

  const largest = bodyByteEntries(sizes)
    .slice(0, LARGEST_LISTED)
    .map((s) => `${s.id} (${s.bytes} bytes)`)
    .join(', ');
  const remedy = overCapRemedy(mode);

  throw new InvalidInputError(
    `Thread bodies total ${total} bytes across ${sizes.length} message(s), over the ${THREAD_BODY_BYTE_CAP}-byte limit for a single get_thread response. ` +
    `${remedy} Largest: ${largest}.`,
  );
}

// Raw-path body size: everything Email/get returned in bodyValues. On an HTML-only message
// that includes the HTML value, which the simplified path never returns (#249).
function rawBodyBytes(emails: any[]): Array<{ id: string; bytes: number }> {
  return emails.map((e: any) => ({
    id: e?.id ?? '(unknown id)',
    bytes: Object.values(e?.bodyValues ?? {}).reduce(
      (sum: number, bv: any) => sum + byteLength(typeof bv?.value === 'string' ? bv.value : ''),
      0,
    ),
  }));
}

export async function readThread(args: any, client: ThreadClient): Promise<string> {
  const { threadId } = args ?? {};
  const raw = coerceBool(args?.raw, 'raw') ?? false;
  const includeDrafts = coerceBool(args?.includeDrafts, 'includeDrafts') ?? false;
  const includeBodies = coerceBool(args?.includeBodies, 'includeBodies') ?? false;
  const stripQuoted = coerceBool(args?.stripQuoted, 'stripQuoted') ?? false;

  assertStripQuotedNotRaw(stripQuoted, raw);
  // Validated before the fetch, and rejected with raw for the same reason as the other
  // read tools: raw is untransformed JMAP, whose field names differ (#69).
  const fields = parseEmailFields(args?.fields, { raw });
  // Rejected rather than ignored: a silent no-op would let a caller believe it read
  // stripped bodies when it read previews.
  if (stripQuoted && !includeBodies) {
    throw new InvalidInputError(
      'stripQuoted has nothing to strip without includeBodies: get_thread returns no bodies by default. ' +
      'Set includeBodies:true, or drop stripQuoted.',
    );
  }

  // Not on raw: its output stays the unmodified JMAP response, and its byte cap with it.
  const { emails, hiddenDraftCount } = await client.getThread(threadId, includeDrafts, includeBodies, includeBodies && !raw);

  if (raw) {
    // No draft note on raw, so the output stays parseable JSON; a raw consumer can pass
    // includeDrafts itself. The size cap still applies: it guards the response, not the
    // formatting.
    if (includeBodies) assertThreadBodiesWithinCap(rawBodyBytes(emails), { stripQuoted: false, raw: true });
    return toolJson(emails);
  }

  if (wantsMemo(fields)) await attachMemos(emails, () => client.memoAccess());
  const simplified: SimplifiedEmail[] = emails.map((e: any) =>
    simplifyEmail(e, { stripQuoted, htmlFallback: false, convertHtmlOnly: true }));

  if (includeBodies) {
    // Set before projection so the reason rides along with a projected bodyText.
    simplified.forEach((msg, i) => {
      // Checked first: a whitespace-only text/plain value would otherwise be returned as
      // the body of a message whose real body is the HTML that did not arrive.
      if (htmlValueMissing(emails[i])) {
        delete msg.bodyText;
        delete msg.bodyTextFromHtml;
        if (stripQuoted) {
          delete msg.quotedBytesStripped;
          msg.quotedStripSkipped = NO_PLAIN_TEXT_BODY;
        }
        msg.bodyTextUnavailable = BODY_TEXT_UNAVAILABLE.htmlNotFetched;
        return;
      }
      if (typeof msg.bodyText !== 'string') msg.bodyTextUnavailable = bodyTextUnavailableReason(emails[i], msg);
    });
  }

  // Projection runs BEFORE the cap so the cap measures what is actually returned:
  // a caller who projected bodyText away gets the small response they asked for, not
  // an error about bytes that never reach the output.
  const projected = simplified.map((m) => (includeBodies ? projectEmail(m, fields) : projectCompactEmail(m, fields)));

  if (includeBodies) {
    assertThreadBodiesWithinCap(
      // Ids come from the pre-projection objects so the over-cap error can still name
      // the largest messages when the caller didn't project id.
      projected.map((m, i) => ({ id: simplified[i].id, bytes: byteLength((m as Partial<SimplifiedEmail>).bodyText ?? '') })),
      { stripQuoted, raw: false },
    );
  }

  let text = toolJson(projected);
  if (hiddenDraftCount > 0) {
    text += `\n\nNote: ${hiddenDraftCount} draft(s) in this thread are hidden; set includeDrafts:true to include them.`;
  }
  return text;
}
