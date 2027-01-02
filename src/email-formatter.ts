import { stripQuotedText } from './quote-strip.js';
import { buildUnionParts } from './inline-images.js';
import { htmlToText, isBlank } from './body-format.js';
import { quoteDisplayName } from './coerce.js';

// Reason string for `quotedStripSkipped`. Fixed wording so a client can match on it.
// "non-empty" is load-bearing: extractBody cannot tell a missing text/plain part from an
// empty one, so the wording covers both.
export const NO_PLAIN_TEXT_BODY = 'no non-empty plain-text body to strip';

export interface SimplifiedEmail {
  id: string;
  subject: string;
  from: string;
  date?: string;
  sentAt?: string;
  threadId?: string;
  messageId?: string[];
  references?: string[];
  to?: string[];
  cc?: string[];
  bcc?: string[];
  replyTo?: string[];
  inReplyTo?: string[];
  isReply?: boolean;
  // The forwarded original's Message-ID (from X-Forwarded-Message-Id). VERBOSE-tier:
  // list items show forward-ness via isForwarded instead.
  forwardedMessageId?: string[];
  // The JMAP id of the exact stored copy a reply/forward draft was composed from (from
  // X-Fastmail-MCP-Source-Id): the copy send_draft will mark. VERBOSE-tier; absent on
  // drafts made by other clients.
  sourceEmailId?: string;
  isRead?: boolean;
  isFlagged?: boolean;
  isDraft?: boolean;
  isAnswered?: boolean;
  isForwarded?: boolean;
  mailboxes?: string[];
  roles?: string[];
  unresolvedMailboxIds?: string[];
  preview?: string;
  listUnsubscribe?: string[];
  hasAttachment?: boolean;
  bodyText?: string;
  bodyHtml?: string;
  // The HTML's size in bytes: the summed JMAP `size` of the HTML body parts.
  bodyHtmlSize?: number;
  bodyTextSize?: number;
  // bodyText is this server's text rendering of an HTML-only message's HTML (#250).
  bodyTextFromHtml?: true;
  // Quote-stripping signals (#73), emitted ONLY when the caller asked for stripQuoted.
  // Exactly one of the two appears, and neither is ever omitted for being "empty":
  //   quotedBytesStripped: 0 -> the body is verbatim, no marker matched.
  //   quotedBytesStripped: N -> N UTF-8 bytes of quoted history were removed.
  //   quotedStripSkipped     -> stripping did not run; the string says why.
  quotedBytesStripped?: number;
  quotedStripSkipped?: string;
  // Why no bodyText came back (bodyTextUnavailableReason). Set by get_email and by
  // get_thread's includeBodies path, not by simplifyEmail: list reads fetch no bodies.
  bodyTextUnavailable?: string;
  // The lost-update token edit_draft requires before it will write or clear this draft's
  // body. On a get_email read of a draft, exactly one of bodyHash / bodyHashWithheld is
  // present.
  //
  // Set by get_email after simplification, not by simplifyEmail, because whether a hash
  // can be issued depends on what the read asked for: a truncated part, a projected-away
  // body field or a stripQuoted body would make the hash describe something other than
  // the stored draft.
  bodyHash?: string;
  // Why no hash came back, naming the read that would issue one. Without it a draft read
  // with no hash is indistinguishable from a non-draft.
  bodyHashWithheld?: string;
  blobId?: string;
  size?: number;
  keywords?: Record<string, boolean>;
  // Fastmail memo (#266), attached by the read handlers; see attachMemos in src/memo.ts.
  memo?: string;
  memoUnresolved?: true;
  // The message's parts: the JMAP `attachments` array plus the media parts the server
  // routed into the body lists (see buildUnionParts). Present only on the read paths
  // that fetch `attachments` — list/search results carry `hasAttachment` instead.
  attachments?: Array<{
    partId?: string;
    name?: string;
    contentType: string;
    size: number;
    blobId: string;
    // The server routed the part into a body list, or the sender marked it inline.
    // SENDER-DECLARED, like `name` and `contentType`: never a sign the part is safe to
    // skip (#13).
    isInline?: true;
    // The part's Content-ID, verbatim: what a `cid:` reference in the HTML body points
    // at. Omitted when the part has none.
    cid?: string;
  }>;
}

export interface SimplifyOptions {
  includeHtml?: boolean;
  // false: a message with no plain text that is not converted (a draft) returns no bodyHtml,
  // only bodyHtmlSize. get_thread sets it: its simplified read never returns HTML.
  htmlFallback?: boolean;
  // Read a non-draft HTML-only message's HTML as text (#250). Drafts are never converted:
  // edit_draft's bodyHash and bodyEdits work on the stored HTML.
  convertHtmlOnly?: boolean;
  // Remove recognised quoted correspondence from `bodyText` and report how much went
  // (#73). Opt-in per call; the default output is always verbatim. Applies to `bodyText`
  // ONLY — a `bodyHtml` returned alongside it (verbose) is untouched.
  stripQuoted?: boolean;
  // IANA timezone name (e.g. 'America/New_York') to render `date` and `sentAt` in. Takes
  // precedence over the module default set by setDefaultTimezone(); falls back
  // to the host zone when neither is set.
  timezone?: string;
}

// The canonical message-state keywords (RFC 3501/5788/8621), each mapped to the `is*`
// flag it promotes to. Both promotion and the passthrough exclusion (STANDARD_KEYWORDS)
// derive from this one map so they cannot drift (#49).
export const KEYWORD_FLAGS: Record<string, string> = {
  $seen: 'isRead',
  $flagged: 'isFlagged',
  $draft: 'isDraft',
  $answered: 'isAnswered',
  $forwarded: 'isForwarded',
};

const STANDARD_KEYWORDS = new Set(Object.keys(KEYWORD_FLAGS));

// Static deployment config: the timezone all emails render their `date` in,
// resolved once at startup from FASTMAIL_TIMEZONE (see setDefaultTimezone). An
// explicit options.timezone overrides it per call; both unset means host zone.
let defaultTimezone: string | undefined;

export function setDefaultTimezone(tz?: string): void {
  defaultTimezone = tz && tz.trim() ? tz.trim() : undefined;
}

// The same stored value, for paths that INTERPRET a local date (list_calendar_events'
// date-only window). Read from here, never re-derived from the environment, so a calendar
// day and an email's printed `date` cannot disagree. `undefined` means the host zone.
export function getDefaultTimezone(): string | undefined {
  return defaultTimezone;
}

// Format a UTC instant in an explicit zone (or host zone when undefined).
// Throws RangeError for an invalid IANA name — callers handle the fallback.
function renderLocalIso(date: Date, zone: string | undefined): string {
  const parts = new Intl.DateTimeFormat('en-US', {
    timeZone: zone,
    hour12: false,
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
    second: '2-digit',
  }).formatToParts(date);

  const get = (type: string) => parts.find((p) => p.type === type)?.value ?? '';
  const year = get('year');
  const month = get('month');
  const day = get('day');
  // Intl can emit '24' for midnight in some engines; normalize to '00'.
  let hour = get('hour');
  if (hour === '24') hour = '00';
  const minute = get('minute');
  const second = get('second');

  // Second formatter purely to read the offset for this instant/zone.
  const offsetPart = new Intl.DateTimeFormat('en-US', {
    timeZone: zone,
    timeZoneName: 'longOffset',
  })
    .formatToParts(date)
    .find((p) => p.type === 'timeZoneName')?.value ?? '';
  // 'GMT+10:00' / 'GMT-05:30' → '+10:00' / '-05:30'; bare 'GMT' (UTC) → '+00:00'.
  const stripped = offsetPart.replace('GMT', '');
  const offset = stripped === '' ? '+00:00' : stripped;
  // A local-mean-time offset carries seconds, which ISO 8601 and new Date() reject; UTC
  // renders the same instant.
  if (!/^[+-]\d\d:\d\d$/.test(offset)) return renderLocalIso(date, 'UTC');

  return `${year}-${month}-${day}T${hour}:${minute}:${second}${offset}`;
}

// Intl writes a year outside 0001-9999 as it is ("10000", "1"), which no ISO 8601 reader takes.
const LOCAL_ISO = /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d[+-]\d\d:\d\d$/;

// Render a UTC ISO instant as local ISO-8601 with numeric offset, e.g.
// "2026-03-02T08:00:00+10:00". timeZone is an IANA name; invalid/empty falls
// back to the host zone, then to the original UTC string, which is also returned
// when the rendered year is not four digits. Never throws —
// simplifyEmail is a per-email hot path.
export function toLocalIso(utcIso: string, timeZone?: string): string {
  const zone = timeZone || defaultTimezone || undefined;
  const date = new Date(utcIso);
  const render = (z: string | undefined): string => {
    const out = renderLocalIso(date, z);
    return LOCAL_ISO.test(out) ? out : utcIso;
  };
  try {
    return render(zone);
  } catch {
    // Invalid IANA name throws RangeError. Retry with the host zone (bypassing
    // the configured default); if even that fails, hand back the UTC string.
    if (zone) {
      try {
        return render(undefined);
      } catch {
        return utcIso;
      }
    }
    return utcIso;
  }
}

export function formatAddress(addr: { name?: string; email: string }): string {
  if (!addr) return 'unknown';
  return addr.name ? `${addr.name} <${addr.email}>` : addr.email;
}

// formatAddress for a value a caller may pass back as a recipient. formatAddress itself also
// writes a quoted reply's attribution line, where a name is shown without quotes.
function formatPerson(addr: { name?: string; email: string }): string {
  return formatAddress(addr?.name ? { ...addr, name: quoteDisplayName(addr.name) } : addr);
}

// Format a UTC instant as a reply-attribution date in LOCAL time, e.g.
// "Mon, Jun 15, 2026, at 1:29 PM". Returns '' when the instant is absent or unparseable,
// so the caller omits the date rather than print "Invalid Date". Node ICU inserts a
// narrow no-break space (U+202F) before AM/PM, so every Unicode space separator becomes
// an ASCII space to match the captured Fastmail format. Never throws.
export function formatReplyDate(utcIso: string | null | undefined, timezone?: string): string {
  if (!utcIso) return '';
  const date = new Date(utcIso);
  if (Number.isNaN(date.getTime())) return '';
  const zone = timezone || defaultTimezone || undefined;
  const render = (z: string | undefined): string => {
    const datePart = new Intl.DateTimeFormat('en-US', {
      timeZone: z, weekday: 'short', month: 'short', day: 'numeric', year: 'numeric',
    }).format(date);
    // hour:'numeric' + hour12 renders midnight as "12:00 AM" (not "0:00"/"24:00").
    const timePart = new Intl.DateTimeFormat('en-US', {
      timeZone: z, hour: 'numeric', minute: '2-digit', hour12: true,
    }).format(date);
    return `${datePart}, at ${timePart}`.replace(/\p{Zs}/gu, ' ');
  };
  try {
    return render(zone);
  } catch {
    try { return render(undefined); } catch { return ''; }
  }
}

function extractBody(
  parts: any[] | undefined | null,
  bodyValues: Record<string, any> | undefined | null,
  preferType: 'text/plain' | 'text/html'
): string | null {
  if (!parts?.length || !bodyValues) return null;

  const chunks: string[] = [];
  for (const part of parts) {
    // Skip parts that don't match the preferred type (defensive: allow parts with no type)
    if (part.type && part.type !== preferType) continue;
    const bv = bodyValues[part.partId];
    if (!bv?.value) continue;

    let text = bv.value;
    if (bv.isTruncated) text += '\n[body truncated]';
    if (bv.isEncodingProblem) text += '\n[encoding issues detected]';
    chunks.push(text);
  }

  return chunks.length > 0 ? chunks.join('\n') : null;
}

// Typeless parts count, as extractBody reads them.
function isHtmlPart(part: any): boolean {
  return !part?.type || part.type === 'text/html';
}

// From the part sizes rather than the value, so it is the same whether or not this read
// fetched the HTML. 0 when unknown.
function htmlBodyBytes(raw: any): number {
  if (!Array.isArray(raw?.htmlBody)) return 0;
  return raw.htmlBody.reduce(
    (sum: number, p: any) => (isHtmlPart(p) && typeof p.size === 'number' ? sum + p.size : sum),
    0,
  );
}

// bodyTextUnavailable values (#250). Fixed wording, one sentence per cause.
export const BODY_TEXT_UNAVAILABLE = {
  draftHtmlOnly: 'This draft has no plain-text body; get_email returns its HTML.',
  noBody: 'This message has no text or HTML body.',
  htmlNotFetched: 'The HTML could not be fetched on this read; read this message with get_email.',
} as const;

/**
 * A non-draft message with no non-blank text/plain value whose HTML part's value this read
 * does not hold. get_thread fetches only textBody values, so a message with an empty
 * text/plain alternative beside its text/html part arrives in this state.
 */
export function htmlValueMissing(raw: any): boolean {
  if (raw?.keywords?.$draft) return false;
  if (!isBlank(extractBody(raw?.textBody, raw?.bodyValues, 'text/plain'))) return false;
  const values = raw?.bodyValues ?? {};
  return Array.isArray(raw?.htmlBody) && raw.htmlBody.some(
    (p: any) => isHtmlPart(p) && typeof p?.partId === 'string' && !Object.prototype.hasOwnProperty.call(values, p.partId),
  );
}

export function blankHtmlSentence(bytes: number): string {
  const size = bytes > 0 ? ` (${bytes} bytes)` : '';
  return `The HTML has no readable text (it may hold only images or layout); read it with get_email fields:["bodyHtml"]${size}.`;
}

/**
 * Why `simplified` (from simplifyEmail with convertHtmlOnly) has no bodyText, or undefined
 * when it has one.
 */
export function bodyTextUnavailableReason(raw: any, simplified: SimplifiedEmail): string | undefined {
  if (typeof simplified.bodyText === 'string') return undefined;
  const html = extractBody(raw?.htmlBody, raw?.bodyValues, 'text/html');
  const bytes = htmlBodyBytes(raw);
  if (raw?.keywords?.$draft) {
    return html || bytes > 0 ? BODY_TEXT_UNAVAILABLE.draftHtmlOnly : BODY_TEXT_UNAVAILABLE.noBody;
  }
  return html ? blankHtmlSentence(bytes) : BODY_TEXT_UNAVAILABLE.noBody;
}

function addIf<T>(obj: Record<string, any>, key: string, value: T): void {
  if (value === null || value === undefined) return;
  if (Array.isArray(value) && value.length === 0) return;
  obj[key] = value;
}

// Only these specific flags are noise when false — omit them to save tokens.
// Other booleans (including unknown future ones) pass through as-is.
// NOTE: isRead is deliberately NOT here — isRead:false is the only reliable "unread"
// signal (JMAP has no $unseen; absence of $seen is ambiguous), so it's always shown.
const DROP_WHEN_FALSE = new Set(['isReply', 'isFlagged', 'isDraft', 'isAnswered', 'isForwarded', 'hasAttachment']);

function addFlag(obj: Record<string, any>, key: string, value: boolean): void {
  if (!value && DROP_WHEN_FALSE.has(key)) return;
  obj[key] = value;
}

const ENCODED_WORD = /=\?([^?\s]+)\?([QB])\?([^?\s]*)\?=/gi;

// The bytes one encoded word's text stands for, or null when the text is malformed. Base64
// missing only its padding decodes whole; one character over a multiple of four is cut short.
function encodedWordBytes(encoding: string, text: string): Buffer | null {
  if (encoding === 'B') {
    const body = /^([A-Za-z0-9+/]*)={0,2}$/.exec(text)?.[1];
    return body === undefined || body.length % 4 === 1 ? null : Buffer.from(body, 'base64');
  }
  if (/=(?![0-9A-F]{2})|[^\x21-\x7e]/i.test(text)) return null;
  const latin1 = text.replaceAll('_', ' ').replace(/=(..)/g, (_, hex) => String.fromCodePoint(Number.parseInt(hex, 16)));
  return Buffer.from(latin1, 'latin1');
}

interface HeaderPart {
  text: string;
  encoded: boolean;
}

// The header in order, its encoded words decoded, or null when one cannot be. Whitespace
// outside the words is dropped, so any in the result came out of a word.
function decodeEncodedWords(header: string): HeaderPart[] | null {
  const unfolded = header.replace(/\r?\n[ \t]*/g, '');
  const literal = (from: number, to?: number) => unfolded.slice(from, to).replace(/[ \t\r\n]+/g, '');
  // Adjacent words of one charset and encoding are decoded together: a sender may split a
  // multi-byte character across two.
  const runs: Array<{ key: string; charset: string; bytes: Buffer[]; unpadded: boolean } | string> = [];
  let end = 0;
  for (const match of unfolded.matchAll(ENCODED_WORD)) {
    const [word, label, encoding, text] = match;
    const bytes = encodedWordBytes(encoding.toUpperCase(), text);
    if (!bytes) return null;
    const between = literal(end, match.index);
    if (between) runs.push(between);
    end = match.index + word.length;
    // The label may name a language after the charset: `UTF-8*en`.
    const charset = label.split('*')[0];
    const key = `${charset}?${encoding}`.toLowerCase();
    const previous = runs.at(-1);
    const unpadded = encoding.toUpperCase() === 'B' && text.length % 4 !== 0;
    if (typeof previous === 'object' && previous.key === key) {
      // A sender that cut the base64 text itself, not the bytes, leaves both words misread.
      if (previous.unpadded) return null;
      previous.bytes.push(bytes);
      previous.unpadded = unpadded;
    } else {
      runs.push({ key, charset, bytes: [bytes], unpadded });
    }
  }
  runs.push(literal(end));
  try {
    return runs.map((run) => (typeof run === 'string'
      ? { text: run, encoded: false }
      : { text: new TextDecoder(run.charset, { fatal: true }).decode(Buffer.concat(run.bytes)), encoded: true }));
  } catch {
    return null;
  }
}

// What each `<...>` holds, or null when the brackets do not pair up one after another. Both
// brackets of a pair must come from encoded words or both from plain text: plain URLs holding
// `=?` and `?=` can together look like a word that runs from one entry into the next.
function bracketedEntries(parts: HeaderPart[]): string[] | null {
  const tokens = parts.flatMap(({ text, encoded }) => text.split(/([<>])/).map((token) => ({ token, encoded })));
  const entries: string[] = [];
  let entry = '';
  let openedInWord: boolean | null = null;
  for (const { token, encoded } of tokens) {
    if (token === '<') {
      if (openedInWord !== null) return null;
      openedInWord = encoded;
      entry = '';
    } else if (token === '>') {
      if (openedInWord !== encoded) return null;
      entries.push(entry);
      openedInWord = null;
    } else {
      entry += token;
    }
  }
  return entries;
}

/**
 * The List-Unsubscribe URLs to show. `asUrls` is the server's own parse; upstream Cyrus
 * builds it from the text between each `<` and `>` with encoded words left undecoded, so a
 * raw header holding one is decoded and parsed here. When it does not decode cleanly,
 * `asUrls` is returned unchanged.
 */
export function listUnsubscribeUrls(rawHeader: unknown, asUrls: string[] | null | undefined): string[] | null | undefined {
  if (typeof rawHeader !== 'string' || !rawHeader.includes('=?')) return asUrls;
  const parts = decodeEncodedWords(rawHeader);
  if (!parts) return asUrls;
  const decoded = parts.map((part) => part.text).join('');
  // Text straight after a `>`, other than a separator or a comment, means the `>` belonged to
  // the URL and cut it short.
  if (decoded.includes('=?') || />[^\s,()<>]/.test(decoded)) return asUrls;
  const urls = bracketedEntries(parts)?.filter((url) => url !== '') ?? [];
  // Removing decoded whitespace, control or invisible characters would make a different URL.
  if (urls.length === 0 || urls.some((url) => /[\s\p{Cc}\p{Cf}]/u.test(url))) return asUrls;
  return urls;
}

export function simplifyEmail(raw: any, options?: SimplifyOptions): SimplifiedEmail {
  const result: Record<string, any> = {
    id: raw.id,
    subject: raw.subject || '(no subject)',
    from: raw.from?.length ? formatPerson(raw.from[0]) : 'unknown',
  };

  addIf(result, 'date', raw.receivedAt ? toLocalIso(raw.receivedAt, options?.timezone) : undefined);
  addIf(result, 'sentAt', raw.sentAt ? toLocalIso(raw.sentAt, options?.timezone) : undefined);
  addIf(result, 'threadId', raw.threadId);
  addIf(result, 'messageId', raw.messageId);
  addIf(result, 'references', raw.references);
  addIf(result, 'to', (raw.to ?? []).map(formatPerson));
  addIf(result, 'cc', (raw.cc ?? []).map(formatPerson));
  addIf(result, 'bcc', (raw.bcc ?? []).map(formatPerson));
  addIf(result, 'replyTo', (raw.replyTo ?? []).map(formatPerson));
  addIf(result, 'inReplyTo', raw.inReplyTo);
  addFlag(result, 'isReply', !!(raw.inReplyTo?.length));
  addIf(result, 'forwardedMessageId', raw['header:X-Forwarded-Message-Id:asMessageIds']);
  // asText header values can carry folding whitespace; trim, and treat blank as absent
  // (mirrors readSourceReferences in jmap-source-references.ts).
  const rawSourceId = raw['header:X-Fastmail-MCP-Source-Id:asText'];
  addIf(result, 'sourceEmailId', typeof rawSourceId === 'string' && rawSourceId.trim() !== '' ? rawSourceId.trim() : undefined);
  for (const [kw, flag] of Object.entries(KEYWORD_FLAGS)) {
    addFlag(result, flag, !!(raw.keywords?.[kw]));
  }
  // Two AXES of message metadata, intentionally separate (do not dedupe them): the
  // keyword axis (`is*`, what the message is) and the location axis (`mailboxes`/`roles`,
  // where it is filed, attached by the client layer as non-enumerable `_mailbox*`). They
  // can legitimately diverge: a draft moved to Trash is isDraft:true with roles:["trash"].
  // `mailboxes` and `roles` are NOT parallel arrays: a custom folder has no role.
  // (#10, #49, #53)
  addIf(result, 'mailboxes', raw._mailboxNames);
  addIf(result, 'roles', raw._mailboxRoles);
  addIf(result, 'unresolvedMailboxIds', raw._unresolvedMailboxIds);
  addIf(result, 'preview', raw.preview);
  addIf(result, 'listUnsubscribe', listUnsubscribeUrls(raw['header:List-Unsubscribe'], raw['header:List-Unsubscribe:asURLs']));
  // hasAttachment is suppressed whenever the read fetched `attachments` at all (an empty
  // array counts): the listing is authoritative. The two are NOT interchangeable, since
  // hasAttachment is a server content-or-decoration heuristic (docs/conventions.md): a
  // message whose only image is embedded in its body can report false yet list a part.
  if (!raw.attachments) {
    addFlag(result, 'hasAttachment', !!raw.hasAttachment);
  }
  addIf(result, 'blobId', raw.blobId);
  addIf(result, 'size', raw.size);

  // Surface non-standard keywords (anything not $seen/$flagged/$draft/$answered/$forwarded)
  if (raw.keywords) {
    const nonStandard: Record<string, boolean> = {};
    for (const [key, value] of Object.entries(raw.keywords)) {
      if (!STANDARD_KEYWORDS.has(key) && value) {
        nonStandard[key] = true;
      }
    }
    if (Object.keys(nonStandard).length > 0) {
      result.keywords = nonStandard;
    }
  }
  // An empty memo is omitted, as every empty field is.
  if (raw._memo) result.memo = raw._memo;
  if (raw._memoUnresolved === true) result.memoUnresolved = true;

  const plainText = extractBody(raw.textBody, raw.bodyValues, 'text/plain');
  const bodyHtml = extractBody(raw.htmlBody, raw.bodyValues, 'text/html');
  // A whitespace-only text/plain placeholder counts as no plain text. A conversion that
  // comes out blank leaves no bodyText; the handler says why (bodyTextUnavailableReason).
  const convert = !!options?.convertHtmlOnly && !raw.keywords?.$draft && isBlank(plainText) && !!bodyHtml;
  let bodyText = plainText;
  if (convert) {
    const converted = htmlToText(bodyHtml);
    bodyText = isBlank(converted) ? null : converted;
  }
  const htmlBytes = htmlBodyBytes(raw);

  addIf(result, 'bodyText', bodyText);
  if (convert && bodyText !== null) result.bodyTextFromHtml = true;
  if (options?.includeHtml) {
    addIf(result, 'bodyHtml', bodyHtml);
    if (result.bodyTextFromHtml && htmlBytes > 0) result.bodyHtmlSize = htmlBytes;
  } else if (!convert && !bodyText && bodyHtml && options?.htmlFallback !== false) {
    // A draft (or an unconverted read) with no plain text: the HTML stands in for it.
    addIf(result, 'bodyHtml', bodyHtml);
  } else if (htmlBytes > 0) {
    // The HTML is not returned: its size tells the caller it exists and can be requested.
    result.bodyHtmlSize = htmlBytes;
  }

  // bodyTextSize: compact (list/search) reads fetch the textBody part structure but no
  // bodyValues, so the total text/* size tells a ~256-char `preview` apart from a large
  // message (#59). An upper bound: quoted history is included. Emitted only when no body
  // content is present. A message with no plain text holds its html parts in textBody, and
  // get_email reads it as converted text, so it reports bodyHtmlSize instead (#250).
  if (!bodyText && !bodyHtml && Array.isArray(raw.textBody)) {
    const bytesOf = (matches: (type: string) => boolean): number => raw.textBody.reduce(
      (sum: number, p: any) =>
        typeof p?.type === 'string' && matches(p.type) && typeof p.size === 'number' ? sum + p.size : sum,
      0
    );
    const htmlTextBodyBytes = bytesOf((t) => t === 'text/html');
    if (bytesOf((t) => t === 'text/plain') === 0 && htmlTextBodyBytes > 0) {
      result.bodyHtmlSize ??= htmlTextBodyBytes;
    } else {
      const textBytes = bytesOf((t) => t.startsWith('text/'));
      if (textBytes > 0) addIf(result, 'bodyTextSize', textBytes);
    }
  }

  // Quote stripping (#73) runs on bodyText, converted or not. Any `bodyHtml` above is left
  // verbatim and not counted: HTML quoting has no reliable text-level boundary.
  if (options?.stripQuoted) {
    if (typeof bodyText === 'string') {
      const { text, quotedBytesStripped } = stripQuotedText(bodyText);
      result.bodyText = text;
      result.quotedBytesStripped = quotedBytesStripped;
    } else {
      result.quotedStripSkipped = NO_PLAIN_TEXT_BODY;
    }
  }

  // The part listing is the UNION of `attachments` and the media parts the server routed
  // into the body lists, where some MIME shapes put an embedded image (#13).
  //
  // Computed BESIDE the raw email, never onto it: `raw: true` paths hand `raw` back
  // untouched.
  const attachments = buildUnionParts(raw).map(({ part, inBodyList }) => {
    const att: Record<string, any> = {
      contentType: part.type ?? 'application/octet-stream',
      size: part.size ?? 0,
      blobId: part.blobId,
    };
    if (part.partId) att.partId = part.partId;
    if (part.name) att.name = part.name;
    // Two independent grounds, per RFC 8621 §4.1.4: the routing itself, and the
    // sender's own Content-Disposition. Neither is available on the other's shapes,
    // so both are needed for the flag to mean the same thing on every message.
    if (inBodyList || String(part.disposition ?? '').trim().toLowerCase() === 'inline') {
      att.isInline = true;
    }
    // Verbatim and untruncated: the value has to compare equal to the `cid:` reference
    // in the body and to download_attachment's `cid:` handle, so it is data in a JSON
    // field, not prose. (Prose that echoes a cid renders it through describePart.)
    if (part.cid) att.cid = part.cid;
    return att;
  });
  addIf(result, 'attachments', attachments);

  return result as SimplifiedEmail;
}
