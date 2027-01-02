import type { DAVCalendarObject, DAVClient, DAVResponse } from 'tsdav';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { assertDavOk, davCall, isAddressedResourceMissing, readCalendarObjects } from './caldav-dav-answers.js';
import type { CalendarObjectMatch } from './caldav-dav-answers.js';
import { recordText, textAsStored } from './caldav-event-reminders.js';
import { recordAsHeld } from './caldav-series-clock.js';
import { mayHaveMailed } from './caldav-series-people.js';
import { storesSeriesAs, wholeRecord } from './caldav-stored-state.js';
import { isSameRecord } from './caldav-urls.js';
import type { JudgedWrite, SeriesMail } from './caldav-write-results.js';
import { echoCallerText, toolJson } from './coerce.js';

export type RecordWriteClient = Pick<CalendarClientMembers, 'readRecord' | 'config' | 'judgeWrite'>;

/** A write to a series, in whole or in part, or one that can mail an event's guests, that was sent and not done, with the record as it was before it (#146, #304). Also a delete of a task (#197). */
export class SeriesWriteError extends Error {
  readonly previousICalendar: string;
  constructor(message: string, previousICalendar: string) {
    super(message);
    this.name = 'SeriesWriteError';
    this.previousICalendar = previousICalendar;
  }
}

const readAs = (isChanged?: true) => `read as ${isChanged ? 'still stored (changed since it was first read)' : 'unchanged'} just afterwards`;
const changedNotDeleted = (noun: 'event' | 'series') => `The ${noun} has changed since it was first read, and nothing was deleted.`;

/** The tool result of a `SeriesWriteError`: `message`, which the caller has redacted, and the record as data. */
export function seriesWriteErrorResult(message: string, err: SeriesWriteError): { isError: true; content: Array<{ type: 'text'; text: string }> } {
  return { isError: true, content: [{ type: 'text', text: message }, { type: 'text', text: toolJson({ previousICalendar: err.previousICalendar }) }] };
}

/**
 * The record's own url read again. `gone` only when a read that succeeded says so of this
 * record, or holds no record at all; tsdav raises one error for that and for a read that itself
 * got a 404, so the answer is looked at again. Neither is set when the answer does not say.
 */
export async function readRecord(client: DAVClient, { calendar, object }: Pick<CalendarObjectMatch, 'calendar' | 'object'>): Promise<{ held?: DAVCalendarObject; gone?: true }> {
  const isWanted = (url: unknown) => isSameRecord(object.url, url, calendar.url);
  let answer: DAVResponse[] | undefined;
  try {
    const objects = await readCalendarObjects(client, calendar, { objectUrls: [object.url] }, (entries) => { answer = entries; });
    const held = objects.find(o => isWanted(o.url));
    return held ? { held } : answer && objects.length === 0 ? { gone: true } : {};
  } catch (err) {
    if (!answer || !isAddressedResourceMissing(err)) throw err;
    if (answer.some(entry => isWanted(entry.href) && (entry.status === 404 || entry.status === 410))) return { gone: true };
    throw err;
  }
}

/**
 * Send a write of a whole record and judge it by what the server then stores: an error or a lost
 * answer can hide a write that landed, and a success one that did not. `before` is the record as
 * it was, undefined for a create, and `written` the one sent, undefined for a delete.
 * `readsRefusal` is for a write whose refusal would have another record taken away: a request sent
 * twice on its way can be stored the first time and refused the second. `trustsSuccess` reads
 * nothing back after a success. `noun` is what the record is called, `op` the verb of an error, and `holds` says whether a
 * record read back is the one written.
 */
export async function judgeWrite(
  caldav: RecordWriteClient, client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>, before: string | undefined, written: string | undefined, send: () => Promise<unknown>,
  { readsRefusal = false, trustsSuccess = false, noun = 'series', holds = storesSeriesAs, op }: { readsRefusal?: boolean; trustsSuccess?: boolean; noun?: 'series' | 'event'; holds?: typeof storesSeriesAs; op?: string },
): Promise<JudgedWrite> {
  let answer: unknown;
  let sendError: Error | undefined;
  let refusal: string | undefined;
  try {
    answer = await davCall(send);
    assertDavOk(answer, `${op ?? (before === undefined ? 'create' : written === undefined ? 'delete' : 'update')} calendar event`);
  } catch (err) {
    const status = (answer as { status?: number } | undefined)?.status;
    if (status && status < 500) refusal = (err as Error).message;
    if (refusal !== undefined && !readsRefusal) return { state: 'refused', message: refusal };
    sendError = err as Error;
  }
  if (trustsSuccess && !sendError) return { state: 'done' };

  const asItWas: JudgedWrite = refusal === undefined ? { state: 'unchanged', sendError } : { state: 'refused', message: refusal };
  try {
    const read = await caldav.readRecord(client, match);
    const { held } = read;
    const told = held?.data;
    if (read.gone) {
      if (written === undefined) return { state: 'done' };
      return before === undefined ? asItWas : { state: 'unknown', sendError, why: 'the calendar server no longer holds the event' };
    }
    if (typeof told !== 'string') return { state: 'unknown', sendError, why: 'the read that would show it did not return the event' };
    if (written !== undefined && holds(told, written, caldav.config.username)) return { state: 'done', held };
    if (before !== undefined && recordText(told) === recordText(before)) return asItWas;
    if (written === undefined) return { ...asItWas, isChanged: true };
    return { state: 'unknown', sendError, held, why: `what the calendar server now holds is ${before === undefined ? 'not' : `neither the ${noun} as it was nor`} what was asked for` };
  } catch {
    return { state: 'unknown', sendError, why: 'the read that would show it failed' };
  }
}

/**
 * Send a write of one event that is a create or can send mail: a failure is read back, since it
 * may hide a write that was done, and one that a read shows done is no failure. `warning` ends
 * the error where the write may yet have been done.
 */
export async function sendEventWrite(
  caldav: RecordWriteClient, client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>, before: string | undefined, written: string | undefined, send: () => Promise<unknown>, warning: string,
): Promise<void> {
  const judged = await caldav.judgeWrite(client, match, before, written, send, { readsRefusal: true, trustsSuccess: true, noun: 'event' });
  if (judged.state === 'done') return;
  if (judged.state === 'refused') throw new Error(judged.isChanged ? `${judged.message}. ${changedNotDeleted('event')}` : judged.message);
  const { message } = judged.sendError!;
  const failure = `${judged.state === 'unchanged'
    ? `${message}. The event ${before === undefined ? 'read as not stored just afterwards' : readAs(judged.isChanged)}, but the ${written === undefined ? 'delete' : 'write'} may still land`
    : `${message}, and ${judged.why}, so whether the event is ${written === undefined ? 'deleted' : 'stored as asked'} is unknown`}. ${warning}`;
  throw before === undefined ? new Error(failure) : new SeriesWriteError(failure, wholeRecord(before));
}

/**
 * `judgeWrite` for a write that is the whole of a call: undefined when it was done; the sentence
 * that leads the result when that cannot be told; a `SeriesWriteError` when it was not. `reach` is
 * what of the series the call was for. A refusal of a write that could mail is read too, for the
 * reason `judgeWrite` gives.
 */
export async function settleSeriesWrite(
  caldav: RecordWriteClient, client: DAVClient, match: CalendarObjectMatch, title: string, written: string | undefined, send: () => Promise<unknown>, mail: SeriesMail,
  { verb, reach, holds, look = 'check it with list_calendar_events' }: { verb: 'update' | 'delete' | 'answer'; reach: string; holds?: typeof storesSeriesAs; look?: string } = { verb: written === undefined ? 'delete' : 'update', reach: 'every occurrence' },
): Promise<string | undefined> {
  const before = recordAsHeld(match);
  const judged = await caldav.judgeWrite(client, match, before, written, send, { readsRefusal: mail.isOn, holds, op: verb });
  const failed = (message: string) => new SeriesWriteError(message, wholeRecord(before));
  if (judged.state === 'done') return undefined;
  if (judged.state === 'refused') throw failed(judged.isChanged ? `${judged.message}. ${changedNotDeleted('series')}` : judged.message);
  const { sendError } = judged;
  if (judged.state === 'unchanged') {
    throw failed((sendError
      ? `${sendError.message}. The series ${readAs(judged.isChanged)}, but the write`
      : `The calendar server ${verb === 'answer' ? 'took' : 'answered'} the ${verb} as a success, but "${echoCallerText(title)}" ${readAs(judged.isChanged)}. The write`)
      + ` may still land: ${look} before trying again.${mayHaveMailed(mail)}`);
  }
  return `Not confirmed: the ${verb} ${verb === 'answer' ? 'to' : 'of'} ${reach} of "${echoCallerText(title)}" ${sendError ? `gave an error (${sendError.message})` : 'was sent'}, `
    + `and ${judged.why}, so whether it was done is unknown; ${look}.${mayHaveMailed(mail)}`;
}

/**
 * Put a record back as it was before this call's write, only while it is still what that write
 * stored, and say how it stands then; undefined unless a read then shows the earlier text. The
 * write's own etag proves that it is still what was stored. The server leaves it out for some
 * records (derived from the Cyrus source: one that follows the calendar's default reminders is
 * one), and any etag read later could be another client's, so without it the record and its etag
 * are read together and the text must be the one sent.
 */
export async function restoreRecord(
  caldav: RecordWriteClient, client: DAVClient, match: CalendarObjectMatch, put: (obj: DAVCalendarObject) => Promise<unknown>,
  record: { before: string; written: string }, answer: unknown,
): Promise<string | undefined> {
  const { object } = match;
  const text = textAsStored;
  const readRecord = async () => (await davCall(() => caldav.readRecord(client, match))).held;
  try {
    let etag = (answer as { headers?: { get?: (name: string) => string | null } })?.headers?.get?.('etag');
    if (!etag) {
      const held = await readRecord();
      if (text(held?.data) === text(record.before)) return 'is stored as it was';
      if (text(held?.data) !== text(record.written)) return undefined;
      etag = held?.etag;
    }
    if (!etag) return undefined;
    await put({ ...object, data: record.before, etag }).catch(() => undefined);
    return text((await readRecord())?.data) === text(record.before) ? 'was put back as it was' : undefined;
  } catch {
    return undefined;
  }
}
