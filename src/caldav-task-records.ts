import { davRequest } from 'tsdav';
import type { DAVCalendar, DAVCalendarObject, DAVClient } from 'tsdav';
import { matchCollections, namedCollections, TASK_LIST_URL_READ, unwrapDisplayName } from './caldav-calendar-target.js';
import { describeBrokenCollections } from './caldav-collections.js';
import { assertDavOk, calendarLabel, davCall, isAddressedResourceMissing, renderDavRejection, UnreadableDavAnswerError } from './caldav-dav-answers.js';
import type { CalendarQueryFilters } from './caldav-dav-answers.js';
import { AMBIGUOUS_COPY_URL_ECHO_LIMIT, CALENDAR_NAME_LIST_CAP, CALENDAR_URL_ECHO_LIMIT, cutOrAltered } from './caldav-limits.js';
import { readAskedObjects } from './caldav-stored-reads.js';
import type { AskedRead } from './caldav-stored-reads.js';
import type { BrokenCollections } from './caldav-types.js';
import { CALDAV_URL_MATCH_BASE, resolveEventUrlTargets } from './caldav-urls.js';
import { echoCallerText, InvalidInputError } from './coerce.js';
import { countBlocks } from './task-record.js';

// ---- Task lists and tasks as the server holds them (#197) ----
//
// What a stored task means is decided in task-record.ts. Every message here speaks of tasks: the
// event tools' own refusals name calendarId, eventId and list_calendar_events.

/** A task list. `name` is its url where it has no name of its own, so either is a `listId`. */
export interface TaskList {
  name: string;
  url: string;
}

/** A task as the server gave it. `data` or `version` is absent where the server sent none, and then it is not written. */
export interface TaskRecord {
  list: TaskList;
  url: string;
  version?: string;
  data?: string;
}

export const asTaskList = (list: DAVCalendar): TaskList => ({ name: calendarLabel(list), url: list.url });

function asTaskRecord(list: DAVCalendar, { url, etag, data }: DAVCalendarObject): TaskRecord {
  const text = (value: unknown) => (typeof value === 'string' && value.trim() !== '' ? value : undefined);
  const [version, stored] = [text(etag), text(data)];
  return { list: asTaskList(list), url, ...(version !== undefined && { version }), ...(stored !== undefined && { data: stored }) };
}

/**
 * A name as these tools would show it once stored, by the library's own writer and parser: text
 * that looks like a number or a boolean, or that holds an entity, comes back as something else.
 */
export async function nameAsShown(name: string): Promise<string | undefined> {
  const [entry] = await davRequest({
    url: CALDAV_URL_MATCH_BASE,
    init: { method: 'PROPFIND', namespace: 'd', body: { multistatus: { response: { propstat: { prop: { displayname: name } } } } } },
    fetch: async (_url, init) => new Response(init?.body, { status: 207, headers: { 'content-type': 'application/xml' } }),
  });
  return unwrapDisplayName(entry.props?.displayname);
}

const quotedList = ({ name, url }: TaskList) => `"${echoCallerText(name, CALENDAR_URL_ECHO_LIMIT)}" ("${echoCallerText(url, CALENDAR_URL_ECHO_LIMIT)}")`;

export function capped<T>(items: T[], cap: number, show: (item: T) => string): string {
  return `${items.slice(0, cap).map(show).join(', ')}${items.length > cap ? `, …and ${items.length - cap} more` : ''}`;
}

export function resolveTaskListTarget(listId: unknown, lists: DAVCalendar[], broken: BrokenCollections): DAVCalendar {
  const matched = matchCollections(listId, lists);
  if (matched.length === 1) return matched[0];
  const asked = `"${echoCallerText(listId, CALENDAR_URL_ECHO_LIMIT)}"`;
  const brokenClause = describeBrokenCollections(broken, 'task list');
  if (matched.length > 1) {
    const unshown = cutOrAltered(matched.slice(0, CALENDAR_NAME_LIST_CAP).map(c => ({ text: c.url, limit: CALENDAR_URL_ECHO_LIMIT })), 'url', TASK_LIST_URL_READ);
    throw new InvalidInputError(
      `The listId ${asked} names ${matched.length} task lists, and this server will not guess which one you mean: `
      + `${capped(matched.map(asTaskList), CALENDAR_NAME_LIST_CAP, quotedList)}. Pass the url of the one you mean as listId.${unshown}${brokenClause}`,
    );
  }
  const { names, unshown } = namedCollections(lists, TASK_LIST_URL_READ);
  throw new InvalidInputError(
    `Task list not found: ${asked}. listId takes a task list's url or its name, both from list_task_lists, and a name is matched case-sensitively.`
    + `${names === '' ? ' There are no task lists; create_task_list makes one.' : ` The task lists are: ${names}.${unshown}`}${brokenClause}`,
  );
}

function taskReadError(err: unknown, list: DAVCalendar): unknown {
  if (!(err instanceof UnreadableDavAnswerError)) return renderDavRejection(err);
  return new Error(
    `The server answered a read of the task list "${echoCallerText(calendarLabel(list), CALENDAR_URL_ECHO_LIMIT)}" with a success status but not with a whole `
    + 'answer, so what the list holds is unknown. Nothing was changed. Try the call again; a failure that persists is the server, not this request.',
  );
}

/**
 * EVERY read of stored tasks: the records one list answers with, those that `isTaskRecord` leaves
 * out included. A write goes to the address a record came under, so a record from any address but
 * those asked for, or outside the list, fails the read. A url with nothing at it gives none.
 */
export async function readTaskRecords(client: DAVClient, list: DAVCalendar, options: { objectUrls: string[] } | { filters: CalendarQueryFilters }): Promise<TaskRecord[]> {
  let read: AskedRead;
  try {
    read = await readAskedObjects(client, list, options);
  } catch (err) {
    if ('objectUrls' in options && isAddressedResourceMissing(err)) return [];
    throw taskReadError(err, list);
  }
  const { objects, wasAsked } = read;
  if (!objects.every(obj => wasAsked(obj) && resolveEventUrlTargets(obj.url, [list]).length > 0)) {
    throw new Error(
      `The server answered a read of the task list "${echoCallerText(calendarLabel(list), CALENDAR_URL_ECHO_LIMIT)}" with an address it was not asked for, `
      + 'so nothing was changed. Try the call again, with any task\'s url spelled as list_tasks gives it.',
    );
  }
  return objects.map(obj => asTaskRecord(list, obj));
}

/** False only for a record that holds an event and no task. */
export const isTaskRecord = ({ data }: TaskRecord) => countBlocks(data, 'VTODO') > 0 || countBlocks(data, 'VEVENT') === 0;

export const quotedTask = ({ url }: TaskRecord) => `The task at "${echoCallerText(url, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}"`;

/**
 * The version a write of this task presents. Refused without one: tsdav drops an empty condition,
 * and `*` holds for any record, so the write would replace whatever is there.
 */
export function taskVersion(task: TaskRecord): string {
  if (task.version !== undefined && !['', '*'].includes(task.version.trim())) return task.version;
  throw new Error(`${quotedTask(task)} was read without the version that shows whether it has changed since, so it cannot be written safely and nothing was changed. Try the call again.`);
}

/**
 * Send one write of a task or a task list: undefined once the server has accepted it, else what
 * went wrong. `none` closes the message of a write the server refused, and `unsure` that of one it
 * may yet have done. `refusals` words a status of its own. A 207 is one it may have done: it should
 * list what failed, but a server can send one after doing the write.
 */
export async function taskWriteFailure(
  action: string, send: () => Promise<unknown>, { none, unsure, refusals = {} }: { none: string; unsure: string; refusals?: Record<number, string> },
): Promise<string | undefined> {
  let answer: unknown;
  try {
    answer = await davCall(send);
    assertDavOk(answer, action);
    if (![answer].flat().some(result => (result as { status?: unknown }).status === 207)) return undefined;
    return `Failed to ${action}: the server answered with a list of results (207), which does not settle whether it was done. ${unsure}`;
  } catch (err) {
    const status = ([answer].flat()[0] as { status?: unknown } | undefined)?.status;
    const { message } = err as Error;
    if (typeof status !== 'number' || status < 300 || status >= 500) return `${message}. ${unsure}`;
    return refusals[status] ?? `${message}. ${none}`;
  }
}

export const LOOK_FIRST = 'Look at it with list_tasks before trying again.';

export const changedSince = (task: TaskRecord, undone: string): Record<number, string> => {
  const gone = `${quotedTask(task)} is no longer there, so ${undone}. List the tasks again.`;
  return { 412: `${quotedTask(task)} has changed since it was read, so ${undone}. Read it again with list_tasks, then repeat the call.`, 404: gone, 410: gone };
};
