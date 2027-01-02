import { randomUUID } from 'node:crypto';
import type { DAVCalendar, DAVClient, DAVResponse } from 'tsdav';
import { taskLists, unwrapDisplayName } from './caldav-calendar-target.js';
import type { CalendarClientMembers } from './caldav-client-members.js';
import { asBrokenCollectionsField, describeBrokenCollections } from './caldav-collections.js';
import { assertDavOk, componentFilter, davCall, multistatusClosesWhole, readMultistatus, uidEqualsFilter, XML_UNSENDABLE_CHARS } from './caldav-dav-answers.js';
import type { CalendarQueryFilters } from './caldav-dav-answers.js';
import { AMBIGUOUS_COPY_LIST_CAP, AMBIGUOUS_COPY_URL_ECHO_LIMIT, CALENDAR_UID_ECHO_LIMIT, CALENDAR_URL_ECHO_LIMIT, cutOrAltered } from './caldav-limits.js';
import { SeriesWriteError } from './caldav-record-write.js';
import { wholeRecord } from './caldav-stored-state.js';
import { asTaskList, capped, changedSince, isTaskRecord, LOOK_FIRST, nameAsShown, quotedTask, readTaskRecords, resolveTaskListTarget, taskVersion, taskWriteFailure } from './caldav-task-records.js';
import type { TaskList, TaskRecord } from './caldav-task-records.js';
import type { BrokenCollections } from './caldav-types.js';
import { isBrokenCalendarHomeEntry, newRecordAddress, resolveEventUrlTargets, resolveResponseHref, writtenAddress } from './caldav-urls.js';
import { echoCallerText, InvalidInputError, requireNonEmpty } from './coerce.js';
import { MAX_ICAL_FIELD_BYTES } from './ical-limits.js';
import { assertTextType, requireNonEmptyText, UNSAFE_ICAL_CHARS } from './ical-text.js';
import { taskIdOf } from './task-record.js';

export type TasksClient = Pick<CalendarClientMembers,
  'listCalendarHome' | 'serverUrl' | 'discoverTaskLists' | 'getClient' | 'queryTasks' | 'taskAtUrl'
>;

// ---- Task lists and tasks (#197) ----

/**
 * The task lists, and every collection beside them. Asked for on every call and never kept, nor
 * read from the event tools' list: that lasts until restart, and another client can add a task
 * list at any time. An empty home is a normal answer, so one that failed, or was cut short, must
 * not read as it: tsdav gives `[]` for the first and the part it parsed for the second.
 */
export async function discoverTaskLists(caldav: TasksClient, client: DAVClient): Promise<{ all: DAVCalendar[]; lists: DAVCalendar[]; brokenCollections: BrokenCollections }> {
  const { calendars, brokenCollections, answer } = await caldav.listCalendarHome(client);
  // Undefined only for a stubbed client that never calls the fetch.
  if (answer !== undefined) {
    const { body, status, contentType } = answer;
    if (status < 200 || status >= 300) throw new Error(`The task lists could not be listed: the server returned ${status}.`);
    const entries = await readMultistatus(body, status, contentType, caldav.serverUrl());
    if (entries === undefined || !multistatusClosesWhole(body)) {
      throw new Error('The task lists could not be listed: the server answered with a success status but not with a whole answer. Try the call again.');
    }
    // The home's own entry can fail inside a success, or one that names no collection.
    const failed = entries.filter(isBrokenCalendarHomeEntry);
    if (calendars.length === 0 && failed.length > brokenCollections.length) {
      throw new Error('The task lists could not be listed: the server answered that it could not list them. Try the call again.');
    }
  }
  return { all: calendars, lists: taskLists(calendars), brokenCollections };
}

export async function listTaskLists(caldav: TasksClient): Promise<{ lists: TaskList[]; brokenCollections?: BrokenCollections }> {
  const { lists, brokenCollections } = await caldav.discoverTaskLists(await caldav.getClient());
  return { lists: lists.map(asTaskList), brokenCollections: asBrokenCollectionsField(brokenCollections) };
}

/** The one task list `listId` is the url or the name of. Throws an `InvalidInputError` for none or several. */
export async function resolveTaskList(caldav: TasksClient, listId: unknown): Promise<{ list: TaskList; brokenCollections?: BrokenCollections }> {
  const { lists, brokenCollections } = await caldav.discoverTaskLists(await caldav.getClient());
  return { list: asTaskList(resolveTaskListTarget(listId, lists, brokenCollections)), brokenCollections: asBrokenCollectionsField(brokenCollections) };
}

/** Make a task list, and give it as the server then shows it. A name any calendar or task list has is refused, since a name is an id here. */
export async function createTaskList(caldav: TasksClient, name: unknown): Promise<{ list: TaskList; brokenCollections?: BrokenCollections }> {
  assertTextType('name', name);
  const wanted = requireNonEmptyText(name, 'name', 'pass a name for the task list');
  const size = Buffer.byteLength(wanted, 'utf8');
  if (size > MAX_ICAL_FIELD_BYTES) throw new InvalidInputError(`name is too large: ${size} bytes; the limit is ${MAX_ICAL_FIELD_BYTES} bytes.`);
  // Tab and the line breaks are what `UNSAFE_ICAL_CHARS` leaves to its writers.
  if (wanted.replace(UNSAFE_ICAL_CHARS, '') !== wanted || /[\t\r\n]/.test(wanted) || XML_UNSENDABLE_CHARS.test(wanted)) {
    throw new InvalidInputError('name holds a control or invisible formatting character, which a task list\'s name cannot. Pass it without.');
  }
  const shown = `"${echoCallerText(wanted)}"`;
  const readBack = await nameAsShown(wanted);
  if (readBack !== wanted) {
    throw new InvalidInputError(`A task list named ${shown} would be shown as "${echoCallerText(readBack)}", and a list is found by the name shown, so none was made. Pass another name.`);
  }
  const client = await caldav.getClient();
  const { all, brokenCollections } = await caldav.discoverTaskLists(client);
  if (all.some(c => unwrapDisplayName(c.displayName) === wanted)) {
    throw new InvalidInputError(`A calendar or task list named ${shown} is already there, and a list is found by its name, so none was made. Pass another name.`);
  }
  const homeUrl = client.account?.homeUrl;
  if (!homeUrl) throw new Error('The task list was not made: the account names no place to make one.');

  const url = new URL(`${randomUUID()}/`, homeUrl).href;
  const unsure = 'The task list may have been made all the same: call list_task_lists before trying again.';
  const failure = await taskWriteFailure(`make the task list ${shown}`, () => client.makeCalendar({
    url,
    props: { displayname: wanted, 'c:supported-calendar-component-set': { 'c:comp': { _attributes: { name: 'VTODO' } } } },
  }), { none: 'No task list was made.', unsure });
  if (failure !== undefined) throw new Error(failure);

  let entry: DAVResponse | undefined;
  try {
    const answer = await davCall(() => client.propfind({ url, props: { 'd:displayname': {} }, depth: '0' }));
    assertDavOk(answer, 'read the new task list back');
    [entry] = answer;
  } catch (err) {
    throw new Error(`${(err as Error).message}. ${unsure}`);
  }
  if (!entry?.props) throw new Error(`The new task list could not be read back. ${unsure}`);
  const made = { displayName: entry.props.displayname?._cdata ?? entry.props.displayname, url: resolveResponseHref(entry.href ?? '', url) };
  return { list: asTaskList(made), brokenCollections: asBrokenCollectionsField(brokenCollections) };
}

/** A task that came without its data or version is among them. */
export async function readTasks(caldav: TasksClient, listId?: unknown): Promise<{ lists: TaskList[]; tasks: TaskRecord[]; brokenCollections?: BrokenCollections }> {
  const client = await caldav.getClient();
  const { lists, brokenCollections } = await caldav.discoverTaskLists(client);
  // Presence, not truthiness: an empty listId is refused, never read as every list.
  const read = listId === undefined || listId === null ? lists : [resolveTaskListTarget(listId, lists, brokenCollections)];
  const tasks = await caldav.queryTasks(client, read, componentFilter('VTODO'));
  return { lists: read.map(asTaskList), tasks, brokenCollections: asBrokenCollectionsField(brokenCollections) };
}

export async function queryTasks(client: DAVClient, lists: DAVCalendar[], filters: CalendarQueryFilters): Promise<TaskRecord[]> {
  return (await Promise.all(lists.map(list => readTaskRecords(client, list, { filters })))).flat().filter(isTaskRecord);
}

/**
 * The one task `taskId` is the url or the id of, looked for in every task list. A url is tried
 * first and beats an id spelled like it. Throws an `InvalidInputError` for none and for an id
 * that several tasks have; `taskAtUrl` has a refusal of its own. One that came without its data
 * or version is still given, and the writes refuse it.
 */
export async function findTask(caldav: TasksClient, taskId: unknown): Promise<{ task: TaskRecord; brokenCollections?: BrokenCollections }> {
  const hint = 'pass a task\'s id or url from list_tasks';
  assertTextType('taskId', taskId);
  const wanted = requireNonEmpty(taskId, 'taskId', hint);
  if (XML_UNSENDABLE_CHARS.test(wanted)) throw new InvalidInputError(`taskId holds a character that no task's id or url has; ${hint}.`);
  const client = await caldav.getClient();
  const { lists, brokenCollections } = await caldav.discoverTaskLists(client);
  const broken = { brokenCollections: asBrokenCollectionsField(brokenCollections) };

  const addressed = await caldav.taskAtUrl(client, wanted, lists);
  if (addressed) return { task: addressed, ...broken };

  // The server compares ids without regard to case, and those of every part of a record. A task it could not send is
  // kept, as what may be the one asked for.
  const isWanted = ({ data }: TaskRecord) => data === undefined || taskIdOf(data) === wanted;
  const found = (await caldav.queryTasks(client, lists, uidEqualsFilter(wanted, 'VTODO'))).filter(isWanted);
  const asked = `"${echoCallerText(wanted, CALENDAR_URL_ECHO_LIMIT)}"`;
  const clause = describeBrokenCollections(brokenCollections, 'task list');
  if (found.length === 0) throw new InvalidInputError(`Task not found: ${asked}. taskId takes a task's id or url from list_tasks, and only task lists are searched.${clause}`);
  if (found.length > 1) {
    const copies = capped(found, AMBIGUOUS_COPY_LIST_CAP, ({ list, url }) =>
      `"${echoCallerText(list.name, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}" ("${echoCallerText(url, AMBIGUOUS_COPY_URL_ECHO_LIMIT)}")`);
    const unshown = cutOrAltered(found.slice(0, AMBIGUOUS_COPY_LIST_CAP).map(({ url }) => ({ text: url, limit: AMBIGUOUS_COPY_URL_ECHO_LIMIT })), 'url',
      'call list_tasks with status "all" and pass the `url` of that task\'s row as taskId');
    throw new InvalidInputError(`The taskId ${asked} names ${found.length} tasks, and this server will not guess which one you mean: ${copies}. Pass the url of the one you mean as taskId.${unshown}${clause}`);
  }
  return { task: found[0], ...broken };
}

/**
 * The task a url inside a task list addresses; undefined for any other text and where no task is
 * there. The address is chosen over the answers of every list the url is inside, events included:
 * the only one answered, else the url as passed. Throws where several are answered and none is that.
 */
export async function taskAtUrl(client: DAVClient, text: string, lists: DAVCalendar[]): Promise<TaskRecord | undefined> {
  const targets = resolveEventUrlTargets(text, lists);
  if (targets.length === 0) return undefined;
  const answers = (await Promise.all(targets.map(({ calendar, objectUrl }) => readTaskRecords(client, calendar, { objectUrls: [objectUrl] })))).flat();
  const addresses = new Set(answers.map(({ url }) => writtenAddress(url)));
  // Every target has the same url.
  const passed = writtenAddress(targets[0].objectUrl);
  if (addresses.size > 1 && !addresses.has(passed)) {
    throw new Error(
      `The server answered the read of the url passed as taskId with tasks or other records at ${addresses.size} addresses, none of them the address as it was passed, `
      + 'so nothing was changed. Try the call again with the task\'s url spelled as list_tasks gives it; a failure that persists is the server, not this request.',
    );
  }
  return answers.find(answer => (addresses.size === 1 || writtenAddress(answer.url) === passed) && isTaskRecord(answer));
}

/** `uid` is the id in `data`. */
export async function createTask(caldav: TasksClient, list: TaskList, uid: string, data: string): Promise<{ url: string }> {
  const client = await caldav.getClient();
  const filename = `${uid}.ics`;
  const { home, url } = newRecordAddress(list.url, filename);
  const unsure = `The task may be stored all the same: look for the id "${echoCallerText(uid, CALENDAR_UID_ECHO_LIMIT)}" with list_tasks before trying again, or there may be two.`;
  const failure = await taskWriteFailure('store the task', () => client.createCalendarObject({
    calendar: { url: home }, filename, iCalString: data,
  }), {
    none: 'Nothing was stored.', unsure,
    // Its id is new, so what is already there can only be this task, from a request that was sent twice on its way.
    refusals: { 412: `The server says something is already stored where the task was to go. ${unsure}` },
  });
  if (failure !== undefined) throw new Error(failure);
  return { url };
}

export async function replaceTask(caldav: TasksClient, task: TaskRecord, data: string): Promise<void> {
  const etag = taskVersion(task);
  const client = await caldav.getClient();
  const failure = await taskWriteFailure('change the task', () => client.updateCalendarObject({ calendarObject: { url: task.url, etag, data: wholeRecord(data) } }), {
    none: 'Nothing was changed.', unsure: `The task may have been changed all the same. ${LOOK_FIRST}`, refusals: changedSince(task, 'nothing was changed'),
  });
  if (failure !== undefined) throw new Error(failure);
}

/** Any failure once the request was sent is a `SeriesWriteError`, which carries the record too. */
export async function deleteTask(caldav: TasksClient, task: TaskRecord): Promise<{ previousICalendar: string }> {
  const etag = taskVersion(task);
  if (task.data === undefined) {
    throw new Error(`${quotedTask(task)} was read without its contents, which a delete gives back so that it can be undone, so it was not deleted. Try the call again.`);
  }
  const previousICalendar = wholeRecord(task.data);
  const client = await caldav.getClient();
  const failure = await taskWriteFailure('delete the task', () => client.deleteCalendarObject({ calendarObject: { url: task.url, etag } }), {
    none: 'It was not deleted.', unsure: `The task may have been deleted all the same. ${LOOK_FIRST}`, refusals: changedSince(task, 'it was not deleted'),
  });
  if (failure !== undefined) throw new SeriesWriteError(failure, previousICalendar);
  return { previousICalendar };
}
