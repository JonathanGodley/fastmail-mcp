// The handlers of the seven task tools (#197). What a stored task means is decided in
// task-record.ts, and the server is spoken to in caldav-tasks.ts.

import { InvalidInputError, coerceBool, coercePosition, describeUntrusted, resolveUsableTimezone, toolJson } from './coerce.js';
import type { CalDAVCalendarClient } from './caldav-client.js';
import type { TaskRecord } from './caldav-task-records.js';
import { newEventUid } from './caldav-urls.js';
import type { ToolContent } from './contacts-handler.js';
import { getDefaultTimezone } from './email-formatter.js';
import { buildBrokenTaskListNote, formatQuerySummary } from './response-formatters.js';
import { buildTask, countBlocks, editTask, orderTasks, readTask, tickTask } from './task-record.js';
import type { TaskClock, TaskRow } from './task-record.js';

/** The slice of the CalDAV client the task tools need, so each handler can be exercised with a stub. */
export type TaskToolsClient = Pick<CalDAVCalendarClient,
  'listTaskLists' | 'resolveTaskList' | 'createTaskList' | 'readTasks' | 'findTask' | 'createTask' | 'replaceTask' | 'deleteTask'>;

/** A task as a tool shows it. One that cannot be read has only `url`, `list` and `unreadable`, which says why. */
type ShownTask = Partial<TaskRow> & { url: string; list: string; unreadable?: string };

const taskClock = (): TaskClock => ({ now: Date.now(), configuredZone: resolveUsableTimezone(getDefaultTimezone()) });

const NO_LISTS_NOTE = '\n\nNote: no task list was found. create_task_list makes one.';

const text = (value: unknown, notes: string): ToolContent => [{ type: 'text', text: `${toolJson(value)}${notes}` }];

function shownTask({ url, list }: TaskRecord, data: string | undefined): ShownTask {
  const read = readTask(data);
  return { ...(read.kind === 'task' ? read.row : { unreadable: read.reason }), url, list: list.name };
}

function requireArg(args: any, name: string, from: string): void {
  if (args?.[name] === undefined || args[name] === null) throw new InvalidInputError(`${name} is required; ${from}.`);
}

export async function listTaskListsTool(client: TaskToolsClient): Promise<ToolContent> {
  const { lists, brokenCollections } = await client.listTaskLists();
  return text(lists, `${lists.length === 0 ? NO_LISTS_NOTE : ''}${buildBrokenTaskListNote(brokenCollections, 'read')}`);
}

export async function createTaskListTool(args: any, client: TaskToolsClient): Promise<ToolContent> {
  requireArg(args, 'name', 'pass a name for the task list');
  const { list, brokenCollections } = await client.createTaskList(args.name);
  return text(list, buildBrokenTaskListNote(brokenCollections, 'create'));
}

const STATUSES = new Set(['open', 'completed', 'all']);

function readStatus(value: unknown): string {
  if (value === undefined || value === null) return 'open';
  if (typeof value === 'string' && STATUSES.has(value)) return value;
  throw new InvalidInputError(`status must be "open", "completed" or "all"; received "${describeUntrusted(value)}".`);
}

// `limit` arrives clamped: tool-schema-list-params.test.ts checks the clamp in the index-task-calls.ts case.
export async function listTasksTool(args: any, limit: number, client: TaskToolsClient, clock = taskClock()): Promise<ToolContent> {
  const status = readStatus(args?.status);
  const position = coercePosition(args?.position) ?? 0;
  const { lists, tasks, brokenCollections } = await client.readTasks(args?.listId);
  // One that cannot be read may be open, so it is shown with those that are.
  const isWanted = (row: ShownTask) => status === 'all' || (row.status ?? 'open') === status;
  const rows = orderTasks(tasks.map(task => shownTask(task, task.data)).filter(isWanted), clock.configuredZone);
  const items = rows.slice(position, position + limit);
  const summary = formatQuerySummary({ items, total: rows.length, position }, { paged: true });
  const notes = `${lists.length === 0 ? NO_LISTS_NOTE : ''}${buildBrokenTaskListNote(brokenCollections, 'read')}`;
  return [{ type: 'text', text: `${summary}\n${toolJson(items)}${notes}` }];
}

export async function createTaskTool(args: any, client: TaskToolsClient, clock = taskClock()): Promise<ToolContent> {
  requireArg(args, 'listId', 'pass a task list\'s url or name from list_task_lists');
  const { listId, title, due, notes, timeZone, recurrenceRule } = args;
  const id = newEventUid();
  // Built first, so that a task that cannot be made asks the server nothing.
  const { data, skipped } = buildTask({ title, due, notes, timeZone, recurrenceRule }, id, clock);
  const { list, brokenCollections } = await client.resolveTaskList(listId);
  const { url } = await client.createTask(list, id, data);
  return text({ id, url, skipped }, buildBrokenTaskListNote(brokenCollections, 'create'));
}

const TASK_ID_HINT = 'pass a task\'s id or url from list_tasks';

export async function updateTaskTool(args: any, client: TaskToolsClient, clock = taskClock()): Promise<ToolContent> {
  requireArg(args, 'taskId', TASK_ID_HINT);
  const { taskId, title, due, notes, timeZone, recurrenceRule, clearFields } = args;
  const { task, brokenCollections } = await client.findTask(taskId);
  const note = buildBrokenTaskListNote(brokenCollections, 'write');
  const edit = editTask(task.data, { title, due, notes, timeZone, recurrenceRule, clearFields }, clock);
  if (edit.kind === 'no-change') return text({ task: shownTask(task, task.data), unchanged: edit.reason }, note);
  await client.replaceTask(task, edit.data);
  return text({ task: shownTask(task, edit.data), skipped: edit.skipped }, note);
}

const FINISHED = 'This repeating task has no occurrence left, so it is now completed.';

export async function completeTaskTool(args: any, client: TaskToolsClient, clock = taskClock()): Promise<ToolContent> {
  requireArg(args, 'taskId', TASK_ID_HINT);
  const completed = coerceBool(args.completed, 'completed') ?? true;
  const { task, brokenCollections } = await client.findTask(args.taskId);
  const note = buildBrokenTaskListNote(brokenCollections, 'write');
  const tick = tickTask(task.data, completed, clock);
  if (tick.kind === 'no-change') return text({ task: shownTask(task, task.data), unchanged: tick.reason }, note);
  await client.replaceTask(task, tick.data);
  return text({
    task: shownTask(task, tick.data),
    ...(tick.kind === 'moved' && { moved: tick.due, count: tick.count, skipped: tick.skipped }),
    ...(tick.kind === 'finished' && { finished: FINISHED }),
  }, note);
}

export async function deleteTaskTool(args: any, client: TaskToolsClient): Promise<ToolContent> {
  requireArg(args, 'taskId', TASK_ID_HINT);
  const { task, brokenCollections } = await client.findTask(args.taskId);
  const shown = shownTask(task, task.data);
  const { previousICalendar } = await client.deleteTask(task);
  return text({
    deletedTask: shown.unreadable === undefined ? shown : undefined,
    ...(countBlocks(task.data, 'VEVENT') > 0 && { alsoDeleted: 'the calendar event stored in the same record' }),
    previousICalendar,
  }, buildBrokenTaskListNote(brokenCollections, 'write'));
}
