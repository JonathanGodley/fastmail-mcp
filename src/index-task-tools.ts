import { CONFIGURED_TIMEZONE } from './index-env.js';
import { LENIENT_LIST_DESC, MAX_ICAL_FIELD_KB, lenientBool } from './index-shared-descriptions.js';

// Shared by the task tools (#197).

const TASK_BROKEN_DESC =
  'A trailing "Note:" line names any collection the server failed to list, which was not looked in and may be a task list. ';

const TASK_ID_DESC =
  'The task\'s `id` or `url` from a list_tasks row. An id that several tasks have is refused, naming each one\'s url, or, where an error cannot show one whole, the call that returns it. Where the server answers a url with records at several spellings of the address, the url means the one spelled as passed, and the call is refused where none is.';

const TASK_LIST_ID_DESC =
  'The task list\'s `url` or `name` from list_task_lists. A name is matched case-sensitively, and one that several lists have is refused, naming their urls, or, where an error cannot show one whole, the call that returns it.';

/** `due` on both tools that take one; `zone` is where a time with no zone of its own is read. */
const taskDueDesc = (zone: string) =>
  `When the task is due: a date alone, or a time. Only these spellings: 2026-04-07, 2026-04-07T14:00:00, 2026-04-07T14:00:00Z or 2026-04-07T14:00:00+10:00 (or +1000). A time with no Z or offset is a clock in \`timeZone\`, else in ${zone}, and is stored as given, even one daylight saving skips (the result then has \`skipped\`, saying when it really falls). One with Z or an offset is that instant, stored on the clock of ${zone}, and is refused in the second pass of an hour that comes twice when daylight saving finishes.`;

const TASK_ZONE_DESC =
  'IANA zone name (e.g. "Australia/Sydney") that `due` is read and stored in. Only with a `due` that has a time and no Z or offset; refused alone, as null, blank or "floating", and as an abbreviation such as "EST".';

/** `recurrenceRule` on both tools that take one; `use` is each tool's own. */
function taskRuleSchemaProperty(use: string) {
  return {
    type: ['object', 'string'],
    description:
      `${use} { frequency, interval?, byDay?, count? or until? }, as an object or as one JSON string. With neither count nor until it repeats forever. Any other part is refused. ` +
      'The task keeps the clock time of `due` in its own zone on every date. A month or year without the date of `due` (the 31st, 29 February) is passed over.',
    properties: {
      frequency: { type: 'string', description: '"daily", "weekly", "monthly" or "yearly". Weekly alone repeats on the weekday of `due`, monthly alone on its day of the month.' },
      interval: { type: ['integer', 'string'], description: 'Every how many days, weeks, months or years; default 1. On a weekly rule a week runs Monday to Sunday.' },
      byDay: {
        type: ['array', 'string'],
        items: { type: 'string' },
        description: 'Weekly: every weekday it repeats on, by name (["saturday", "sunday"]). Monthly: one weekday of the month, "1st" to "5th" or "last" (["2nd tuesday"]); a month with no 5th is passed over. It must include the day `due` falls on. Not for daily or yearly.' + LENIENT_LIST_DESC,
      },
      count: { type: ['integer', 'string'], description: 'How many times it falls due, the first included. Not with until.' },
      until: {
        type: 'string',
        description: 'The last date or time it can fall due. A date includes that whole day, and is the only form a task whose `due` is a date alone takes; a time with no Z or offset is on the task\'s own zone\'s clock. Spelled as `due` is.',
      },
    },
  };
}

const TASK_TIMES_DESC =
  `Every time shown is on the task's own \`timeZone\` clock, as stored and with no offset, unlike the calendar tools, which show the configured zone's (${CONFIGURED_TIMEZONE}); a \`due\` that is a date alone has no zone, and \`completedAt\` is in UTC. `;

export const TASK_TOOLS = [
      {
        name: 'list_task_lists',
        description:
          'List the task lists in this account, each with its `name` and `url`; either is a `listId`. The Fastmail web app has no screen for tasks, so these tools and other CalDAV apps are where they show. ' +
          'The server is asked on every call, so a list another app has just made is there. With none, the answer is empty and a "Note:" line names create_task_list. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {},
        },
      },
      {
        name: 'create_task_list',
        description:
          'Make a task list, and return its `name` and `url` as the server then shows them. It cannot be renamed or removed by these tools once made, so check the name first. ' +
          'Refused: a name that a calendar or a task list already has, compared case-sensitively, and one the server would read back differently, such as "1.0" as "1". An error after which the list may have been made says so and names list_task_lists: look there before trying again. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            name: {
              type: 'string',
              description: `Name of the list (max ${MAX_ICAL_FIELD_KB}KB); trimmed. Refused when blank, or holding a tab, a line break or another control or invisible formatting character.`,
            },
          },
          required: ['name'],
        },
      },
      {
        name: 'list_tasks',
        description:
          'List tasks from one task list or from all of them, soonest due first and those with no due date last. Completed tasks are hidden by default: see `status`. ' +
          'A row has the task\'s `id`, `url`, `list` (the list\'s name), `title`, `notes`, `due`, `timeZone`, `recurrenceRule` and `status`, with what is empty left out, and `completedAt` once completed. ' + TASK_TIMES_DESC +
          'A repeating task is one row, at the date it is now due; ticking it moves that date on. ' +
          '`outOfShape` marks a task another app stored in a form these tools do not write, saying what is different: complete_task and update_task refuse it, delete_task takes it. It counts as open unless its status is completed. ' +
          'A row with `unreadable` is a record this server cannot read as a task, with its `url`, `list` and why; whether it is done is unknown, and it is listed with the open ones. ' +
          'With no task list at all the answer is empty and a "Note:" line names create_task_list. A list that fails to be read fails the call. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            listId: {
              type: 'string',
              description: `Which task list to read; leave it out to read every one (an empty string is refused, not read as all). ${TASK_LIST_ID_DESC}`,
            },
            status: {
              type: 'string',
              enum: ['open', 'completed', 'all'],
              description: 'Which tasks to show: "open" (the default), "completed" or "all".',
              default: 'open',
            },
            limit: {
              type: ['number', 'string'],
              description: 'Maximum number of tasks to return (default: 50, max: 100); a larger value is reduced to 100.',
              default: 50,
            },
            position: {
              type: ['number', 'string'],
              description: '0-based offset into the whole ordered list. The summary states the total that matched, and a `nextPosition` to pass back here while more remain. Each page reads the lists again, so a task added, moved on or deleted between calls can repeat or skip a row. A whole number, 0 or more.',
            },
          },
        },
      },
      {
        name: 'create_task',
        description:
          'Add a task to a task list: a reminder with a `due`, or a plain item with none. Repeats when `recurrenceRule` is given, which needs a `due`. No alarm is set: whether anything alerts at the due time is up to the app that reads the list. ' +
          'Returns the `id` and `url` the new task was sent with; it is not read back. ' + TASK_TIMES_DESC +
          'An error after which the task may be stored says so and gives the id to look for: look for it with list_tasks before trying again, since another try would make a second one. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            listId: {
              type: 'string',
              description: `Which task list to add it to. ${TASK_LIST_ID_DESC}`,
            },
            title: {
              type: 'string',
              description: `What the task is (max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            due: {
              type: 'string',
              description: taskDueDesc(`the configured zone (${CONFIGURED_TIMEZONE})`),
            },
            notes: {
              type: 'string',
              description: `More about the task (optional, max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            timeZone: {
              // 'null' stays a valid schema type, as on create_calendar_event.
              type: ['string', 'null'],
              description: TASK_ZONE_DESC,
            },
            recurrenceRule: taskRuleSchemaProperty('Makes the task repeat from its `due`:'),
          },
          required: ['listId', 'title'],
        },
      },
      {
        name: 'update_task',
        description:
          'Change a task: only the fields passed change, and `clearFields` removes one. Returns the `task` as it was written, not read back. Where it already has every value passed, nothing is written and `unchanged` says so. ' + TASK_TIMES_DESC +
          'On a repeating task a new `due` needs a `recurrenceRule` in the same call, and the task then repeats from the new date by that rule; or list recurrenceRule in clearFields to stop it repeating. To undo a tick that moved one on, pass the old `due`, `timeZone` and `recurrenceRule`. ' +
          'Refused: a task marked `outOfShape` or `unreadable` by list_tasks, and one that has changed since this call read it. An error after which the change may be stored says so: look at the task with list_tasks before trying again. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            taskId: {
              type: 'string',
              description: TASK_ID_DESC,
            },
            title: {
              type: 'string',
              description: `New title (max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            due: {
              type: 'string',
              description: taskDueDesc(`the zone the task has, or the configured one (${CONFIGURED_TIMEZONE}) where it has none`),
            },
            notes: {
              type: 'string',
              description: `New notes (max ${MAX_ICAL_FIELD_KB}KB), replacing the old; trimmed, and a blank one is refused.`,
            },
            timeZone: {
              // 'null' stays a valid schema type, as on create_calendar_event.
              type: ['string', 'null'],
              description: TASK_ZONE_DESC,
            },
            recurrenceRule: taskRuleSchemaProperty('Makes the task repeat, or replaces its whole repeat rule:'),
            clearFields: {
              type: ['array', 'string'],
              items: { type: 'string', enum: ['due', 'notes', 'recurrenceRule'] },
              description: 'Fields to remove: due, notes, recurrenceRule; one named here is not also passed as a value. Clearing recurrenceRule leaves a single task at the date it is now due. Clearing due on a repeating task needs recurrenceRule cleared too.' + LENIENT_LIST_DESC,
            },
          },
          required: ['taskId'],
        },
      },
      {
        name: 'complete_task',
        description:
          'Tick a task, or untick a completed one with `completed: false`. A task that does not repeat is marked completed. ' +
          'A repeating one is not: it moves to its next date that has not passed and stays open, and the date done is not recorded. Ticking it is not repeatable: sent twice, it moves the task on twice, so after an error look at the task with list_tasks before trying again. ' +
          'Returns the `task` as it was written, not read back. When a repeating one moved, `moved` has its `due` before (`from`) and after (`to`), `count` the times left before and after where its rule has a count, and `skipped` says when it really falls if daylight saving skips its clock time that day. `finished` says that a repeating task had no date left, so it is now completed. ' +
          '`unchanged` says that the task already was as asked, so nothing was written. ' + TASK_TIMES_DESC +
          'Refused: a task marked `outOfShape` or `unreadable` by list_tasks, and one that has changed since this call read it. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            taskId: {
              type: 'string',
              description: TASK_ID_DESC,
            },
            completed: {
              type: ['boolean', 'string'],
              description: lenientBool('true ticks the task; false opens a completed one again, at the date it has'),
              default: true,
            },
          },
          required: ['taskId'],
        },
      },
      {
        name: 'delete_task',
        description:
          'Delete a task, a repeating one with all its dates. Irreversible: nothing goes to Trash. To mark one done, use complete_task instead. ' +
          'Any task can be deleted, also one list_tasks marks `outOfShape` or `unreadable`. ' +
          'Returns `deletedTask`, the task as it was (left out when it could not be read), and `previousICalendar`, the stored record, raw, which is the only copy left. A calendar entry another app stored in the same record is deleted with the task, and `alsoDeleted` then says so. create_task can make the task again from `deletedTask`, under a new id, but not one that was out of shape, nor anything else another app stored on it. An error raised once the delete was sent carries `previousICalendar` too. ' + TASK_TIMES_DESC +
          'A task that has changed since this call read it is refused. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            taskId: {
              type: 'string',
              description: TASK_ID_DESC,
            },
          },
          required: ['taskId'],
        },
      },
];
