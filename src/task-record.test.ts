import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { buildTask, countBlocks, editTask, namesPeople, orderTasks, readTask, taskIdOf, tickTask } from './task-record.js';
import type { NewTask, TaskChanges, TaskClock, TaskRow, TaskTick } from './task-record.js';
import { isUsableTimezone, validateCallerTimezone } from './coerce.js';
import { recurrenceRuleLine } from './ical-recurrence-rule.js';
import { assertICalTextLimits } from './ical-limits.js';
import { generateVTimezone } from './vtimezone.js';

const SYDNEY = 'Australia/Sydney';
const HOST_ZONE = new Intl.DateTimeFormat().resolvedOptions().timeZone;
const CLOCK: TaskClock = { now: Date.UTC(2036, 0, 20, 1, 2, 3, 987), configuredZone: SYDNEY };
const STAMP = '20360120T010203Z';
const at = (iso: string, configuredZone = SYDNEY): TaskClock => ({ now: Date.parse(iso), configuredZone });

// ---- Records written out as they are stored ----

/** Sydney's definition; `until` its last instant, none for a rule with no end. */
const sydney = (until?: string) => [
  'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney', 'X-LIC-LOCATION:Australia/Sydney', ...(until ? [`TZUNTIL:${until}`] : []),
  'BEGIN:STANDARD', 'TZNAME:AEST', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'DTSTART:20080406T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'END:STANDARD',
  'BEGIN:DAYLIGHT', 'TZNAME:AEDT', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'DTSTART:20081005T020000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU', 'END:DAYLIGHT',
  'END:VTIMEZONE',
];
const record = (body: string[], zone: string[] = []) => [
  'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//CalDAV//EN', ...zone, 'BEGIN:VTODO', ...body, 'END:VTODO', 'END:VCALENDAR', '',
].join('\r\n');
const HEAD = ['UID:task-1', 'DTSTAMP:20360101T000000Z', 'LAST-MODIFIED:20360101T000000Z', 'SEQUENCE:0', 'SUMMARY:Water the plants'];
/** `HEAD` once a write has been made at `stamp`. */
const written = (stamp = STAMP, title = 'Water the plants', sequence = 1) => ['UID:task-1', `DTSTAMP:${stamp}`, `LAST-MODIFIED:${stamp}`, `SEQUENCE:${sequence}`, `SUMMARY:${title}`];
const both = (value: string) => [`DTSTART${value}`, `DUE${value}`];
const inSydney = (value: string) => both(`;TZID=Australia/Sydney:${value}`);
const onDate = (value: string) => both(`;VALUE=DATE:${value}`);
const OPEN = ['STATUS:NEEDS-ACTION'];
const DONE = ['STATUS:COMPLETED', 'COMPLETED:20360110T030000Z', 'PERCENT-COMPLETE:100'];
const doneAt = (stamp: string) => ['STATUS:COMPLETED', `COMPLETED:${stamp}`, 'PERCENT-COMPLETE:100'];

const T9 = '20360205T090000';
const TIMED = record([...HEAD, ...inSydney(T9), ...OPEN], sydney('20360204T220000Z'));
const DATED = record([...HEAD, ...onDate('20360205'), ...OPEN]);
const UNDATED = record([...HEAD, ...OPEN]);
const WEEKLY = record([...HEAD, ...inSydney(T9), 'RRULE:FREQ=WEEKLY', ...OPEN], sydney());

const build = (task: Partial<NewTask>, clock = CLOCK) => buildTask({ title: 'Water the plants', ...task }, 'task-1', clock);
const rowOf = (data: string): TaskRow => {
  const read = readTask(data);
  assert.equal(read.kind, 'task');
  return (read as { row: TaskRow }).row;
};
const faultOf = (body: string[]) => rowOf(record([...HEAD, ...body])).outOfShape;
const edited = (data: string, changes: TaskChanges, clock = CLOCK) => {
  const result = editTask(data, changes, clock);
  assert.equal(result.kind, 'edited');
  return (result as { data: string }).data;
};
const messageOf = (run: () => unknown): string => {
  try { run(); } catch (err) {
    assert.equal((err as Error).name, 'InvalidInputError');
    return (err as Error).message;
  }
  return assert.fail('nothing was refused');
};

describe('building a task', () => {
  // The nine records scripts/probes/calendar-task-shape.probe.mjs sent, which the server stored as sent.
  const START = '2036-02-05T09:00:00';
  const weekly = (parts = {}) => ({ frequency: 'weekly', ...parts });
  const SHAPES: Record<string, { task: Partial<NewTask>; body: string[]; zone?: string[] }> = {
    once: { task: { due: START }, body: inSydney(T9), zone: sydney('20360204T220000Z') },
    weekly: { task: { due: START, recurrenceRule: weekly() }, body: [...inSydney(T9), 'RRULE:FREQ=WEEKLY'], zone: sydney() },
    skipped: { task: { due: '2036-10-05T02:30:00' }, body: inSydney('20361005T023000'), zone: sydney('20361004T163000Z') },
    date: { task: { due: '2036-02-05' }, body: onDate('20360205') },
    datecount: { task: { due: '2036-02-05', recurrenceRule: weekly({ count: 5 }) }, body: [...onDate('20360205'), 'RRULE:FREQ=WEEKLY;COUNT=5'] },
    dateuntil: { task: { due: '2036-02-05', recurrenceRule: weekly({ until: '2036-03-04' }) }, body: [...onDate('20360205'), 'RRULE:FREQ=WEEKLY;UNTIL=20360304T000000Z'] },
    count: { task: { due: START, recurrenceRule: weekly({ count: 5 }) }, body: [...inSydney(T9), 'RRULE:FREQ=WEEKLY;COUNT=5'], zone: sydney('20360303T220000Z') },
    until: { task: { due: START, recurrenceRule: weekly({ until: '2036-03-04' }) }, body: [...inSydney(T9), 'RRULE:FREQ=WEEKLY;UNTIL=20360304T125959Z'], zone: sydney('20360304T125959Z') },
    undated: { task: {}, body: [] },
  };
  for (const [name, { task, body, zone }] of Object.entries(SHAPES)) {
    it(`stores the probe's "${name}" as the probe sent it`, () => {
      assert.equal(build(task).data, record([...written(STAMP, undefined, 0), ...body, ...OPEN], zone));
    });
  }

  const ROUND_TRIPS: Record<string, { task: Partial<NewTask>; clock?: TaskClock }> = {
    ...SHAPES,
    'in a zone other than the configured one': { task: { due: START, timeZone: 'America/New_York', recurrenceRule: weekly({ count: 3 }) } },
    'with a timed end, in another zone': { task: { due: START, timeZone: 'America/New_York', recurrenceRule: weekly({ until: '2036-03-04T21:00:00' }) } },
    'with an end given as an instant': { task: { due: START, recurrenceRule: weekly({ until: '2036-03-04T12:00:00Z', interval: 2 }) } },
    'in UTC': { task: { due: START, timeZone: 'UTC', recurrenceRule: weekly({ until: '2036-03-04' }) } },
    'monthly by weekday': { task: { due: START, recurrenceRule: { frequency: 'monthly', byDay: ['1st tuesday'] } } },
    'ending on a day whose last hour comes twice': { task: { due: START, timeZone: 'America/Santiago', recurrenceRule: weekly({ until: '2036-04-05' }) } },
  };
  for (const [name, { task }] of Object.entries(ROUND_TRIPS)) {
    it(`a task ${name} built again from its row is the same record`, () => {
      const first = build(task).data;
      const { due, timeZone, recurrenceRule, title, outOfShape } = rowOf(first);
      assert.equal(outOfShape, undefined);
      // Read back and built where another zone is configured, which nothing stored may depend on.
      const again = buildTask({ title, due, timeZone, recurrenceRule }, 'task-1', { ...CLOCK, configuredZone: 'Europe/Paris' }).data;
      assert.equal(again, first);
    });
  }

  it('shows an end on the task\'s own clock', () => {
    const untilOf = (task: Partial<NewTask>) => (rowOf(build(task).data).recurrenceRule as { until: string }).until;
    assert.equal(untilOf(SHAPES.until.task), '2036-03-04T23:59:59');
    assert.equal(untilOf(SHAPES.dateuntil.task), '2036-03-04');
    assert.equal(untilOf(ROUND_TRIPS['with a timed end, in another zone'].task), '2036-03-04T21:00:00');
    assert.equal(untilOf(ROUND_TRIPS['with an end given as an instant'].task), '2036-03-04T23:00:00');
    // 16:30 on that day is in the second pass of a repeated hour when it is read as UTC, not on this clock.
    assert.equal(untilOf({ due: START, recurrenceRule: weekly({ until: '2036-04-05T16:30:00' }) }), '2036-04-05T16:30:00');
    assert.equal(untilOf(ROUND_TRIPS['ending on a day whose last hour comes twice'].task), '2036-04-05');
  });

  it('writes the notes after the title, both escaped and folded', () => {
    const { data } = build({ title: ' Buy; milk, eggs ', notes: `line one\nline two ${'x'.repeat(80)}` });
    const lines = data.split('\r\n');
    assert.deepEqual(lines.slice(8, 13), [
      String.raw`SUMMARY:Buy\; milk\, eggs`, String.raw`DESCRIPTION:line one\nline two ${'x'.repeat(44)}`, ` ${'x'.repeat(36)}`, 'STATUS:NEEDS-ACTION', 'END:VTODO',
    ]);
    assert.equal(rowOf(data).notes, `line one\nline two ${'x'.repeat(80)}`);
  });

  it('reads null notes, due and rule as left out', () => {
    assert.equal(build({ notes: null, due: null, recurrenceRule: null }).data, build({}).data);
  });

  it('writes an instant on the clock of the configured zone, and a clock in the zone named', () => {
    assert.equal(build({ due: '2036-02-04T22:00:00Z' }).data, build({ due: START }).data);
    assert.equal(build({ due: '2036-02-05T08:00:00+10:00' }).data, build({ due: START }).data);
    const { due, timeZone } = rowOf(build({ due: START, timeZone: 'america/new_york' }).data);
    assert.deepEqual([due, timeZone], [START, 'America/New_York']);
  });

  it('takes a zone whose name holds a hyphen or an offset further in', () => {
    for (const timeZone of ['America/Port-au-Prince', 'Etc/GMT+10']) assert.equal(rowOf(build({ due: START, timeZone }).data).timeZone, timeZone);
  });

  it('takes an end with no Z as a clock in the task\'s zone, whatever zone the host is in', () => {
    // Read on the host's own clock, each of these is an instant in the second pass of the task zone's repeated hour.
    for (const [timeZone, secondPass] of [[SYDNEY, '2036-04-05T16:30:00Z'], ['America/New_York', '2036-11-02T06:30:00Z']]) {
      const instant = new Date(secondPass);
      const until = new Date(instant.getTime() - instant.getTimezoneOffset() * 60_000).toISOString().slice(0, 19);
      const { recurrenceRule } = rowOf(build({ due: START, timeZone, recurrenceRule: weekly({ until }) }).data);
      assert.deepEqual(recurrenceRule, { frequency: 'weekly', until });
    }
  });

  it('keeps a clock daylight saving skips, saying when it falls, and one it repeats', () => {
    assert.equal(build({ due: '2036-10-05T02:30:00' }).skipped,
      'Daylight saving skips 2036-10-05T02:30:00 in time zone "Australia/Sydney", so the task falls at 2036-10-05T03:30:00 there.');
    const repeated = build({ due: '2036-04-06T02:30:00' });
    assert.deepEqual([rowOf(repeated.data).due, 'skipped' in repeated], ['2036-04-06T02:30:00', false]);
    // The first pass has a clock of its own; the second does not (see the refusals).
    assert.equal(rowOf(build({ due: '2036-04-05T15:30:00Z' }).data).due, '2036-04-06T02:30:00');
  });

  it('writes no definition longer than the event tools do, near the last year', () => {
    const { data } = build({ due: '9999-12-30T09:00:00', recurrenceRule: { frequency: 'daily' } });
    assert.equal(data, record([...written(STAMP, undefined, 0), ...inSydney('99991230T090000'), 'RRULE:FREQ=DAILY', ...OPEN],
      sydney().map(line => line.replace('20080406', '98990402').replace('20081005', '98991001'))));
  });
});

describe('reading a task', () => {
  it('gives every field of a done one', () => {
    const data = record(['UID:task-1 ', 'SUMMARY:Water\\, again', 'DESCRIPTION:a\\nb', ...inSydney(T9), 'RRULE:FREQ=WEEKLY;INTERVAL=2;COUNT=3', ...DONE]);
    assert.deepEqual(readTask(data), { kind: 'task', row: {
      id: 'task-1', title: 'Water, again', notes: 'a\nb', due: '2036-02-05T09:00:00', timeZone: SYDNEY,
      recurrenceRule: { frequency: 'weekly', interval: 2, count: 3 }, status: 'completed', completedAt: '2036-01-10T03:00:00Z',
    } });
  });

  it('leaves out what is empty or absent', () => {
    assert.deepEqual(readTask(record(['UID:task-1', 'SUMMARY:', 'DESCRIPTION:', ...OPEN])), { kind: 'task', row: { id: 'task-1', status: 'open' } });
  });

  it('reads through folds, line feeds alone, lower case and values with spaces', () => {
    const data = ['begin:vcalendar', 'begin:vtodo', 'uid:task-1', 'summary:Wat', ' er', 'dtstart;tzid=Australia/Sydney:20360205T090000 ', 'due;tzid=Austra', ' lia/Sydney:20360205T090000 ',
      'rrule:freq=weekly ', 'status: completed ', 'completed: 20360110T030000Z ', 'percent-complete: 100 ', 'end:vtodo', 'end:vcalendar'].join('\n');
    assert.deepEqual(rowOf(data), {
      id: 'task-1', title: 'Water', due: '2036-02-05T09:00:00', timeZone: SYDNEY, recurrenceRule: { frequency: 'weekly' }, status: 'completed', completedAt: '2036-01-10T03:00:00Z',
    });
    assert.equal(rowOf(record([...HEAD, ...OPEN.map(line => line.toLowerCase())])).outOfShape, undefined);
  });

  it('does not put a task out of shape for an alarm, a missing definition or any other property', () => {
    const alarm = ['BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:Alarm text', 'TRIGGER:-PT5M', 'END:VALARM'];
    const row = rowOf(record([...HEAD, ...inSydney(T9), ...OPEN, 'PRIORITY:1', 'X-OTHER:kept', ...alarm]));
    assert.deepEqual(row, { id: 'task-1', title: 'Water the plants', due: '2036-02-05T09:00:00', timeZone: SYDNEY, status: 'open' });
  });

  it('takes one zone in two spellings as the same', () => {
    const row = rowOf(record([...HEAD, 'DTSTART;TZID=Pacific/Auckland:20360205T090000', 'DUE;TZID=NZ:20360205T090000', ...OPEN]));
    assert.deepEqual([row.timeZone, row.outOfShape], ['NZ', undefined]);
  });

  const DUE = `DUE;TZID=${SYDNEY}:${T9}`;
  const BEGIN = `DTSTART;TZID=${SYDNEY}:${T9}`;
  const repeat = (rule: string) => [...inSydney(T9), rule, ...OPEN];
  const NOT_HAVE = 'its repeat rule is not one a task here can have: ';
  const FAULTS: Array<[string[], string]> = [
    [[...onDate('20360205'), 'DUE;VALUE=DATE:20360205', ...OPEN], 'it states its due more than once'],
    [[...onDate('20360205'), 'DTSTART;VALUE=DATE:20360205', ...OPEN], 'it states its time to begin more than once'],
    [[...repeat('RRULE:FREQ=WEEKLY'), 'RRULE:FREQ=DAILY'], 'it states its repeat rule more than once'],
    [[...OPEN, ...OPEN], 'it states its status more than once'],
    [[...DONE, 'COMPLETED:20360110T030000Z'], 'it states its completion time more than once'],
    [[...DONE, 'PERCENT-COMPLETE:100'], 'it states its percentage done more than once'],
    [[BEGIN, ...OPEN], 'it has a time to begin but no due'],
    [[DUE, ...OPEN], 'it has a due but no time to begin, which a task made here has at the same moment'],
    [[...both(';VALUE=DATE:20360231'), ...OPEN], 'its due cannot be read'],
    [[...both(':20360204T220000Z'), ...OPEN], 'its due is a time in UTC, with no time zone named'],
    [[...both(':20360205T090000'), ...OPEN], 'its due is a time with no time zone'],
    [[...both(';TZID=Mars/Base:20360205T090000'), ...OPEN], 'its time zone "Mars/Base" is not one this server can resolve'],
    [[`DTSTART;TZID=${SYDNEY}:20360205T080000`, DUE, ...OPEN], 'its time to begin is not its due, in the same time zone'],
    [[`DTSTART;TZID=Europe/Paris:${T9}`, DUE, ...OPEN], 'its time to begin is not its due, in the same time zone'],
    [[`DTSTART:${T9}`, DUE, ...OPEN], 'its time to begin is not its due, in the same time zone'],
    [['DTSTART:20360205', 'DUE;VALUE=DATE:20360206', ...OPEN], 'its time to begin is not its due, in the same time zone'],
    // A start with no zone would match a due in the host's own zone if a missing zone were read as the host's.
    [[`DTSTART:${T9}`, `DUE;TZID=${HOST_ZONE}:${T9}`, ...OPEN], 'its time to begin is not its due, in the same time zone'],
    [[`DTSTART:${T9}`, `DUE;VALUE=DATE:${T9}`, ...OPEN], 'its due is marked as a date but holds a time'],
    [[...onDate(T9), ...OPEN], 'its due is marked as a date but holds a time'],
    [[...onDate(`${T9}Z`), ...OPEN], 'its due is marked as a date but holds a time'],
    [[...both(';VALUE=DATE-TIME:20360205'), ...OPEN], 'its due is marked as a time but holds a date'],
    [['DUE;VALUE=DATE-TIME:20360205', ...OPEN], 'its due is marked as a time but holds a date'],
    [['DTSTART;VALUE=DATE-TIME:20360205', 'DUE;VALUE=DATE:20360205', ...OPEN], 'its time to begin is marked as a time but holds a date'],
    [[`DTSTART;VALUE=DATE:${T9}`, DUE, ...OPEN], 'its time to begin is marked as a date but holds a time'],
    [['DTSTART;VALUE=DATE:TOMORROW', DUE, ...OPEN], 'its time to begin is not its due, in the same time zone'],
    [[...inSydney(T9), `RECURRENCE-ID;TZID=${SYDNEY}:${T9}`, ...OPEN], 'it is one changed occurrence of a repeating task, stored by itself'],
    [[...repeat('RRULE:FREQ=WEEKLY'), `EXDATE;TZID=${SYDNEY}:20360212T090000`], 'it has dates excluded from its repeats'],
    [repeat(`RDATE;TZID=${SYDNEY}:20360212T090000`), 'it has extra dates added to its repeats'],
    [repeat('EXRULE:FREQ=WEEKLY'), 'it has a rule that excludes some of its repeats'],
    [['RRULE:FREQ=WEEKLY', ...OPEN], 'it repeats but has no due'],
    [repeat('RRULE:FREQ=WEEKLY;X-PART=1'), 'its repeat rule is not one this server can read'],
    [repeat('RRULE:FREQ=HOURLY'), `${NOT_HAVE}recurrenceRule.frequency must be daily, weekly, monthly or yearly`],
    [repeat('RRULE:FREQ=WEEKLY;BYDAY=MO'), `${NOT_HAVE}recurrenceRule.byDay must include the weekday of the due date (2036-02-05)`],
    [repeat('RRULE:FREQ=YEARLY;BYMONTH=2'), `${NOT_HAVE}recurrenceRule "byMonth" is not supported; a repeating task takes frequency, interval, byDay, and count or until`],
    [repeat('RRULE:FREQ=DAILY;COUNT=40000'), `${NOT_HAVE}recurrenceRule runs past the year 9999 or for more than 36600 days (about 100 years), further than this server can write; give it a lower count or an earlier until, or neither`],
    [[], 'it has no status'],
    [['STATUS:IN-PROCESS'], 'its status is "IN-PROCESS", which is neither open nor completed'],
    [[...OPEN, 'COMPLETED:20360110T030000Z'], 'it is open but has a completion time'],
    [[...OPEN, 'PERCENT-COMPLETE:0'], 'it is open but has a percentage done'],
    [['STATUS:COMPLETED', 'PERCENT-COMPLETE:100'], 'it is completed but has no completion time in UTC'],
    [['STATUS:COMPLETED', 'COMPLETED:20360110T030000', 'PERCENT-COMPLETE:100'], 'it is completed but has no completion time in UTC'],
    [['STATUS:COMPLETED', 'COMPLETED:yesterdayZ', 'PERCENT-COMPLETE:100'], 'it is completed but has no completion time in UTC'],
    [['STATUS:COMPLETED', 'COMPLETED:20360110T030000Z'], 'it is completed but is not marked 100 percent done'],
    [['STATUS:COMPLETED', 'COMPLETED:20360110T030000Z', 'PERCENT-COMPLETE:50'], 'it is completed but is not marked 100 percent done'],
  ];
  for (const [body, fault] of FAULTS) {
    it(`says what is out of shape: ${fault.slice(0, 70)} (${body.join(' ').slice(0, 60)})`, () => assert.equal(faultOf(body), fault));
  }

  it('refuses to tick or edit a repeating task whose date holds a time, and takes a bare date marked or not', () => {
    const malformed = record([...HEAD, ...onDate(T9), 'RRULE:FREQ=WEEKLY', ...OPEN]);
    for (const change of [() => tickTask(malformed, true, CLOCK), () => editTask(malformed, { title: 'New' }, CLOCK)]) {
      assert.equal(messageOf(change), 'This task is not in the form these tools write, so it cannot be changed here: its due is marked as a date but holds a time. Change it in the app that made it.');
    }
    for (const times of [onDate('20360205'), both(':20360205')]) assert.equal(faultOf([...times, ...OPEN]), undefined);
    assert.equal(faultOf([...both(`;VALUE=DATE-TIME;TZID=${SYDNEY}:${T9}`), ...OPEN]), undefined);
  });

  it('shows what it can of a task out of shape, which is open unless its status is completed', () => {
    const shown = (body: string[]) => { const { id, title, outOfShape, ...row } = rowOf(record([...HEAD, ...body])); assert.ok(outOfShape); return row; };
    assert.deepEqual(shown([DUE]), { due: '2036-02-05T09:00:00', timeZone: SYDNEY, status: 'open' });
    assert.deepEqual(shown([BEGIN, ...DONE]), { status: 'completed', completedAt: '2036-01-10T03:00:00Z' });
    assert.deepEqual(shown(['STATUS:COMPLETED', 'COMPLETED:20360110T030000']), { status: 'completed' });
    assert.deepEqual(shown([...OPEN, 'COMPLETED:20360110T030000Z']), { status: 'open' });
    assert.deepEqual(shown(['DUE:nonsense', ...OPEN]), { status: 'open' });
    assert.deepEqual(shown([...inSydney(T9), 'RRULE:FREQ=SOMETIMES', ...OPEN]).recurrenceRule, 'FREQ=SOMETIMES');
  });

  it('shows the end of a rule with a Z where the task has no clock to show it on', () => {
    const until = (times: string[], value: string) => (rowOf(record([...HEAD, ...times, `RRULE:FREQ=WEEKLY;UNTIL=${value}`, ...OPEN])).recurrenceRule as { until: string }).until;
    assert.equal(until(both(':20360204T220000Z'), '20360304T120000Z'), '2036-03-04T12:00:00Z');
    assert.equal(until(both(';TZID=Mars/Base:20360205T090000'), '20360304T120000Z'), '2036-03-04T12:00:00Z');
    assert.equal(until([], '20360304T120000Z'), '2036-03-04T12:00:00Z');
    assert.equal(until(both(':20360205T090000'), '20360304T120000Z'), '2036-03-04T12:00:00');
    assert.equal(until(both(':20360204T220000Z'), '20360304'), '2036-03-04');
    assert.equal(until(inSydney(T9), '20360304'), '2036-03-04');
    // An end in the second pass of a repeated hour has no clock of its own.
    assert.equal(until(inSydney(T9), '20360405T163000Z'), '2036-04-06T02:30:00+10:00');
  });

  it('reads the task itself from a record with changed occurrences beside it', () => {
    const occurrence = ['BEGIN:VTODO', 'UID:task-1', 'SUMMARY:Changed', 'RECURRENCE-ID;VALUE=DATE:20360212', ...DONE, 'END:VTODO'];
    const itself = ['BEGIN:VTODO', ...HEAD, ...onDate('20360205'), ...OPEN, 'END:VTODO'];
    const row = { id: 'task-1', title: 'Water the plants', due: '2036-02-05', status: 'open', outOfShape: 'it is stored in 2 parts, where a task here has one' };
    assert.deepEqual(rowOf(['BEGIN:VCALENDAR', ...occurrence, ...itself, 'END:VCALENDAR'].join('\n')), row);
    assert.deepEqual(rowOf(['BEGIN:VCALENDAR', ...itself, ...occurrence, 'END:VCALENDAR'].join('\n')), row);
    assert.equal(rowOf(['BEGIN:VCALENDAR', ...occurrence, ...occurrence, 'END:VCALENDAR'].join('\n')).title, 'Changed');
  });

  const UNREADABLE: Array<[string, string | undefined, string]> = [
    ['no data', undefined, 'the server gave no record for it'],
    ['blank data', ' \r\n', 'the server gave no record for it'],
    ['an event', 'BEGIN:VCALENDAR\r\nBEGIN:VEVENT\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n', 'its record holds no task'],
    ['a record cut short', TIMED.slice(0, -30), 'its record is damaged'],
    ['parts closed out of order', 'BEGIN:VCALENDAR\nBEGIN:VTODO\nEND:VCALENDAR\nEND:VTODO', 'its record is damaged'],
    ['a part closed that was never opened', 'END:VTODO\nBEGIN:VTODO\nEND:VTODO', 'its record is damaged'],
    ['a part opened across a fold', DATED.replace('BEGIN:VTODO', 'BEG\r\n IN:VTODO'), 'its record is damaged'],
    ['a part closed across a fold', DATED.replace('END:VTODO', 'EN\r\n D:VTODO'), 'its record is damaged'],
    ['a part opened and closed across folds', DATED.replace('BEGIN:VTODO', 'BEG\r\n IN:VTODO').replace('END:VTODO', 'EN\r\n D:VTODO'), 'its record is damaged'],
    ['a part opened on a line that goes on', DATED.replace('BEGIN:VTODO', 'BEGIN:VTODO\r\n X'), 'its record is damaged'],
    ['a part closed on a line that goes on', DATED.replace('END:VTODO', 'END:VTODO\n\tX'), 'its record is damaged'],
  ];
  for (const [label, data, reason] of UNREADABLE) {
    it(`cannot read ${label}, nor tick or edit it`, () => {
      assert.deepEqual(readTask(data), { kind: 'unreadable', reason });
      for (const change of [
        () => tickTask(data, true, CLOCK), () => editTask(data, { title: 'New' }, CLOCK), () => editTask(data, { due: '2036-02-05T09:00:00' }, CLOCK),
      ]) assert.equal(messageOf(change), `This task cannot be read (${reason}), so it cannot be changed here.`);
    });
  }

  it('puts a task out of shape for a calendar event in its record, which may share its time zone', () => {
    const mixed = WEEKLY.replace('END:VCALENDAR', `BEGIN:VEVENT\r\nUID:task-1\r\nDTSTART;TZID=${SYDNEY}:20260101T090000\r\nEND:VEVENT\r\nEND:VCALENDAR`);
    const fault = 'its record also holds a calendar event';
    assert.equal(rowOf(mixed).outOfShape, fault);
    assert.equal(rowOf(mixed.replaceAll('\r\n', '\n')).outOfShape, fault);
    for (const change of [() => tickTask(mixed, true, CLOCK), () => editTask(mixed, { title: 'New' }, CLOCK)]) assert.ok(messageOf(change).includes(fault));
  });

  it('counts a block opened across a fold, whichever line endings the record has', () => {
    for (const eol of ['\r\n', '\n']) {
      const data = ['BEGIN:VCALENDAR', 'BEG', ' IN:VEVENT', 'END:VEVENT', 'BEGIN:VTODO', 'END:VTODO', 'END:VCALENDAR'].join(eol);
      assert.deepEqual([countBlocks(data, 'VEVENT'), countBlocks(data, 'VTODO')], [1, 1]);
    }
    assert.equal(countBlocks(undefined, 'VTODO'), 0);
  });

  it('gives the id of a readable task, and of one whose record is damaged', () => {
    assert.equal(taskIdOf(TIMED), 'task-1');
    // Cut short, with the ids of an event before the task and of an alarm inside it ahead of the task's own.
    const damaged = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', 'UID:event', 'END:VEVENT', 'BEGIN:VTODO', 'SUMMARY:Bins', 'BEGIN:VALARM', 'UID:alarm', 'END:VALARM'];
    for (const eol of ['\r\n', '\n']) {
      assert.equal(taskIdOf([...damaged, 'UID: task\\,1 '].join(eol)), 'task,1');
      assert.equal(taskIdOf(damaged.join(eol)), undefined);
    }
  });

  it('knows a task that names people, whichever line endings its record has', () => {
    for (const eol of ['\r\n', '\n']) {
      for (const line of ['ORGANIZER:mailto:sam@example.com', 'ATTENDEE:mailto:sam@example.com']) {
        assert.equal(namesPeople(record([...HEAD, line, ...OPEN]).replaceAll('\r\n', eol)), true);
      }
      assert.equal(namesPeople(UNDATED.replaceAll('\r\n', eol)), false);
    }
    assert.equal(namesPeople(undefined), false);
  });
});

describe('the order of tasks', () => {
  const order = (rows: Array<Partial<TaskRow>>, zone = SYDNEY) => orderTasks(rows, zone).map(row => row.id);

  it('is by due, a date before the times of its day, undated last', () => {
    const rows = [
      { id: 'none' }, { id: 'late', due: '2036-02-05T09:00:00', timeZone: SYDNEY }, { id: 'at midnight', due: '2036-02-05T00:00:00', timeZone: SYDNEY },
      { id: 'day', due: '2036-02-05' }, { id: 'before', due: '2036-02-04T23:59:59', timeZone: SYDNEY }, { id: 'next', due: '2036-02-06' },
    ];
    const expected = ['before', 'day', 'at midnight','late', 'next', 'none'];
    assert.deepEqual(order(rows), expected);
    assert.deepEqual(order([...rows].reverse()), expected);
    assert.equal(rows[0].id, 'none');
  });

  it('is by the moment, whatever zone each is in, an unknown one read as the configured', () => {
    const due = '2036-02-05T09:00:00';
    const rows = [{ id: 'Perth', due, timeZone: 'Australia/Perth' }, { id: 'Mars', due: '2036-02-05T10:00:00', timeZone: 'Mars/Base' }, { id: 'Sydney', due, timeZone: SYDNEY }];
    assert.deepEqual(order(rows), ['Sydney', 'Mars', 'Perth']);
    assert.deepEqual(order(rows, 'Europe/Paris'), ['Sydney', 'Perth', 'Mars']);
    assert.deepEqual(order([{ id: 'day', due: '2036-02-05' }, { id: 'Sydney', due, timeZone: SYDNEY }], 'Europe/Paris'), ['Sydney', 'day']);
  });

  it('settles a tie by title, then id, one without either first', () => {
    const rows = [{ id: '3', title: 'b' }, { id: '2', title: 'a' }, { id: '1', title: 'b' }, { id: '4' }, {}];
    assert.deepEqual(order(rows), [undefined, '4', '2', '1', '3']);
    assert.deepEqual(order([...rows].reverse()), [undefined, '4', '2', '1', '3']);
    assert.deepEqual(order([{ id: 'titled', title: 'A' }, { id: 'untitled' }]), ['untitled', 'titled']);
    assert.deepEqual(orderTasks([{ id: 'x', status: 'open' }, { id: 'x', status: 'completed' }], SYDNEY).map(row => row.status), ['open', 'completed']);
  });
});

describe('ticking a task', () => {
  it('writes the done form of a one-off one, dated or not', () => {
    for (const completed of [undefined, true]) {
      assert.deepEqual(tickTask(TIMED, completed, CLOCK), { kind: 'done', data: record([...written(), ...inSydney(T9), ...doneAt(STAMP)], sydney('20360204T220000Z')) });
    }
    assert.deepEqual(tickTask(UNDATED, true, CLOCK), { kind: 'done', data: record([...written(), ...doneAt(STAMP)]) });
  });

  it('reopens a done one at its stored date, repeating or not', () => {
    for (const rule of [[], ['RRULE:FREQ=WEEKLY;COUNT=1']]) {
      const data = record([...HEAD, ...onDate('20360105'), ...rule, ...DONE]);
      assert.deepEqual(tickTask(data, false, CLOCK), { kind: 'reopened', data: record([...written(), ...onDate('20360105'), ...rule, ...OPEN]) });
    }
  });

  it('changes nothing where nothing would change', () => {
    assert.deepEqual(tickTask(record([...HEAD, ...DONE]), true, CLOCK), { kind: 'no-change', reason: 'The task is already completed, so nothing was changed.' });
    assert.deepEqual(tickTask(record([...HEAD, ...DONE]), undefined, CLOCK), { kind: 'no-change', reason: 'The task is already completed, so nothing was changed.' });
    assert.deepEqual(tickTask(WEEKLY, false, CLOCK), { kind: 'no-change', reason: 'The task is already open, so nothing was changed.' });
  });

  it('moves a repeating one on, its rule and the rest as stored', () => {
    const tail = ['RRULE;X-A="B:COUNT=9":FREQ=WEEKLY;WKST=MO;COUNT=10', ...OPEN, 'X-OTHER:kept', 'BEGIN:VALARM', 'ACTION:DISPLAY', 'STATUS:NEEDS-ACTION', 'END:VALARM'];
    const data = record([...HEAD, ...inSydney('20261207T090000'), ...tail], sydney('20270207T220000Z'));
    assert.deepEqual(tickTask(data, true, at('2026-12-29T23:00:00Z')), {
      kind: 'moved', due: { from: '2026-12-07T09:00:00', to: '2027-01-04T09:00:00' }, count: { before: 10, after: 6 },
      data: record([...written('20261229T230000Z'), ...inSydney('20270104T090000'), 'RRULE;X-A="B:COUNT=9":FREQ=WEEKLY;WKST=MO;COUNT=6', ...tail.slice(1)], sydney('20270207T220000Z')),
    });
  });

  it('writes the zone\'s definition where the record has none, and drops no other', () => {
    const paris = generateVTimezone('Europe/Paris', Date.UTC(2036, 0, 1), Date.UTC(2036, 0, 1)).split('\r\n');
    const moved = tickTask(record([...HEAD, ...inSydney(T9), 'RRULE:FREQ=WEEKLY', ...OPEN], paris), true, CLOCK);
    assert.deepEqual(moved, {
      kind: 'moved', due: { from: '2036-02-05T09:00:00', to: '2036-02-12T09:00:00' },
      data: record([...written(), ...inSydney('20360212T090000'), 'RRULE:FREQ=WEEKLY', ...OPEN], [...paris, ...sydney()]),
    });
  });

  it('moves one stored with line feeds alone the same way, and keeps them', () => {
    const lineFeeds = (data: string) => data.replaceAll('\r\n', '\n');
    const moved = tickTask(WEEKLY, true, CLOCK) as { data: string };
    assert.deepEqual(tickTask(lineFeeds(WEEKLY), true, CLOCK), { ...moved, data: lineFeeds(moved.data) });
  });

  it('quotes a stored zone name that needs it', () => {
    const data = record([...HEAD, ...both(';TZID="+10:00":20360205T090000'), 'RRULE:FREQ=WEEKLY', ...OPEN]);
    // Node 20 takes no offset as a zone name, so the task is out of shape there.
    if (!isUsableTimezone('+10:00')) {
      assert.match(messageOf(() => tickTask(data, true, CLOCK)), /not in the form these tools write.*its time zone "\+10:00" is not one this server can resolve/);
      return;
    }
    const moved = tickTask(data, true, CLOCK) as { data: string };
    assert.deepEqual(moved.data.split('\r\n').filter(line => line.includes(';TZID=')), both(';TZID="+10:00":20360212T090000'));
  });

  /** Where a tick at `now` leaves a repeating task: its new due, its count, or its kind. */
  const land = (due: string, rule: object, now: string, zone = SYDNEY) => {
    const data = build({ due, recurrenceRule: rule }).data;
    const result: TaskTick = tickTask(data, true, at(now, zone));
    if (result.kind !== 'moved') return result.kind;
    assert.equal(rowOf(result.data).due, result.due.to);
    return result.count ? [result.due.to, result.count.after] : result.due.to;
  };

  it('moves one ticked early by one step', () => {
    assert.deepEqual(land('2036-02-05T09:00:00', { frequency: 'weekly', count: 10 }, '2036-01-01T00:00:00Z'), ['2036-02-12T09:00:00', 9]);
    assert.equal(land('2036-02-05', { frequency: 'daily' }, '2036-01-01T00:00:00Z'), '2036-02-06');
  });

  it('takes a time as past at the moment it falls, in the task\'s zone', () => {
    const daily = { frequency: 'daily' };
    assert.equal(land('2036-02-05T09:00:00', daily, '2036-02-05T21:59:59Z'), '2036-02-06T09:00:00');
    assert.equal(land('2036-02-05T09:00:00', daily, '2036-02-05T22:00:00Z'), '2036-02-07T09:00:00');
    assert.equal(land('2036-02-05T09:00:00', daily, '2036-02-05T21:59:59Z', 'America/New_York'), '2036-02-06T09:00:00');
  });

  it('takes a date as past once its day is over in the configured zone', () => {
    const daily = { frequency: 'daily' };
    assert.equal(land('2036-02-01', daily, '2036-02-05T12:59:59Z'), '2036-02-05');
    assert.equal(land('2036-02-01', daily, '2036-02-05T13:00:00Z'), '2036-02-06');
    assert.equal(land('2036-02-01', daily, '2036-02-05T13:00:00Z', 'America/New_York'), '2036-02-05');
  });

  it('ends a date-only one the day after its last', () => {
    const rule = { frequency: 'weekly', until: '2026-12-21' };
    assert.equal(land('2026-12-07', rule, '2026-12-21T01:00:00Z'), '2026-12-21');
    assert.equal(land('2026-12-07', rule, '2026-12-22T01:00:00Z'), 'finished');
  });

  it('skips the months and years without the day, and steps weeks from Monday', () => {
    assert.equal(land('2036-01-31T09:00:00', { frequency: 'monthly' }, '2036-01-01T00:00:00Z'), '2036-03-31T09:00:00');
    assert.equal(land('2036-02-29', { frequency: 'yearly' }, '2036-01-01T00:00:00Z'), '2040-02-29');
    const fortnightly = { frequency: 'weekly', interval: 2, byDay: ['monday', 'wednesday'] };
    assert.equal(land('2036-02-06T09:00:00', fortnightly, '2036-01-01T00:00:00Z'), '2036-02-18T09:00:00');
    assert.equal(land('2036-02-06T09:00:00', fortnightly, '2036-02-18T00:00:00Z'), '2036-02-20T09:00:00');
  });

  it('is done when no occurrence is left, its rule and count unchanged', () => {
    const body = (state: string[], head: string[]) => record([...head, ...onDate('20360105'), 'RRULE:FREQ=WEEKLY;COUNT=2', ...state]);
    assert.deepEqual(tickTask(body(OPEN, HEAD), true, CLOCK), { kind: 'finished', data: body(doneAt(STAMP), written()) });
  });

  it('keeps a clock daylight saving skips, saying when it falls', () => {
    const result = tickTask(build({ due: '2036-09-28T02:30:00', recurrenceRule: { frequency: 'weekly' } }).data, true, CLOCK) as { data: string; skipped?: string };
    assert.equal(rowOf(result.data).due, '2036-10-05T02:30:00');
    assert.equal(result.skipped, 'Daylight saving skips 2036-10-05T02:30:00 in time zone "Australia/Sydney", so the task falls at 2036-10-05T03:30:00 there.');
  });
});

describe('editing a task', () => {
  it('changes a title or notes and nothing else, the lines this server does not know kept in place', () => {
    const rest = ['X-OTHER:kept ', ...inSydney(T9), 'RRULE:FREQ=WEEKLY;WKST=MO', ...OPEN, 'BEGIN:VALARM', 'DESCRIPTION:Alarm text', 'TRIGGER:-PT5M', 'END:VALARM'];
    const data = record([...HEAD, 'DESCRIPTION:ol', ' d', ...rest]);
    assert.deepEqual(editTask(data, { title: 'New', notes: 'fresh' }, CLOCK), { kind: 'edited', data: record([...written(STAMP, 'New'), 'DESCRIPTION:fresh', ...rest]) });
    assert.equal(edited(data, { clearFields: ['notes'] }), record([...written(), ...rest]));
    const alarm = ['BEGIN:VALARM', 'DESCRIPTION:Alarm text', 'END:VALARM'];
    assert.equal(edited(record([...HEAD, ...OPEN, ...alarm]), { notes: 'fresh' }), record([...written(), ...OPEN, 'DESCRIPTION:fresh', ...alarm]));
  });

  it('adds the bookkeeping a record lacks, keeps its line endings, and takes out a second title', () => {
    const data = ['BEGIN:VCALENDAR', 'BEGIN:VTODO', 'UID:task-1', 'SUMMARY:a', 'SUMMARY:b', ...OPEN, 'END:VTODO', 'END:VCALENDAR', ''].join('\n');
    assert.equal(edited(data, { title: `c${'d'.repeat(80)}` }), ['BEGIN:VCALENDAR', 'BEGIN:VTODO', 'UID:task-1', `SUMMARY:c${'d'.repeat(66)}`, ` ${'d'.repeat(14)}`, ...OPEN,
      `DTSTAMP:${STAMP}`, `LAST-MODIFIED:${STAMP}`, 'SEQUENCE:1', 'END:VTODO', 'END:VCALENDAR', ''].join('\n'));
  });

  it('sets the due in the zone named, else the task\'s, else the configured one', () => {
    const newYork = (data: string) => [rowOf(data).due, rowOf(data).timeZone];
    const inNewYork = build({ due: '2036-02-05T09:00:00', timeZone: 'America/New_York' }).data;
    assert.deepEqual(newYork(edited(inNewYork, { due: '2036-02-06T10:00:00' })), ['2036-02-06T10:00:00', 'America/New_York']);
    assert.deepEqual(newYork(edited(inNewYork, { due: '2036-02-06T10:00:00Z' })), ['2036-02-06T05:00:00', 'America/New_York']);
    assert.deepEqual(newYork(edited(inNewYork, { due: '2036-02-06T10:00:00', timeZone: 'Europe/Paris' })), ['2036-02-06T10:00:00', 'Europe/Paris']);
    assert.deepEqual(newYork(edited(DATED, { due: '2036-02-06T10:00:00' })), ['2036-02-06T10:00:00', SYDNEY]);
    assert.deepEqual(newYork(edited(UNDATED, { due: '2036-02-06T10:00:00Z' })), ['2036-02-06T21:00:00', SYDNEY]);
  });

  it('moves the start and due together with the zone\'s definition, and drops the one it leaves unused', () => {
    assert.equal(edited(TIMED, { due: '2036-02-06T09:00:00' }), record([...written(), ...inSydney('20360206T090000'), ...OPEN], sydney('20360205T220000Z')));
    assert.equal(edited(TIMED, { due: '2036-02-06' }), record([...written(), ...onDate('20360206'), ...OPEN]));
    assert.equal(edited(TIMED, { clearFields: ['due'] }), UNDATED.replace(HEAD.join('\r\n'), written().join('\r\n')));
    const paris = generateVTimezone('Europe/Paris', Date.UTC(2036, 1, 5, 8), Date.UTC(2036, 1, 5, 8)).split('\r\n');
    assert.equal(edited(TIMED, { due: '2036-02-05T09:00:00', timeZone: 'Europe/Paris' }), record([...written(), ...both(`;TZID=Europe/Paris:${T9}`), ...OPEN], paris));
  });

  it('sets a rule at the due the task has, with its zone\'s definition', () => {
    assert.equal(edited(TIMED, { recurrenceRule: { frequency: 'weekly' } }), record([...written(), ...inSydney(T9), ...OPEN, 'RRULE:FREQ=WEEKLY'], sydney()));
    assert.equal(edited(WEEKLY, { recurrenceRule: '{"frequency":"weekly","count":5}' }), record([...written(), ...inSydney(T9), 'RRULE:FREQ=WEEKLY;COUNT=5', ...OPEN], sydney('20360303T220000Z')));
    assert.equal(edited(DATED, { recurrenceRule: { frequency: 'daily' } }), record([...written(), ...onDate('20360205'), ...OPEN, 'RRULE:FREQ=DAILY']));
  });

  it('moves a repeating task with its rule restated, or cleared', () => {
    const due = '2036-02-06T09:00:00';
    assert.equal(edited(WEEKLY, { due, recurrenceRule: { frequency: 'weekly' } }), record([...written(), ...inSydney('20360206T090000'), 'RRULE:FREQ=WEEKLY', ...OPEN], sydney()));
    assert.equal(edited(WEEKLY, { due, clearFields: ['recurrenceRule'] }), record([...written(), ...inSydney('20360206T090000'), ...OPEN], sydney('20360205T220000Z')));
    assert.equal(edited(WEEKLY, { clearFields: ['due', 'recurrenceRule'] }), record([...written(), ...OPEN]));
    // The zone's definition is left where no time or rule is set.
    assert.equal(edited(WEEKLY, { clearFields: 'recurrenceRule' }), record([...written(), ...inSydney(T9), ...OPEN], sydney()));
  });

  it('edits a done task, which stays done', () => {
    assert.equal(edited(record([...HEAD, ...DONE]), { title: 'New' }), record([...written(STAMP, 'New'), ...DONE]));
  });

  it('stores a clock daylight saving skips as given, saying when it falls, and only where a due was given', () => {
    const result = editTask(TIMED, { due: '2036-10-05T02:30:00' }, CLOCK);
    assert.deepEqual(result, {
      kind: 'edited', data: record([...written(), ...inSydney('20361005T023000'), ...OPEN], sydney('20361004T163000Z')),
      skipped: 'Daylight saving skips 2036-10-05T02:30:00 in time zone "Australia/Sydney", so the task falls at 2036-10-05T03:30:00 there.',
    });
    assert.equal('skipped' in editTask((result as { data: string }).data, { title: 'New' }, CLOCK), false);
    assert.equal('skipped' in editTask(TIMED, { due: '2036-10-06T02:30:00' }, CLOCK), false);
  });

  it('changes nothing where every value is already stored', () => {
    const none = { kind: 'no-change', reason: 'The task already has every value given, so nothing was changed.' };
    const full = record([...HEAD, 'DESCRIPTION:n', 'DTSTART;TZID=NZ:20360205T090000', 'DUE;TZID=NZ:20360205T090000', 'RRULE:BYDAY=TU;FREQ=WEEKLY;WKST=MO', ...OPEN]);
    const { title, notes, due, timeZone, recurrenceRule } = rowOf(build({ notes: 'n', due: '2036-02-05T09:00:00', timeZone: 'Pacific/Auckland', recurrenceRule: { frequency: 'weekly' } }).data);
    assert.deepEqual(editTask(full, { title, notes, due, timeZone, recurrenceRule }, CLOCK), none);
    assert.deepEqual(editTask(record(HEAD.concat(OPEN).map(line => line.replace('plants', 'plants '))), { title: 'Water the plants ' }, CLOCK), none);
    assert.deepEqual(editTask(UNDATED, { clearFields: ['due', 'notes', 'recurrenceRule'] }, CLOCK), none);
    for (const changes of [{ title: 'b' }, { notes: 'b' }, { due: '2036-02-05T09:00:01', recurrenceRule }, { recurrenceRule: { frequency: 'daily' } }, { clearFields: ['notes'] }]) {
      assert.equal(editTask(full, changes, CLOCK).kind, 'edited', JSON.stringify(changes));
    }
    assert.equal(editTask(TIMED, { due: '2036-02-05T09:00:00', timeZone: 'Europe/Paris' }, CLOCK).kind, 'edited');
  });
});

describe('what a task tool\'s caller is told', () => {
  const START = '2036-02-05T09:00:00';
  const rule = { frequency: 'weekly' };
  const TOO_LONG = 'recurrenceRule runs past the year 9999 or for more than 36600 days (about 100 years), further than this server can write; give it a lower count or an earlier until, or neither.';
  const SECOND_PASS = 'falls in the second pass through the hour that comes twice when daylight saving finishes in time zone "Australia/Sydney", so no clock time there names it.';
  const FAR = (due: string) => `This server cannot write a time zone for a due as far back or ahead as ${due}. It must fall from 3 January of year 2 up to the last day of year 9999, in UTC.`;
  const NO_ZONE = 'timeZone cannot be null or empty. Leave it out to use the time zone the task has, or the configured one on a new task.';
  const NEEDS_DUE = 'A recurrenceRule needs a due to repeat from.';
  const big = 'x'.repeat(64 * 1024 + 1);
  const seq = (value: string) => UNDATED.replace('SEQUENCE:0', `SEQUENCE:${value}`);
  const REVISION = 'This task holds a revision number that this server cannot read or raise, so it cannot be changed here. Change it in the app that made it.';
  const FOLLOW = 'This task repeats further on than this server can follow, so its next due cannot be worked out and nothing was changed. Give it a new due and recurrenceRule instead.';

  const REFUSALS: Array<[() => unknown, string]> = [
    [() => build({ title: undefined }), 'title cannot be empty; pass the title of the task'],
    [() => build({ title: '\u202e' }), 'title cannot be empty; pass the title of the task'],
    [() => build({ title: 5 }), 'title must be a string; received number.'],
    [() => build({ title: big }), 'title is too large: 65537 bytes; the limit is 65536 bytes (64 KB). Shorten it, or keep the long text somewhere the task can link to.'],
    [() => build({ notes: big }), 'notes is too large: 65537 bytes; the limit is 65536 bytes (64 KB). Shorten it, or keep the long text somewhere the task can link to.'],
    [() => build({ notes: ' ' }), 'notes cannot be empty; leave it out for no notes'],
    [() => build({ notes: [] }), 'notes must be a string; received array.'],
    [() => build({ due: 5 }), 'due must be a string'],
    [() => build({ due: 'next week' }), 'due must be ISO-8601 date or datetime (got: "next week")'],
    [() => build({ due: '2036-02-31' }), 'due is not a real calendar date (got: 2036-02-31)'],
    [() => build({ due: '2036-02-05T25:00:00' }), 'due has a time out of range; hours run 00-23 and minutes and seconds 00-59 (got: 2036-02-05T25:00:00)'],
    [() => build({ due: '2036-04-05T16:30:00Z' }), `due "2036-04-05T16:30:00Z" ${SECOND_PASS} Pass it with no Z or offset and with timeZone "UTC".`],
    [() => build({ due: '9999-12-31T23:00:00Z' }), 'due "9999-12-31T23:00:00Z" is outside the years 0001-9999 on the clock of time zone "Australia/Sydney".'],
    [() => build({ due: '0001-06-01T09:00:00' }), FAR('0001-06-01T09:00:00')],
    [() => build({ due: '9999-12-31T23:00:00', timeZone: 'America/New_York' }), FAR('9999-12-31T23:00:00')],
    [() => build({ timeZone: SYDNEY }), 'timeZone is the zone a due is read in. Pass it together with a due that has a time.'],
    [() => build({ due: null, timeZone: SYDNEY }), 'timeZone is the zone a due is read in. Pass it together with a due that has a time.'],
    [() => build({ due: '2036-02-05', timeZone: SYDNEY }), 'timeZone cannot be passed with a due that is a date alone, which has no time to read in it.'],
    [() => build({ due: '2036-02-05T09:00:00Z', timeZone: SYDNEY }), 'timeZone cannot be passed with a due that carries Z or an offset, which already says when it falls. Pass one or the other.'],
    [() => build({ due: START, timeZone: null }), NO_ZONE],
    [() => build({ due: START, timeZone: ' ' }), NO_ZONE],
    [() => build({ due: START, timeZone: ' Floating ' }), 'A task with a time always has a time zone, so timeZone cannot be "floating". Pass a zone such as "Australia/Sydney", or a due that is a date alone.'],
    [() => build({ due: START, timeZone: 5 }), 'timeZone must be an IANA zone name string (e.g. "Australia/Sydney"), not number.'],
    [() => build({ due: START, timeZone: 'Mars/Base' }), 'timeZone "Mars/Base" is not a time zone this server can resolve. Pass a standard IANA name such as "Australia/Sydney" or "America/New_York".'],
    ...['+10:00', '-0500', 'UTC+10', 'gmt-5', 'UT+1', '10:00', '/+10:00'].map((offset): [() => unknown, string] => [() => build({ due: START, timeZone: ` ${offset} ` }),
      `timeZone must be the name of a zone, such as "Australia/Sydney" or "America/New_York", not an offset ("${offset}"). Pass the zone the due is in, or put the offset on the due itself.`]),
    [() => build({ recurrenceRule: rule }), NEEDS_DUE],
    [() => build({ due: START, recurrenceRule: 'weekly' }), 'recurrenceRule must be an object such as {"frequency": "weekly", "byDay": ["monday"], "count": 10}.'],
    [() => build({ due: START, recurrenceRule: { frequency: 'hourly' } }), 'recurrenceRule.frequency must be daily, weekly, monthly or yearly.'],
    [() => build({ due: START, recurrenceRule: { ...rule, byMonth: ['may'] } }), 'recurrenceRule "byMonth" is not supported; a repeating task takes frequency, interval, byDay, and count or until.'],
    [() => build({ due: START, recurrenceRule: { ...rule, byDay: ['monday'] } }), 'recurrenceRule.byDay must include the weekday of the due date (2036-02-05).'],
    [() => build({ due: START, recurrenceRule: { frequency: 'monthly', byDay: ['2nd tuesday'] } }), 'recurrenceRule.byDay must be the weekday of the month the due date (2036-02-05) falls on.'],
    [() => build({ due: START, recurrenceRule: { frequency: 'daily', byDay: ['tuesday'] } }), 'recurrenceRule.byDay is supported only on a weekly or monthly rule.'],
    [() => build({ due: START, recurrenceRule: { ...rule, interval: 0 } }), 'recurrenceRule.interval must be a whole number of 1 or more.'],
    [() => build({ due: START, recurrenceRule: { ...rule, interval: 1e9 } }), 'recurrenceRule.interval must be at most 999999999.'],
    [() => build({ due: START, recurrenceRule: { ...rule, count: 2, until: '2036-03-04' } }), 'recurrenceRule.count cannot be given together with until.'],
    [() => build({ due: START, recurrenceRule: { ...rule, until: '2036-02-04' } }), 'recurrenceRule.until is before the due date (2036-02-05).'],
    [() => build({ due: '2036-02-05', recurrenceRule: { ...rule, until: START } }), 'recurrenceRule.until must be a real date.'],
    [() => build({ due: START, recurrenceRule: { ...rule, until: '2036-04-05T16:30:00Z' } }), `recurrenceRule.until "2036-04-05T16:30:00Z" ${SECOND_PASS} Pass an earlier or later time.`],
    [() => build({ due: START, recurrenceRule: { ...rule, count: 6000 } }), TOO_LONG],
    [() => build({ due: '2036-02-05', recurrenceRule: { ...rule, until: '2236-02-05' } }), TOO_LONG],
    [() => build({ due: '9999-12-01T09:00:00', timeZone: 'America/New_York', recurrenceRule: { ...rule, until: '9999-12-31' } }), TOO_LONG],
    // 36600 days on by the clock, and an hour more by the time that passes.
    [() => build({ due: '2036-02-05T09:00:00', recurrenceRule: { frequency: 'daily', count: 36601 } }), TOO_LONG],
    [() => editTask(UNDATED, {}, CLOCK), 'Nothing to change was named. Pass title, due, notes, timeZone, recurrenceRule or clearFields.'],
    [() => editTask(UNDATED, { clearFields: [], recurrenceRule: ' ' }, CLOCK), 'Nothing to change was named. Pass title, due, notes, timeZone, recurrenceRule or clearFields.'],
    [() => editTask(UNDATED, { clearFields: 5 }, CLOCK), 'clearFields must be an array of strings (or a comma-separated string); received number.'],
    [() => editTask(UNDATED, { clearFields: ['title'] }, CLOCK), 'Cannot clear "title"; clearable fields are: due, notes, recurrenceRule'],
    [() => editTask(UNDATED, { notes: 'a', clearFields: ['notes'] }, CLOCK), 'cannot both set and clear notes; pass it as a value or in clearFields, not both'],
    [() => editTask(TIMED, { due: START, clearFields: ['due'] }, CLOCK), 'cannot both set and clear due; pass it as a value or in clearFields, not both'],
    [() => editTask(WEEKLY, { recurrenceRule: rule, clearFields: ['recurrenceRule'] }, CLOCK), 'cannot both set and clear recurrenceRule; pass it as a value or in clearFields, not both'],
    [() => editTask(UNDATED, { title: null }, CLOCK), 'title cannot be empty; leave it out to keep the title the task has'],
    [() => editTask(UNDATED, { notes: '' }, CLOCK), 'notes cannot be empty; leave it out to keep the notes, or list notes in clearFields to remove them'],
    [() => editTask(TIMED, { due: null }, CLOCK), 'due must be a string'],
    [() => editTask(TIMED, { timeZone: 'Europe/Paris' }, CLOCK), 'timeZone is the zone a due is read in. Pass it together with a due that has a time.'],
    [() => editTask(WEEKLY, { due: START }, CLOCK), 'This task repeats, so a new due needs a recurrenceRule in the same call, which it then repeats by from that due. To stop it repeating, list recurrenceRule in clearFields.'],
    [() => editTask(WEEKLY, { clearFields: ['due'] }, CLOCK), 'This task repeats, so its due cannot be cleared by itself. List recurrenceRule in clearFields too.'],
    [() => editTask(WEEKLY, { recurrenceRule: rule, clearFields: ['due'] }, CLOCK), NEEDS_DUE],
    [() => editTask(UNDATED, { recurrenceRule: rule }, CLOCK), NEEDS_DUE],
    [() => editTask(record([...HEAD, 'STATUS:CANCELLED']), { title: 'New' }, CLOCK),
      'This task is not in the form these tools write, so it cannot be changed here: its status is "CANCELLED", which is neither open nor completed. Change it in the app that made it.'],
    [() => tickTask(record([...HEAD, ...both(`:${T9}`), ...OPEN]), true, CLOCK),
      'This task is not in the form these tools write, so it cannot be changed here: its due is a time with no time zone. Change it in the app that made it.'],
    [() => editTask(undefined, { title: 'New' }, CLOCK), 'This task cannot be read (the server gave no record for it), so it cannot be changed here.'],
    [() => tickTask(seq('2147483647'), true, CLOCK), REVISION],
    [() => editTask(seq('one'), { title: 'New' }, CLOCK), REVISION],
    [() => tickTask(build({ due: '1900-01-01', recurrenceRule: { frequency: 'daily' } }).data, true, CLOCK), FOLLOW],
    [() => tickTask(build({ due: '9999-12-30', recurrenceRule: { frequency: 'yearly' } }).data, true, CLOCK), FOLLOW],
    [() => tickTask(WEEKLY.replace('TZNAME:AEST', 'BEGIN:X-PART\r\nEND:X-PART'), true, CLOCK), 'The stored record has a malformed time zone definition.'],
  ];
  for (const [i, [run, message]] of REFUSALS.entries()) {
    it(`refusal ${i + 1}: ${message.slice(0, 80)}`, () => assert.equal(messageOf(run), message));
  }

  // Reads every refusal above, and what a result says that is not one. It does not see a refusal
  // with no row above, nor what a caller's or a stored value quoted in a message says.
  const EVENT_WORDS = /\bevents?\b|\bseries\b|\bstart(s|ing)?\b|\bend(s|ing)?\b|\battendee|\b(DTSTART|DUE|RRULE|VTODO|UNTIL|COUNT|TZID|SEQUENCE|SUMMARY|DESCRIPTION)\b|RFC/;

  it('names no event, start or end, and no stored property', () => {
    const said = REFUSALS.map(([run]) => messageOf(run));
    const skipped = build({ due: '2036-10-05T02:30:00' }).skipped!;
    const notes = [tickTask(UNDATED, false, CLOCK), editTask(UNDATED, { clearFields: ['due'] }, CLOCK)].map(result => (result as { reason: string }).reason);
    for (const text of [...said, skipped, ...notes]) assert.doesNotMatch(text, EVENT_WORDS);
  });

  it('would notice the wording the event tools give for the same faults', () => {
    const event = { start: START, zone: SYDNEY };
    for (const run of [
      () => recurrenceRuleLine({ ...rule, byDay: ['monday'] }, event),
      () => recurrenceRuleLine({ ...rule, until: '2036-02-04' }, event),
      () => recurrenceRuleLine({ ...rule, byMonth: ['may'] }, event),
      () => recurrenceRuleLine({ ...rule, count: 6000 }, event),
      () => validateCallerTimezone(null),
      () => generateVTimezone(SYDNEY, Date.UTC(1, 0, 1) - 6e13, 0),
      () => assertICalTextLimits({ title: big }),
    ]) assert.throws(run, { message: EVENT_WORDS });
  });

  it('lets a text of exactly the limit through', () => {
    assert.equal(rowOf(build({ title: 'x'.repeat(64 * 1024) }).data).title?.length, 64 * 1024);
  });
});
