import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { buildTask, countBlocks, editTask, namesPeople, orderTasks, readTask, taskIdOf, tickTask } from './task-record.js';
import type { NewTask, TaskClock, TaskRow } from './task-record.js';
import {
  both, build, CLOCK, DATED, DONE, HEAD, inSydney, messageOf, onDate, OPEN, record, rowOf, STAMP, sydney,
  SYDNEY, T9, TIMED, UNDATED, WEEKLY, written,
} from './testing/task-record-helpers.js';

const HOST_ZONE = new Intl.DateTimeFormat().resolvedOptions().timeZone;
const faultOf = (body: string[]) => rowOf(record([...HEAD, ...body])).outOfShape;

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
