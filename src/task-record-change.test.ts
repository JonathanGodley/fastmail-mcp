import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { editTask, tickTask } from './task-record.js';
import type { TaskChanges, TaskClock, TaskTick } from './task-record.js';
import { isUsableTimezone, validateCallerTimezone } from './coerce.js';
import { recurrenceRuleLine } from './ical-recurrence-rule.js';
import { assertICalTextLimits } from './ical-limits.js';
import { generateVTimezone } from './vtimezone.js';
import {
  both, build, CLOCK, DATED, DONE, HEAD, inSydney, messageOf, onDate, OPEN, record, rowOf, STAMP, sydney,
  SYDNEY, T9, TIMED, UNDATED, WEEKLY, written,
} from './testing/task-record-helpers.js';

const at = (iso: string, configuredZone = SYDNEY): TaskClock => ({ now: Date.parse(iso), configuredZone });
const doneAt = (stamp: string) => ['STATUS:COMPLETED', `COMPLETED:${stamp}`, 'PERCENT-COMPLETE:100'];
const edited = (data: string, changes: TaskChanges, clock = CLOCK) => {
  const result = editTask(data, changes, clock);
  assert.equal(result.kind, 'edited');
  return (result as { data: string }).data;
};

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
