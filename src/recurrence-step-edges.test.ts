// The menu-rule stepper beside its limits: zones far from UTC, a day a zone skipped, values it
// cannot read, and the last start it examines.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { resolveCalendarInstantMs } from './coerce.js';
import { MAX_RECURRENCE_STEPS, SeriesTooLongError, endsBeforeStart, lastOccurrence, menuRuleProblem, occurrencePosition, occurrencesAt, walk } from './recurrence-step.js';

const DAY_MS = 86_400_000;
const HOUR_MS = 3_600_000;
const utc = (text: string) => Date.parse(`${text}Z`);

// First, because zoneOffsetMsAt keeps the host's zone from its first use in a process.
describe('a floating series on a host far from UTC', () => {
  const hostTz = process.env.TZ;
  const hostZone = Intl.DateTimeFormat().resolvedOptions().timeZone;
  before(() => { process.env.TZ = 'Australia/Sydney'; });
  after(() => {
    // A deleted TZ alone leaves the process in the zone it had.
    process.env.TZ = hostZone;
    if (hostTz === undefined) delete process.env.TZ; else process.env.TZ = hostTz;
  });

  it('has its occurrences at its own clock times', () => {
    assert.equal(new Date(0).getHours(), 10, 'the host zone was not set');
    const evening = utc('2027-10-02T20:00:00');
    assert.equal(occurrencesAt({ frequency: 'daily' }, { start: '2027-10-01T20:00:00' }, [evening])(evening), 'occurrence');
  });
});

describe('a series in a zone 14 hours ahead of UTC', () => {
  // 09:00 on 12 March there is 19:00 UTC on the 11th, and 08:00 on the 11th in Pago Pago.
  const at = { start: '2027-03-10T09:00:00', zone: 'Pacific/Kiritimati', untilZone: 'Pacific/Pago_Pago' };

  it('includes the occurrence at the instant it ends', () => {
    for (const until of ['2027-03-11T19:00:00Z', '2027-03-11T08:00:00']) {
      assert.deepEqual(lastOccurrence({ frequency: 'daily', until }, at), { kind: 'last', start: '2027-03-12T09:00:00', position: 3 }, until);
    }
  });

  it('finds the occurrence at an instant', () => {
    assert.deepEqual(occurrencePosition({ frequency: 'daily' }, at, '2027-03-11T19:00:00Z'), { kind: 'position', position: 3 });
  });
});

it('an occurrence on a day its zone skipped is found a day later', () => {
  // Samoa had no Friday 30 December 2011, so 09:00 that day falls at 09:00 on the Saturday.
  const at = { start: '2011-12-23T09:00:00', zone: 'Pacific/Apia' };
  const saturday = '2011-12-31T09:00:00+14:00';
  assert.deepEqual(occurrencePosition({ frequency: 'weekly' }, at, saturday), { kind: 'position', position: 2 });
  assert.equal(occurrencesAt({ frequency: 'weekly' }, at, [Date.parse(saturday)])(Date.parse(saturday)), 'occurrence');
});

it('steps past the months without the start\'s day where the end is an instant', () => {
  assert.deepEqual(lastOccurrence({ frequency: 'monthly', until: '2027-05-31T09:00:00' }, { start: '2027-01-31T09:00:00', zone: 'Australia/Sydney' }),
    { kind: 'last', start: '2027-05-31T09:00:00', position: 3 });
});

describe('what it cannot read', () => {
  it('names the end of an all-day series, rather than failing', () => {
    assert.deepEqual(menuRuleProblem({ frequency: 'daily', until: 'June' }, { start: '2027-03-10' }), { part: 'until', problem: 'must be a real date' });
  });

  it('does not call a series ended by an instant when nothing gives the series a zone', () => {
    assert.equal(endsBeforeStart({ frequency: 'daily', until: '2020-01-01T00:00:00Z' }, { start: '2027-03-10T09:00:00' }), false);
  });

  it('refuses to look for an occurrence of a series whose start is not a date', () => {
    for (const occurrence of ['2027-03-10', 'soon']) {
      assert.throws(() => occurrencePosition({ frequency: 'daily' }, { start: 'soon' }, occurrence), /was not checked before it was stepped: start must be a real date/);
    }
  });
});

describe('the last start it examines', () => {
  const daily = { frequency: 'daily' };
  const far = (from: string) => utc(from) + 200 * 366 * 2 * DAY_MS;

  it('answers limit from a day before it, and after it', () => {
    // Every second day, so that a date between two occurrences can be a day from the last one.
    const [rule, at] = [{ frequency: 'daily', interval: 2 }, { start: '2027-01-01T09:00:00' }];
    const lastMs = utc(at.start) + 2 * (MAX_RECURRENCE_STEPS - 1) * DAY_MS;
    const position = (ms: number) => occurrencePosition(rule, at, new Date(ms).toISOString().slice(0, 19)).kind;
    const given = (ms: number) => occurrencesAt(rule, at, [ms])(ms);
    assert.deepEqual([position(lastMs), given(lastMs)], ['position', 'occurrence']);
    for (const ms of [lastMs - DAY_MS, lastMs + HOUR_MS]) assert.deepEqual([position(ms), given(ms)], ['limit', 'limit']);
    const early = lastMs - DAY_MS - HOUR_MS;
    assert.deepEqual([position(early), given(early)], ['not-an-occurrence', 'none']);
  });

  it('is measured on the series\' own clock', () => {
    const at = { start: '2027-01-01T09:00:00', zone: 'America/New_York' };
    const clock = new Date(utc(at.start) + (MAX_RECURRENCE_STEPS - 1) * DAY_MS - DAY_MS - 2 * HOUR_MS).toISOString().slice(0, 19);
    const early = resolveCalendarInstantMs(clock, at.zone);
    const given = occurrencesAt(daily, at, [early, far(at.start)]);
    assert.deepEqual([given(early), given(far(at.start))], ['none', 'limit']);
  });

  it('is the last of the year 9999 for a rule with no end, which is not the end of the rule', () => {
    const starts: number[] = [];
    assert.equal(walk({ frequency: 'yearly' }, { start: '9998-03-10' }, (ms) => { starts.push(ms); return false; }), 'years');
    assert.deepEqual(starts, [utc('9998-03-10T00:00:00'), utc('9999-03-10T00:00:00')]);
  });
});

it('the refusal of a series that ends too far on has a name of its own', () => {
  assert.equal(new SeriesTooLongError('span').name, 'SeriesTooLongError');
});
