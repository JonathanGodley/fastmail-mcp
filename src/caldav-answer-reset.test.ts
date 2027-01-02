// Guests' answers when update_calendar_event changes an event's start (#329): which lines go back to
// "not answered", which stay as stored, and what the caller is told.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { approvalPreview } from './approval-preview.js';
import { describeUpdateCalendarEventResult } from './caldav-write-text.js';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SeriesServerOptions } from './testing/caldav-series-server.js';
import { FOURTH, ORGANIZER, OWN, SERIES, SINGLE, SIXTH, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const ALIAS = 'alias@example.com';
const ME = `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`;
const MY_ALIAS = `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${ALIAS}`;
/** A guest who accepted, one who declined and one who said maybe, each as stored and as reset. */
const ANN = 'ATTENDEE;RSVP=FALSE;PARTSTAT=ACCEPTED;CN=Ann:mailto:ann@example.com';
const ANN_RESET = 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;CN=Ann:mailto:ann@example.com';
const BOB = 'ATTENDEE;PARTSTAT=DECLINED:mailto:bob@example.com';
const BOB_RESET = 'ATTENDEE;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:bob@example.com';
const CAROL = 'ATTENDEE;PARTSTAT=TENTATIVE:mailto:carol@example.com';
const CAROL_RESET = 'ATTENDEE;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:carol@example.com';
const PEOPLE = [ORGANIZER, ME, ANN, BOB];
const RESET = [ME, ANN_RESET, BOB_RESET];
const KEPT = [ME, ANN, BOB];
const [ann, bob, dan] = ['ann', 'bob', 'dan'].map(name => ({ email: `${name}@example.com` }));

/** The sixth occurrence, renamed and left at its own time. */
const RENAMED = vevent(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T090000'), 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3');
const FLOATING = SINGLE.map(line => line.replace(`;TZID=${SYDNEY}`, ''));
const UTC = vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'SUMMARY:Once', 'SEQUENCE:3', ...PEOPLE);
const NO_START = vevent('SUMMARY:Once', 'SEQUENCE:3', ...PEOPLE);
const single = (...people: string[]) => inserted(SINGLE, ...people);
const attendees = (block: string[]) => block.filter(line => line.startsWith('ATTENDEE'));

/** Preview the call, make it, and give the guest lines it sent by block, and what the preview and the result say of answers. */
async function change(blocks: string[][], fields: UpdateEventFields, options: Partial<SeriesServerOptions> = {}) {
  const { client, writes } = makeSeriesServer(record(blocks), { starts: THURSDAYS, addresses: [LOGIN, ALIAS], ...options });
  const [{ text }] = await approvalPreview({ tool: 'update_calendar_event', input: JSON.stringify({ eventId: UID, ...fields }) }, { calendar: () => client } as any);
  const result = await client.updateCalendarEvent(UID, fields);
  assert.equal(result.unconfirmed, undefined);
  assert.equal(writes.length, fields.fromOccurrence === undefined ? 1 : 2);
  const sent = writes.map(write => eventBlocks(write.body!.join('\r\n')));
  return {
    sent, result, lines: sent.flat().map(attendees),
    previewed: JSON.parse(text).hookSpecificOutput.updatedInput['4_answers_reset'] as string | undefined,
    told: /\d+ guest[^.]* reset to [^.]*\./.exec(describeUpdateCalendarEventResult(result))?.[0],
  };
}
const TOLD = {
  none: { previewed: undefined, told: undefined },
  one: { previewed: '1 guest, to not answered, because the start changes', told: "1 guest's answer was reset to not answered, because the start changed." },
  two: { previewed: '2 guests, to not answered, because the start changes', told: "2 guests' answers were reset to not answered, because the start changed." },
};
/** Assert the guest lines of every block sent, and what the preview and the result said. */
async function expectLines(call: ReturnType<typeof change>, lines: string[][], told: keyof typeof TOLD) {
  const { previewed, told: said, lines: sent } = await call;
  assert.deepEqual(sent, lines);
  assert.equal(previewed, TOLD[told].previewed);
  assert.equal(said, TOLD[told].told);
}

describe('a single event whose start changes', () => {
  it('resets every guest\'s answer and leaves this account\'s own', () =>
    expectLines(change([single(...PEOPLE)], { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00' }), [RESET], 'two'));

  it('resets a maybe, and counts no guest who had not answered', () =>
    expectLines(change([single(ORGANIZER, CAROL, 'ATTENDEE:mailto:bob@example.com')], { start: '2027-01-08T09:00:00', end: '2027-01-08T10:00:00' }),
      [[CAROL_RESET, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:bob@example.com']], 'one'));

  it('resets them when it is made all-day', () =>
    expectLines(change([single(...PEOPLE)], { start: '2027-01-07', end: '2027-01-08' }), [RESET], 'two'));

  it('resets them with notify false, and on an event long over', async () => {
    const fields = { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00' };
    await expectLines(change([single(...PEOPLE)], { ...fields, notify: false }), [RESET], 'two');
    await expectLines(change([single(...PEOPLE)], fields, { now: Date.parse('2030-01-01T00:00:00Z') }), [RESET], 'two');
  });

  it('resets a guest who stays on a new list, and counts none who goes', () =>
    expectLines(change([single(...PEOPLE)], { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00', participants: [ann, dan] }),
      [[ME, ANN_RESET, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:dan@example.com']], 'one'));

  it('resets a silent guest notify: true invites, with a new list or without', async () => {
    const people = [ORGANIZER, ME, BOB.replace('ATTENDEE', 'ATTENDEE;SCHEDULE-AGENT=NONE')];
    const fields = { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00', notify: true };
    for (const list of [{}, { participants: [bob] }]) {
      const call = change([single(...people)], { ...fields, ...list });
      await expectLines(call, [[ME, BOB_RESET]], 'one');
      assert.equal((await call).result.scheduling?.unsilenced, 1);
    }
  });

  it('resets them where the stored start is in a time zone that cannot be read', () =>
    expectLines(change([inserted(SINGLE.map(line => line.replace(SYDNEY, 'Nowhere/Land')), ...PEOPLE)], { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', timeZone: SYDNEY }), [RESET], 'two'));

  it('resets them where an event stored with no start is given one', () =>
    expectLines(change([NO_START], { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' }), [RESET], 'two'));

  it('leaves the line this account gets with its first guests', () =>
    expectLines(change([SINGLE], { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00', participants: [ann] }),
      [[`ATTENDEE;CN=${LOGIN};PARTSTAT=ACCEPTED:mailto:${LOGIN}`, 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:ann@example.com']], 'none'));

  it('resets them where the same clock in another time zone is the same moment', async () => {
    const winter = vevent(at('DTSTART', '20270708T110000'), at('DTEND', '20270708T120000'), 'SUMMARY:Once', 'SEQUENCE:3', ...PEOPLE);
    const call = change([winter], { start: '2027-07-08T11:00:00', end: '2027-07-08T12:00:00', timeZone: 'Australia/Brisbane' });
    await expectLines(call, [RESET], 'two');
    assert.equal(property((await call).sent[0][0], 'DTSTART'), 'DTSTART;TZID=Australia/Brisbane:20270708T110000');
  });

  it('resets them where another clock in another time zone is the same moment', async () => {
    const brisbane = vevent('DTSTART;TZID=Australia/Brisbane:20270708T110000', 'DTEND;TZID=Australia/Brisbane:20270708T120000', 'SUMMARY:Once', 'SEQUENCE:3', ...PEOPLE);
    const call = change([brisbane], { start: '2027-07-08T10:00:00', end: '2027-07-08T11:00:00', timeZone: 'Asia/Tokyo' });
    await expectLines(call, [RESET], 'two');
    assert.equal(property((await call).sent[0][0], 'DTSTART'), 'DTSTART;TZID=Asia/Tokyo:20270708T100000');
  });

  it('resets them where one stored in UTC is given the same moment in a time zone', async () => {
    const call = change([UTC], { start: '2027-01-07T08:00:00', end: '2027-01-07T09:00:00', timeZone: 'Australia/Brisbane' });
    await expectLines(call, [RESET], 'two');
    assert.equal(property((await call).sent[0][0], 'DTSTART'), 'DTSTART;TZID=Australia/Brisbane:20270107T080000');
  });

  it('resets them where one stored in UTC gets another end alone, since its start is then written in a time zone', async () => {
    const call = change([UTC], { end: '2027-01-07T12:00:00' });
    await expectLines(call, [RESET], 'two');
    assert.equal(property((await call).sent[0][0], 'DTSTART'), at('DTSTART', '20270107T090000'));
  });

  it('resets them on a floating event', () =>
    expectLines(change([inserted(FLOATING, ...PEOPLE)], { start: '2027-01-07T09:30:00' }), [RESET], 'two'));

  it('resets them when the same call makes it repeat', () =>
    expectLines(change([single(...PEOPLE)], { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00', recurrenceRule: { frequency: 'weekly', count: 4 } }), [RESET], 'two'));

  it('raises its revision number by one in the write that resets them', async () => {
    const call = change([single(...PEOPLE)], { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00' });
    await expectLines(call, [RESET], 'two');
    assert.deepEqual((await call).sent.flat().map(block => block.filter(line => line.startsWith('SEQUENCE'))), [['SEQUENCE:4']]);
  });

  it('is refused, with no answer reset, where its revision number cannot be raised', async () => {
    const stored = record([inserted(SINGLE.map(line => line.replace('SEQUENCE:3', 'SEQUENCE:2147483647')), ...PEOPLE)]);
    const { client, writes } = makeSeriesServer(stored, { starts: [], addresses: [LOGIN, ALIAS] });
    const outcome = await client.updateCalendarEvent(UID, { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00' }).catch((e: Error) => e);
    assert.deepEqual(writes, []);
    assert.match(outcome instanceof Error ? outcome.message : '', /^"Once" cannot be given a new start, .* Nothing was changed\. /);
  });
});

describe('a whole series whose start changes', () => {
  const later = { series: true, start: '2027-01-07T11:00:00' };

  it('resets the answers on every block, one whose own start stays and one with other guests included', () =>
    expectLines(change([inserted(SERIES, ...PEOPLE), inserted(OWN, ORGANIZER, ME, ANN)], later), [RESET, [ME, ANN_RESET]], 'two'));

  it('resets a guest who is on an edited occurrence alone', () =>
    expectLines(change([inserted(SERIES, ORGANIZER, ME), inserted(RENAMED, ORGANIZER, ME, BOB)], later), [[ME], [ME, BOB_RESET]], 'one'));

  it('resets those who stay on a new list, and those on a block it does not reach', () =>
    expectLines(change([inserted(SERIES, ...PEOPLE), inserted(OWN, ORGANIZER, CAROL)], { ...later, participants: [ann] }), [[ME, ANN_RESET], [CAROL_RESET]], 'two'));

  it('resets them where the first occurrence is at the same moment in another time zone', () =>
    expectLines(change([inserted(SERIES, ...PEOPLE)], { series: true, start: '2027-01-07T08:00:00', end: '2027-01-07T09:00:00', timeZone: 'Australia/Brisbane' }), [RESET], 'two'));

  it('resets them where the first occurrence is at the same moment by a clock daylight saving skips', () => {
    const early = [vevent(at('DTSTART', '20271003T033000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3', ...PEOPLE)];
    return expectLines(change(early, { series: true, start: '2027-10-03T02:30:00' }), [RESET], 'two');
  });

  it('resets the one event left when the repeat is taken off, and counts no guest of an occurrence that goes', async () => {
    await expectLines(change([inserted(SERIES, ORGANIZER, ME, ANN), inserted(OWN, ORGANIZER, BOB)], { ...later, clearFields: ['recurrenceRule'] }), [[ME, ANN_RESET]], 'one');
  });

  it('is not confirmed where the server keeps an answer that was sent as reset', async () => {
    const { client } = makeSeriesServer(record([inserted(SERIES, ...PEOPLE)]), {
      starts: THURSDAYS, onWrite: (land, sent) => { land(sent.replace(ANN_RESET, ANN)); return { status: 204 }; },
    });
    const { unconfirmed, scheduling } = await client.updateCalendarEvent(UID, later);
    assert.match(unconfirmed?.failure ?? '', /^Not confirmed: .* what the calendar server now holds is neither the series as it was nor what was asked for/);
    assert.equal(scheduling?.answersReset, undefined);
  });
});

describe('one occurrence whose start changes', () => {
  it('resets the answers on a new block for it, and none on the series', () =>
    expectLines(change([inserted(SERIES, ...PEOPLE)], { occurrence: FOURTH, start: '2027-01-28T10:00:00' }), [KEPT, RESET], 'two'));

  it('resets them on its block alone at the same moment in another time zone', () =>
    expectLines(change([inserted(SERIES, ...PEOPLE)], { occurrence: FOURTH, start: '2027-01-28T08:00:00', end: '2027-01-28T09:00:00', timeZone: 'Australia/Brisbane' }), [KEPT, RESET], 'two'));

  it('resets those on the block it has, and no other\'s', () =>
    expectLines(change([inserted(SERIES, ...PEOPLE), inserted(OWN, ORGANIZER, ME, ANN)], { occurrence: SIXTH, start: '2027-02-11T14:00:00' }), [KEPT, [ME, ANN_RESET]], 'one'));

  it('is not confirmed where the server keeps an answer that was sent as reset', async () => {
    const { client } = makeSeriesServer(record([inserted(SERIES, ...PEOPLE)]), {
      starts: THURSDAYS, onWrite: (land, sent) => { land(sent.replace(ANN_RESET, ANN)); return { status: 204 }; },
    });
    const { unconfirmed, scheduling } = await client.updateCalendarEvent(UID, { occurrence: FOURTH, start: '2027-01-28T10:00:00' });
    assert.match(unconfirmed?.failure ?? '', /^Not confirmed: .* what the calendar server now holds is neither the series as it was nor what was asked for/);
    assert.equal(scheduling?.answersReset, undefined);
  });
});

describe('a line that is reset', () => {
  const move = { start: '2027-01-07T10:00:00', end: '2027-01-07T11:00:00' };

  it('keeps the mark that its guest is not to be mailed', () =>
    expectLines(change([single(ORGANIZER, BOB.replace('ATTENDEE', 'ATTENDEE;SCHEDULE-AGENT=NONE'))], move),
      [[BOB_RESET.replace('ATTENDEE', 'ATTENDEE;SCHEDULE-AGENT=NONE')]], 'one'));

  it('is each line of a guest who has two, counted once', () =>
    expectLines(change([single(ORGANIZER, BOB, BOB.replace('DECLINED', 'ACCEPTED'))], move), [[BOB_RESET, BOB_RESET]], 'one'));

  it('counts a guest who had answered on the one of two lines a new list drops', async () => {
    const people = [ORGANIZER, 'ATTENDEE;PARTSTAT=NEEDS-ACTION:mailto:ann@example.com', 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:ann@EXAMPLE.com'];
    const reset = 'ATTENDEE;PARTSTAT=NEEDS-ACTION;RSVP=TRUE:mailto:ann@example.com';
    await expectLines(change([single(...people)], { ...move, participants: [ann] }), [[reset]], 'one');
    await expectLines(change([inserted(SERIES, ...people)], { series: true, start: '2027-01-07T11:00:00', participants: [ann] }), [[reset]], 'one');
  });

  it('is none that cannot be read, which is not counted', async () => {
    const unread = 'ATTENDEE;PARTSTAT=ACCEPTED';
    await expectLines(change([single(ORGANIZER, ANN, unread)], move), [[ANN_RESET, unread]], 'one');
    await expectLines(change([inserted(SERIES, ORGANIZER, ANN, unread)], { series: true, start: '2027-01-07T11:00:00' }), [[ANN_RESET, unread]], 'one');
  });

  it('is none at an address of this account', async () => {
    await expectLines(change([single(ORGANIZER, MY_ALIAS, ANN)], move), [[MY_ALIAS, ANN_RESET]], 'one');
    await expectLines(change([inserted(SERIES, ORGANIZER, MY_ALIAS, ANN)], { series: true, start: '2027-01-07T11:00:00' }), [[MY_ALIAS, ANN_RESET]], 'one');
  });

  it('is not told of where no guest had answered', () => {
    const asked = 'ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:dan@example.com';
    return expectLines(change([single(ORGANIZER, ME, asked)], move), [[ME, asked]], 'none');
  });
});

describe('answers stay as stored', () => {
  const calls: Array<[name: string, fields: UpdateEventFields]> = [
    ['the title', { title: 'New' }], ['the place', { location: 'Room 2' }], ['free/busy', { transparency: 'free' }],
    ['the reminders', { reminders: [{ amount: 1, unit: 'hours' }] }],
  ];
  for (const [name, fields] of [...calls, ['the length', { end: '2027-01-07T12:00:00' }] as (typeof calls)[number]]) {
    it(`on a single event when only ${name} changes`, () => expectLines(change([single(...PEOPLE)], fields), [KEPT], 'none'));
  }
  for (const [name, fields] of [...calls, ['the length', { end: '2027-01-07T12:00:00' }] as (typeof calls)[number]]) {
    it(`on a whole series when only ${name} changes`, () => expectLines(change([inserted(SERIES, ...PEOPLE)], { series: true, ...fields }), [KEPT], 'none'));
  }
  for (const [name, fields] of [...calls, ['the length', { end: '2027-01-28T12:00:00' }] as (typeof calls)[number]]) {
    it(`on one occurrence when only ${name} changes`, () => expectLines(change([inserted(SERIES, ...PEOPLE)], { occurrence: FOURTH, ...fields }), [KEPT, KEPT], 'none'));
  }

  it('when the stored start is passed back beside another change', async () => {
    await expectLines(change([single(...PEOPLE)], { start: '2027-01-07T09:00:00', end: '2027-01-07T12:00:00' }), [KEPT], 'none');
    await expectLines(change([inserted(SERIES, ...PEOPLE)], { series: true, start: '2027-01-07T09:00:00', title: 'New' }), [KEPT], 'none');
    await expectLines(change([inserted(SERIES, ...PEOPLE)], { occurrence: FOURTH, start: FOURTH, title: 'New' }), [KEPT, KEPT], 'none');
  });

  it('when the stored start of a floating event is passed back beside another change', () =>
    expectLines(change([inserted(FLOATING, ...PEOPLE)], { start: '2027-01-07T09:00:00', title: 'New' }), [KEPT], 'none'));

  it('when a whole series stored in UTC gets another end, which leaves its start in UTC', async () => {
    const utc = vevent('DTSTART:20270106T220000Z', 'DTEND:20270106T230000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3', ...PEOPLE);
    const call = change([utc], { series: true, end: '2027-01-07T10:30:00' }, { starts: ['20270106T220000Z', '20270113T220000Z'] });
    await expectLines(call, [KEPT], 'none');
    assert.equal(property((await call).sent[0][0], 'DTSTART'), 'DTSTART:20270106T220000Z');
  });

  it('when an event stored with no start gets another title', () =>
    expectLines(change([NO_START], { title: 'New' }), [KEPT], 'none'));

  it('when a day stored as a clock gets another end, though its start is then written as a date', async () => {
    const camp = vevent('DTSTART;VALUE=DATE:20270201', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp', 'SEQUENCE:3', ...PEOPLE);
    const asClock = vevent('RECURRENCE-ID;VALUE=DATE:20270208', 'DTSTART:20270208T133000', 'DURATION:P1D', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'SUMMARY:Stocktake', 'SEQUENCE:3', ...PEOPLE);
    const call = change([camp, asClock], { occurrence: '2027-02-08', end: '2027-02-10' }, { starts: ['20270201', '20270208', '20270215', '20270222'] });
    await expectLines(call, [KEPT, KEPT], 'none');
    assert.equal(property((await call).sent[0][1], 'DTSTART'), 'DTSTART;VALUE=DATE:20270208');
  });

  it('on both series when an occurrence and every later one move', () =>
    expectLines(change([inserted(SERIES, ...PEOPLE)], { fromOccurrence: FOURTH, start: '2027-01-28T11:00:00' }), [KEPT, KEPT], 'none'));
});
