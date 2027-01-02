// The people lines of a repeating event this account organises: which are guests, which a write
// changes, and that every other line stays as stored (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import type { UpdateEventFields } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks } from './testing/caldav-expansion.js';
import { LOGIN, SYDNEY, UID, at, inserted, makeSeriesServer, record, vevent, type SentWrite } from './testing/caldav-series-server.js';
import { ANN, FOURTH, ORGANIZER, SERIES, SINGLE, SIXTH, THURSDAYS } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const ME = `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${LOGIN}`;
const BOB = 'ATTENDEE:mailto:bob@example.com';
const CAROL = 'ATTENDEE:mailto:carol@example.com';
const silent = (line: string) => line.replace('ATTENDEE', 'ATTENDEE;SCHEDULE-AGENT=NONE');
/** A guest's line as this server writes a new one. */
const asNew = (line: string) => line.replace(/(;SCHEDULE-AGENT=NONE)?:mailto/, ';RSVP=TRUE;PARTSTAT=NEEDS-ACTION$1:mailto');
/** A line whose quote is never closed, so that its address cannot be read. */
const UNREAD = 'ATTENDEE;CN="Dan:mailto:dan@example.com';
const [ann, bob, carol] = ['ann', 'bob', 'carol'].map(name => ({ email: `${name}@example.com` }));
/** The occurrence of 11 February, under a title of its own. */
const edited = (...people: string[]) => vevent(at('RECURRENCE-ID', '20270211T090000'), at('DTSTART', '20270211T090000'), 'DURATION:PT1H', 'SUMMARY:Offsite', 'SEQUENCE:3', ...people);
const series = (...people: string[]) => inserted(SERIES, ...people);

const server = (...blocks: string[][]) => makeSeriesServer(record(blocks), { starts: THURSDAYS });
const written = (write: SentWrite) => eventBlocks(write.body!.join('\r\n'));
/** A block as a write leaves it, but for the number and stamps it raises. */
const content = (block: string[]) => block.filter(line => !/^(SEQUENCE|DTSTAMP|LAST-MODIFIED)[:;]/.test(line));
const attendees = (block: string[]) => block.filter(line => line.startsWith('ATTENDEE'));
async function update(blocks: string[][], fields: UpdateEventFields) {
  const made = server(...blocks);
  const { scheduling, unchanged, unconfirmed } = await made.client.updateCalendarEvent(UID, { series: true, ...fields });
  assert.equal(unconfirmed, undefined);
  assert.equal(made.writes.length, unchanged ? 0 : 1);
  return { scheduling, unchanged, blocks: unchanged ? [] : written(made.writes[0]) };
}
const byDefault = (reason: string, notify = true) => ({ notify, source: 'default', reason, role: 'organised' });

describe('who counts as a guest', () => {
  it('not this account, whose own line is not one the server mails', async () => {
    const people = [ORGANIZER, ME, silent(BOB)];
    assert.deepEqual((await update([series(...people)], { title: 'New' })).scheduling, byDefault('no-mailed-guests', false));
    const { client } = server(series(ORGANIZER, ME, ANN));
    for (const plan of [await client.planCalendarUpdate(UID, { series: true, title: 'New' }), await client.planCalendarDelete(UID, undefined, true)]) {
      assert.equal(plan.role, 'organised');
      assert.deepEqual(plan.guests.map(guest => guest.email), ['ann@example.com']);
    }
  });

  it('one whose line cannot be read, beside as many that can', async () => {
    const people = [ORGANIZER, ANN, UNREAD];
    assert.deepEqual((await update([series(...people)], { title: 'New' })).scheduling, byDefault('mailed-guests'));
    const { client, writes } = server(series(...people));
    assert.deepEqual((await client.deleteCalendarEvent(UID, undefined, undefined, { series: true })).scheduling, byDefault('mailed-guests'));
    assert.deepEqual(writes[0].headers, {});
  });

  it('of an event read by its id, one whose line cannot be read too', async () => {
    const { client } = server(inserted(SINGLE, ORGANIZER, UNREAD));
    assert.equal((await client.getCalendarEventById(UID)).scheduling.hasOtherGuests, true);
    assert.equal((await server(inserted(SINGLE, ORGANIZER, ME)).client.getCalendarEventById(UID)).scheduling.hasOtherGuests, undefined);
  });
});

describe('a new list of guests', () => {
  it('goes to an occurrence with the same guests in another order', async () => {
    const { blocks } = await update([series(ORGANIZER, ANN, BOB), edited(ORGANIZER, BOB, ANN)], { participants: [carol] });
    assert.deepEqual(blocks.map(attendees), [[asNew(CAROL)], [asNew(CAROL)]]);
  });

  it('goes to no occurrence with other guests', async () => {
    const { blocks } = await update([series(ORGANIZER, ANN), edited(ORGANIZER, BOB)], { participants: [carol] });
    assert.deepEqual(blocks.map(attendees), [[asNew(CAROL)], [BOB]]);
  });

  it('goes to no occurrence whose one guest has an address that runs two of the series\' together', async () => {
    const joined = 'ATTENDEE:mailto:ann@invalidbob@example.com';
    const { blocks } = await update([series(ORGANIZER, 'ATTENDEE:mailto:ann@invalid', BOB), edited(ORGANIZER, joined)], { participants: [carol] });
    assert.deepEqual(blocks.map(attendees), [[asNew(CAROL)], [joined]]);
  });

  it('with no one on it takes the lines off and leaves none in their place', async () => {
    const { blocks } = await update([series(ORGANIZER, ANN)], { participants: [] });
    assert.deepEqual(blocks.map(content), [content(series(ORGANIZER))]);
  });

  it('with no one on it changes nothing where only an edited occurrence has a guest', async () => {
    assert.deepEqual((await update([series(ORGANIZER), edited(ORGANIZER, ANN)], { participants: [] })).unchanged, { of: 'series' });
  });

  it('keeps the line of a guest given the name they have, and changes nothing else on that of one renamed', async () => {
    const stored = 'ATTENDEE;PARTSTAT=ACCEPTED;CN=Ann;ROLE=OPT-PARTICIPANT:mailto:ann@example.com';
    assert.deepEqual((await update([series(ORGANIZER, stored)], { participants: [{ ...ann, name: 'Ann' }] })).unchanged, { of: 'series' });
    const same = await update([series(ORGANIZER, stored)], { participants: [{ ...ann, name: 'Ann' }, bob] });
    assert.deepEqual(attendees(same.blocks[0]), [stored, asNew(BOB)]);
    const { blocks } = await update([series(ORGANIZER, stored)], { participants: [{ ...ann, name: 'Anna' }] });
    assert.deepEqual(attendees(blocks[0]), ['ATTENDEE;CN=Anna;PARTSTAT=ACCEPTED;ROLE=OPT-PARTICIPANT:mailto:ann@example.com']);
  });

  it('that is the first has this account as accepted, under the organizer\'s name and no other parameter of it', async () => {
    const { blocks, scheduling } = await update([series(`ORGANIZER;SCHEDULE-AGENT=SERVER;CN=Owner:mailto:${LOGIN}`)], { participants: [ann] });
    assert.deepEqual(attendees(blocks[0]), [`ATTENDEE;CN=Owner;PARTSTAT=ACCEPTED:mailto:${LOGIN}`, asNew('ATTENDEE:mailto:ann@example.com')]);
    assert.deepEqual(scheduling, byDefault('create'));
  });

  it('that is the first goes by the notify passed', async () => {
    const quiet = await update([series(ORGANIZER)], { participants: [ann], notify: false });
    assert.deepEqual(quiet.scheduling, { notify: false, source: 'caller', role: 'organised', silentGuests: 1 });
    assert.deepEqual(content(quiet.blocks[0]), content(series(ORGANIZER, asNew('ATTENDEE;SCHEDULE-AGENT=NONE:mailto:ann@example.com'))));
    assert.deepEqual((await update([series(ORGANIZER)], { participants: [ann], notify: true })).scheduling, { notify: true, source: 'caller', role: 'organised' });
  });
});

describe('notify: true', () => {
  it('takes the silent mark off the guests that have it, and counts only those', async () => {
    const { blocks, scheduling } = await update([series(ORGANIZER, silent(ME), ANN, silent(BOB))], { notify: true });
    assert.deepEqual(attendees(blocks[0]), [silent(ME), ANN, BOB]);
    assert.deepEqual(scheduling, { notify: true, source: 'caller', role: 'organised', unsilenced: 1 });
  });

  it('by itself is a change for a silent guest alone, and not for this account\'s own silent line', async () => {
    await assert.rejects(update([series(ORGANIZER, silent(ME), ANN)], { notify: true }), /^InvalidInputError: Nothing to change on that series: /);
    await assert.rejects(update([series(ORGANIZER, silent(BOB))], { notify: false }), /^InvalidInputError: Nothing to change on that series: /);
  });
});

describe('the lines a change does not concern', () => {
  it('keep their place, those of two guests in the middle of a block included', async () => {
    const stored = [...SERIES.slice(0, 3), ORGANIZER, ANN, BOB, ...SERIES.slice(3)];
    const { blocks } = await update([stored], { title: 'New' });
    assert.deepEqual(content(blocks[0]), content(stored).map(line => line.replace('SUMMARY:Planning', 'SUMMARY:New')));
  });

  const named = (name: string) => `ORGANIZER;CN=${name}:mailto:${LOGIN}`;
  it('keep each block\'s own spelling of the organizer', async () => {
    const stored = [series(named('Owner'), ANN), edited(named('The owner'), ANN)];
    for (const fields of [{ title: 'New' }, { participants: [ann, bob] }]) {
      const { blocks } = await update(stored, fields);
      assert.deepEqual(blocks.map(block => block.filter(line => line.startsWith('ORGANIZER'))), [[named('Owner')], [named('The owner')]]);
    }
  });

  const BLANK = '\u00a0';
  it('include one of nothing but a no-break space, on an edited occurrence that gets an organizer', async () => {
    const people = (block: string[]) => block.filter(line => line === BLANK || /^(ORGANIZER|ATTENDEE)/.test(line));
    // With the first guests of the whole series, and by a change of title where the series has guests already.
    const first = await update([SERIES, edited(BLANK)], { participants: [ann] });
    assert.deepEqual(people(first.blocks[1]).map(line => line.split(/[;:]/)[0]), [BLANK, 'ATTENDEE', 'ATTENDEE', 'ORGANIZER']);
    const second = await update([series(ORGANIZER, ANN), edited(BLANK)], { title: 'New' });
    assert.deepEqual(people(second.blocks[1]), [BLANK, ORGANIZER]);
  });

  it('of an occurrence, include every other occurrence', async () => {
    const other = vevent(at('RECURRENCE-ID', '20270204T090000'), at('DTSTART', '20270204T090000'), 'DURATION:PT1H', 'SUMMARY:Review', 'SEQUENCE:3', ORGANIZER, ANN);
    const made = server(series(ORGANIZER, ANN), other, edited(ORGANIZER, ANN));
    for (const occurrence of [FOURTH, SIXTH]) assert.equal((await made.client.updateCalendarEvent(UID, { occurrence, location: 'Room 2' })).unconfirmed, undefined);
    assert.deepEqual(written(made.writes[1]).map(block => block.find(line => line.startsWith('SUMMARY'))), ['SUMMARY:Planning', 'SUMMARY:Review', 'SUMMARY:Offsite', 'SUMMARY:Planning']);
  });
});
