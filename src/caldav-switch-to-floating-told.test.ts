// What a change to floating time says of itself, in its result and in the approval prompt, and the lengths it
// keeps (#328). What it stores is in caldav-switch-to-floating.test.ts.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { approvalPreview, type PreviewSources } from './approval-preview.js';
import { type UpdateEventFields } from './caldav-write-results.js';
import { updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { eventBlocks, expand, property } from './testing/caldav-expansion.js';
import { EVENT_URL, LOGIN, SYDNEY, UID, at, makeSeriesServer, record, vevent } from './testing/caldav-series-server.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const HOUR = 'DURATION:PT1H';
const inZone = (zone: string) => (name: string, clock: string) => `${name};TZID=${zone}:${clock}`;
const [tokyo, newYork] = ['Asia/Tokyo', 'America/New_York'].map(inZone);
const GUESTS = [`ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;PARTSTAT=ACCEPTED:mailto:guest@example.com'];

/** Has the server place the zone `Probe/Unlisted`, which only the record defines, as it does `zone`: the stand-in's own expansion cannot. */
function placeUnlistedAs(zone: string, client: object, held: () => { data: string; etag: string }, starts: string[]) {
  const dav = (client as any).client;
  const plain = dav.fetchCalendarObjects;
  dav.fetchCalendarObjects = async (p: any) => {
    if (!p.expand) return plain(p);
    const { data, etag } = held();
    const blocks = expand(data.replaceAll('Probe/Unlisted', zone), starts, Date.parse(p.timeRange.start), Date.parse(p.timeRange.end));
    return [{ url: EVENT_URL, etag, data: ['BEGIN:VCALENDAR', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n') }];
  };
}

/** Makes a change that must be accepted: what the prompt said first, then the blocks sent, if any, and the result in words. */
async function change(blocks: string[][], fields: UpdateEventFields, starts: string[] = [], unlistedAs?: string) {
  const { client, writes, held } = makeSeriesServer(record(blocks), { starts });
  if (unlistedAs !== undefined) placeUnlistedAs(unlistedAs, client, () => held.get(EVENT_URL)!, starts);
  const given = { timeZone: 'floating', ...fields };
  const sources = { mail: assert.fail, contacts: assert.fail, tasks: assert.fail, calendar: () => client } as unknown as PreviewSources;
  const [item] = await approvalPreview({ tool: 'update_calendar_event', input: JSON.stringify({ eventId: UID, ...given }) }, sources);
  const prompt: Record<string, string> = JSON.parse(item.text).hookSpecificOutput?.updatedInput ?? {};
  assert.equal(writes.length, 0);
  const result = await client.updateCalendarEvent(UID, given).catch((err: Error) => assert.fail(`refused: ${err.message}`));
  assert.equal(result.unconfirmed, undefined);
  return { prompt, result, sent: writes.flatMap(({ body }) => eventBlocks(body!.join('\r\n'))), text: updateCalendarEventContent(result, '')[0].text };
}
const refusal = async (blocks: string[][], fields: UpdateEventFields = {}) => {
  const { client, writes } = makeSeriesServer(record(blocks), { starts: [] });
  const message = await client.updateCalendarEvent(UID, { timeZone: 'floating', ...fields }).then(() => assert.fail('the call was not refused'), (err: Error) => err.message);
  assert.equal(writes.length, 0);
  return message;
};
const once = (...times: string[]) => vevent(...times, ...GUESTS, 'SUMMARY:Once', 'SEQUENCE:3');
const weekly = (...times: string[]) => vevent(...times, 'RRULE:FREQ=WEEKLY', 'SUMMARY:Planning', 'SEQUENCE:3');
const own = (...times: string[]) => vevent(...times, 'SUMMARY:Offsite', 'SEQUENCE:3');

describe('a series whose own start and end are in two zones', () => {
  it('keeps the length of an occurrence in one zone, whichever of its two lengths that is the same as (#328)', async () => {
    // From 13:00 in Sydney to 14:00 in Tokyo is three hours in January.
    const series = weekly(at('DTSTART', '20270107T130000'), tokyo('DTEND', '20270107T140000'));
    const long = own(at('RECURRENCE-ID', '20270121T130000'), at('DTSTART', '20270121T150000'), at('DTEND', '20270121T180000'));
    for (const fields of [{}, { start: '2027-01-07T13:00:00', end: '2027-01-07T14:00:00' }]) {
      const { sent, result } = await change([series, long], { series: true, ...fields });
      assert.deepEqual([property(sent[0], 'DTSTART'), property(sent[0], 'DURATION')], ['DTSTART:20270107T130000', HOUR]);
      assert.deepEqual([property(sent[1], 'DTSTART'), property(sent[1], 'DURATION') ?? property(sent[1], 'DTEND')], ['DTSTART:20270121T150000', 'DURATION:PT3H']);
      assert.deepEqual(result.series?.length, { before: '3 hours', after: '1 hour', keepOwn: 1 });
    }
  });

  for (const [day, scope] of [['07', { series: true }], ['14', { fromOccurrence: '2027-01-14T13:00:00' }]] as const) {
    it(`gives a new length to the occurrences that really ran as long as it did, and to no other, with ${Object.keys(scope)[0]}`, async () => {
      const series = weekly(at('DTSTART', '20270107T130000'), tokyo('DTEND', '20270107T140000'));
      const [hour, three] = [HOUR, 'DURATION:PT3H'].map((length, i) => own(at('RECURRENCE-ID', `202701${21 + 7 * i}T130000`), at('DTSTART', `202701${21 + 7 * i}T150000`), length));
      const { sent, result, prompt } = await change([series, hour, three], { ...scope, start: `2027-01-${day}T13:00:00`, end: `2027-01-${day}T15:00:00` }, ['07', '14', '21', '28'].map(d => `202701${d}T130000`));
      assert.deepEqual(sent.slice(0, 3).map(block => property(block, 'DURATION')), ['DURATION:PT2H', HOUR, 'DURATION:PT2H']);
      assert.deepEqual(result.series?.length, { before: '3 hours', after: '2 hours', keepOwn: 1 });
      assert.equal(prompt['3_length'], '3 hours, which becomes 2 hours; 1 edited occurrence keeps its own length');
    });
  }

  it('is measured by its clocks where the start has no zone, there being no other length to state', async () => {
    const series = weekly('DTSTART:20270107T130000', at('DTEND', '20270107T140000'));
    const [same, long] = [own('RECURRENCE-ID:20270114T130000', 'DTSTART:20270114T150000', HOUR), own('RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T150000', 'DURATION:PT3H')];
    const { result } = await change([series, same, long], { series: true });
    assert.equal(result.series?.length, undefined);
    const longer = await change([series, same, long], { series: true, start: '2027-01-07T13:00:00', end: '2027-01-07T15:00:00' });
    assert.deepEqual(longer.result.series?.length, { before: '1 hour', after: '2 hours', keepOwn: 1 });
    assert.deepEqual(longer.sent.map(block => property(block, 'DURATION')), ['DURATION:PT2H', 'DURATION:PT2H', 'DURATION:PT3H']);
  });
});

describe('part of a series with a zone on one of its start and end only, put on floating time', () => {
  // Where the server places the two, the end is before the start.
  const forms = {
    'on the end': [weekly('DTSTART:20270107T130000', at('DTEND', '20270107T140000')), own('RECURRENCE-ID:20270121T130000', 'DTSTART:20270121T130000', at('DTEND', '20270121T140000'))],
    'on the start': [weekly(newYork('DTSTART', '20270107T130000'), 'DTEND:20270107T140000'), own(newYork('RECURRENCE-ID', '20270121T130000'), newYork('DTSTART', '20270121T130000'), HOUR)],
  };
  const starts = ['07', '14', '21', '28'].map(day => `202701${day}T130000`);
  for (const [form, [series, edited]] of Object.entries(forms)) {
    const second = form === 'on the end' ? '2027-01-14T13:00:00' : '2027-01-15T05:00:00';

    it(`keeps the length between the clocks stored, ${form}, from one occurrence on`, async () => {
      const { sent, result, prompt } = await change([series], { fromOccurrence: second }, starts);
      assert.deepEqual([property(sent[0], 'DTSTART'), property(sent[0], 'DURATION'), property(sent[0], 'DTEND')], ['DTSTART:20270114T130000', HOUR, undefined]);
      assert.equal(result.series?.length, undefined);
      assert.equal(prompt['3_length'], undefined);
    });

    it(`gives a new length to an edited occurrence as long by those clocks, ${form}`, async () => {
      const { sent, result, text } = await change([series, edited], { fromOccurrence: second, start: '2027-01-14T13:00:00', end: '2027-01-14T15:00:00' }, starts);
      assert.deepEqual(sent.slice(0, 2).map(block => property(block, 'DURATION')), ['DURATION:PT2H', 'DURATION:PT2H']);
      assert.deepEqual(result.series?.length, { before: '1 hour', after: '2 hours' });
      assert.doesNotMatch(text, /keeps its own length/);
    });

    it(`keeps that length for one occurrence, ${form}`, async () => {
      const { sent, prompt } = await change([series], { occurrence: second }, starts);
      assert.deepEqual([property(sent[1], 'DTSTART'), property(sent[1], 'DURATION'), property(sent[1], 'DTEND')], ['DTSTART:20270114T130000', HOUR, undefined]);
      assert.match(prompt['3_times'], /^2027-01-14T13:00:00 to 2027-01-14T14:00:00 on floating time/);
    });
  }

  for (const [times, end, length] of [[{}, '14', HOUR], [{ start: '2027-01-14T13:00:00', end: '2027-01-14T15:00:00' }, '15', 'DURATION:PT2H']] as const) {
    it(`says the zone is taken off one occurrence where it is one this server cannot resolve, on the end, with ${end === '14' ? 'no times' : 'times'} passed`, async () => {
      const series = weekly('DTSTART:20270107T130000', inZone('Probe/Unlisted')('DTEND', '20270107T140000'));
      const { sent, prompt, text } = await change([series], { occurrence: '2027-01-14T13:00:00', ...times }, starts, 'Asia/Karachi');
      assert.deepEqual([property(sent[1], 'DTSTART'), property(sent[1], 'DURATION')], ['DTSTART:20270114T130000', length]);
      assert.equal(prompt['3_times'], `2027-01-14T13:00:00 to 2027-01-14T${end}:00:00 on floating time: the time zone is taken off`);
      assert.ok(text.includes('The time zone was taken off, and the start was 2027-01-14T13:00:00.'), text);
    });
  }
});

describe('the zone a change to floating time names', () => {
  it('is the one an end was stored in, where the start had none', async () => {
    for (const [line, zone] of [[at('DTEND', '20270107T140000'), '"Australia/Sydney"'], ['DTEND:20270107T140000Z', '"UTC"']]) {
      const { prompt, text, result } = await change([weekly('DTSTART:20270107T130000', line)], { series: true });
      assert.equal(result.series?.zone, undefined);
      assert.ok(text.includes(`The series' end was stored in time zone ${zone}, which was taken off.`), text);
      assert.equal(prompt['3_time_zone'], `the end is stored in ${zone.slice(1, -1)}, which is taken off`);
    }
  });

  it('is taken off the end of an edited occurrence stored in that form too, and counted', async () => {
    const series = weekly('DTSTART:20270107T130000', at('DTEND', '20270107T140000'));
    const edited = own('RECURRENCE-ID:20270114T130000', 'DTSTART:20270114T130000', at('DTEND', '20270114T143000'));
    // One that starts in a zone of its own is left as stored.
    const abroad = own('RECURRENCE-ID:20270121T130000', tokyo('DTSTART', '20270121T130000'), at('DTEND', '20270121T160000'));
    const { sent, text, prompt } = await change([series, edited, abroad], { series: true });
    assert.ok(!sent.slice(0, 2).join().includes('TZID'), sent.join());
    assert.deepEqual([property(sent[1], 'DTSTART'), property(sent[1], 'DURATION')], ['DTSTART:20270114T130000', 'DURATION:PT1H30M']);
    assert.deepEqual([property(sent[2], 'DTSTART'), property(sent[2], 'DTEND')], [property(abroad, 'DTSTART'), property(abroad, 'DTEND')]);
    assert.ok(text.includes('The series\' end was stored in time zone "Australia/Sydney", which was taken off, and off the end of 1 edited occurrence.'), text);
    assert.equal(prompt['3_time_zone'], 'the end is stored in Australia/Sydney, which is taken off, and off the end of 1 edited occurrence');
    const moved = await change([series, edited], { series: true, start: '2027-01-07T15:00:00', end: '2027-01-07T16:00:00' });
    assert.deepEqual([property(moved.sent[1], 'DTSTART'), property(moved.sent[1], 'DURATION')], ['DTSTART:20270114T150000', 'DURATION:PT1H30M']);
  });

  it('is not guessed at for an edited occurrence whose end is in another, or before its start on its clocks', async () => {
    const series = weekly('DTSTART:20270107T130000', at('DTEND', '20270107T140000'));
    const ending = (end: string) => refusal([series, own('RECURRENCE-ID:20270114T130000', 'DTSTART:20270114T130000', end)], { series: true });
    assert.equal(await ending(tokyo('DTEND', '20270114T140000')),
      'An edited occurrence of this event starts in no time zone and ends in "Asia/Tokyo", and a repeating event keeps a length, which cannot carry the second zone. '
      + 'Take the time zone off the occurrence of 2027-01-14T13:00:00 first, in a call that passes occurrence with start, end and timeZone "floating". Nothing was changed.');
    assert.match(await ending(at('DTEND', '20270114T123000')), /the edited occurrence of 2027-01-14T13:00:00 would end at or before it starts, by the clock times it is stored at\. Take the time zone off that occurrence first, in a call that passes occurrence with start, end and timeZone "floating"\. Nothing was changed\.$/);
    // What both say to do first is taken.
    for (const end of [tokyo('DTEND', '20270114T140000'), at('DTEND', '20270114T123000')]) {
      const { sent } = await change([series, own('RECURRENCE-ID:20270114T130000', 'DTSTART:20270114T130000', end)],
        { occurrence: '2027-01-14T13:00:00', start: '2027-01-14T13:00:00', end: '2027-01-14T14:00:00' }, ['20270107T130000', '20270114T130000', '20270121T130000']);
      assert.deepEqual([property(sent[1], 'DTSTART'), property(sent[1], 'DTEND'), property(sent[1], 'DURATION')], ['DTSTART:20270114T130000', undefined, HOUR]);
    }
  });

  it('is told from none by the stored form, also where it is named "floating"', async () => {
    const odd = inZone('floating');
    const { prompt, text } = await change([weekly(odd('DTSTART', '20270107T130000'), odd('DTEND', '20270107T140000'))], { series: true });
    assert.ok(text.includes('The series\' time zone changed from "floating" to none (floating time).'), text);
    assert.equal(prompt['3_time_zone'], 'floating, which becomes none (floating time)');
  });
});

describe('a series put on floating time whose repeat goes in the same call', () => {
  const alone = { series: true, clearFields: ['recurrenceRule'] };
  const hour = { start: '2027-01-07T13:00:00', end: '2027-01-07T14:00:00' };
  const endZoned = weekly('DTSTART:20270107T130000', at('DTEND', '20270107T140000'));
  const startZoned = weekly(at('DTSTART', '20270107T130000'), 'DTEND:20270107T140000');

  it('has the zone its end alone was stored in named, and no change of length', async () => {
    for (const times of [{}, hour]) {
      const { sent, result, text, prompt } = await change([endZoned], { ...alone, ...times });
      assert.deepEqual(['DTSTART', 'DTEND', 'RRULE'].map(name => property(sent[0], name)), ['DTSTART:20270107T130000', 'DTEND:20270107T140000', undefined]);
      assert.equal(result.series?.length, undefined);
      assert.ok(text.includes('The series\' end was stored in time zone "Australia/Sydney", which was taken off.'), text);
      assert.equal(prompt['3_time_zone'], 'the end is stored in Australia/Sydney, which is taken off');
      assert.equal(prompt['3_length'], undefined);
    }
  });

  it('has its length measured by its clocks where its start alone had a zone too', async () => {
    for (const times of [{}, hour]) {
      const { result, prompt } = await change([startZoned], { ...alone, ...times });
      assert.equal(result.series?.length, undefined);
      assert.equal(prompt['3_length'], undefined);
    }
    for (const series of [endZoned, startZoned]) {
      const { result } = await change([series], { ...alone, ...hour, end: '2027-01-07T15:00:00' });
      assert.deepEqual(result.series?.length, { before: '1 hour', after: '2 hours' });
    }
  });

  it('is not refused for an edited occurrence that goes with the repeat, nor said to free its end', async () => {
    for (const end of [tokyo('DTEND', '20270114T140000'), at('DTEND', '20270114T143000')]) {
      const { sent, result } = await change([endZoned, own('RECURRENCE-ID:20270114T130000', 'DTSTART:20270114T130000', end)], alone);
      assert.equal(sent.length, 1);
      assert.deepEqual(result.series?.endZone, { name: 'Australia/Sydney' });
    }
  });
});

describe('an all-day series made timed on floating time', () => {
  const day = (name: string, date: string) => `${name};VALUE=DATE:${date}`;
  const days = vevent(day('DTSTART', '20270107'), 'DURATION:P1D', 'RRULE:FREQ=DAILY', 'SUMMARY:Planning', 'SEQUENCE:3', 'TRANSP:TRANSPARENT');
  const timed = (date: string) => own(day('RECURRENCE-ID', date), at('DTSTART', `${date}T100000`), at('DTEND', `${date}T110000`), 'TRANSP:TRANSPARENT');
  const nine = { series: true, start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' };

  it('says how many timed occurrences are left as stored, their reminders and free/busy with them', async () => {
    const one = await change([days, timed('20270109')], nine);
    assert.ok(one.text.includes('Every occurrence is now timed, on floating time and shown as busy, except 1 edited occurrence left as stored.'), one.text);
    assert.ok(one.text.includes('Every occurrence now has the calendar\'s default reminders for timed events (except 1 edited occurrence, which keeps its own).'), one.text);
    assert.equal(one.prompt['3_becomes'], 'every occurrence becomes timed, on floating time, except 1 edited occurrence left as stored');
    assert.equal(one.prompt['3_free_busy'], 'busy, for every occurrence but those left as stored');
    assert.equal(one.prompt['5_reminders_added'], 'the calendar\'s default reminders for timed events (except 1 edited occurrence, which keeps its own)');
    assert.deepEqual(one.result.reminders?.removed, []);
    assert.match((await change([days, timed('20270109'), timed('20270111')], nine)).text, /except 2 edited occurrences, which keep their own\)/);
  });

  it('says that the start and end alone stay, where the call reaches such an occurrence with something else', async () => {
    const alike = timed('20270109').map(line => (line === 'SUMMARY:Offsite' ? 'SUMMARY:Planning' : line));
    const { sent, text, prompt } = await change([days, alike], { ...nine, title: 'New' });
    assert.equal(property(sent[1], 'SUMMARY'), 'SUMMARY:New');
    assert.ok(text.includes('and shown as busy, except 1 edited occurrence whose start and end stay as stored.'), text);
    assert.match(prompt['3_becomes'], /except 1 edited occurrence whose start and end stay as stored$/);
    assert.equal(prompt['3_free_busy'], 'busy, for every occurrence but those whose start and end stay as stored');
    // One with a title of its own is not reached.
    assert.match((await change([days, timed('20270109')], { ...nine, title: 'New' })).text, /except 1 edited occurrence left as stored\./);
  });

  it('says so of what was passed for every occurrence no longer', async () => {
    const busy = timed('20270109').map(line => line.replace('TRANSP:TRANSPARENT', 'TRANSP:OPAQUE'));
    const { text, prompt, sent } = await change([days, busy], { ...nine, transparency: 'free', reminders: [{ amount: 10, unit: 'minutes' }] });
    assert.deepEqual(['DTSTART', 'TRANSP', 'TRIGGER'].map(name => property(sent[1], name)), [at('DTSTART', '20270109T100000'), 'TRANSP:TRANSPARENT', 'TRIGGER;RELATED=START:-PT10M']);
    assert.ok(text.includes('Every occurrence is now timed, on floating time, except 1 edited occurrence whose start and end stay as stored.'), text);
    assert.equal(prompt['3_free_busy'], 'free, for every occurrence');
  });

  it('says nothing of it where none is left', async () => {
    const { text, prompt } = await change([days], nine);
    assert.doesNotMatch(text, /except/);
    assert.equal(prompt['3_free_busy'], 'busy, for every occurrence');
  });
});

describe('an event or one occurrence put on floating time with no times passed', () => {
  it('is shown first as it will be stored, and told with the start it had', async () => {
    const forms: Array<[string[], string, string]> = [
      [once(newYork('DTSTART', '20270107T150000'), newYork('DTEND', '20270107T160000')), '2027-01-07T15:00:00 to 2027-01-07T16:00:00', '2027-01-08T07:00:00'],
      // 19:00 in Tokyo is 21:00 in Sydney in January.
      [once(at('DTSTART', '20270107T130000'), tokyo('DTEND', '20270107T190000')), '2027-01-07T13:00:00 to 2027-01-07T19:00:00', '2027-01-07T13:00:00'],
      [once(newYork('DTSTART', '20270107T150000'), 'DURATION:PT90M'), '2027-01-07T15:00:00 to 2027-01-07T16:30:00', '2027-01-08T07:00:00'],
      [once(newYork('DTSTART', '20270107T150000')), '2027-01-07T15:00:00', '2027-01-08T07:00:00'],
    ];
    for (const [stored, times, was] of forms) {
      const { prompt, text, sent } = await change([stored], {});
      assert.equal(prompt['3_times'], `${times} on floating time: the time zone is taken off`);
      assert.ok(times.startsWith(property(sent[0], 'DTSTART')!.replace(/^DTSTART:(\d{4})(\d\d)(\d\dT\d\d)(\d\d)/, '$1-$2-$3:$4:')), property(sent[0], 'DTSTART'));
      assert.ok(text.includes(`The time zone was taken off, and the start was ${was}. Start `), text);
    }
  });

  it('is shown so for one occurrence too', async () => {
    const fridays = vevent(newYork('DTSTART', '20270101T150000'), HOUR, 'RRULE:FREQ=WEEKLY', ...GUESTS, 'SUMMARY:Planning', 'SEQUENCE:3');
    const starts = ['01', '08', '15'].map(day => `202701${day}T150000`);
    const { prompt, text, sent } = await change([fridays], { occurrence: '2027-01-09T07:00:00' }, starts);
    assert.equal(property(sent[1], 'DTSTART'), 'DTSTART:20270108T150000');
    assert.equal(prompt['3_times'], '2027-01-08T15:00:00 to 2027-01-08T16:00:00 on floating time: the time zone is taken off');
    assert.ok(text.includes('The time zone was taken off, and the start was 2027-01-09T07:00:00.'), text);
  });

  it('says nothing of a zone where the event had none', async () => {
    const { prompt, text } = await change([once('DTSTART;VALUE=DATE:20270107', 'DTEND;VALUE=DATE:20270108')], { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00' });
    assert.equal(prompt['3_times'], '2027-01-07T09:00:00 to 2027-01-07T10:00:00 on floating time');
    assert.match(text, /The start was 2027-01-07\. /);
    const named = await change([once(newYork('DTSTART', '20270107T150000'), HOUR)], { start: '2027-01-07T09:00:00', end: '2027-01-07T10:00:00', timeZone: SYDNEY });
    assert.deepEqual([named.prompt['3_times'], /The start was|taken off/.test(named.text)], [undefined, false]);
  });
});

describe('an event already on floating time, asked to be put there', () => {
  const stored = once('DTSTART:20270107T150000', 'DTEND:20270107T160000');

  it('is not written, and says so', async () => {
    const { prompt, text, sent } = await change([stored], {});
    assert.deepEqual(sent, []);
    assert.match(text, /^Nothing was written: this event already has every value passed\. Event ID: /);
    assert.deepEqual([prompt['3_no_change'], prompt['3_times']], ['nothing will be written: this event already has every value passed', undefined]);
  });

  it('is written where the call asks for more', async () => {
    assert.equal(property((await change([stored], { title: 'New' })).sent[0] ?? [], 'SUMMARY'), 'SUMMARY:New');
    const silent = vevent('DTSTART:20270107T150000', HOUR, `ORGANIZER:mailto:${LOGIN}`, 'ATTENDEE;SCHEDULE-AGENT=NONE:mailto:guest@example.com', 'SUMMARY:Once', 'SEQUENCE:3');
    assert.equal((await change([silent], { notify: true })).sent.length, 1);
    assert.equal((await change([silent], { notify: false })).sent.length, 0);
  });
});

describe('a switch to floating time refused for its cause', () => {
  it('says so where the clocks it would keep end before they start', async () => {
    const why = (start: string, end: string) => `timeZone "floating" was passed with no times, and the clock times it would keep, ${start} to ${end}, end at or before they start. Pass both start and end, as plain clock times. Nothing was changed.`;
    const zones = [at('DTSTART', '20270107T130000'), tokyo('DTEND', '20270107T123000')];
    assert.equal(await refusal([once(...zones)]), why('2027-01-07T13:00:00', '2027-01-07T12:30:00'));
    assert.equal(await refusal([weekly(...zones)], { series: true }), why('2027-01-07T13:00:00', '2027-01-07T12:30:00'));
    // Sydney's clocks go back from 3:00 to 2:00 at 16:00 in UTC on 3 April 2027.
    assert.equal(await refusal([once('DTSTART:20270403T153000Z', 'DTEND:20270403T161500Z')]), why('2027-04-04T02:30:00', '2027-04-04T02:15:00'));
    assert.equal(await refusal([once('DTSTART:20270403T153000Z', 'DTEND:20270403T163000Z')]), why('2027-04-04T02:30:00', '2027-04-04T02:30:00'));
    // No length can be worked out from a zone this server cannot resolve.
    assert.equal(await refusal([once('DTSTART;TZID=Probe/Unlisted:20270107T130000', at('DTEND', '20270107T130000'))]), why('2027-01-07T13:00:00', '2027-01-07T13:00:00'));
  });

  it('names the zone that cannot be resolved where a new date would move the days of the rule', async () => {
    const probe = inZone('Probe/Unlisted');
    const series = weekly(probe('DTSTART', '20270107T130000'), probe('DTEND', '20270107T140000'));
    const next = { series: true, start: '2027-01-08T13:00:00', end: '2027-01-08T14:00:00', moveSeriesTo: true };
    assert.match(await refusal([series], next), /in one call: its times are in time zone "Probe\/Unlisted", which this server cannot resolve, so the days of its repeat rule cannot be moved with the start\. Pass recurrenceRule too, with the whole rule the series is to have from the new start\. Nothing was changed\.$/);
    const { sent } = await change([series], { ...next, recurrenceRule: { frequency: 'weekly' } });
    assert.equal(property(sent[0], 'DTSTART'), 'DTSTART:20270108T130000');
  });
});
