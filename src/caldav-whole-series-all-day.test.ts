// Changing a whole repeating event (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { describeMoveEffects, updateCalendarEventContent } from './caldav-write-text.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import {
  accepted, at, changeAll, changed, inserted, makeServer, record, refusesAll, sorted, swapped, SYDNEY,
  title, UID, vevent,
} from './testing/caldav-whole-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

describe('update_calendar_event series: between all-day and timed', () => {
  const MARK = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
  const [DEFAULTS, OWN_FLAG] = ['TRUE', 'FALSE'].map(value => `X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:${value}`);
  const day = (name: string, value: string) => `${name};VALUE=DATE:${value}`;
  const alarm = (trigger: string, uid = 'alarm-1', ...more: string[]) => ['BEGIN:VALARM', `UID:${uid}`, `TRIGGER;RELATED=START:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', ...more, 'END:VALARM'];
  const times = (block: string[]) => block.filter(l => /^(DTSTART|DTEND|DURATION|SHOW-WITHOUT-TIME|RECURRENCE-ID|RRULE|EXDATE|TRANSP)/.test(l)).sort();
  /** The alarms and the line that says whether the defaults are followed. */
  const reminding = (block: string[]) => block.filter(l => /^(TRIGGER|X-JMAP-USEDEFAULTALERTS)/.test(l));

  // Mondays at 11:00 in Sydney from 18 January, the last on 1 March 2027.
  const TIMED = vevent(at('DTSTART', '20270118T110000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;UNTIL=20270301T125959Z', at('EXDATE', '20270201T110000'), 'SUMMARY:Stocktake', 'SEQUENCE:3', ...alarm('-PT40M'));
  const timed = (named: string, start: string, length: string, ...more: string[]) => vevent(at('RECURRENCE-ID', `${named}T110000`), start, length, 'SEQUENCE:3', ...more);
  const DAYS = vevent(day('DTSTART', '20270118'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', day('EXDATE', '20270201'), 'SUMMARY:Stocktake', 'TRANSP:TRANSPARENT', 'SEQUENCE:3', DEFAULTS);
  const dayOf = (named: string, start: string, length: string, ...more: string[]) => vevent(day('RECURRENCE-ID', named), start, length, 'TRANSP:TRANSPARENT', 'SEQUENCE:3', ...more);
  const toDays = { start: '2027-01-18' };
  const toNine = { start: '2027-01-18T09:00:00' };

  it('to all-day: every exclusion and name is a date, each edited occurrence keeps what it had of its own, and one with nothing of its own is a day', async () => {
    const { blocks, data, result } = await changeAll(record([
      TIMED,
      timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H', 'SUMMARY:Own title'),
      timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H'),
      timed('20270215', at('DTSTART', '20270215T110000'), 'DURATION:PT2H'),
      timed('20270222', at('DTSTART', '20270223T140000'), at('DTEND', '20270223T170000')),
    ]), toDays);
    assert.deepEqual(blocks.map(times), [
      [day('DTSTART', '20270118'), 'DURATION:P1D', day('EXDATE', '20270201'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', 'TRANSP:TRANSPARENT'],
      [day('DTSTART', '20270125'), 'DURATION:P1D', day('RECURRENCE-ID', '20270125'), 'TRANSP:TRANSPARENT'],
      ['DTSTART:20270208T123000', 'DURATION:P1D', day('RECURRENCE-ID', '20270208'), MARK, 'TRANSP:TRANSPARENT'],
      ['DTSTART:20270215T000000', 'DURATION:PT2H', day('RECURRENCE-ID', '20270215'), MARK, 'TRANSP:TRANSPARENT'],
      ['DTSTART:20270223T140000', 'DURATION:PT3H', day('RECURRENCE-ID', '20270222'), MARK, 'TRANSP:TRANSPARENT'],
    ]);
    assert.ok(blocks.every(b => b.includes('SEQUENCE:4') && b.includes('DTSTAMP:now')), 'a switch raises the number');
    assert.ok(!data.includes('VTIMEZONE'), 'nothing names a zone now');
    assert.deepEqual(result.series?.length, { before: '1 hour', after: '1 day', keepOwn: 2 });
    assert.equal(result.series?.ruleEnd, undefined, 'the end is the same date');
    assert.equal(result.series?.zone, undefined);
  });

  it('to timed: every exclusion and name is at the new clock, an edited occurrence\'s own date starts at midnight, and a clock with no zone gets one', async () => {
    const { blocks, data, result } = await changeAll(record([
      DAYS,
      dayOf('20270125', day('DTSTART', '20270125'), 'DURATION:P1D', 'SUMMARY:Own title'),
      dayOf('20270208', day('DTSTART', '20270209'), day('DTEND', '20270210')),
      dayOf('20270215', day('DTSTART', '20270215'), 'DURATION:P2D'),
      dayOf('20270222', 'DTSTART:20270222T123000', 'DURATION:P1D', MARK),
      dayOf('20270301', 'DTSTART:20270301T123000', 'DURATION:PT2H', MARK),
      dayOf('20270308', day('DTSTART', '20270309'), day('DTEND', '20270312')),
    ], []), toNine);
    assert.deepEqual(blocks.map(times), [
      [at('DTSTART', '20270118T090000'), 'DURATION:PT1H', at('EXDATE', '20270201T090000'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T125959Z', 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270125T090000'), 'DURATION:PT1H', at('RECURRENCE-ID', '20270125T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270209T000000'), 'DURATION:PT1H', at('RECURRENCE-ID', '20270208T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270215T090000'), 'DURATION:P2D', at('RECURRENCE-ID', '20270215T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270222T123000'), 'DURATION:PT1H', at('RECURRENCE-ID', '20270222T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270301T123000'), 'DURATION:PT2H', at('RECURRENCE-ID', '20270301T090000'), 'TRANSP:OPAQUE'],
      [at('DTSTART', '20270309T000000'), 'DURATION:P3D', at('RECURRENCE-ID', '20270308T090000'), 'TRANSP:OPAQUE'],
    ]);
    assert.equal(data.match(/^TZID:.*$/gm)?.join(), `TZID:${SYDNEY}`);
    const [said] = updateCalendarEventContent(result, '');
    assert.ok(said.text.includes(' Every occurrence is now timed and shown as busy. The first start was 2027-01-18. The series\' length changed from 1 day to 1 hour. 3 edited occurrences keep their own length. '
      + '2 edited occurrences now start at midnight: the one of 2027-02-08 at 2027-02-09T00:00:00, the one of 2027-03-08 at 2027-03-09T00:00:00. '), said.text);
  });

  it('there and back gives each occurrence its clock again, on the series\' new length unless it had its own', async () => {
    const own = [timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H'), timed('20270215', at('DTSTART', '20270216T140000'), 'DURATION:PT3H')];
    const { data } = await changeAll(record([TIMED, ...own]), toDays);
    const { blocks } = await changeAll(data, { start: '2027-01-18T11:00:00' });
    assert.deepEqual(blocks.map(b => times(b).filter(l => !l.startsWith('TRANSP'))), [TIMED, ...own].map(times));
  });

  it('takes the length, the zone and the free/busy the call gives', async () => {
    const edited = dayOf('20270125', day('DTSTART', '20270125'), 'DURATION:P1D');
    const zoned = (clock: string) => `DTSTART;TZID=America/New_York:${clock}`;
    for (const fields of [{ start: '2027-01-18T08:00:00', timeZone: 'America/New_York' }, { start: '2027-01-18T08:00:00', end: '2027-01-18T09:00:00', timeZone: 'America/New_York' }]) {
      const { blocks } = await changeAll(record([DAYS, edited], []), { ...fields, transparency: 'free' });
      assert.ok(blocks[0].includes(zoned('20270118T080000')), blocks[0].join());
      assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270302T045959Z'), 'the last second of 1 March in New York');
      assert.ok(blocks.every(b => b.includes('TRANSP:TRANSPARENT') && b.includes('DURATION:PT1H')));
    }
    const busy = [inserted(TIMED, 'TRANSP:OPAQUE'), timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H', 'TRANSP:TRANSPARENT')];
    const long = await changeAll(record(busy), { ...toDays, end: '2027-01-20', clearFields: ['transparency'] });
    assert.ok(long.blocks.every(b => b.includes('DURATION:P2D') && !b.some(l => l.startsWith('TRANSP'))));
    assert.equal(long.result.series?.switched?.byDefault, undefined);
    const offset = await changeAll(record([DAYS], []), { start: '2027-01-17T23:00:00Z' });
    assert.ok(offset.blocks[0].includes(at('DTSTART', '20270118T100000')), 'a time that names its own instant goes on the configured clock');
    const halfPast = await changeAll(record([DAYS], []), { start: '2027-01-18T09:00:00', end: '2027-01-18T10:30:00' });
    assert.ok(halfPast.blocks[0].includes('DURATION:PT1H30M'));
  });

  it('drops an old length with no meaning on the new kind, whatever form it is in', async () => {
    for (const end of ['DURATION:PT24H', at('DTEND', '20270119T110000'), 'DTEND;TZID=Asia/Tokyo:20270118T120000', day('DTEND', '20270119')]) {
      const { blocks, result } = await changeAll(record([swapped(TIMED, { DURATION: end })]), toDays);
      assert.deepEqual(times(blocks[0]).slice(0, 2), [day('DTSTART', '20270118'), 'DURATION:P1D']);
      assert.equal(result.series?.length?.after, '1 day');
    }
  });

  it('an occurrence in a third zone keeps the date and clock it has there, and one in UTC those a listing shows', async () => {
    // Noon on the ninth in Sydney.
    const { blocks, result } = await changeAll(record([
      TIMED, timed('20270208', 'DTSTART;TZID=America/New_York:20270208T200000', 'DURATION:PT1H'), timed('20270215', 'DTSTART:20270215T230000Z', 'DURATION:PT1H'),
      // The series' own moment, spelled in another zone, is no start of its own.
      timed('20270222', 'DTSTART:20270222T000000Z', 'DURATION:PT1H'),
    ]), toDays);
    assert.deepEqual(blocks.slice(1).map(b => b.find(l => l.startsWith('DTSTART'))), ['DTSTART:20270208T200000', 'DTSTART:20270216T100000', day('DTSTART', '20270222')]);
    assert.match(updateCalendarEventContent(result, '')[0].text, / 1 edited occurrence is now on another date than list_calendar_events showed: the one of 2027-02-08T11:00:00 at 2027-02-08\. /);
    // One that stays on the date it was shown on is not told.
    const { result: same } = await changeAll(record([TIMED, timed('20270208', 'DTSTART;TZID=Asia/Tokyo:20270209T100000', 'DURATION:PT1H')]), toDays);
    assert.doesNotMatch(updateCalendarEventContent(same, '')[0].text, /another date/);
  });

  it('with a move of the date, an occurrence with a start of its own stays on its date and the rest go by days', async () => {
    await refusesAll(record([TIMED]), { start: '2027-01-20' }, /its first occurrence starts at 2027-01-18T11:00:00, and the start passed is on another date on the clock of "Australia\/Sydney"\. .* pass moveSeriesTo: true as well/);
    await refusesAll(record([DAYS], []), { start: '2027-01-20T09:00:00' }, /its first occurrence starts at 2027-01-18, and the start passed is on another date on the clock of "Australia\/Sydney"\. /);
    const { blocks, result } = await changeAll(record([TIMED, timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H'), timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H')]),
      { start: '2027-01-20', moveSeriesTo: true });
    assert.deepEqual(blocks.map(b => times(b).filter(l => /^(DTSTART|EXDATE|RECURRENCE-ID|RRULE)/.test(l))), [
      [day('DTSTART', '20270120'), day('EXDATE', '20270203'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z'],
      [day('DTSTART', '20270127'), day('RECURRENCE-ID', '20270127')],
      ['DTSTART:20270208T123000', day('RECURRENCE-ID', '20270210')],
    ]);
    assert.deepEqual(result.series?.move, { from: '2027-01-18T11:00:00', fewer: { before: 7, after: 6, until: '2027-03-01' } });
  });

  it('tells a rule\'s end only where it was partway through its day, which can let one more occurrence in', async () => {
    const partway = record([swapped(TIMED, { RRULE: 'RRULE:FREQ=WEEKLY;UNTIL=20270228T220000Z' })]);
    const { blocks, result } = await changeAll(partway, toDays);
    assert.ok(blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z'));
    assert.deepEqual(result.series?.ruleEnd, { before: '2027-03-01T09:00:00', after: '2027-03-01' });
    const counted = 'The rule still ends on 2027-03-01, up to which it now gives 7 occurrences, not 6';
    assert.ok(updateCalendarEventContent(result, '')[0].text.includes(` ${counted}.`));
    const plan = await accepted(makeServer(partway).client.planCalendarUpdate(UID, { series: true, ...toDays }));
    assert.equal(describeMoveEffects(plan.series!).more, counted);
    assert.doesNotMatch(updateCalendarEventContent((await changeAll(record([TIMED]), toDays)).result, '')[0].text, /occurrences, not/);
    // A new time alone does the same to such an end.
    assert.ok(updateCalendarEventContent((await changeAll(partway, { start: '2027-01-18T12:00:00' })).result, '')[0].text.includes(` ${counted}.`));
    for (const until of ['20270301', '20270301T125959Z']) {
      const back = await changeAll(record([swapped(DAYS, { RRULE: `RRULE:FREQ=WEEKLY;UNTIL=${until}` })], []), toNine);
      assert.ok(back.blocks[0].includes('RRULE:FREQ=WEEKLY;UNTIL=20270301T125959Z'));
      assert.equal(back.result.series?.ruleEnd, undefined);
    }
  });

  describe('its reminders', () => {
    const follower = timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H', ...alarm('-PT40M'));
    const own = timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H', ...alarm('-PT5H', 'alarm-2'), ...alarm('-PT90S', 'alarm-3'));

    it('go back to the calendar\'s defaults on every block, and the ones replaced are told and returned', async () => {
      const { blocks, result } = await changeAll(record([TIMED, follower, own]), toDays);
      assert.deepEqual(blocks.map(reminding), Array(3).fill([DEFAULTS]));
      assert.ok(blocks.every(b => !b.includes('BEGIN:VALARM')));
      const [said, data] = updateCalendarEventContent(result, '');
      assert.match(said.text, / Every occurrence now has the calendar's default reminders for all-day events \(for timed events on 1 edited occurrence stored with a time\), in place of: pop-up 40 minutes before; pop-up 5 hours before; pop-up reminder this server cannot write \(-PT90S\)\.$/);
      assert.deepEqual(JSON.parse(data.text), { removedReminders: [alarm('-PT40M'), alarm('-PT5H', 'alarm-2'), alarm('-PT90S', 'alarm-3')].map(a => a.join('\r\n')) });
    });

    it('where there were none, or only the defaults, none is called replaced', async () => {
      const marked = inserted(swapped(DAYS, {}), ...alarm('-PT8H', 'alarm-9', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'));
      for (const series of [DAYS.filter(l => l !== DEFAULTS), marked]) {
        const { blocks, result } = await changeAll(record([series], []), toNine);
        assert.deepEqual(reminding(blocks[0]), [DEFAULTS]);
        const content = updateCalendarEventContent(result, '');
        assert.equal(content.length, 1);
        assert.match(content[0].text, / Every occurrence now has the calendar's default reminders for timed events\.$/);
      }
    });

    it('passed, replace every block\'s with no flag, counted from the clock a block is stored at', async () => {
      const { blocks, result } = await changeAll(record([TIMED, own]), { ...toDays, reminders: [{ daysBefore: 1, at: '18:00' }] });
      assert.deepEqual(blocks.map(reminding), [[OWN_FLAG, 'TRIGGER;RELATED=START:-PT6H'], [OWN_FLAG, 'TRIGGER;RELATED=START:-PT18H30M']].map(l => l));
      const [said, data] = updateCalendarEventContent(result, '');
      assert.match(said.text, / The reminders replaced were: pop-up 40 minutes before; pop-up 5 hours before; pop-up reminder this server cannot write \(-PT90S\)\.$/);
      assert.equal(JSON.parse(data.text).removedReminders.length, 3);
      const none = await changeAll(record([inserted(DAYS, ...alarm('-PT8H', 'alarm-9', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'))], []), { ...toNine, reminders: [] });
      assert.deepEqual(reminding(none.blocks[0]), [OWN_FLAG]);
      assert.match(updateCalendarEventContent(none.result, '')[0].text, / The series no longer follows its calendar's default reminders/);
    });

    it('passed in the old kind\'s form, or as one this server cannot write, are refused', async () => {
      await refusesAll(record([TIMED]), { ...toDays, reminders: [{ amount: 1, unit: 'hours' }] }, /reminders\[0\] gives amount and unit, and this event is all-day/);
      await refusesAll(record([TIMED, own]), { ...toDays, reminders: [{ unsupported: true, trigger: '-PT90S', action: 'display' }] },
        /^reminders\[0\] is marked unsupported, and a series that changes between all-day and timed keeps none of the reminders it had\. Leave it out\. Nothing was changed\.$/);
    });

    it('a stored copy to which the server added the default reminders is the change', async () => {
      const { client } = makeServer(record([TIMED, own]), undefined, (land, sent) => {
        land(sent!.replaceAll('END:VEVENT', [...alarm('-PT8H', 'alarm-9', 'X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE'), 'END:VEVENT'].join('\r\n')));
        return { status: 204 };
      });
      assert.equal((await accepted(client.updateCalendarEvent(UID, { series: true, ...toDays }))).unconfirmed, undefined);
      const without = makeServer(record([TIMED, own]), undefined, (land, sent) => { land(sent!.replace(DEFAULTS, OWN_FLAG)); return { status: 204 }; });
      assert.match((await accepted(without.client.updateCalendarEvent(UID, { series: true, ...toDays }))).unconfirmed?.failure ?? '', /^Not confirmed/);
    });
  });

  it('is refused where an occurrence is of the other kind already, which the web app cannot make', async () => {
    const mixed = record([TIMED, timed('20270208', day('DTSTART', '20270208'), 'DURATION:P1D')]);
    await refusesAll(mixed, toDays, /the edited occurrence of 2027-02-08T11:00:00 is all-day, and this server does not make a series all-day that has such an occurrence\. Make this change in Fastmail\. Nothing was changed\.$/);
    const other = record([DAYS, dayOf('20270208', at('DTSTART', '20270208T100000'), 'DURATION:PT1H')]);
    await refusesAll(other, toNine, /the edited occurrence of 2027-02-08 is timed, and this server does not make a series timed that has such an occurrence\. /);
    // What a read shows of either, passed back, is no switch.
    for (const [stored, same] of [[mixed, { start: '2027-01-18T11:00:00', end: '2027-01-18T12:00:00' }], [other, { start: '2027-01-18', end: '2027-01-19' }]] as const) {
      assert.deepEqual((await accepted(makeServer(stored).client.updateCalendarEvent(UID, { series: true, ...same }))).unchanged, { of: 'series' });
    }
  });

  it('is refused where an edited occurrence\'s own times cannot be read or put in the new form', async () => {
    const start = at('DTSTART', '20270208T123000');
    await refusesAll(record([TIMED, timed('20270208', start, day('DTEND', '20270209'))]), toDays, /An edited occurrence of this event .*Change that occurrence first, passing both start and end/);
    await refusesAll(record([TIMED, timed('20270208', start, 'DTEND;TZID=Asia/Tokyo:20270208T140000')]), toDays, /An edited occurrence of this event .*zone/);
    await refusesAll(record([TIMED, timed('20270208', start, 'DURATION:soon')]), toDays, /the stored length of the edited occurrence of 2027-02-08T11:00:00 cannot be read\. Change that occurrence first, passing both start and end\./);
  });

  it('an edited occurrence with only a length of its own, stored at midnight with no zone, goes back to midnight in the zone', async () => {
    const { blocks, result } = await changeAll(record([DAYS, dayOf('20270215', 'DTSTART:20270215T000000', 'DURATION:PT2H', MARK)], []), toNine);
    assert.deepEqual(times(blocks[1]), [at('DTSTART', '20270215T000000'), 'DURATION:PT2H', at('RECURRENCE-ID', '20270215T090000'), 'TRANSP:OPAQUE']);
    assert.deepEqual(result.series?.switched?.midnight, [{ of: '2027-02-15', start: '2027-02-15T00:00:00' }]);
    // The other way it has the date it is on, and no time to tell.
    const night = await changeAll(record([TIMED, timed('20270215', at('DTSTART', '20270216T000000'), 'DURATION:PT1H')]), toDays);
    assert.equal(night.result.series?.switched?.midnight, undefined);
  });

  it('the ones that now start at midnight are told on the clock the series is given', async () => {
    const { result } = await changeAll(record([DAYS, dayOf('20270125', day('DTSTART', '20270127'), 'DURATION:P1D')], []), { start: '2027-01-18T08:00:00', timeZone: 'America/New_York' });
    assert.ok(updateCalendarEventContent(result, '')[0].text.includes(' 1 edited occurrence now starts at midnight in time zone "America/New_York": the one of 2027-01-25 at 2027-01-27T00:00:00. '), updateCalendarEventContent(result, '')[0].text);
  });

  it('is refused by the end alone, and values passed back are no switch', async () => {
    await refusesAll(record([TIMED]), { end: '2027-01-19' }, /it is timed and the end passed is a date alone\. To make every occurrence all-day, pass start as well\. Nothing/);
    await refusesAll(record([DAYS], []), { end: '2027-01-18T10:00:00' }, /it is all-day and the end passed is a time\. To make every occurrence timed, pass start as well\. Nothing/);
    await refusesAll(record([TIMED]), { ...toDays, end: '2027-01-18T12:00:00' }, /all-day/);
    const floating = record([vevent('DTSTART:20270118T110000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY', 'SEQUENCE:3')], []);
    await refusesAll(floating, { end: '2027-01-19' }, /it is timed and the end passed is a date alone\. To make every occurrence all-day, pass start as well\. Nothing/);
    const same = { start: '2027-01-18T11:00:00', end: '2027-01-18T12:00:00' };
    assert.deepEqual((await accepted(makeServer(floating).client.updateCalendarEvent(UID, { series: true, ...same }))).unchanged, { of: 'series' });
  });

  it('is refused where an exclusion is not at the series\' time of day, which as a date would delete an occurrence', async () => {
    const stray = record([swapped(TIMED, { EXDATE: at('EXDATE', '20270201T150000') })]);
    await refusesAll(stray, toDays, /a deleted or edited occurrence of it is stored in a form that cannot be moved with the series/);
  });

  it('says where two occurrences then share a start, a clock with no zone being that clock in UTC, and is refused where that cannot be checked', async () => {
    const midnight = timed('20270208', at('DTSTART', '20270215T000000'), 'DURATION:PT1H');
    assert.equal((await changeAll(record([TIMED, midnight]), toDays)).result.series?.sharedStarts, 1);
    assert.equal((await changeAll(record([TIMED, timed('20270208', at('DTSTART', '20270215T001000'), 'DURATION:PT1H')]), toDays)).result.series?.sharedStarts, undefined);
    const sundays = swapped(TIMED, { RRULE: 'RRULE:FREQ=WEEKLY;WKST=SU' });
    await refusesAll(record([sundays, midnight]), toDays, /its repeat rule is not one this server can step through/);
    await changeAll(record([sundays]), toDays);
  });

  it('is planned for the approval prompt with its new length, free/busy, reminders and every edited occurrence\'s new start', async () => {
    const own = timed('20270208', at('DTSTART', '20270208T123000'), 'DURATION:PT1H');
    const { client, puts } = makeServer(record([TIMED, own]));
    const plan = await accepted(client.planCalendarUpdate(UID, { series: true, ...toDays }));
    assert.equal(puts.length, 0);
    assert.deepEqual(plan.series, {
      firstStart: { before: '2027-01-18T11:00:00', after: '2027-01-18' }, length: { before: '1 hour', after: '1 day' },
      switched: { to: 'all-day', from: '2027-01-18T11:00:00', transparency: 'free', byDefault: true, edited: [{ of: '2027-02-08T11:00:00', start: '2027-02-08' }] },
    });
    assert.deepEqual(plan.reminders, { added: [], removed: [{ amount: 40, unit: 'minutes', when: 'before', action: 'display' }], defaultsFor: 'all-day', keptTimed: 1 });
  });

  it('from midnight, which leaves the clock as it was, still changes every name and the rule\'s end, and still refuses a rule with times of its own', async () => {
    const midnight = swapped(TIMED, { DTSTART: at('DTSTART', '20270118T000000'), EXDATE: at('EXDATE', '20270201T000000') });
    const { blocks } = await changeAll(record([midnight, vevent(at('RECURRENCE-ID', '20270208T000000'), at('DTSTART', '20270208T000000'), 'DURATION:PT1H', 'SEQUENCE:3')]), toDays);
    assert.deepEqual(blocks.map(times), [
      [day('DTSTART', '20270118'), 'DURATION:P1D', day('EXDATE', '20270201'), 'RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z', 'TRANSP:TRANSPARENT'],
      [day('DTSTART', '20270208'), 'DURATION:P1D', day('RECURRENCE-ID', '20270208'), 'TRANSP:TRANSPARENT'],
    ]);
    await refusesAll(record([swapped(midnight, { RRULE: 'RRULE:FREQ=WEEKLY;BYHOUR=0,9' })]), toDays, /times of day/);
  });

  it('beside a new title, changes the title only where it was the series\' own', async () => {
    const { blocks } = await changeAll(record([TIMED, timed('20270125', at('DTSTART', '20270125T110000'), 'DURATION:PT1H', 'SUMMARY:Own'), timed('20270208', at('DTSTART', '20270208T110000'), 'DURATION:PT1H', 'SUMMARY:Stocktake')]), { ...toDays, title });
    assert.deepEqual(blocks.map(b => b.find(l => l.startsWith('SUMMARY'))), ['SUMMARY:New', 'SUMMARY:Own', 'SUMMARY:New']);
  });
});

describe('a whole all-day series with an edited occurrence stored as a clock with no zone', () => {
  const alarm = (trigger: string) => ['BEGIN:VALARM', 'UID:alarm-1', `TRIGGER;RELATED=START:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
  const CAMP = vevent('DTSTART;VALUE=DATE:20270201', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:3');
  const edited = (clock = '20270208T133000', length = 'P1D', ...more: string[]) =>
    vevent('RECURRENCE-ID;VALUE=DATE:20270208', `DTSTART:${clock}`, `DURATION:${length}`, 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'SUMMARY:Camp', 'TRANSP:TRANSPARENT', 'SEQUENCE:3', ...more);

  it('a move of the dates changes only which occurrence it is, midnight included', async () => {
    for (const clock of ['20270208T133000', '20270208T000000']) {
      const { blocks, data } = await changeAll(record([CAMP, edited(clock)], []), { start: '2027-02-03', moveSeriesTo: true });
      assert.deepEqual(sorted(blocks), sorted([changed(CAMP, { DTSTART: 'DTSTART;VALUE=DATE:20270203' }), changed(edited(clock), { RECURRENCE: 'RECURRENCE-ID;VALUE=DATE:20270210' })]));
      assert.ok(!data.includes('VTIMEZONE'), 'nothing in it is in a time zone');
    }
  });

  it('it takes a new title and length where it had the series\' own', async () => {
    const [, block] = (await changeAll(record([CAMP, edited()], []), { title, start: '2027-02-01', end: '2027-02-03' })).blocks;
    assert.deepEqual([...block].sort(), [...changed(edited(), { DURATION: 'DURATION:P2D', SUMMARY: 'SUMMARY:New' })].sort());
    const own = await changeAll(record([CAMP, edited('20270208T133000', 'PT2H')], []), { start: '2027-02-01', end: '2027-02-03' });
    assert.ok(own.blocks[1].includes('DURATION:PT2H'));
    assert.equal(own.result.series?.length?.keepOwn, 1);
  });

  it('a stored copy without its mark, which would show a time, is not confirmed', async () => {
    const { client } = makeServer(record([CAMP, edited()], []), undefined, (land, sent) => { land(sent!.replace(/^SHOW-WITHOUT-TIME.*\r\n/m, '')); return { status: 204 }; });
    assert.match((await accepted(client.updateCalendarEvent(UID, { series: true, title }))).unconfirmed?.failure ?? '', /^Not confirmed/);
  });

  it('it takes new reminders where its own go off at the series\' day and clock', async () => {
    const triggers = (block: string[]) => block.filter(l => l.startsWith('TRIGGER')).map(l => l.split(':')[1]);
    const run = async (own: string) => (await changeAll(record([inserted(CAMP, ...alarm('-PT15H')), edited('20270208T133000', 'P1D', ...alarm(own))], []),
      { reminders: [{ daysBefore: 0, at: '08:00' }] as any, replaceReminders: true })).blocks.map(triggers);
    assert.deepEqual(await run('-PT28H30M'), [['PT8H'], ['-PT5H30M']]);
    assert.deepEqual(await run('-PT15H'), [['PT8H'], ['-PT15H']]);
  });
});
