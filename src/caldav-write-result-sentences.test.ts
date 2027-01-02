// The text an update or a delete of a repeating event answers with, whole (#146).

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { type DeleteCalendarEventResult, type UpdateCalendarEventResult } from './caldav-write-results.js';
import { deleteCalendarEventContent, describeKeeps, updateCalendarEventContent } from './caldav-write-text.js';

const eventId = 'series-1@example.com';
const url = 'https://caldav.example.invalid/series-1.ics';
const IDS = `Event ID: "${eventId}", resource url: "${url}"`;
const RECORD = 'BEGIN:VCALENDAR\r\nEND:VCALENDAR\r\n';
const NOTE = ' NOTE';
const LEFT_ON = 'Scheduling was left on, as you asked: the calendar server decides what to mail.';
const SUPPRESSED = 'Scheduling was suppressed, as you asked (Scheduling-Enabled: F): the calendar server was asked to mail no one about this write.';
const received = (notify: boolean) => ({ notify, source: 'caller', role: 'received' }) as const;

/** A delete's whole content: its sentences, then the record from before as data. */
function saysOfDelete(result: Omit<DeleteCalendarEventResult, 'eventId' | 'url'>, text: string): void {
  assert.deepEqual(deleteCalendarEventContent({ eventId, url, ...result }, NOTE), [
    { type: 'text', text: `${text}${NOTE}` }, { type: 'text', text: JSON.stringify({ previousICalendar: RECORD }) },
  ]);
}
const saysOfUpdate = (result: Omit<UpdateCalendarEventResult, 'eventId'>, text: string) =>
  assert.deepEqual(updateCalendarEventContent({ eventId, ...result }, NOTE), [{ type: 'text', text: `Calendar event updated. Event ID: "${eventId}". ${text}${NOTE}` }]);

describe('delete_calendar_event\'s answer', () => {
  describe('for a whole series', () => {
    const series = { previousICalendar: RECORD, remakeable: true };
    it('of this account\'s own never speaks of declining', () => {
      saysOfDelete({ series }, `Repeating event deleted, every occurrence of it. ${IDS}.`);
      saysOfDelete({ series, scheduling: { notify: true, source: 'caller', role: 'organised' } }, `Repeating event deleted, every occurrence of it. ${IDS}. ${LEFT_ON}`);
    });

    const invitation = `${IDS}. It was an invitation, which only its organizer can send again.`;
    it('it was invited to says a decline may be mailed only where one may be', () => {
      saysOfDelete({ series, scheduling: received(true) }, `Repeating event deleted, every occurrence of it. ${invitation} Its organizer may be mailed that you declined. ${LEFT_ON}`);
      saysOfDelete({ series, scheduling: received(false) }, `Repeating event deleted, every occurrence of it. ${invitation} ${SUPPRESSED}`);
    });
    it('it was invited to does not speak of a decline where the delete is not confirmed', () => {
      saysOfDelete({ series: { ...series, failure: 'Not confirmed: the answer was lost.' }, scheduling: received(true) }, `Not confirmed: the answer was lost. ${invitation} ${LEFT_ON}`);
    });
  });

  describe('for an occurrence and every later one', () => {
    const from = { at: '2027-01-28T09:00:00', ends: { count: 3 }, parts: { exclusions: 0, edited: 0 }, previousICalendar: RECORD };
    it('says that no edited or deleted one went with them', () => {
      saysOfDelete({ from }, `Deleted the occurrence of 2027-01-28T09:00:00 and every later one from a repeating event. ${IDS}. `
        + 'The series now ends after 3 occurrences, deleted ones counted. Edited and deleted occurrences dropped with them: none.');
    });
    it('leads with why it is not confirmed', () => {
      saysOfDelete({ from: { ...from, failure: 'Not confirmed: the answer was lost.' } }, `Not confirmed: the answer was lost. ${IDS}.`);
    });
  });

  describe('for one occurrence of an invitation', () => {
    const occurrence = { excluded: '2027-01-28T09:00:00', written: { kind: 'zoned', zone: 'Australia/Sydney' }, isDeclined: true, previousICalendar: RECORD } as const;
    it('says it was declined, and what is still listed', () => {
      const declined = `One occurrence of a repeating invitation declined; the other occurrences and your answer to the series are unchanged. ${IDS}. `
        + 'Declined occurrence: 2027-01-28T09:00:00. It is still stored, so list_calendar_events goes on listing it; the Fastmail app hides it.';
      saysOfDelete({ occurrence, scheduling: received(true) }, `${declined} Its organizer may be mailed that you declined. ${LEFT_ON}`);
      saysOfDelete({ occurrence, scheduling: received(false) }, `${declined} ${SUPPRESSED}`);
    });
    it('says only why it is not known to be declined', () => {
      saysOfDelete({ occurrence: { ...occurrence, failure: 'Not declined: the server kept the answer it had.' }, scheduling: received(true) },
        `Not declined: the server kept the answer it had. ${IDS}. ${LEFT_ON}`);
    });
  });
});

describe('update_calendar_event\'s answer', () => {
  it('tells what an edited occurrence keeps, and the start and length it has or will have', () => {
    const own = (what: string[], now?: { start?: string; length?: string }) => ({ what, now, under: '2027-01-28T10:00:00' });
    assert.equal(describeKeeps(own(['title'], { length: '2 hours' }), 'planned'), 'was edited on its own and keeps its own title, and will last 2 hours');
    assert.equal(describeKeeps(own(['title', 'location', 'reminders'], { start: '2027-01-28T10:00:00', length: '2 hours' }), 'done'),
      'was edited on its own and keeps its own title, location and reminders, and now starts at 2027-01-28T10:00:00 and lasts 2 hours');
  });

  it('for a series cut in two with nothing edited or deleted in the later one, speaks of nothing moved', () => {
    saysOfUpdate({ split: { at: '2027-01-28T09:00:00', ends: { until: '2027-01-21' }, parts: { exclusions: 0, edited: 0 }, newEventId: 'later-1@example.com' } },
      'The occurrence of 2027-01-28T09:00:00 and every later one are now a series of their own, event ID "later-1@example.com", which has the change. '
      + 'The original series keeps the earlier ones and now ends on 2027-01-21.');
  });

  it('for a series made all-day, names the free/busy only where the call did not give it, and the edited ones that changed date', () => {
    const switched = { to: 'all-day', from: '2027-01-07T09:00:00', transparency: 'free' } as const;
    const lead = 'Every occurrence is now all-day';
    const from = 'The first start was 2027-01-07T09:00:00.';
    saysOfUpdate({ series: { switched } }, `${lead}. ${from}`);
    saysOfUpdate({ series: { switched: { ...switched, byDefault: true } } }, `${lead} and shown as free. ${from}`);
    const moved = [{ of: '2027-01-14T09:00:00', start: '2027-01-15' }, { of: '2027-01-21T09:00:00', start: '2027-01-22' }];
    saysOfUpdate({ series: { switched: { ...switched, redated: moved.slice(0, 1) } } },
      `${lead}. ${from} 1 edited occurrence is now on another date than list_calendar_events showed: the one of 2027-01-14T09:00:00 at 2027-01-15.`);
    saysOfUpdate({ series: { switched: { ...switched, redated: moved } } },
      `${lead}. ${from} 2 edited occurrences are now on another date than list_calendar_events showed: the one of 2027-01-14T09:00:00 at 2027-01-15, the one of 2027-01-21T09:00:00 at 2027-01-22.`);
  });
});

describe('an event id or url that an answer cannot show whole (#368)', () => {
  const ELSEWHERE = 'get_calendar_event with the eventId passed here returns it as `id`';
  const updated = (id: string) => updateCalendarEventContent({ eventId: id }, NOTE)[0].text;
  const deleted = (given: { eventId?: string; url?: string }) => deleteCalendarEventContent({ eventId, url, ...given }, NOTE)[0].text;
  const urlOf = (length: number) => 'https://caldav.example.invalid/'.padEnd(length, 'a');

  it('is said beside an id cut in an update', () => {
    assert.equal(updated('a'.repeat(321)), `Calendar event updated. Event ID: "${'a'.repeat(320)}…" (not whole: the id is longer than a result shows; ${ELSEWHERE})${NOTE}`);
  });
  it('is said beside an id altered in an update', () => {
    assert.equal(updated('a"b@fm'), `Calendar event updated. Event ID: "a'b@fm" (not whole: the id holds a character a result does not show; ${ELSEWHERE})${NOTE}`);
  });
  it('is said beside an id cut in a delete', () => {
    assert.equal(deleted({ eventId: 'a'.repeat(321) }), `Calendar event deleted. Event ID: "${'a'.repeat(320)}…" (not whole: the id is longer than a result shows), resource url: "${url}"${NOTE}`);
  });
  it('is said beside an id altered in a delete', () => {
    assert.equal(deleted({ eventId: 'a"b@fm' }), `Calendar event deleted. Event ID: "a'b@fm" (not whole: the id holds a character a result does not show), resource url: "${url}"${NOTE}`);
  });
  it('is said beside a url cut in a delete', () => {
    assert.equal(deleted({ url: urlOf(201) }), `Calendar event deleted. Event ID: "${eventId}", resource url: "${urlOf(200)}…" (not whole: the url is longer than a result shows)${NOTE}`);
  });
  it('is said beside a url altered in a delete', () => {
    assert.equal(deleted({ url: 'https://caldav.example.invalid/a"b.ics' }), `Calendar event deleted. Event ID: "${eventId}", resource url: "https://caldav.example.invalid/a'b.ics" (not whole: the url holds a character a result does not show)${NOTE}`);
  });
  it('is not said in an update that shows the id whole', () => {
    assert.equal(updated(eventId), `Calendar event updated. Event ID: "${eventId}"${NOTE}`);
    assert.equal(updated('a'.repeat(320)), `Calendar event updated. Event ID: "${'a'.repeat(320)}"${NOTE}`);
  });
  it('is not said in a delete that shows both whole', () => {
    assert.equal(deleted({}), `Calendar event deleted. ${IDS}${NOTE}`);
    assert.equal(deleted({ eventId: 'a'.repeat(320) }), `Calendar event deleted. Event ID: "${'a'.repeat(320)}", resource url: "${url}"${NOTE}`);
    assert.equal(deleted({ url: urlOf(200) }), `Calendar event deleted. Event ID: "${eventId}", resource url: "${urlOf(200)}"${NOTE}`);
  });
});
