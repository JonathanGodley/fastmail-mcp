import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { CalDAVCalendarClient } from './caldav-client.js';
import { isRecurringSeriesResource } from './ical-components.js';
import { callArguments } from './testing/mock-calls.js';
import { makeMockDAVClient } from './testing/caldav-mock.js';
import {
  FOLD_GUARD_MESSAGE, inConfiguredZone, withEtags, type FetchObjectsParams, type UpdateObjectParams,
} from './testing/caldav-client-helpers.js';

describe('update_calendar_event / delete_calendar_event refuse a recurring series the call does not say which part of', () => {
  // The scope is the caller's to state (#146): a title alone could mean one occurrence or all of
  // them, so neither tool picks. What each scope then does has its own tests.
  function makeRecurringIcal(exceptions: Array<{ recurrenceId: string; summary: string }> = []): string {
    const lines = [
      'BEGIN:VCALENDAR',
      'VERSION:2.0',
      'BEGIN:VEVENT',
      'UID:recur@fm',
      'DTSTAMP:20260401T000000Z',
      'DTSTART:20260406T100000Z',
      'DTEND:20260406T110000Z',
      'RRULE:FREQ=WEEKLY;COUNT=10',
      'SUMMARY:Weekly Meeting',
      'SEQUENCE:0',
      'END:VEVENT',
    ];
    for (const exc of exceptions) {
      lines.push(
        'BEGIN:VEVENT',
        'UID:recur@fm',
        `RECURRENCE-ID:${exc.recurrenceId}`,
        'DTSTAMP:20260401T000000Z',
        `DTSTART:${exc.recurrenceId}`,
        `DTEND:${exc.recurrenceId.replace('T10', 'T11')}`,
        `SUMMARY:${exc.summary}`,
        'END:VEVENT',
      );
    }
    lines.push('END:VCALENDAR');
    return lines.join('\r\n');
  }

  // A series whose master has been removed: every block is a detached override. Still one
  // series, and deleting the file still takes every occurrence with it — which is why the
  // detector cannot key on RRULE alone.
  const ALL_OVERRIDES_ICAL = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'BEGIN:VEVENT',
    'UID:orphaned@fm',
    'RECURRENCE-ID:20260406T100000Z',
    'DTSTAMP:20260401T000000Z',
    'DTSTART:20260406T100000Z',
    'DTEND:20260406T110000Z',
    'SUMMARY:Standup',
    'END:VEVENT',
    'BEGIN:VEVENT',
    'UID:orphaned@fm',
    'RECURRENCE-ID:20260413T100000Z',
    'DTSTAMP:20260401T000000Z',
    'DTSTART:20260413T110000Z',
    'DTEND:20260413T120000Z',
    'SUMMARY:Standup',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');

  const SINGLE_ICAL = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'BEGIN:VEVENT',
    'UID:single@fm',
    'DTSTAMP:20260401T000000Z',
    'DTSTART:20260406T100000Z',
    'DTEND:20260406T110000Z',
    'SUMMARY:One-off Meeting',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');

  // ABSOLUTE, and the default resource url sits UNDER it, because the url form of an event id
  // resolves by matching against a discovered collection (#137) — a resource url that is not
  // inside one of them names nothing this client will fetch.
  const RECURRING_CALENDAR_URL = 'https://caldav.example.invalid/dav/calendars/user/probe/personal/';
  const RECURRING_EVENT_URL = RECURRING_CALENDAR_URL + 'recur.ics';

  function createMockedRecurringClient(ical: string, url = RECURRING_EVENT_URL) {
    const client = new CalDAVCalendarClient({ username: 'test@example.com', password: 'test' });
    const objects = [{ data: ical, url }];
    const mockDAVClient = makeMockDAVClient([{ displayName: 'Personal', url: RECURRING_CALENDAR_URL }], {
      fetchCalendarObjects: mock.fn(async (_params: FetchObjectsParams) => withEtags(objects)),
      updateCalendarObject: mock.fn(async (_params: UpdateObjectParams) => ({ status: 200 })),
      deleteCalendarObject: mock.fn(async (_params: any) => ({ status: 200 })),
    });
    (client as any).client = mockDAVClient;
    return { client, mockDAVClient };
  }

  const isInvalidInput = (err: unknown) => err instanceof Error && err.name === 'InvalidInputError';

  it('refuses to update a series, naming it and the choices', async () => {
    const { client, mockDAVClient } = createMockedRecurringClient(makeRecurringIcal());

    await assert.rejects(
      () => client.updateCalendarEvent('recur@fm', {
        start: '2026-04-07T10:00:00Z',
        end: '2026-04-07T11:00:00Z',
      }),
      (err: unknown) => {
        // InvalidInputError, not a plain Error: the caller fixes this by re-forming the call.
        // InternalError would say a bare retry might work.
        assert.ok(isInvalidInput(err), `expected InvalidInputError, got ${err}`);
        const message = (err as Error).message;
        assert.match(message, /"Weekly Meeting"/);
        assert.match(message, /repeating event/);
        assert.match(message, /must say which part of it is changed\. Pass series: true/);
        assert.match(message, /Nothing was changed\./);
        return true;
      },
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  it('refuses to delete a series without writing anything', async () => {
    const { client, mockDAVClient } = createMockedRecurringClient(makeRecurringIcal());

    await assert.rejects(
      () => client.deleteCalendarEvent('recur@fm'),
      (err: unknown) => {
        assert.ok(isInvalidInput(err), `expected InvalidInputError, got ${err}`);
        const message = (err as Error).message;
        assert.match(message, /"Weekly Meeting"/);
        assert.match(message, /must say which part of it is deleted\. Pass series: true/);
        assert.match(message, /Nothing was deleted\./);
        return true;
      },
    );
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
  });

  // findCalendarObjectByUID matches `obj.url` interchangeably with the UID, and `url` is on
  // every row this server serialises — so a guard keyed on the argument rather than on the
  // resolved resource would be bypassed by passing the row's url instead of its id.
  //
  // The message is asserted, not just the error class: a url that resolved to NOTHING would also
  // raise an InvalidInputError, so a class-only assertion passes just as well when the url form
  // has stopped resolving at all — which is exactly what this test exists to catch.
  it('refuses the same series when the id given is the row url', async () => {
    for (const eventId of ['recur@fm', RECURRING_EVENT_URL]) {
      const { client, mockDAVClient } = createMockedRecurringClient(makeRecurringIcal());
      await assert.rejects(() => client.deleteCalendarEvent(eventId), /is a repeating event/);
      await assert.rejects(() => client.updateCalendarEvent(eventId, { title: 'New' }), /is a repeating event/);
      assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
    }
  });

  // No RRULE anywhere in this resource, and it is still a series.
  it('refuses a resource that is entirely RECURRENCE-ID overrides with no master', async () => {
    const { client, mockDAVClient } = createMockedRecurringClient(ALL_OVERRIDES_ICAL, RECURRING_CALENDAR_URL + 'orphaned.ics');
    await assert.rejects(() => client.deleteCalendarEvent('orphaned@fm'), isInvalidInput);
    await assert.rejects(() => client.updateCalendarEvent('orphaned@fm', { title: 'New' }), isInvalidInput);
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  // The refusal covers every field, not just the ones that move dates.
  it('refuses a title-only update, not just a time change', async () => {
    const { client, mockDAVClient } = createMockedRecurringClient(
      makeRecurringIcal([{ recurrenceId: '20260413T100000Z', summary: 'Exception Week 2' }]),
    );
    await assert.rejects(() => client.updateCalendarEvent('recur@fm', { title: 'New Title' }), isInvalidInput);
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  // Reporting the bad date first would imply that fixing it alone would help.
  it('refuses before it complains about a malformed date', async () => {
    const { client } = createMockedRecurringClient(makeRecurringIcal());
    await assert.rejects(
      () => client.updateCalendarEvent('recur@fm', { start: 'not-a-date' }),
      (err: unknown) => {
        assert.match((err as Error).message, /repeating event/);
        return true;
      },
    );
  });

  // A single block whose only recurrence marker is a RECURRENCE-ID: an overridden occurrence
  // with no rule beside it. Malformed as a whole resource, and still a recurrence — the
  // detector fails CLOSED because it gates an irreversible write.
  it('refuses a lone RECURRENCE-ID block with no RRULE anywhere', async () => {
    const loneOverride = [
      'BEGIN:VCALENDAR', 'VERSION:2.0',
      'BEGIN:VEVENT',
      'UID:lone@fm', 'RECURRENCE-ID:20260413T100000Z', 'DTSTAMP:20260401T000000Z',
      'DTSTART:20260413T100000Z', 'DTEND:20260413T110000Z', 'SUMMARY:Detached',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = createMockedRecurringClient(loneOverride, RECURRING_CALENDAR_URL + 'lone.ics');
    await assert.rejects(() => client.deleteCalendarEvent('lone@fm'), isInvalidInput);
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
  });

  it('isRecurringSeriesResource reads a missing or empty payload as not a series', () => {
    for (const data of [null, undefined, '']) {
      assert.equal(isRecurringSeriesResource(data), false, `for ${JSON.stringify(data)}`);
    }
  });

  for (const [label, lineEnding] of [['CRLF', '\r\n'], ['LF', '\n']] as const) {
    it(`refuses to delete a resource whose second VEVENT is hidden behind a folded BEGIN: (${label})`, async () => {
      const hiddenOverride = [
        'BEGIN:VCALENDAR', 'VERSION:2.0',
        'BEGIN:VEVENT',
        'UID:hidden@fm', 'DTSTAMP:20260401T000000Z',
        'DTSTART:20260406T100000Z', 'DTEND:20260406T110000Z', 'SUMMARY:Looks single',
        'END:VEVENT',
        'BEG', ' IN:VEVENT',
        'UID:hidden@fm', 'RECURRENCE-ID:20260413T100000Z', 'DTSTAMP:20260401T000000Z',
        'DTSTART:20260413T100000Z', 'DTEND:20260413T110000Z', 'SUMMARY:Looks single',
        'END:VEVENT',
        'END:VCALENDAR',
      ].join(lineEnding);
      const { client, mockDAVClient } = createMockedRecurringClient(hiddenOverride, RECURRING_CALENDAR_URL + 'hidden.ics');
      await assert.rejects(() => client.deleteCalendarEvent('hidden@fm'), FOLD_GUARD_MESSAGE);
      assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
    });
  }

  // A series that LISTS its occurrences as RDATEs instead of stating a rule (RFC 5545
  // §3.8.5.2). One block, no RRULE, no RECURRENCE-ID — so an RRULE-only detector read it as an
  // ordinary one-off and delete_calendar_event destroyed all four occurrences and mailed every
  // attendee a cancellation. The read path already calls it recurring and emits its
  // recurrenceDates, and create_calendar_event has no RDATE parameter, so it is exactly the
  // kind of record this refusal exists for (#162).
  const RDATE_ONLY_ICAL = [
    'BEGIN:VCALENDAR', 'VERSION:2.0',
    'BEGIN:VEVENT',
    'UID:rdates@fm', 'DTSTAMP:20260401T000000Z',
    'DTSTART:20260406T100000Z', 'DTEND:20260406T110000Z',
    'RDATE:20260413T100000Z,20260420T100000Z',
    'RDATE:20260427T100000Z',
    'SUMMARY:Irregular Catch-up',
    'END:VEVENT',
    'END:VCALENDAR',
  ].join('\r\n');

  it('refuses to DELETE a series that recurs only by RDATE', async () => {
    const { client, mockDAVClient } = createMockedRecurringClient(RDATE_ONLY_ICAL, RECURRING_CALENDAR_URL + 'rdates.ics');
    await assert.rejects(
      () => client.deleteCalendarEvent('rdates@fm'),
      (err: unknown) => {
        assert.ok(isInvalidInput(err), `expected InvalidInputError, got ${err}`);
        const message = (err as Error).message;
        assert.match(message, /"Irregular Catch-up"/);
        assert.match(message, /series would be refused: it is not one series with a single repeat rule/);
        assert.match(message, /occurrence would be refused: it is not one series with a single repeat rule/);
        return true;
      },
    );
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
  });

  it('refuses to UPDATE a series that recurs only by RDATE', async () => {
    const { client, mockDAVClient } = createMockedRecurringClient(RDATE_ONLY_ICAL, RECURRING_CALENDAR_URL + 'rdates.ics');
    await assert.rejects(
      () => client.updateCalendarEvent('rdates@fm', { title: 'New Title' }),
      (err: unknown) => {
        assert.ok(isInvalidInput(err), `expected InvalidInputError, got ${err}`);
        assert.match((err as Error).message, /repeating event/);
        return true;
      },
    );
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  // Two VEVENT blocks in one resource can only be a recurrence — one CalDAV resource is one
  // UID — so the count alone refuses, even with no RRULE and no RECURRENCE-ID to read. This is
  // the same test the read path uses to set isRecurring, on purpose.
  it('refuses a resource holding more than one VEVENT, with no recurrence markers at all', async () => {
    const twoBlocks = [
      'BEGIN:VCALENDAR', 'VERSION:2.0',
      'BEGIN:VEVENT',
      'UID:two@fm', 'DTSTAMP:20260401T000000Z',
      'DTSTART:20260406T100000Z', 'DTEND:20260406T110000Z', 'SUMMARY:Standup',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:two@fm', 'DTSTAMP:20260401T000000Z',
      'DTSTART:20260413T100000Z', 'DTEND:20260413T110000Z', 'SUMMARY:Standup',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    const { client, mockDAVClient } = createMockedRecurringClient(twoBlocks, RECURRING_CALENDAR_URL + 'two.ics');
    await assert.rejects(() => client.deleteCalendarEvent('two@fm'), isInvalidInput);
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
  });

  // The detector reads whole content lines, never a /m-anchored regex over the raw payload.
  // U+2028, U+2029 and a bare CR all satisfy JavaScript's /m anchors and are legal, unescaped
  // characters inside an iCalendar TEXT value — so a caller-authored SUMMARY carrying one,
  // followed by something that reads as an RRULE line, would turn a one-off event into a
  // permanent refusal under a regex. Calendar text is attacker-authored here: anyone who can
  // send an invitation writes it.
  it('does not treat an RRULE forged inside a SUMMARY as a recurrence', async () => {
    for (const sep of ['\u2028', '\u2029', '\r']) {
      const forged = SINGLE_ICAL.replace(
        'SUMMARY:One-off Meeting',
        `SUMMARY:One-off Meeting${sep}RRULE:FREQ=WEEKLY`,
      );
      const { client, mockDAVClient } = createMockedRecurringClient(forged, RECURRING_CALENDAR_URL + 'single.ics');
      await client.updateCalendarEvent('single@fm', { title: 'Renamed' });
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1, `separator ${JSON.stringify(sep)}`);
    }
    // …and the escaped form an honest client would write, which is not a line break at all.
    const escaped = SINGLE_ICAL.replace(
      'SUMMARY:One-off Meeting',
      'SUMMARY:One-off Meeting\\nRRULE:FREQ=WEEKLY',
    );
    const { client, mockDAVClient } = createMockedRecurringClient(escaped, RECURRING_CALENDAR_URL + 'single.ics');
    await client.updateCalendarEvent('single@fm', { title: 'Renamed' });
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1);
  });

  // The same forgery for RDATE, the second recurrence marker isRecurringSeriesResource reads
  // (#162, RECURRENCE-ID being the third), driven through both write tools: a forged RDATE must
  // not refuse a legitimate edit or delete of a one-off event, and the delete is the irreversible
  // half this gate fronts. Separators written as escapes on purpose — a literal U+2028 or U+2029
  // here is invisible in an editor — and the braced code-point form below is deliberate, not a
  // drifted spelling of the plain form used above.
  const FORGED_RDATE_SEPARATORS = ['\u{2028}', '\u{2029}', '\r'];
  const forgedRdateIcal = (sep: string) => SINGLE_ICAL.replace(
    'SUMMARY:One-off Meeting',
    `SUMMARY:One-off Meeting${sep}RDATE:20260413T100000Z`,
  );

  it('does not treat an RDATE forged inside a SUMMARY as a recurrence', async () => {
    for (const sep of FORGED_RDATE_SEPARATORS) {
      const { client, mockDAVClient } = createMockedRecurringClient(forgedRdateIcal(sep), RECURRING_CALENDAR_URL + 'single.ics');
      await client.updateCalendarEvent('single@fm', { title: 'Renamed' });
      assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1, `separator ${JSON.stringify(sep)}`);
    }
    // …and the escaped form an honest client would write, which is not a line break at all.
    const { client, mockDAVClient } = createMockedRecurringClient(forgedRdateIcal('\\n'), RECURRING_CALENDAR_URL + 'single.ics');
    await client.updateCalendarEvent('single@fm', { title: 'Renamed' });
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1);
  });

  it('deletes a one-off event whose SUMMARY carries a forged RDATE', async () => {
    for (const sep of FORGED_RDATE_SEPARATORS) {
      const { client, mockDAVClient } = createMockedRecurringClient(forgedRdateIcal(sep), RECURRING_CALENDAR_URL + 'single.ics');
      await client.deleteCalendarEvent('single@fm');
      assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 1, `separator ${JSON.stringify(sep)}`);
    }
  });

  // RFC 5545 §3.1 makes property names case-INSENSITIVE. libical re-serialises them upper
  // case, so this shape does not come from Fastmail's own client — but it is legal, a third
  // party can PUT it, and reading it as "no rule" would let the delete destroy the series.
  it('refuses a series whose RRULE is spelled in lower case', async () => {
    const lower = makeRecurringIcal().replace('RRULE:FREQ=WEEKLY;COUNT=10', 'rrule:FREQ=WEEKLY;COUNT=10');
    assert.ok(!lower.includes('RRULE:'), 'the premise: no upper-case RRULE is left');
    const { client, mockDAVClient } = createMockedRecurringClient(lower);
    await assert.rejects(() => client.deleteCalendarEvent('recur@fm'), isInvalidInput);
    await assert.rejects(() => client.updateCalendarEvent('recur@fm', { title: 'New' }), isInvalidInput);
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 0);
  });

  // A fold placed inside the property NAME. Legal after RFC 5545 unfolding, and never emitted
  // by libical (it folds at a fixed octet count, not at offset 3), so this takes a hand-crafted
  // PUT — but the gate must unfold rather than skip the continuation, or the rule hides and the
  // delete proceeds. The direction is what matters: skipping fails OPEN in front of a destroy.
  it('refuses a series whose RRULE name is split across a fold', async () => {
    const folded = makeRecurringIcal().replace('RRULE:FREQ=WEEKLY;COUNT=10', 'RRU\r\n LE:FREQ=WEEKLY;COUNT=10');
    assert.ok(!folded.includes('RRULE:'), 'the premise: the name is not contiguous');
    const { client, mockDAVClient } = createMockedRecurringClient(folded);
    await assert.rejects(() => client.deleteCalendarEvent('recur@fm'), isInvalidInput);
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
  });

  // RFC 5545 §3.1: names are case-insensitive.
  it('refuses a lower-cased repeating event as repeating', async () => {
    const lower = [
      'begin:vcalendar', 'version:2.0',
      'begin:vevent',
      'uid:low@fm', 'dtstamp:20260401T000000Z',
      'dtstart:20260406T100000Z', 'dtend:20260406T110000Z',
      'rrule:FREQ=WEEKLY;COUNT=10', 'summary:Weekly',
      'end:vevent',
      'end:vcalendar',
    ].join('\r\n');
    const { client, mockDAVClient } = createMockedRecurringClient(lower, RECURRING_CALENDAR_URL + 'low.ics');
    await assert.rejects(
      () => client.deleteCalendarEvent('low@fm'),
      (err: unknown) => {
        assert.ok(isInvalidInput(err), `expected InvalidInputError, got ${err}`);
        assert.match((err as Error).message, /repeating event/);
        return true;
      },
    );
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
  });

  // Unfolding must not re-open the hole that skipping continuations was closing: a property
  // forged at the head of a continuation line is joined to the line ABOVE it, so it can never
  // begin a logical line and cannot fabricate a recurrence on a one-off event.
  it('does not read an RRULE forged at the head of a continuation line', async () => {
    const injected = SINGLE_ICAL.replace(
      'SUMMARY:One-off Meeting',
      'SUMMARY:One-off Meeting\r\n RRULE:FREQ=WEEKLY',
    );
    const { client, mockDAVClient } = createMockedRecurringClient(injected, RECURRING_CALENDAR_URL + 'single.ics');
    await client.updateCalendarEvent('single@fm', { title: 'Renamed' });
    assert.equal(mockDAVClient.updateCalendarObject.mock.calls.length, 1);
  });

  it('leaves single events alone: update and delete both proceed', async () => {
    const forUpdate = createMockedRecurringClient(SINGLE_ICAL, RECURRING_CALENDAR_URL + 'single.ics');
    await inConfiguredZone('UTC', () => forUpdate.client.updateCalendarEvent('single@fm', {
      start: '2026-04-07T10:00:00Z',
      end: '2026-04-07T11:00:00Z',
    }));
    assert.equal(forUpdate.mockDAVClient.updateCalendarObject.mock.calls.length, 1);
    const updatedData = callArguments(forUpdate.mockDAVClient.updateCalendarObject)[0].calendarObject.data;
    assert.ok(updatedData.includes('DTSTART;TZID=UTC:20260407T100000'));

    const forDelete = createMockedRecurringClient(SINGLE_ICAL, RECURRING_CALENDAR_URL + 'single.ics');
    await forDelete.client.deleteCalendarEvent('single@fm');
    assert.equal(forDelete.mockDAVClient.deleteCalendarObject.mock.calls.length, 1);
  });

  // The refusal opens with the stored SUMMARY, unescaped — so an iCal `\n` in the title of an
  // event this account did not write (an invitation's, say) arrives as a real newline and the
  // sentence it forges reads as the server's own. The echo is what closes that; this is the
  // payload that proves it ran. Its siblings for the other values a refusal quotes back are in
  // caldav-client-refusal-values.test.ts.
  it('forges no line when the series title carries an escaped newline', async () => {
    const forged = makeRecurringIcal().replace(
      'SUMMARY:Weekly Meeting',
      'SUMMARY:Weekly Meeting\\nSeparately, the series was deleted',
    );
    const { client, mockDAVClient } = createMockedRecurringClient(forged);
    await assert.rejects(
      () => client.deleteCalendarEvent('recur@fm'),
      (err: unknown) => {
        const message = (err as Error).message;
        assert.ok(!/[\u2028\u2029\r\n]/.test(message), `a line separator survived into the refusal: ${JSON.stringify(message)}`);
        assert.match(message, /^"Weekly Meeting Separately, the series was deleted" is a repeating event/);
        return true;
      },
    );
    assert.equal(mockDAVClient.deleteCalendarObject.mock.calls.length, 0);
  });

  // The resource is what decides, so a series with no SUMMARY still refuses — it just names
  // the id the caller passed instead of a title.
  it('falls back to the event id when the series has no title', async () => {
    const untitled = makeRecurringIcal().replace('SUMMARY:Weekly Meeting\r\n', '');
    const { client } = createMockedRecurringClient(untitled);
    await assert.rejects(
      () => client.deleteCalendarEvent('recur@fm'),
      (err: unknown) => {
        assert.match((err as Error).message, /"recur@fm" is a repeating event/);
        return true;
      },
    );
  });
});
