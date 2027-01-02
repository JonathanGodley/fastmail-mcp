// Shared by the caldav-reminders-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import { mock } from 'node:test';
import assert from 'node:assert/strict';
import type { DAVClient } from 'tsdav';
import { CalDAVCalendarClient } from '../caldav-client.js';
import { InvalidInputError } from '../coerce.js';
import { makeMockDAVClient } from './caldav-mock.js';

type CreateObjectParams = Parameters<DAVClient['createCalendarObject']>[0];
type UpdateObjectParams = Parameters<DAVClient['updateCalendarObject']>[0];

export const LOGIN = 'owner@example.com';
export const UID = 'reminders@fixture.invalid';
export const FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN;X-JMAP-ATAG=abc:TRUE';

export const POPUP_1H = ['BEGIN:VALARM', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Stored text', 'X-JMAP-ID:keep-me', 'END:VALARM'];
export const EMAIL_1D = ['BEGIN:VALARM', 'UID:e-1', 'TRIGGER;RELATED=START:-P1D', 'ACTION:EMAIL', `ATTENDEE:mailto:${LOGIN}`, 'END:VALARM'];
export const AUDIO = ['BEGIN:VALARM', 'TRIGGER:-PT5M', 'ACTION:AUDIO', 'ATTACH:https://example.com/chime.wav', 'END:VALARM'];
export const DEFAULT_1H = ['BEGIN:VALARM', 'UID:d-1', 'X-JMAP-ID:d-1', 'TRIGGER:-PT1H', 'ACTION:DISPLAY', 'DESCRIPTION:Planning', 'X-JMAP-DEFAULT-ALARM:TRUE', 'END:VALARM'];
export const alarm = (trigger: string, related = 'START') => ['BEGIN:VALARM', `TRIGGER;RELATED=${related}:${trigger}`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];

export const HOUR_BEFORE = { amount: 1, unit: 'hours', when: 'before', action: 'display' };
export const DAY_BEFORE_EMAIL = { amount: 1, unit: 'days', when: 'before', action: 'email' };

export function eventWith(...inside: string[][]): string {
  return [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', `UID:${UID}`, 'DTSTAMP:20270101T000000Z',
    'DTSTART:20270112T090000Z', 'DTEND:20270112T100000Z', 'SUMMARY:Planning', 'SEQUENCE:0',
    ...inside.flat(), 'END:VEVENT', 'END:VCALENDAR',
  ].join('\r\n');
}

/** The same event on 12 January 2027 as an all-day one. */
export const allDayWith = (...inside: string[][]) =>
  eventWith(...inside).replace('DTSTART:20270112T090000Z', 'DTSTART;VALUE=DATE:20270112').replace('DTEND:20270112T100000Z', 'DTEND;VALUE=DATE:20270113');

export function clientOver(data: string, username = LOGIN) {
  const client = new CalDAVCalendarClient({ username, password: 'test' });
  const dav = makeMockDAVClient([{ displayName: 'Personal', url: '/cal/personal/' }], {
    fetchCalendarObjects: mock.fn(async () => [{ data, url: '/cal/personal/r.ics', etag: '"e1"' }]),
    createCalendarObject: mock.fn(async (_p: CreateObjectParams) => ({ status: 201 })),
    updateCalendarObject: mock.fn(async (_p: UpdateObjectParams) => ({ status: 204 })),
  });
  (client as any).client = dav;
  return { client, dav };
}

export async function refused(run: () => Promise<unknown>, message: RegExp): Promise<void> {
  await assert.rejects(run, (e: unknown) => {
    assert.ok(e instanceof InvalidInputError, `expected InvalidInputError, got ${String(e)}`);
    assert.match(e.message, message);
    return true;
  });
}

export const TIMED_ON_ALL_DAY = /^reminders\[0\] gives amount and unit, and this event is all-day: give \{ daysBefore, at \}/;
export const ALL_DAY_ON_TIMED = /^reminders\[0\] gives daysBefore and at, and this event is not all-day: give \{ amount, unit, when\? \}/;
