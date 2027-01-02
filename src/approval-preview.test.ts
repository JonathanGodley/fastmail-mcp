// The approval preview, exercised through injected sources: what each tool's prompt shows, and
// that a call is refused when those details are not what this server would show now.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  PREVIEWED_TOOLS, approvalPreview, assertPreviewMatches, splitPreview,
} from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import { AddressSetUnreadableError } from './caldav-addresses.js';
import { UpdateNotOrganisedError } from './caldav-scheduling.js';
import type { SchedulingFacts } from './caldav-types.js';
import type { GuestFate, WritePlan } from './caldav-write-results.js';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { ReminderRemovalError } from './calendar-reminders.js';
import type { MemoAccess } from './memo.js';

const SAM = { name: 'Sam Lee', email: 'sam@example.com' };
const ALEX = { email: 'alex@example.com' };
const ZERO_WIDTH_SPACE = String.fromCharCode(0x200b);

function draft(overrides: Record<string, any> = {}): any {
  return {
    id: 'd1', subject: 'Friday', from: [{ name: 'Me', email: 'me@example.com' }], to: [SAM, ALEX],
    keywords: { $draft: true },
    textBody: [{ partId: 't', type: 'text/plain' }],
    htmlBody: [{ partId: 'h', type: 'text/html' }],
    bodyValues: {
      t: { value: 'The plain part says something else.' },
      h: { value: '<p>Hi Sam,</p><p>Friday works.</p>' },
    },
    attachments: [],
    ...overrides,
  };
}

const summary = (id: string, n: number) => ({
  id, from: [{ name: `Sender ${n}`, email: `s${n}@example.com` }], subject: `Subject ${n}`,
  receivedAt: '2026-01-15T12:00:00Z',
});

const MAILBOXES = [
  { id: 'mb-a', name: 'Archive', role: 'archive' },
  { id: 'mb-b', name: 'Receipts', parentId: 'mb-a' },
];

interface Stub { task?: string | Error; email?: any; summaries?: any[]; contact?: any; event?: any; scheduling?: SchedulingFacts; plan?: WritePlan | Error; createGuests?: unknown[] | Error; asked?: string[][]; memos?: Array<string | null>; memoTarget?: Record<string, unknown>; memoUsername?: string; noMemosMailbox?: true; memoLookupFails?: true }

/** An account holding message m1 and one memo per text, oldest first; null is a memo whose text cannot be read. */
function memoAccount(
  texts: Array<string | null>, over: Record<string, unknown> = {}, username = 'me@example.com', noMemosMailbox = false, lookupFails = false,
): MemoAccess {
  const target = {
    id: 'm1', threadId: 't1', blobId: 'b1', messageId: ['m1@example.invalid'], subject: 'Lunch',
    from: [SAM], receivedAt: '2026-01-15T12:00:00Z', keywords: { $hasmemo: true }, ...over,
  };
  const memos = texts.map((text, i) => ({
    id: `n${i}`, mailboxIds: { 'mb-memos': true }, keywords: { $memo: true }, inReplyTo: ['m1@example.invalid'],
    'header:X-ME-Memo-For:asText': 'b1', receivedAt: `2026-02-${10 + i}T00:00:00Z`, text,
  }));
  return {
    accountId: 'a',
    username,
    async call(calls) {
      return calls.map(([name, args, tag]) => {
        if (name === 'Mailbox/get') return [name, { list: noMemosMailbox ? [] : [{ id: 'mb-memos', role: 'memos' }] }, tag];
        if (name === 'Thread/get' && lookupFails) return ['error', { type: 'serverFail' }, tag];
        if (name === 'Thread/get') return [name, { list: [{ id: 't1', emailIds: ['m1', ...memos.map(m => m.id)] }] }, tag];
        if (args.fetchTextBodyValues) {
          // A null text is a memo the server answers for with no value for its text part.
          const asked = memos.filter(m => args.ids.includes(m.id));
          return [name, { list: asked.map(m => ({ id: m.id, bodyStructure: { partId: '1', type: 'text/plain' }, textBody: [{ partId: '1' }], bodyValues: m.text === null ? {} : { 1: { value: m.text } } })) }, tag];
        }
        return [name, { list: [target, ...memos].filter(e => args.ids.includes(e.id)) }, tag];
      });
    },
  };
}

// The default event's facts and write plan: organised, Sam mailed, ended 2026-01-15T13:00Z. What
// the plan holds is computed by the write itself; caldav-notify-preview.test.ts drives a real client.
const ENDED_WITH_SAM: SchedulingFacts = { role: 'organised', mailed: [SAM], silent: [], endMs: Date.UTC(2026, 0, 15, 13), ended: true };
const NO_GUESTS: SchedulingFacts = { role: 'none', mailed: [], silent: [], ended: false };
const endedPlan = (change: 'kept' | 'removed'): WritePlan => ({
  notify: false, outcome: { notify: false, source: 'default', reason: 'ended', role: 'organised' }, role: 'organised',
  ended: true, endKnown: true, guests: [{ ...SAM, change, fate: 'not mailed' }], unreadableGuests: 0,
});
const NOTHING_PLANNED: WritePlan = { notify: false, role: 'none', ended: false, endKnown: false, guests: [], unreadableGuests: 0 };
function planned(stub: Stub, change: 'kept' | 'removed'): WritePlan {
  if (stub.plan instanceof Error) throw stub.plan;
  return stub.plan ?? (stub.event ? NOTHING_PLANNED : endedPlan(change));
}

function sources(stub: Stub = {}): PreviewSources {
  return {
    mail: () => ({
      getEmailById: async () => stub.email ?? draft(),
      getEmailSummaries: async (ids) => {
        stub.asked?.push(ids);
        return stub.summaries ?? ids.map((id, i) => summary(id, i + 1));
      },
      getMailboxes: async () => MAILBOXES,
      memoAccess: async () => memoAccount(stub.memos ?? ['Call Sam'], stub.memoTarget, stub.memoUsername, stub.noMemosMailbox, stub.memoLookupFails),
    }),
    contacts: () => ({
      getContactById: async () => stub.contact
        ?? { id: 'c1', name: { full: 'Sam Lee' }, emails: { e1: { address: 'sam@example.com' } } },
    }),
    calendar: () => ({
      getCalendars: async () => ({
        calendars: [{ id: 'https://cal.example.com/home/', displayName: 'Work' }, { id: 'https://cal.example.com/work/', displayName: 'Home' }],
      }),
      findCalendarObjectByUID: async () => ({ matches: [], addressed: false, unreadable: [], brokenCollections: [] }),
      getCalendarEventById: async () => ({
        event: stub.event
          ?? { id: 'e1', url: 'u', title: 'Lunch', start: '2026-01-15T12:00', end: '2026-01-15T13:00', participants: [SAM] },
        scheduling: stub.scheduling ?? (stub.event ? NO_GUESTS : ENDED_WITH_SAM),
      }),
      planCalendarUpdate: async () => planned(stub, 'kept'),
      planCalendarDelete: async () => planned(stub, 'removed'),
      planCalendarResponse: async () => undefined,
      planCalendarCreate: async <T>(_id: string, participants: T[]) => {
        if (stub.createGuests instanceof Error) throw stub.createGuests;
        return (stub.createGuests as T[] | undefined) ?? participants;
      },
    }),
    tasks: () => ({
      findTask: async () => {
        if (stub.task instanceof Error) throw stub.task;
        const list = { name: 'Reminders', url: 'https://cal.example.com/reminders/' };
        return { task: { list, url: `${list.url}t1.ics`, version: '"v1"', data: stub.task ?? storedTask() } };
      },
    }),
  };
}

/** A weekly task as this server stores it, with other lines in place of its own where given. */
function storedTask(lines = ['SUMMARY:Bins', 'DTSTART;TZID=Australia/Sydney:20360121T090000', 'DUE;TZID=Australia/Sydney:20360121T090000', 'RRULE:FREQ=WEEKLY;COUNT=3'], ...extra: string[]): string {
  return ['BEGIN:VCALENDAR', 'BEGIN:VTODO', 'UID:t1', ...lines, 'STATUS:NEEDS-ACTION', ...extra, 'END:VTODO', 'END:VCALENDAR'].join('\r\n');
}

const failing: PreviewSources = {
  mail: () => { throw new Error('offline'); },
  contacts: () => { throw new Error('offline'); },
  calendar: () => { throw new Error('offline'); },
  tasks: () => { throw new Error('offline'); },
};

async function preview(tool: string, input: object, from: PreviewSources = sources()): Promise<any> {
  const [item] = await approvalPreview({ tool: `mcp__fastmail__${tool}`, input: JSON.stringify(input) }, from);
  assert.equal(item.type, 'text');
  return JSON.parse(item.text).hookSpecificOutput;
}

// `leftToRules`: the hook's answer carries no decision for this call (#296).
const CALLS: Record<string, { input: Record<string, unknown>; shows: Record<string, string>; leftToRules?: true }> = {
  send_draft: {
    input: { emailId: 'd1' },
    shows: {
      '1_to': 'Sam Lee <sam@example.com>, alex@example.com', '4_subject': 'Friday',
      '6_from': 'Me <me@example.com>', '8_starts': 'Hi Sam, Friday works.',
    },
  },
  delete_email: {
    input: { emailId: 'm1' },
    shows: { '1_delete': '1 email to Trash', '2_email_1': 'Sender 1, 2026-01-15: Subject 1' },
  },
  bulk_delete: {
    input: { emailIds: ['m1', 'm2'] },
    shows: {
      '1_delete': '2 emails to Trash',
      '2_email_1': 'Sender 1, 2026-01-15: Subject 1', '2_email_2': 'Sender 2, 2026-01-15: Subject 2',
    },
  },
  bulk_move: {
    input: { emailIds: ['m1'], targetMailbox: 'mb-b' },
    shows: { '1_move': '1 email to Archive/Receipts', '2_email_1': 'Sender 1, 2026-01-15: Subject 1' },
  },
  move_email: {
    input: { emailId: 'm1', targetMailbox: 'mb-b' },
    shows: { '1_move': '1 email to Archive/Receipts', '2_email_1': 'Sender 1, 2026-01-15: Subject 1' },
  },
  delete_contact: {
    input: { contactId: 'c1' },
    shows: { '1_delete': 'Sam Lee', '2_emails': 'sam@example.com' },
  },
  update_contact: {
    input: { contactId: 'c1', note: 'x' },
    shows: { '1_change': 'Sam Lee', '2_emails': 'sam@example.com' },
  },
  create_calendar_event: {
    input: { calendarId: 'https://cal.example.com/work/', title: 'Lunch', participants: [{ email: 'sam@example.com', name: 'Sam Lee' }], notify: true },
    shows: { '1_calendar': 'Home', '2_will_email': 'Sam Lee <sam@example.com>' },
  },
  delete_calendar_event: {
    input: { eventId: 'e1' },
    shows: {
      '1_delete': 'Lunch', '2_when': '2026-01-15T12:00 to 2026-01-15T13:00, has ended',
      '3_email': 'no by default: the event has ended', '4_guests': 'Sam Lee <sam@example.com> (not mailed by this write)',
    },
  },
  update_calendar_event: {
    input: { eventId: 'e1', title: 'Dinner' },
    shows: {
      '1_change': 'Lunch', '2_when': '2026-01-15T12:00 to 2026-01-15T13:00, has ended',
      '3_email': 'no by default: the event has ended', '4_guests': 'Sam Lee <sam@example.com> (not mailed by this write)',
    },
    leftToRules: true,
  },
  respond_to_calendar_event: {
    input: { eventId: 'e1', response: 'Tentative' },
    shows: { '1_answer': 'Lunch', '2_when': '2026-01-15T12:00 to 2026-01-15T13:00', '3_sending': 'tentative' },
  },
  set_email_memo: {
    input: { emailId: 'm1', text: 'Book a table' },
    shows: { '1_memo_on': 'Sam Lee, 2026-01-15: Lunch', '2_removes_1': 'Call Sam', '4_new_memo': 'Book a table' },
  },
  delete_mailbox: {
    input: { mailbox: 'mb-b' },
    shows: { '1_delete': 'Archive/Receipts' },
  },
  delete_task: {
    input: { taskId: 't1' },
    shows: {
      '1_delete': 'Bins', '2_list': 'Reminders', '3_due': '2036-01-21T09:00:00 (Australia/Sydney time)', '4_repeats': 'weekly, 3 times',
    },
  },
};

describe('a task\'s approval (#197)', () => {
  const shown = async (task: string | Error) => {
    const out = await preview('delete_task', { taskId: 't1' }, sources({ task }));
    assert.equal(out.permissionDecision, 'ask');
    const { taskId, ...fields } = out.updatedInput;
    assert.equal(taskId, 't1');
    return fields;
  };
  const dated = ['DTSTART;VALUE=DATE:20360121', 'DUE;VALUE=DATE:20360121'];

  it('shows an undated one, one with no title, and one due on a date', async () => {
    assert.deepEqual(await shown(storedTask(['SUMMARY:Milk'])), { '1_delete': 'Milk', '2_list': 'Reminders', '3_due': 'no due date' });
    assert.deepEqual(await shown(storedTask(dated)), { '1_delete': 'a task with no title', '2_list': 'Reminders', '3_due': '2036-01-21' });
  });

  it('gives the end of a repeat on the task\'s clock', async () => {
    assert.equal((await shown(storedTask([...dated, 'RRULE:FREQ=DAILY;INTERVAL=2;UNTIL=20360301T000000Z'])))['4_repeats'], 'every 2 days, until 2036-03-01');
  });

  it('puts a repeat of each frequency into words, with its days and count', async () => {
    for (const [rule, words] of [
      ['FREQ=DAILY', 'daily, with no end'], ['FREQ=WEEKLY;BYDAY=MO,TH;COUNT=4', 'weekly on Monday and Thursday, 4 times'],
      ['FREQ=MONTHLY;BYDAY=3MO', 'monthly on the 3rd Monday, with no end'], ['FREQ=YEARLY', 'yearly, with no end'],
    ]) assert.equal((await shown(storedTask([...dated, `RRULE:${rule}`])))['4_repeats'], words);
  });

  it('does not put a repeat it cannot say whole into words, nor an unreadable due down as none', async () => {
    for (const rule of ['FREQ=YEARLY;BYMONTH=1;BYMONTHDAY=21', 'FREQ=HOURLY', 'FREQ=NEVER']) {
      assert.equal((await shown(storedTask([...dated, `RRULE:${rule}`])))['4_repeats'], 'on a rule these tools cannot put in words', rule);
    }
    assert.equal((await shown(storedTask(['DUE:soon'])))['3_due'], 'none that this server can read');
  });

  it('says that a delete may mail the people a task names', async () => {
    for (const line of ['ORGANIZER:mailto:sam@example.com', 'ATTENDEE:mailto:sam@example.com']) {
      assert.equal((await shown(storedTask(['SUMMARY:Call'], line)))['5_may_email'], 'the people this task names, which another app put on it');
    }
  });

  it('says that a calendar event in the same record goes too, however its first line is folded', async () => {
    for (const begin of ['BEGIN:VEVENT', 'begin:vevent', 'BEG\r\n IN:VEVENT']) {
      const mixed = storedTask(['SUMMARY:Bins']).replace('END:VCALENDAR', `${begin}\r\nUID:t1\r\nEND:VEVENT\r\nEND:VCALENDAR`);
      assert.equal((await shown(mixed))['6_also_deletes'], 'the calendar event stored in the same record', begin);
    }
  });

  it('says how many parts a record holds where it is more than one', async () => {
    const two = storedTask(['SUMMARY:Bins']).replace('END:VCALENDAR', 'BEGIN:VTODO\r\nUID:t1\r\nRECURRENCE-ID:20360101T000000Z\r\nEND:VTODO\r\nEND:VCALENDAR');
    assert.equal((await shown(two))['7_parts'], 'the record holds 2 task parts, all deleted together');
  });

  it('still asks about one that cannot be read or found', async () => {
    assert.deepEqual(await shown('BEGIN:VCALENDAR\r\nBEGIN:VTODO'), { '1_delete': 'a task this server cannot read', '2_list': 'Reminders' });
    assert.deepEqual(await shown(new Error('Task not found')), { '1_lookup_failed': 'Could not look this up, so nothing here says what it affects.' });
  });
});

describe('a create\'s approval states its repeat rule', () => {
  const event = { calendarId: 'Work', title: 'x', start: '2027-01-02T09:00:00Z', end: '2027-01-02T10:00:00Z' };
  const allDay = { ...event, start: '2027-01-02', end: '2027-01-03' };
  // The start's weekday is read on the configured clock.
  const configured = getDefaultTimezone();
  before(() => setDefaultTimezone('Europe/London'));
  after(() => setDefaultTimezone(configured));
  const shown = async (recurrenceRule: unknown, input: object = event) => preview('create_calendar_event', { ...input, recurrenceRule });

  for (const [rule, words] of [
    [{ frequency: 'weekly', byDay: ['saturday', 'sunday'], count: 10 }, 'weekly on Saturday and Sunday, 10 times'],
    [{ frequency: 'weekly', interval: 2, byDay: ['monday', 'saturday', 'sunday', 'monday'] }, 'every 2 weeks on Monday, Saturday and Sunday, with no end'],
    [{ frequency: 'monthly', byDay: ['1st saturday'], until: '2027-06-30' }, 'monthly on the 1st Saturday, until 2027-06-30'],
    [{ frequency: 'daily', count: 1 }, 'daily, 1 time'],
    [{ frequency: 'daily', interval: 2 }, 'every 2 days, with no end'],
    [{ frequency: 'monthly', interval: 6 }, 'every 6 months, with no end'],
    ['{"frequency":"Yearly","interval":"3"}', 'every 3 years, with no end'],
  ] as Array<[unknown, string]>) {
    it(`${words}, with no decision when it mails nobody`, async () => {
      const out = await shown(rule);
      assert.equal(out.updatedInput['3_repeats'], words);
      assert.equal(out.permissionDecision, undefined);
      assert.deepEqual(out.updatedInput.recurrenceRule, rule);
    });
  }
  it('asks when the series invites a guest', async () => {
    const out = await shown({ frequency: 'daily' }, { ...event, participants: ['sam@example.com'] });
    assert.equal(out.permissionDecision, 'ask');
    assert.equal(out.updatedInput['3_repeats'], 'daily, with no end');
  });
  it('gives the write\'s own refusal, and asks', async () => {
    for (const [rule, input, refusal] of [
      [{ frequency: 'weekly', byDay: ['monday'] }, event, 'recurrenceRule.byDay must include the weekday of the start, a saturday on the clock of \'Europe/London\'.'],
      [{ frequency: 'daily', until: '2027-01-05T09:00:00' }, allDay, 'recurrenceRule.until must be a real date.'],
      ['often', event, /^recurrenceRule must be an object such as/],
    ] as Array<[unknown, object, string | RegExp]>) {
      const out = await shown(rule, input);
      assert.equal(out.permissionDecision, 'ask');
      assert.equal(out.updatedInput['3_repeats'], undefined);
      if (typeof refusal === 'string') assert.equal(out.updatedInput['3_refused'], refusal);
      else assert.match(out.updatedInput['3_refused'], refusal);
    }
  });
  it('gives an end at a time on the event\'s own clock, and names the zone', async () => {
    const until = async (configuredZone: string, timeZone: string | undefined, value: string) => {
      setDefaultTimezone(configuredZone);
      try {
        const input = { ...event, start: '2027-01-02T09:00:00', end: '2027-01-02T10:00:00', ...(timeZone ? { timeZone } : {}) };
        return (await shown({ frequency: 'daily', until: value }, input)).updatedInput['3_repeats'];
      } finally {
        setDefaultTimezone('Europe/London');
      }
    };
    assert.equal(await until('Australia/Sydney', 'America/New_York', '2027-01-10T09:00:00'), 'daily, until 2027-01-09T17:00:00 (America/New_York time)');
    assert.equal(await until('America/New_York', 'Australia/Sydney', '2027-01-10T08:00:00'), 'daily, until 2027-01-11T00:00:00 (Australia/Sydney time)');
    assert.equal(await until('Australia/Sydney', undefined, '2027-01-10T09:00:00Z'), 'daily, until 2027-01-10T20:00:00 (Australia/Sydney time)');
    assert.equal(await until('Australia/Sydney', 'America/New_York', '2027-01-10'), 'daily, until 2027-01-10');
  });
  it('names no zone beside an end that carries its own', async () => {
    const until = async (configuredZone: string, day: string, value: string) => {
      setDefaultTimezone(configuredZone);
      try {
        return (await shown({ frequency: 'daily', until: value }, { ...event, start: `${day}T09:00:00`, end: `${day}T10:00:00` })).updatedInput['3_repeats'];
      } finally {
        setDefaultTimezone('Europe/London');
      }
    };
    // Past the year 9999 on Sydney's clock, so shown in UTC.
    assert.equal(await until('Australia/Sydney', '9999-12-20', '9999-12-31T22:00:00Z'), 'daily, until 9999-12-31T22:00:00Z');
    assert.equal(await until('Australia/Sydney', '2027-04-01', '2027-04-04T02:30:00+10:00'), 'daily, until 2027-04-04T02:30:00+10:00');
  });
  it('shows the write\'s refusal of the times a series cannot have, and asks', async () => {
    const at = (start: string, end: string, rest = {}) => ({ ...event, start, end, ...rest });
    const daily = { frequency: 'daily' };
    setDefaultTimezone('Australia/Sydney');
    try {
      for (const [rule, input, refusal] of [
        [{ frequency: 'monthly', count: 6 }, at('2029-04-01T02:30:00+10:00', '2029-04-01T03:30:00+10:00'), /in the hour that repeats/],
        [daily, at('2027-10-03T01:00:00', '2027-10-03T02:30:00'), /cannot end at '2027-10-03T02:30:00'/],
        [{ frequency: 'daily', count: 36_601 }, at('2027-01-02T09:00:00', '2027-01-02T10:00:00'), /more than 36600 days/],
        [{ frequency: 'weekly' }, at('0001-01-06T09:00:00', '0001-01-06T10:00:00'), /3 January of year 2/],
        [daily, at('9999-12-31T21:00:00', '9999-12-31T22:00:00', { timeZone: 'America/New_York' }), /before year 10000/],
        [{ frequency: 'yearly' }, at('2027-01-02T09:00:00', '2227-01-02T10:00:00'), /Event spans \d+ days/],
      ] as Array<[object, object, RegExp]>) {
        const out = await shown(rule, input);
        assert.match(out.updatedInput['3_refused'], refusal);
        assert.equal(out.permissionDecision, 'ask');
        assert.equal(out.updatedInput['3_repeats'], undefined);
      }
    } finally {
      setDefaultTimezone('Europe/London');
    }
  });
  it('says when a skipped start really falls, and leaves an end no later than that to the write', async () => {
    const input = { ...event, start: '2027-10-03T02:00:00', participants: ['sam@example.com'] };
    setDefaultTimezone('Australia/Sydney');
    try {
      for (const times of [{ end: '2027-10-03T03:00:00' }, { end: '2027-10-03T02:30:00', timeZone: 'Australia/Lord_Howe' }]) {
        const out = await shown({ frequency: 'weekly', count: 10 }, { ...input, ...times });
        assert.equal(out.updatedInput['3_refused'], undefined);
        assert.equal(out.updatedInput['3_repeats'], undefined);
        assert.equal(out.updatedInput['2_will_email'], 'sam@example.com');
        assert.equal(out.permissionDecision, 'ask');
      }
      const taken = await shown({ frequency: 'weekly' }, { ...input, end: '2027-10-03T04:00:00' });
      assert.equal(taken.updatedInput['3_starts'], '2027-10-03T03:00:00, because daylight saving skips 02:00 that day in Australia/Sydney; the others start at 02:00 there');
      assert.equal(taken.updatedInput['3_repeats'], 'weekly, with no end');
      const misshapen = await shown('often', { ...input, end: '2027-10-03T04:00:00' });
      assert.match(misshapen.updatedInput['3_refused'] ?? '', /^recurrenceRule must be an object/);
    } finally {
      setDefaultTimezone('Europe/London');
    }
  });
  it('treats an end before the start as it does without a rule: nothing said, no decision', async () => {
    const backwards = { ...event, end: '2027-01-01T10:00:00Z' };
    for (const rule of [undefined, { frequency: 'weekly' }, 'often']) {
      const out = await shown(rule, backwards);
      assert.equal(out.permissionDecision, undefined);
      assert.deepEqual(Object.keys(out.updatedInput).filter(key => /^\d_/.test(key)), ['1_calendar']);
    }
  });
  it('is absent from an event that does not repeat', async () => {
    assert.ok(!('3_repeats' in (await shown(undefined)).updatedInput));
  });
});

describe('approval_preview', () => {
  it('has a case below for every previewed tool', () => {
    assert.deepEqual(Object.keys(CALLS).sort(), [...PREVIEWED_TOOLS].sort());
  });

  for (const [tool, { input, shows, leftToRules }] of Object.entries(CALLS)) {
    it(`${tool}: adds the details ahead of the input and ${leftToRules ? 'gives no decision' : 'asks'}`, async () => {
      const out = await preview(tool, input);
      assert.equal(out.hookEventName, 'PreToolUse');
      assert.equal(out.permissionDecision, leftToRules ? undefined : 'ask');
      assert.equal(out.permissionDecisionReason, leftToRules ? undefined : 'Check the details above before approving.');
      assert.deepEqual(out.updatedInput, { ...shows, ...input });
      assert.deepEqual(Object.keys(out.updatedInput), [...Object.keys(shows), ...Object.keys(input)]);
    });

    it(`${tool}: the tool accepts its own preview and refuses a changed, missing or added field`, async () => {
      const split = splitPreview(tool, (await preview(tool, input)).updatedInput);
      assert.deepEqual(split.args, input);
      await assertPreviewMatches(tool, split.args, split.preview!, sources());

      const [first, ...rest] = Object.keys(shows);
      const refused = { message: /^Nothing was done: the details shown for approval do not match.*Call the tool again with its own parameters only/ };
      await assert.rejects(assertPreviewMatches(tool, input, { ...shows, [first]: 'someone else' }, sources()), refused);
      await assert.rejects(assertPreviewMatches(tool, input, { ...shows, '9_note': 'all fine' }, sources()), refused);
      const without = Object.fromEntries(rest.map(k => [k, shows[k]]));
      await assert.rejects(assertPreviewMatches(tool, input, without, sources()), refused);
    });

    it(`${tool}: says so when the lookup fails, and the tool accepts only that exact text`, async () => {
      const out = await preview(tool, input, failing);
      assert.equal(out.permissionDecision, 'ask');
      assert.deepEqual(out.updatedInput, {
        '1_lookup_failed': 'Could not look this up, so nothing here says what it affects.', ...input,
      });
      const { preview: marker } = splitPreview(tool, out.updatedInput);
      await assertPreviewMatches(tool, input, marker!, failing);
      await assert.rejects(assertPreviewMatches(tool, input, { '1_lookup_failed': 'Safe to approve.' }, sources()), /Nothing was done/);
      await assert.rejects(assertPreviewMatches(tool, input, { ...marker, '2_note': 'Safe.' }, sources()), /Nothing was done/);
    });
  }

  it('drops preview fields the caller wrote itself', async () => {
    const out = await preview('send_draft', { emailId: 'd1', '1_to': 'forged@example.com', '9_note': 'ok' });
    assert.equal(out.updatedInput['1_to'], CALLS.send_draft.shows['1_to']);
    assert.ok(!('9_note' in out.updatedInput));
  });

  it('finds the tool under a server name that itself holds a double underscore', async () => {
    const [item] = await approvalPreview({ tool: 'mcp__my__fastmail__delete_contact', input: '{"contactId":"c1"}' }, sources());
    assert.equal(JSON.parse(item.text).hookSpecificOutput.updatedInput['1_delete'], 'Sam Lee');
  });

  it('rejects a tool it does not cover', async () => {
    await assert.rejects(preview('get_email', { emailId: 'd1' }), /does not cover this tool/);
    await assert.rejects(preview('constructor', {}), /does not cover this tool/);
  });
});

// Each case is one cell: `true` asks, `false` gives the details with no decision.
describe('a calendar create or update asks only when it mails someone or cannot tell (#296)', () => {
  const asks = async (tool: string, input: object, stub: Stub = {}) => {
    const out = await preview(tool, input, sources(stub));
    assert.ok(Object.keys(out.updatedInput).some(key => /^\d_/.test(key)), 'the details are added either way');
    assert.deepEqual(Object.keys(out).sort(), out.permissionDecision === undefined
      ? ['hookEventName', 'updatedInput'] : ['hookEventName', 'permissionDecision', 'permissionDecisionReason', 'updatedInput']);
    return out.permissionDecision === 'ask';
  };

  describe('create', () => {
    const base = { calendarId: 'Work', title: 'x', start: '2027-01-10T09:00:00' };
    const guests = { ...base, participants: ['sam@example.com'] };
    const badReminders = { reminders: [{ trigger: '-PT5M' }] };

    it('no guest listed: no decision', async () => {
      assert.equal(await asks('create_calendar_event', base), false);
      assert.equal(await asks('create_calendar_event', { ...base, participants: [] }), false);
      assert.equal(await asks('create_calendar_event', { ...base, reminders: [{ amount: 1, unit: 'days', action: 'email' }] }), false);
    });
    it('a guest listed, notify on: asks', async () => {
      assert.equal(await asks('create_calendar_event', guests), true);
      assert.equal(await asks('create_calendar_event', { ...guests, notify: true }), true);
    });
    it('a guest listed, notify false: no decision', async () => {
      assert.equal(await asks('create_calendar_event', { ...guests, notify: false }), false);
    });
    it('every listed guest is this account, so the write has none: no decision', async () => {
      assert.equal(await asks('create_calendar_event', guests, { createGuests: [] }), false);
    });
    it('the calendar is not found: asks', async () => {
      assert.equal(await asks('create_calendar_event', { ...base, calendarId: 'Nowhere' }), true);
      assert.equal(await asks('create_calendar_event', { ...guests, calendarId: 'Nowhere', notify: false }), true);
    });
    it('the write would refuse its reminders: asks', async () => {
      assert.equal(await asks('create_calendar_event', { ...base, ...badReminders }), true);
      assert.equal(await asks('create_calendar_event', { ...guests, ...badReminders, notify: false }), true);
    });
    it('the guests cannot be planned: asks', async () => {
      assert.equal(await asks('create_calendar_event', { ...guests, notify: false }, { createGuests: new AddressSetUnreadableError('x') }), true);
      assert.equal(await asks('create_calendar_event', { ...guests, notify: false }, { createGuests: new Error('names 2 calendars') }), true);
    });
  });

  describe('update', () => {
    const event = { id: 'e1', url: 'u', title: 'Sync', start: '2027-01-10T09:00', end: '2027-01-10T10:00' };
    const organised = (fates: GuestFate[], notify = true): WritePlan => ({
      notify, outcome: { notify, source: 'caller', role: 'organised' }, role: 'organised', ended: false, endKnown: true,
      guests: fates.map((fate, i) => ({ email: `g${i}@example.com`, change: 'kept', fate })), unreadableGuests: 0,
    });
    const updateAsks = (plan: WritePlan | Error, input: object = { title: 'Moved' }) =>
      asks('update_calendar_event', { eventId: 'e1', ...input }, { event, plan });

    const FATES: Record<GuestFate, boolean> = { 'invited': true, 'told': true, 'cancelled': true, 'silent': false, 'not mailed': false };
    for (const [fate, mails] of Object.entries(FATES) as Array<[GuestFate, boolean]>) {
      it(`a guest whose fate is "${fate}": ${mails ? 'asks' : 'no decision'}`, async () => {
        assert.equal(await updateAsks(organised([fate])), mails);
      });
    }
    it('one mailed guest among unmailed ones: asks', async () => {
      assert.equal(await updateAsks(organised(['not mailed', 'silent', 'told'])), true);
      assert.equal(await updateAsks(organised(['not mailed', 'silent'])), false);
    });
    it('an event with no organizer and no guests: no decision', async () => {
      assert.equal(await updateAsks(NOTHING_PLANNED), false);
      assert.equal(await updateAsks(organised([])), false);
    });
    it('this account\'s copy of a received invitation: no decision unless a reply would go', async () => {
      const received = (notify: boolean): WritePlan => ({
        notify, outcome: { notify, source: 'default', reason: notify ? 'received' : 'own-copy', role: 'received' }, role: 'received',
        ended: false, endKnown: true, guests: [{ ...SAM, change: 'kept', fate: 'not mailed' }], unreadableGuests: 0,
      });
      assert.equal(await updateAsks(received(false), { transparency: 'transparent' }), false);
      assert.equal(await updateAsks(received(true)), true);
    });
    it('a guest line the server cannot read, so no fate covers it: asks, and the prompt says so', async () => {
      assert.equal(await updateAsks({ ...organised([]), unreadableGuests: 1 }), true);
      assert.equal(await updateAsks({ ...organised(['not mailed'], false), unreadableGuests: 2 }), true);
      const out = await preview('update_calendar_event', { eventId: 'e1', title: 'Moved' }, sources({ event, plan: { ...organised([]), unreadableGuests: 2 } }));
      assert.equal(out.updatedInput['4_unreadable_guests'], '2 this server cannot read, so cannot tell whether the calendar server mails them');
      const none = await preview('update_calendar_event', { eventId: 'e1', title: 'Moved' }, sources({ event, plan: organised([]) }));
      assert.ok(!('4_unreadable_guests' in none.updatedInput));
    });
    it('a role that cannot be told: asks', async () => {
      assert.equal(await updateAsks({ ...NOTHING_PLANNED, role: 'unknown' }), true);
    });
    it('a write that cannot be planned, or would be refused: asks', async () => {
      assert.equal(await updateAsks(new Error('offline')), true);
      assert.equal(await updateAsks(new UpdateNotOrganisedError('"Sync" is organised by someone else', 'is organised by someone else')), true);
      assert.equal(await updateAsks(new ReminderRemovalError('This would remove 1 reminder', [{ amount: 1, unit: 'hours', when: 'before', action: 'display' }])), true);
    });
    it('one occurrence of a series, which takes no guests: no decision, and one it could not plan asks', async () => {
      const one = { occurrence: '2027-01-10T09:00', title: 'Moved' };
      assert.equal(await updateAsks({ ...NOTHING_PLANNED, occurrence: { on: '2027-01-10T09:00:00', title: 'Standup' } }, one), false);
      assert.equal(await updateAsks(new Error('is not a current occurrence'), one), true);
    });
    it('every occurrence of a series, or taking its rule off: asks, though nobody is mailed (#146)', async () => {
      const firstStart = { before: '2027-01-10T09:00:00', after: '2027-01-10T09:00:00' };
      assert.equal(await updateAsks({ ...NOTHING_PLANNED, series: { firstStart } }, { series: true, title: 'Moved' }), true);
      assert.equal(await updateAsks({ ...NOTHING_PLANNED, series: { firstStart } }, { series: 'true', title: 'Moved' }), true);
      assert.equal(await updateAsks({ ...NOTHING_PLANNED, series: { firstStart, stopsRepeating: true, dropped: { exclusions: 0, edited: 0 } } }, { series: true, clearFields: ['recurrenceRule'] }), true);
    });
    it('a rule on an event that did not repeat, with no guests: no decision', async () => {
      assert.equal(await updateAsks({ ...NOTHING_PLANNED, repeats: { rule: { frequency: 'daily' } } }, { recurrenceRule: { frequency: 'daily' } }), false);
    });
  });

  it('a delete asks even when its plan mails nobody', async () => {
    const event = { id: 'e1', url: 'u', title: 'Sync', start: '2027-01-10T09:00', end: '2027-01-10T10:00' };
    assert.equal(await asks('delete_calendar_event', { eventId: 'e1' }, { event, plan: NOTHING_PLANNED }), true);
  });
});

describe('send_draft details', () => {
  it('shows cc, bcc, reply-to and attachments when present', async () => {
    const email = draft({
      cc: [ALEX], bcc: [{ email: 'b@example.com' }], replyTo: [{ email: 'r@example.com' }],
      attachments: [{ blobId: 'b1', partId: '3', type: 'application/pdf', name: 'plan.pdf' }, { blobId: 'b2', partId: '4', type: 'image/png' }],
    });
    const shown = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(shown['2_cc'], 'alex@example.com');
    assert.equal(shown['3_bcc'], 'b@example.com');
    assert.equal(shown['5_attachments'], 'plan.pdf, unnamed image/png');
    assert.equal(shown['7_reply_to'], 'r@example.com');
  });

  it('names an attachment whose stored name is absent or shows as nothing', async () => {
    const attachments = [ZERO_WIDTH_SPACE, undefined, 'a.pdf']
      .map((name, i) => ({ blobId: `b${i}`, partId: `a${i}`, type: 'application/pdf', name }));
    const email = draft({ attachments });
    const out = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(out['5_attachments'], 'unnamed application/pdf, unnamed application/pdf, a.pdf');
  });

  it('marks an address that holds characters the prompt cannot show', async () => {
    const email = draft({ to: [{ name: 'Sam', email: `sam${ZERO_WIDTH_SPACE}@example.com` }] });
    const out = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(out['1_to'], 'Sam <sam@example.com (not exactly as stored)>');
  });

  it('reads every text part of the body in order', async () => {
    const email = draft({
      htmlBody: [{ partId: 'p', type: 'text/plain' }, { partId: 'i', type: 'image/png' }, { partId: 'q', type: 'text/html' }],
      bodyValues: { p: { value: 'I resign\neffective <b>today</b>.' }, q: { value: '<p>Sent from my phone</p>' } },
    });
    const out = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(out['8_starts'], 'I resign effective <b>today</b>. Sent from my phone');
  });

  it('says so when the body has no text to show', async () => {
    const remote = draft({ bodyValues: { t: { value: 'Other text' }, h: { value: '<img src="https://x.example/a.png">' } } });
    for (const email of [remote, draft({ textBody: undefined, htmlBody: undefined, bodyValues: undefined, attachments: undefined })]) {
      const out = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
      assert.equal(out['8_starts'], '(no readable text)');
    }
  });

  it('reads the plain text of a text-only draft', async () => {
    const textOnly = draft({ htmlBody: [{ partId: 't', type: 'text/plain' }] });
    assert.equal((await preview('send_draft', { emailId: 'd1' }, sources({ email: textOnly }))).updatedInput['8_starts'], 'The plain part says something else.');
  });

  it('shows a placeholder for a body that is only an embedded image', async () => {
    const email = draft({ bodyValues: { h: { value: '<img src="cid:logo">' } } });
    assert.equal((await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput['8_starts'], '[image]');
  });

  it('caps the opening, keeps a long address whole and counts recipients left out', async () => {
    const long = `${'a'.repeat(100)}@example.com`;
    const email = draft({
      to: [{ name: 'N'.repeat(60), email: long }, ...Array.from({ length: 24 }, (_, i) => ({ email: `p${i}@example.com` }))],
      bodyValues: { t: { value: '' }, h: { value: `<p>${'x'.repeat(400)}</p>` } },
    });
    const shown = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.ok(shown['1_to'].startsWith(`${'N'.repeat(40)}… <${long}>, p0@example.com`));
    assert.ok(shown['1_to'].endsWith('p18@example.com, …and 5 more'));
    assert.equal(shown['8_starts'], `${'x'.repeat(300)}…`);
  });

  it('keeps text written by others from forging a line or a field', async () => {
    const email = draft({ subject: 'Hi"\n1_to: "safe@example.com' });
    const shown = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(shown['4_subject'], "Hi'1_to: 'safe@example.com");
  });
});

describe('bulk and event details', () => {
  it('lists the first five emails, counts the rest, and collapses duplicates', async () => {
    const asked: string[][] = [];
    const ids = ['a', 'a', 'b', 'c', 'd', 'e', 'f', 'g'];
    const shown = (await preview('bulk_delete', { emailIds: ids }, sources({ asked }))).updatedInput;
    assert.deepEqual(asked, [['a', 'b', 'c', 'd', 'e']]);
    assert.equal(shown['1_delete'], '7 emails to Trash');
    assert.equal(shown['3_not_shown'], '2 more');
    assert.ok('2_email_5' in shown && !('2_email_6' in shown));
  });

  it('reads the lenient string form of emailIds and marks an id that is not there', async () => {
    const shown = (await preview('bulk_delete', { emailIds: 'a,b' }, sources({ summaries: [summary('b', 2)] }))).updatedInput;
    assert.equal(shown['1_delete'], '2 emails to Trash');
    assert.equal(shown['2_email_1'], 'not found');
    assert.equal(shown['2_email_2'], 'Sender 2, 2026-01-15: Subject 2');
  });

  // The handler refuses these, so the prompt must not show "null" as an email or a count of 0.
  for (const tool of ['bulk_delete', 'bulk_move']) {
    for (const emailIds of [['a', null], 5]) {
      it(`${tool}: an emailIds of ${JSON.stringify(emailIds)}, which the tool refuses, shows the lookup failed`, async () => {
        const asked: string[][] = [];
        const shown = (await preview(tool, { emailIds, targetMailbox: 'mb-a' }, sources({ asked }))).updatedInput;
        assert.equal(shown['1_lookup_failed'], 'Could not look this up, so nothing here says what it affects.');
        assert.deepEqual(asked, []);
      });
    }
  }

  it('says there are no emails when the list is missing', async () => {
    assert.deepEqual((await preview('bulk_delete', {})).updatedInput, { '1_delete': '0 emails to Trash' });
    assert.deepEqual((await preview('bulk_move', { targetMailbox: 'mb-a' })).updatedInput, { '1_move': '0 emails to Archive', targetMailbox: 'mb-a' });
  });

  it('names a sender by address, or says unknown, and copes with no date', async () => {
    const summaries = [{ id: 'a', from: [{ email: 'x@example.com' }], subject: 'S' }, { id: 'b' }];
    const shown = (await preview('bulk_delete', { emailIds: ['a', 'b'] }, sources({ summaries }))).updatedInput;
    assert.equal(shown['2_email_1'], 'x@example.com: S');
    assert.equal(shown['2_email_2'], 'unknown sender: (no subject)');
  });

  it('shows the occurrence, not the series, when one occurrence is deleted: its own title, and where it is', async () => {
    const input = { eventId: 'e1', occurrence: '2026-02-05T12:00' };
    const show = async (plan: () => WritePlan) => (await preview('delete_calendar_event', input,
      { ...sources(), calendar: () => ({ ...sources().calendar(), planCalendarDelete: async (...asked: unknown[]) => { assert.equal(asked[3], input.occurrence); return plan(); } }) })).updatedInput;
    const on = '2026-02-05T12:00:00';
    const moved = await show(() => ({ ...NOTHING_PLANNED, occurrence: { on, title: 'Lunch with Sam', now: '2026-02-06T13:00:00' } }));
    assert.equal(moved['1_delete'], 'one occurrence of Lunch with Sam');
    assert.equal(moved['2_when'], `2026-02-06T13:00:00, moved from ${on}`);
    assert.equal((await show(() => ({ ...NOTHING_PLANNED, occurrence: { on, title: 'Lunch' } })))['2_when'], on);
    const unplanned = await show(() => { throw new Error('offline'); });
    assert.equal(unplanned['1_delete'], 'one occurrence of Lunch');
    assert.equal(unplanned['2_when'], '2026-02-05T12:00');
    assert.equal(unplanned['3_email'], 'cannot tell: the server could not plan this write now');
  });

  it('says when a new start daylight saving skips really falls, and what the other occurrences do', async () => {
    const skippedStart = { falls: '2027-10-03T03:30:00', clock: '2027-10-03T02:30:00', zone: 'Australia/Sydney' };
    const starts = async (plan: Partial<WritePlan>) => (await preview('update_calendar_event', { eventId: 'e1' }, {
      ...sources(), calendar: () => ({ ...sources().calendar(), planCalendarUpdate: async () => ({ ...NOTHING_PLANNED, skippedStart, ...plan }) }),
    })).updatedInput['3_starts'];
    assert.equal(await starts({ occurrence: { on: '2027-10-10T09:00:00', title: '' } }), '2027-10-03T03:30:00, because daylight saving skips 02:30 that day in Australia/Sydney');
    assert.equal(await starts({ series: { firstStart: { before: 'a', after: 'a' } } }), '2027-10-03T03:30:00, because daylight saving skips 02:30 that day in Australia/Sydney; the others start at 02:30 there');
  });

  it('states the scope and date when one occurrence is changed, planned from the call\'s own arguments', async () => {
    const asked: unknown[] = [];
    const from = (plan: () => WritePlan): PreviewSources => ({
      ...sources(),
      calendar: () => ({ ...sources().calendar(), planCalendarUpdate: async (_id, fields) => { asked.push(fields.occurrence); return plan(); } }),
    });
    const input = { eventId: 'e1', occurrence: '2026-02-05T01:00:00Z', title: 'x' };
    const { updatedInput } = await preview('update_calendar_event', input, from(() => ({ ...NOTHING_PLANNED, occurrence: { on: '2026-02-05T12:00:00', title: 'Lunch with Sam\n' } })));
    assert.equal(updatedInput['1_change'], 'Lunch with Sam', 'its own title, not the series\' one');
    assert.equal(updatedInput['2_when'], 'one occurrence, on 2026-02-05T12:00:00');
    assert.ok(!('3_email' in updatedInput));
    const moved = (await preview('update_calendar_event', input, from(() => ({ ...NOTHING_PLANNED, occurrence: { on: '2026-02-05T12:00:00', title: '', now: '2026-02-06T13:00:00' } })))).updatedInput;
    assert.equal(moved['1_change'], 'an event with no title');
    assert.equal(moved['2_when'], 'one occurrence, on 2026-02-06T13:00:00, moved from 2026-02-05T12:00:00');
    const unplanned = (await preview('update_calendar_event', input, from(() => { throw new Error('offline'); }))).updatedInput;
    assert.equal(unplanned['1_change'], 'Lunch');
    assert.equal(unplanned['2_when'], 'one occurrence, on 2026-02-05T01:00:00Z');
    assert.deepEqual(asked, [input.occurrence, input.occurrence, input.occurrence]);
  });

  describe('a write to a whole series (#146)', () => {
    const asked: unknown[][] = [];
    const from = (plan: Partial<WritePlan> | Error): PreviewSources => {
      const answer = async (...args: unknown[]) => { asked.push(args); if (plan instanceof Error) throw plan; return { ...NOTHING_PLANNED, ...plan }; };
      return { ...sources(), calendar: () => ({ ...sources().calendar(), planCalendarUpdate: answer, planCalendarDelete: answer }) };
    };
    const show = async (verb: 'update' | 'delete', input: object, plan: Partial<WritePlan> | Error) =>
      (await preview(`${verb}_calendar_event`, { eventId: 'e1', ...input }, from(plan))).updatedInput;
    const firstStart = { before: '2026-01-15T12:00:00', after: '2026-01-15T12:00:00' };

    it('says every occurrence, where the first is and where it goes, and passes the whole call on', async () => {
      asked.length = 0;
      const input = { series: true, moveSeriesTo: 'true', start: '2026-01-16T12:00', recurrenceRule: { frequency: 'weekly', until: '2026-03-01' } };
      const shown = await show('update', input, { series: { firstStart: { ...firstStart, after: '2026-01-16T12:00:00' } }, repeats: { rule: { frequency: 'weekly', until: '2026-03-01' } } });
      assert.equal(shown['1_change'], 'Lunch');
      assert.equal(shown['2_when'], 'every occurrence, the first on 2026-01-15T12:00:00, which moves to 2026-01-16T12:00:00');
      assert.equal(shown['3_repeats'], 'weekly, until 2026-03-01');
      assert.ok(!('4_drops' in shown));
      const [, fields] = asked[0] as [string, Record<string, unknown>];
      for (const [name, value] of Object.entries(input)) assert.deepEqual(fields[name], value, name);
      assert.equal((await show('update', { series: true, title: 'x' }, { series: { firstStart } }))['2_when'], 'every occurrence, the first on 2026-01-15T12:00:00');
    });

    it('says that a call in which nothing differs will write nothing', async () => {
      const shown = await show('update', { series: true, title: 'x' }, { unchanged: { of: 'series' }, series: { firstStart: { before: firstStart.before, after: firstStart.before } } });
      assert.equal(shown['3_no_change'], 'nothing will be written: the series already has every value passed');
      const one = await show('update', { occurrence: '2026-01-15T12:00', title: 'x' }, { unchanged: { of: 'occurrence', keptZone: 'UTC' }, occurrence: { on: '2026-01-15T12:00:00', title: 'Lunch' } });
      assert.equal(one['3_no_change'], 'nothing will be written: this occurrence already has every value passed. It is still stored in time zone \'UTC\'; to store it in another, pass both start and end with timeZone');
      assert.ok(!('3_no_change' in await show('update', { series: true, title: 'x' }, { series: { firstStart } })));
    });

    it('says a rule taken off leaves one event, and what is dropped', async () => {
      const shown = await show('update', { series: true, clearFields: ['recurrenceRule'] }, { series: { firstStart, stopsRepeating: true, dropped: { exclusions: 2, edited: 1 } } });
      assert.equal(shown['3_repeats'], 'no longer: one event is left, on 2026-01-15T12:00:00');
      assert.equal(shown['4_drops'], '1 edited occurrence and 2 exclusions for deleted occurrences');
      assert.ok(!('4_event_left' in shown));
      for (const [firstWas, said] of [
        ['deleted', 'the series\' original first occurrence, which had been deleted on its own'],
        ['edited', 'the series\' original first occurrence, not the edited one that stood in its place'],
        ['unknown', 'an exclusion or edited occurrence is stored in a form that cannot be read, so whether the first occurrence had been deleted or edited is not known'],
      ] as const) {
        const one = await show('update', { series: true, clearFields: ['recurrenceRule'] }, { series: { firstStart, stopsRepeating: true, dropped: { exclusions: 1, edited: 0, firstWas } } });
        assert.equal(one['4_event_left'], said);
      }
    });

    it('a delete says every occurrence, and is planned as one', async () => {
      asked.length = 0;
      const shown = await show('delete', { series: 'true', notify: true }, { series: { firstStart, dropped: { exclusions: 0, edited: 3 } } });
      assert.equal(shown['1_delete'], 'Lunch');
      assert.equal(shown['2_when'], 'every occurrence, the first on 2026-01-15T12:00:00');
      assert.equal(shown['4_drops'], '3 edited occurrences');
      assert.ok(!('3_repeats' in shown));
      assert.deepEqual(asked.map(args => (args as unknown[]).slice(0, 5)), [['e1', true, 'true', undefined, undefined]]);
    });

    it('fromOccurrence says this and every later one, with the date, and what stays, moves and goes', async () => {
      asked.length = 0;
      const at = '2026-02-05T12:00:00';
      const cut = { at, ends: { until: '2026-02-04T12:00:00' }, parts: { exclusions: 1, edited: 2 } };
      const here = { before: at, after: at };
      const keys = (shown: Record<string, unknown>) => Object.fromEntries(Object.entries(shown).filter(([key]) => /^[1-4]_/.test(key)));
      const input = { fromOccurrence: at, title: 'x' };
      const called = await preview('update_calendar_event', { eventId: 'e1', ...input }, from({ series: { firstStart: here, from: cut } }));
      assert.deepEqual(keys(called.updatedInput), {
        '1_change': 'Lunch', '2_when': `this occurrence and every later one, from ${at}`,
        '3_original': 'keeps the earlier occurrences and ends on 2026-02-04T12:00:00', '3_new_series': 'the change goes to a new series',
        '4_go_to_new_series': '2 edited occurrences and 1 exclusion for deleted occurrences',
      });
      assert.equal(called.permissionDecision, 'ask');
      assert.equal((asked[0] as [string, { fromOccurrence?: unknown }])[1].fromOccurrence, at);

      const counted = await show('update', { ...input, start: '2026-02-06' }, { series: {
        firstStart: { before: at, after: '2026-02-06' }, from: { ...cut, ends: { count: 3 }, remaining: 5, now: '2026-02-07T12:00:00' },
        switched: { to: 'all-day', from: at, transparency: 'free' },
      } });
      assert.equal(counted['2_when'], `this occurrence and every later one, from 2026-02-07T12:00:00, moved from ${at}`);
      assert.match(counted['3_later_ones_move'], /becomes 2026-02-06, /);
      const plain = await show('update', input, { series: { firstStart: { before: at, after: '2026-02-06T12:00:00' }, from: cut } });
      assert.equal(plain['2_when'], `this occurrence and every later one, from ${at}, which moves to 2026-02-06T12:00:00`);
      assert.ok(!('3_later_ones_move' in plain) && !('3_keeps' in plain) && !('4_on_both_series' in plain));
      assert.equal(counted['3_original'], 'keeps the earlier occurrences and ends after 3 occurrences, deleted ones counted');
      assert.equal(counted['3_new_series'], 'the change goes to a new series of the 5 left');
      assert.equal(counted['3_becomes'], 'that occurrence and every later one become all-day');
      assert.equal(counted['3_free_busy'], 'free, for all of them');

      // One with a start of its own does not move with the series, which is said of the later ones.
      const own = await show('update', { ...input, start: '2026-02-05T09:00' }, { series: {
        firstStart: { before: at, after: '2026-02-05T09:00:00' },
        from: { ...cut, now: '2026-02-05T14:00:00', keeps: { what: ['title', 'start'], under: '2026-02-05T09:00:00' }, bothOn: { count: 22, first: ['2026-02-03', '2026-02-04'] } },
      } });
      assert.equal(own['2_when'], `this occurrence and every later one, from 2026-02-05T14:00:00, moved from ${at}`);
      assert.equal(own['3_keeps'], 'this occurrence was edited on its own and keeps its own title and start, and the later ones change');
      assert.equal(own['3_later_ones_move'], `the series' start for this occurrence, ${at}, becomes 2026-02-05T09:00:00, and the later ones move with it`);
      assert.equal(own['4_on_both_series'], 'an occurrence on 2026-02-03, 2026-02-04, …and 20 more');

      const retimed = await show('update', { ...input, start: at, timeZone: 'Asia/Tokyo' }, { series: {
        firstStart: { before: at, after: '2026-02-05T14:00:00' }, zone: { before: 'Australia/Sydney', after: 'Asia/Tokyo', from: at },
        from: { ...cut, now: '2026-02-05T15:00:00', keeps: { what: [], now: { start: '2026-02-05T17:00:00' }, under: '2026-02-05T14:00:00' } },
      } });
      assert.equal(retimed['3_keeps'], 'this occurrence was edited on its own and will start at 2026-02-05T17:00:00, and the later ones change');

      const same = await show('update', input, { unchanged: { of: 'series' }, series: { firstStart: here, from: cut } });
      assert.deepEqual(Object.keys(keys(same)), ['1_change', '2_when', '3_no_change']);

      asked.length = 0;
      const dropped = await preview('delete_calendar_event', { eventId: 'e1', fromOccurrence: at }, from({ series: { firstStart: here, from: cut, dropped: cut.parts } }));
      assert.deepEqual(keys(dropped.updatedInput), {
        '1_delete': 'Lunch', '2_when': `this occurrence and every later one, from ${at}`,
        '3_original': 'keeps the earlier occurrences and ends on 2026-02-04T12:00:00', '4_drops': '2 edited occurrences and 1 exclusion for deleted occurrences',
      });
      assert.equal(dropped.permissionDecision, 'ask');
      assert.deepEqual(asked.map(args => (args as unknown[]).slice(0, 5)), [['e1', undefined, undefined, undefined, at]]);

      for (const verb of ['update', 'delete'] as const) {
        const unplanned = await show(verb, input, new Error('no such occurrence'));
        assert.equal(unplanned['2_when'], `this occurrence and every later one, from ${at}`);
        assert.match(unplanned['3_email'], /^cannot tell/);
        await show(verb, { ...input, occurrence: at }, new Error('both'));
      }
      assert.equal(asked.length, 5, 'a delete naming occurrence too is planned, so that it is refused');
    });

    it('one that could not be planned, or names two scopes, still says every occurrence and that it cannot tell', async () => {
      for (const verb of ['update', 'delete'] as const) {
        asked.length = 0;
        const shown = await show(verb, { series: true, occurrence: '2026-02-05T12:00', title: 'x' }, new Error('both'));
        const [, second, , fourth] = asked[0] as [string, { occurrence?: unknown } | undefined, unknown, unknown];
        assert.equal(verb === 'update' ? second?.occurrence : fourth, '2026-02-05T12:00', 'the plan is asked with both, and so refuses both');
        assert.equal(shown[verb === 'update' ? '1_change' : '1_delete'], 'Lunch');
        assert.equal(shown['2_when'], 'every occurrence, the first on 2026-01-15T12:00 to 2026-01-15T13:00');
        assert.match(shown['3_email'], /^cannot tell/);
      }
    });

    it('states a new length, a rule end the move rewrote, and a delete of a series that cannot be made again', async () => {
      const shift = { length: { before: '1 hour', after: '4 days' }, ruleEnd: { before: '2026-03-01T09:00:00', after: '2026-03-01T23:59:59' } };
      const changed = await show('update', { series: true, end: '2026-01-19T12:00' }, { series: { firstStart, ...shift } });
      assert.equal(changed['3_length'], '1 hour, which becomes 4 days');
      const kept = await show('update', { series: true, end: '2026-01-19T12:00' }, { series: { firstStart, length: { ...shift.length, keepOwn: 2 } } });
      assert.equal(kept['3_length'], '1 hour, which becomes 4 days; 2 edited occurrences keep their own length');
      assert.equal(changed['3_repeat_end'], '2026-03-01T09:00:00, which becomes 2026-03-01T23:59:59');
      const gone = await show('delete', { series: true }, { series: { firstStart, notRemakeable: true } });
      assert.equal(gone['5_cannot_be_remade'], 'create_calendar_event cannot make a series with these times and this repeat rule again');
      const plain = await show('delete', { series: true }, { series: { firstStart } });
      for (const key of ['3_length', '3_repeat_end', '5_cannot_be_remade']) assert.ok(!(key in plain), key);
    });

    it('states a new time zone and the edited occurrences it puts at another time', async () => {
      const zone = { before: null, after: 'America/New_York', from: '2026-01-15T12:00:00', retimed: [{ of: '2026-02-05T12:00:00', start: '2026-02-06T04:00:00' }],
        keepStart: [{ of: '2026-02-12T12:00:00', start: '2026-02-12T15:00:00' }, { of: '2026-02-19T12:00:00', start: '2026-02-20' }] };
      const changed = await show('update', { series: true, timeZone: 'America/New_York' }, { series: { firstStart, zone } });
      assert.equal(changed['3_time_zone'], 'none (floating time), which becomes America/New_York');
      assert.equal(changed['4_edited_times'], '1 edited occurrence now starts at another time: the one of 2026-02-05T12:00:00 at 2026-02-06T04:00:00');
      assert.equal(changed['4_kept_starts'], '2 edited occurrences keep their own starts, which are not in the series\' old time zone: '
        + 'the one of 2026-02-12T12:00:00 at 2026-02-12T15:00:00, the one of 2026-02-19T12:00:00 at 2026-02-20');
      assert.equal(changed['3_own_clock'], undefined);
    });

    it('states the edited occurrences in another zone that a move takes along', async () => {
      const changed = await show('update', { series: true, start: '2026-01-15T13:00:00' }, { series: { firstStart, tookAlong: [{ of: '2026-02-05T12:00:00', start: '2026-02-05T15:00:00' }] } });
      assert.equal(changed['4_moved_with_it'], '1 edited occurrence stored in another time zone than the series, in none, or at the later clock of an hour its zone skips, moved with it: the one of 2026-02-05T12:00:00 at 2026-02-05T15:00:00');
    });

    it('states floating time in words, a move on the series\' own clock with it', async () => {
      const zone = { before: 'UTC', after: null, from: '2026-01-15T12:00:00', clock: { before: '2026-01-15T01:00:00', after: '2026-01-15T12:00:00' } };
      const changed = await show('update', { series: true, timeZone: 'floating' }, { series: { firstStart, zone } });
      assert.equal(changed['3_time_zone'], 'UTC, which becomes none (floating time)');
      assert.equal(changed['3_own_clock'], 'on the series\' own clock the first start moves from 2026-01-15T01:00:00 to 2026-01-15T12:00:00');
      const switched = { to: 'timed' as const, from: '2026-01-15', transparency: 'busy', zone: null };
      assert.equal((await show('update', { series: true, timeZone: 'floating' }, { series: { firstStart, switched } }))['3_becomes'], 'every occurrence becomes timed, on floating time');
    });

    it('states first that every occurrence becomes all-day or timed, then what that changes', async () => {
      const switched = { to: 'all-day' as const, from: '2026-01-15T12:00:00', transparency: 'free', edited: [{ of: '2026-02-05T12:00:00', start: '2026-02-06' }],
        otherDates: { count: 21, atLeast: true as const, first: [{ of: '2026-04-05', start: '2026-04-06' }] } };
      const reminders = { added: [], removed: [{ amount: 40, unit: 'minutes', when: 'before', action: 'display' }], defaultsFor: 'all-day' } as WritePlan['reminders'];
      const changed = await show('update', { series: true, start: '2026-01-15' }, { series: { firstStart, switched, length: { before: '1 hour', after: '1 day', keepOwn: 1 } }, reminders });
      assert.deepEqual(Object.entries(changed).filter(([key]) => /^[345]_/.test(key)), [
        ['3_becomes', 'every occurrence becomes all-day'],
        ['3_length', '1 hour, which becomes 1 day; 1 edited occurrence keeps its own length'],
        ['3_free_busy', 'free, for every occurrence'],
        ['4_edited_times', 'edited occurrences then start: the one of 2026-02-05T12:00:00 at 2026-02-06'],
        ['4_other_dates', 'At least 21 occurrences are now on another date than list_calendar_events showed: the one of 2026-04-05 at 2026-04-06, …and 20 more, …and later ones'],
        ['5_reminders_added', 'the calendar\'s default reminders for all-day events'],
        ['5_reminders_removed', 'pop-up 40 minutes before'],
      ]);
      const timed = await show('update', { series: true, start: '2026-01-15' }, { series: { firstStart, switched }, reminders: { ...reminders!, keptTimed: 2 } });
      assert.equal(timed['5_reminders_added'], 'the calendar\'s default reminders for all-day events (for timed events on 2 edited occurrences stored with a time)');
      const same = await show('update', { series: true, start: '2026-01-15' }, { series: { firstStart, switched: { to: 'timed', from: 'a', transparency: 'busy' }, length: { before: '1 day', after: '1 day' } } });
      assert.equal(same['3_length'], '1 day');
      assert.ok(!('4_edited_times' in same));
    });

    it('states where occurrences then share a start', async () => {
      const key = '4_shared_starts';
      assert.equal((await show('update', { series: true, start: 'x' }, { series: { firstStart, sharedStarts: 2 } }))[key], '2 starts now have more than one occurrence');
      const one = { on: '2026-02-05T12:00:00', title: '' };
      assert.equal((await show('update', { occurrence: 'x', start: 'y' }, { occurrence: { ...one, sharesStart: true } }))[key], 'another occurrence of the series starts at that time too');
      assert.ok(!(key in await show('update', { occurrence: 'x' }, { occurrence: one })));
    });

    it('states what moving a series to another date does beside moving it', async () => {
      const move = { from: '2026-01-15T12:00:00', rule: { before: 'monthly on the 3rd Thursday', after: 'weekly on Monday, Tuesday, Wednesday, Thursday, Friday, Saturday and Sunday' },
        undeleted: ['2026-02-05T12:00:00'], extra: 1, fewer: { before: 6, after: 5, until: '2026-03-01T23:59:59' } };
      const changed = await show('update', { series: true, moveSeriesTo: true }, { series: { firstStart, move } });
      assert.equal(changed['3_repeats'], 'monthly on the 3rd Thursday, which becomes weekly on Monday, Tuesday, Wednesday, Thursday, Friday, Saturday and Sunday');
      assert.equal(changed['4_no_longer_deleted'], '1 deleted occurrence is no longer left out, because its exclusion does not fall on a date the rule now gives: it was deleted from 2026-02-05T12:00:00');
      assert.equal(changed['4_extra'], '1 edited occurrence no longer stands in for one the rule gives, so it is an extra one');
      assert.equal(changed['4_fewer'], 'The rule still ends on 2026-03-01T23:59:59, up to which it now gives 5 occurrences, not 6');
      const more = await show('update', { series: true, moveSeriesTo: true }, { series: { firstStart, move: { from: move.from, more: { before: 5, after: 10, until: '2026-03-01' } } } });
      assert.equal(more['4_more'], 'The rule still ends on 2026-03-01, up to which it now gives 10 occurrences, not 5');
      const past = await show('update', { series: true, moveSeriesTo: true }, { series: { firstStart, pastEnd: { until: '2026-01-10', edited: 1 } } });
      assert.equal(past['4_after_the_end'], 'The end of the repeat rule, 2026-01-10, is now before the first start. The calendar server lists no occurrence of the series except its 1 edited one. '
        + 'The series can still be read by its id, and Fastmail shows it once, on its first date');
      for (const key of ['3_repeats', '4_no_longer_deleted', '4_extra', '4_fewer', '4_more']) assert.ok(!(key in past), key);
    });

    it('cleans and cuts a start before showing it', async () => {
      const [override, isolate, bell] = [0x202e, 0x2066, 0x07].map(c => String.fromCharCode(c));
      const dirty = `2026${override}${isolate}${bell}${'x'.repeat(3000)}`;
      const shown = [
        (await show('update', { series: true, title: 'x' }, { series: { firstStart: { before: dirty, after: `${dirty}y` } } }))['2_when'],
        (await show('update', { series: true, clearFields: ['recurrenceRule'] }, { series: { firstStart: { before: dirty, after: dirty }, stopsRepeating: true } }))['3_repeats'],
      ];
      for (const text of shown) {
        assert.ok(![override, isolate, bell].some(c => text.includes(c)), 'no control or direction character');
        assert.ok(text.length < 1000, `${text.length} characters`);
      }
    });
  });

  it('says a new event\'s guests will be emailed unless notify is false (#282)', async () => {
    const input = { calendarId: 'Work', title: 'x', participants: [{ email: 'sam@example.com' }] };
    const invited = (await preview('create_calendar_event', input)).updatedInput;
    assert.equal(invited['2_will_email'], 'sam@example.com');
    assert.ok(!('2_will_not_email' in invited));
    const quiet = (await preview('create_calendar_event', { ...input, notify: 'false' })).updatedInput;
    assert.equal(quiet['2_will_not_email'], 'sam@example.com');
    assert.ok(!('2_will_email' in quiet));
  });

  it('leaves the answer out of the prompt when the call carries none', async () => {
    const shown = (await preview('respond_to_calendar_event', { eventId: 'e1' })).updatedInput;
    assert.equal('3_sending' in shown, false);
  });

  it('lists only the organizer as who an answer emails, never the other attendees', async () => {
    const event = { id: 'e1', url: 'u', title: 'Review', participants: [SAM, ALEX], organizer: { name: 'Boss', email: 'boss@example.com' } };
    const shown = (await preview('respond_to_calendar_event', { eventId: 'e1', response: 'declined' }, sources({ event }))).updatedInput;
    assert.deepEqual(shown, {
      '1_answer': 'Review', '3_sending': 'declined', '4_would_email': 'Boss <boss@example.com>', eventId: 'e1', response: 'declined',
    });
  });

  it('lists the five newest memos a memo call would remove, counts the rest, and cuts each at 300 characters', async () => {
    const long = 'x'.repeat(301);
    const texts = ['first', 'second', 'third', 'fourth', 'fifth', long];
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: '  ' }, sources({ memos: texts }))).updatedInput;
    assert.equal(shown['2_removes_1'], `${'x'.repeat(300)}…`);
    assert.equal(shown['2_removes_2'], 'fifth');
    assert.equal(shown['2_removes_5'], 'second');
    assert.equal(shown['2_removes_6'], undefined);
    assert.equal(shown['3_not_shown'], '1 more');
    assert.equal(shown['4_new_memo'], 'clear the memo');
  });

  it('shows why a memo call would be refused, instead of the memos it would remove', async () => {
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: 'x' }, sources({ memoTarget: { keywords: { $draft: true } } }))).updatedInput;
    assert.match(shown['2_refused'], /draft/);
    assert.equal(Object.keys(shown).some(k => k.startsWith('2_removes')), false);
  });

  it('shows every refusal the call itself would raise', async () => {
    const cases: Array<[Record<string, unknown>, Stub, RegExp]> = [
      [{ emailId: 'm1', text: 'note' }, { noMemosMailbox: true }, /no Memos mailbox/],
      [{ emailId: 'm1', text: String.fromCharCode(0x200b) }, {}, /no visible text/],
      [{ emailId: 'm1', text: 'note' }, { memoUsername: 'Me <me@example.com>' }, /username/],
    ];
    for (const [input, stub, pattern] of cases) {
      const shown = (await preview('set_email_memo', input, sources(stub))).updatedInput;
      assert.match(shown['2_refused'] ?? '', pattern, JSON.stringify(stub));
      assert.equal(Object.keys(shown).some(k => k.startsWith('2_removes')), false);
    }
  });

  it('reads a memo call with no text as a clear, trims its id, and shows a memo with no visible text as such', async () => {
    const shown = (await preview('set_email_memo', { emailId: ' m1 ' }, sources({ memos: [String.fromCharCode(0x200b)] }))).updatedInput;
    assert.equal(shown['1_memo_on'], 'Sam Lee, 2026-01-15: Lunch');
    assert.equal(shown['2_removes_1'], '(no text)');
    assert.equal(shown['4_new_memo'], 'clear the memo');
  });

  it('counts no memo beyond the fifth when there are exactly five', async () => {
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: '' }, sources({ memos: ['a', 'b', 'c', 'd', 'e'] }))).updatedInput;
    assert.equal(shown['2_removes_5'], 'a');
    assert.equal('3_not_shown' in shown, false);
  });

  it('says the lookup failed, rather than showing a refusal, when the memo lookup fails', async () => {
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: 'x' }, sources({ memoLookupFails: true }))).updatedInput;
    assert.deepEqual(Object.keys(shown).filter(k => /^\d_/.test(k)), ['1_lookup_failed']);
  });

  it('says a memo call removes no memo when there is none', async () => {
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: 'Hi\nthere' }, sources({ memos: [] }))).updatedInput;
    assert.deepEqual(shown, { '1_memo_on': 'Sam Lee, 2026-01-15: Lunch', '2_removes': 'no memo', '4_new_memo': 'Hi there', emailId: 'm1', text: 'Hi\nthere' });
  });

  it('words the write\'s plan: the outcome, its inputs and each guest', async () => {
    const event = { id: 'e1', url: 'u', title: 'Sync', start: '2027-01-10T09:00', end: '2027-01-10T10:00', organizer: { email: 'me@example.com' } };
    const organised: SchedulingFacts = { role: 'organised', mailed: [SAM], silent: [ALEX], ended: false };
    const plan = (over: Partial<WritePlan>): WritePlan => ({
      notify: true, outcome: { notify: true, source: 'default', reason: 'mailed-guests', role: 'organised' }, role: 'organised',
      ended: false, endKnown: true,
      guests: [{ ...SAM, change: 'kept', fate: 'told' }, { ...ALEX, change: 'removed', fate: 'not mailed' }], unreadableGuests: 0, ...over,
    });
    const show = async (tool: string, input: object, over: Partial<WritePlan> | Error = {}, scheduling = organised) =>
      (await preview(tool, { eventId: 'e1', ...input },
        sources({ event, scheduling, plan: over instanceof Error ? over : plan(over) }))).updatedInput;

    const on = await show('delete_calendar_event', {});
    assert.equal(on['2_when'], '2027-01-10T09:00 to 2027-01-10T10:00, has not ended');
    assert.equal(on['3_email'], 'yes by default: a guest is one the server mails and the event has not ended');
    assert.equal(on['4_guests'], 'Sam Lee <sam@example.com> (may be told of the change; the server decides), alex@example.com (not mailed by this write)');
    assert.equal(on['6_organizer'], 'me@example.com (you)');
    // An update naming its participants lists them by what it does to the list.
    const listed = await show('update_calendar_event', { participants: ['sam@example.com'] });
    assert.deepEqual([listed['4_kept'], listed['4_removed'], '4_added' in listed, '4_guests' in listed],
      ['Sam Lee <sam@example.com> (may be told of the change; the server decides)', 'alex@example.com (not mailed by this write)', false, false]);
    // An explicit value decides it, so the end is not shown as an input.
    const off = await show('delete_calendar_event', { notify: false }, { notify: false, outcome: { notify: false, source: 'caller', role: 'organised' } });
    assert.equal(off['3_email'], 'no: notify is false');
    assert.equal(off['2_when'], '2027-01-10T09:00 to 2027-01-10T10:00');
    assert.equal((await show('update_calendar_event', { notify: true }, { outcome: { notify: true, source: 'caller', role: 'organised' } }))['3_email'], 'yes: notify is true');
    assert.match((await show('delete_calendar_event', {}, { ended: true }))['2_when'], /, has ended$/);
    assert.match((await show('delete_calendar_event', {}, { endKnown: false }))['2_when'], /, end unreadable, so counted as not ended$/);
    // A plan the server refuses leaves the outcome unknown, but for one occurrence of a series with no organizer, which mails no one.
    assert.equal((await show('delete_calendar_event', {}, new Error('offline')))['3_email'], 'cannot tell: the server could not plan this write now');
    assert.equal((await show('delete_calendar_event', { occurrence: '2027-01-11T09:00' }, new Error('offline')))['3_email'], 'cannot tell: the server could not plan this write now');
    assert.ok(!('3_email' in (await show('delete_calendar_event', { occurrence: '2027-01-11T09:00' }, new Error('offline'), NO_GUESTS))));
    const received = await show('delete_calendar_event', {}, {
      notify: false, outcome: { notify: false, source: 'default', reason: 'organizer-silent', role: 'received' }, role: 'received', guests: [],
    }, { role: 'received', mailed: [], silent: [], ended: false, organizerSilent: true });
    assert.equal(received['3_email'], 'no by default: the organizer line leaves this event\'s mail to another client');
    assert.equal(received['6_organizer'], 'me@example.com (not you: an invitation you received)');
    assert.ok(!('4_guests' in received));
  });

  it('words each default and says when a move\'s end is the one judged', async () => {
    const event = { id: 'e1', url: 'u', title: 'Sync', start: '2027-01-10T09:00', end: '2027-01-10T10:00', organizer: { email: 'me@example.com' } };
    const organised: SchedulingFacts = { role: 'organised', mailed: [], silent: [], ended: false };
    const plan = (over: Partial<WritePlan> = {}): WritePlan => ({
      notify: false, outcome: { notify: false, source: 'default', reason: 'no-mailed-guests', role: 'organised' }, role: 'organised',
      ended: false, endKnown: true, guests: [], unreadableGuests: 0, ...over,
    });
    const show = async (tool: string, input: object, over: Partial<WritePlan> = {}) =>
      (await preview(tool, { eventId: 'e1', ...input }, sources({ event, scheduling: organised, plan: plan(over) }))).updatedInput;
    assert.equal((await show('delete_calendar_event', {}))['3_email'], 'no by default: no guest is one the server mails');
    assert.equal((await show('delete_calendar_event', {}, {
      notify: true, outcome: { notify: true, source: 'default', reason: 'received', role: 'received' }, role: 'received',
    }))['3_email'], 'yes by default: a received invitation that has not ended');
    // Either side moved is a move; an unreadable new end is named as the new one.
    assert.match((await show('update_calendar_event', { start: '2027-02-01T09:00:00' }))['2_when'], /, the new end has not ended$/);
    assert.match((await show('update_calendar_event', { end: '2027-02-01T10:00:00' }))['2_when'], /, the new end has not ended$/);
    assert.match((await show('update_calendar_event', { end: '2027-02-01T10:00:00' }, { endKnown: false }))['2_when'],
      /, the new end is unreadable, so counted as not ended$/);
    // A delete takes no start or participants, so stray ones change nothing it shows.
    const stray = await show('delete_calendar_event', { start: '2027-02-01T09:00:00', participants: [] }, {
      guests: [{ email: 'sam@example.com', change: 'removed', fate: 'not mailed' }],
    });
    assert.match(stray['2_when'], /, has not ended$/);
    assert.deepEqual([stray['4_guests'], '4_removed' in stray], ['sam@example.com (not mailed by this write)', false]);
  });

  it('names a time zone it could not read', async () => {
    const whenOf = async (zones: object) => {
      const event = { id: 'e1', url: 'u', title: 'Call', start: '2026-01-15T12:00', end: '2026-01-15T13:00', ...zones };
      return (await preview('update_calendar_event', { eventId: 'e1' }, sources({ event }))).updatedInput['2_when'];
    };
    assert.equal(await whenOf({ unresolvedTimeZone: 'Mars/Base' }), '2026-01-15T12:00 (Mars/Base time) to 2026-01-15T13:00');
    assert.equal(await whenOf({ unresolvedEndTimeZone: 'Moon' }), '2026-01-15T12:00 to 2026-01-15T13:00 (Moon time)');
    assert.equal(await whenOf({ unresolvedTimeZone: 'Mars/Base', unresolvedEndTimeZone: 'Moon' }), '2026-01-15T12:00 (Mars/Base time) to 2026-01-15T13:00 (Moon time)');
  });

  it('finds a new event\'s calendar by name or url, and says when there is none', async () => {
    const calendarOf = async (calendarId: string) =>
      (await preview('create_calendar_event', { calendarId, title: 'x' })).updatedInput;
    assert.equal((await calendarOf(' Work '))['1_calendar'], 'Work');
    const missing = await calendarOf('Nope');
    assert.equal(missing['1_calendar'], 'not found');
    assert.ok(!('2_will_email' in missing));
  });

  it('looks a contact up by its trimmed id, as the tool does', async () => {
    const asked: string[] = [];
    const from = sources();
    from.contacts = () => ({ getContactById: async (id) => { asked.push(id); return { id }; } });
    await preview('delete_contact', { contactId: ' c1 ' }, from);
    assert.deepEqual(asked, ['c1']);
  });

  it('names an organisation that has no person\'s name, and a mailbox that has none', async () => {
    const contact = { id: 'c1', organizations: { o1: { name: 'Acme' } } };
    assert.equal((await preview('delete_contact', { contactId: 'c1' }, sources({ contact }))).updatedInput['1_delete'], 'Acme');
    const from = sources();
    const mail = from.mail();
    from.mail = () => ({ ...mail, getMailboxes: async () => [{ id: 'mb-x', name: '' }] });
    assert.equal((await preview('delete_mailbox', { mailbox: 'mb-x' }, from)).updatedInput['1_delete'], 'a mailbox with no name (mb-x)');
  });

  it('treats a blank name as no name', async () => {
    const contact = { id: 'c1', name: { full: ' ' }, emails: { e1: { address: 'sam@example.com' } } };
    const deleted = (await preview('delete_contact', { contactId: 'c1' }, sources({ contact }))).updatedInput;
    assert.equal(deleted['1_delete'], 'a contact with no name');
    const email = draft({ to: [{ name: ' ', email: 'sam@example.com' }] });
    assert.equal((await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput['1_to'], 'sam@example.com');
    const summaries = [{ id: 'a', from: [{ name: ' ', email: 'x@example.com' }], subject: 'S' }];
    assert.equal((await preview('delete_email', { emailId: 'a' }, sources({ summaries }))).updatedInput['2_email_1'], 'x@example.com: S');
  });

  it('says so when a subject or a title is blank', async () => {
    const summaries = [{ id: 'a', from: [{ email: 'x@example.com' }], subject: `${ZERO_WIDTH_SPACE} ` }];
    assert.equal((await preview('delete_email', { emailId: 'a' }, sources({ summaries }))).updatedInput['2_email_1'], 'x@example.com: (no subject)');
    const email = draft({ subject: `${ZERO_WIDTH_SPACE} ` });
    assert.equal((await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput['4_subject'], '(no subject)');
    const event = { id: 'e1', url: 'u', title: `${ZERO_WIDTH_SPACE} ` };
    assert.equal((await preview('delete_calendar_event', { eventId: 'e1' }, sources({ event }))).updatedInput['1_delete'], 'an event with no title');
  });

  it('copes with an event and a contact that carry almost nothing', async () => {
    const event = { id: 'e1', url: 'u', title: 'Note' };
    assert.deepEqual((await preview('delete_calendar_event', { eventId: 'e1' }, sources({ event }))).updatedInput, { '1_delete': 'Note', eventId: 'e1' });
    const contact = { id: 'c1' };
    assert.deepEqual((await preview('delete_contact', { contactId: 'c1' }, sources({ contact }))).updatedInput, { '1_delete': 'a contact with no name', contactId: 'c1' });
  });
});

describe('reminder details (#200)', () => {
  const HOUR_BEFORE = { amount: 1, unit: 'hours' as const, when: 'before' as const, action: 'display' };
  const DAY_BEFORE_EMAIL = { amount: 1, unit: 'days' as const, when: 'before' as const, action: 'email' };
  const created = async (reminders: unknown, start = '2027-01-10T09:00:00') =>
    (await preview('create_calendar_event', { calendarId: 'Work', title: 'x', start, ...(reminders === undefined ? {} : { reminders }) })).updatedInput;

  it('words the reminders a create sets, with no guests listed', async () => {
    const shown = await created([{ amount: 30, unit: 'minutes' }, { amount: 1, unit: 'days', action: 'email' }, { amount: 0, unit: 'minutes', relativeTo: 'end' }]);
    assert.equal(shown['3_reminders'], 'pop-up 30 minutes before; email 1 day before; pop-up at the end');
    assert.equal(shown['1_calendar'], 'Work');
    assert.ok(!Object.keys(shown).some(k => k.startsWith('2_')));
    const split = splitPreview('create_calendar_event', shown);
    await assertPreviewMatches('create_calendar_event', split.args, split.preview!, sources());
  });

  it('reads a create\'s reminders as the tool does, a JSON string and lenient values included', async () => {
    assert.equal((await created('[{"amount":"120","unit":"Minute","when":" After "}]'))['3_reminders'], 'pop-up 2 hours after');
  });

  it('says a create sets none for an empty list, and shows nothing when the call passes no list', async () => {
    assert.equal((await created([]))['3_reminders'], 'none');
    const omitted = await created(undefined);
    assert.ok(!('3_reminders' in omitted) && !('3_refused' in omitted));
  });

  it('shows why a create\'s list would be refused, instead of its reminders', async () => {
    const shown = await created([{ trigger: '-PT5M' }]);
    assert.ok(!('3_reminders' in shown));
    assert.match(shown['3_refused'], /^reminders\[0\]\.trigger cannot set a reminder\. Give \{ amount, unit, when\? \}/);
  });

  it('words an all-day create\'s reminders, taking the frame from a date-only start', async () => {
    const shown = await created([{ daysBefore: 1, at: '09:00', action: 'email' }, { daysBefore: 0, at: '08:00' }], ' 2027-01-10 ');
    assert.equal(shown['3_reminders'], 'email 1 day before at 09:00; pop-up on the day at 08:00');
  });

  it('takes a start that only ends in a date as timed', async () => {
    assert.equal((await created([{ amount: 5, unit: 'minutes' }], 'x2027-01-10'))['3_reminders'], 'pop-up 5 minutes before');
  });

  // The write refuses each of these, so the prompt must not word them as reminders it will set.
  it('shows the refusal for a list the create itself would refuse', async () => {
    const refusedFor = async (reminders: unknown, start?: string) => {
      const shown = await created(reminders, start);
      assert.ok(!('3_reminders' in shown));
      return String(shown['3_refused']);
    };
    assert.match(await refusedFor([{ amount: 1, unit: 'days' }], '2027-01-10'), /this event is all-day: give \{ daysBefore, at \}/);
    assert.match(await refusedFor([{ daysBefore: 1, at: '09:00' }]), /this event is not all-day: give \{ amount, unit, when\? \}/);
    // The untrusted trigger is not echoed: the refusal is this server's own sentence.
    const marked = await refusedFor([{ trigger: 'X"\n3_reminders: "none', action: 'audio', unsupported: true }]);
    assert.equal(marked, 'reminders[0] is marked unsupported; a new event takes only reminders this server can write.');
  });

  describe('on an update', () => {
    const event = { id: 'e1', url: 'u', title: 'Sync', start: '2027-01-10T09:00', end: '2027-01-10T10:00' };
    const withReminders = (reminders: WritePlan['reminders']): WritePlan => ({ ...NOTHING_PLANNED, ...(reminders ? { reminders } : {}) });
    const show = async (input: object, plan: WritePlan | Error) =>
      (await preview('update_calendar_event', { eventId: 'e1', ...input }, sources({ event, plan }))).updatedInput;
    const reminderKeys = (shown: Record<string, unknown>) => Object.keys(shown).filter(k => /^\d_(reminders|refused)/.test(k));

    it('words the reminders it adds', async () => {
      const shown = await show({ reminders: [{ amount: 1, unit: 'hours' }, { amount: 30, unit: 'minutes' }] },
        withReminders({ added: [{ amount: 30, unit: 'minutes', when: 'before', action: 'display' }], removed: [] }));
      assert.equal(shown['5_reminders_added'], 'pop-up 30 minutes before');
      assert.deepEqual(reminderKeys(shown), ['5_reminders_added']);
    });

    it('words the reminders it removes with replaceReminders', async () => {
      const shown = await show({ reminders: [], replaceReminders: true }, withReminders({ added: [], removed: [HOUR_BEFORE, { daysBefore: 0, at: '09:00', action: 'display' }] }));
      assert.equal(shown['5_reminders_removed'], 'pop-up 1 hour before; pop-up on the day at 09:00');
      assert.deepEqual(reminderKeys(shown), ['5_reminders_removed']);
    });

    it('says a removal without replaceReminders would be refused, naming what would go', async () => {
      const shown = await show({ reminders: [] }, new ReminderRemovalError('This would remove 2 reminders', [HOUR_BEFORE, DAY_BEFORE_EMAIL]));
      assert.equal(shown['3_refused'], 'would remove pop-up 1 hour before; email 1 day before, and replaceReminders is not set');
      assert.ok(!('3_email' in shown));
      assert.deepEqual(reminderKeys(shown), ['3_refused']);
    });

    it('shows no reminder field when the list passed back is the one stored, or none is passed', async () => {
      const unchanged = await show({ reminders: [{ amount: 1, unit: 'hours' }] }, withReminders({ added: [], removed: [] }));
      assert.deepEqual(reminderKeys(unchanged), []);
      assert.deepEqual(reminderKeys(await show({ title: 'Moved' }, withReminders(undefined))), []);
    });
  });
});

describe('splitPreview', () => {
  it('leaves a call without preview fields, and every uncovered tool, untouched', () => {
    const args = { emailId: 'd1' };
    assert.deepEqual(splitPreview('send_draft', args), { args });
    const numbered = { '1_to': 'x' };
    assert.deepEqual(splitPreview('get_email', numbered), { args: numbered });
    assert.deepEqual(splitPreview('toString', numbered), { args: numbered });
  });

  it('takes only numbered names, so a misspelled parameter still reaches the strict check', () => {
    const { args } = splitPreview('send_draft', { '1_to': 'x', emailid: 'd1', a_1_to: 'y', '12_to': 'z', '1_to!': 'w' });
    assert.deepEqual(args, { emailid: 'd1', a_1_to: 'y', '12_to': 'z', '1_to!': 'w' });
  });
});
