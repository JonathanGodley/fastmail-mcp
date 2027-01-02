// Repeating invitations someone else organises: answering and changing this account's own copy, for one
// occurrence or for all of them (#146).

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { approvalPreview } from './approval-preview.js';
import { eventBlocks, property } from './testing/caldav-expansion.js';
import {
  LOGIN, SYDNEY, UID, at, inserted, type OnWrite, type SeriesServerOptions,
} from './testing/caldav-series-server.js';
import { FOURTH } from './testing/series-calls.js';
import {
  alarm, answerOf, asRead, FIFTH, firstStoredAs, ignores, invited, isMailing, moved, rewrites, SERIES,
  server, stampOf, STORED_STAMP, unreadable, written,
} from './testing/caldav-received-series-helpers.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));
/** Stores the write, and leaves the edited occurrence on 4 February out. */
const dropsBlock: OnWrite = (land, sent) => {
  const [head, ...blocks] = sent.replace(/\r\n[ \t]/g, '').split('BEGIN:VEVENT');
  land([head, ...blocks.filter(block => !/RECURRENCE-ID[^:]*:20270204T090000/.test(block)).map((block, i, all) => (i === all.length - 1 && !block.includes('END:VCALENDAR') ? `${block}END:VCALENDAR\r\n` : block))].join('BEGIN:VEVENT'));
  return { status: 204 };
};

describe('changing this account\'s own copy of a repeating invitation', () => {
  const change = async (blocks: string[][], fields: Record<string, unknown>, options: Partial<SeriesServerOptions> = {}) => {
    const it = server(blocks, options);
    const result = await it.client.updateCalendarEvent(UID, fields as any);
    if (it.writes.length > 0) assert.ok(!isMailing(it), 'no request may mail anyone');
    return { it, result, blocks: it.writes.length > 0 ? written(it) : [] };
  };

  it('free/busy on one occurrence: a new block, with the series\' own stamp', async () => {
    const first = await change([invited('ACCEPTED')], { occurrence: FOURTH, transparency: 'free' });
    assert.equal(property(first.blocks[1], 'TRANSP'), 'TRANSP:TRANSPARENT');
    assert.deepEqual(first.blocks.map(stampOf), [STORED_STAMP, STORED_STAMP]);
    assert.deepEqual(first.blocks.map(answerOf), ['ACCEPTED', 'ACCEPTED']);
    assert.deepEqual(first.blocks.map(b => property(b, 'SEQUENCE')), ['SEQUENCE:3', 'SEQUENCE:3']);
    assert.deepEqual(first.result.scheduling, { notify: false, source: 'default', reason: 'own-copy', role: 'received' });
    const later = await change([invited('ACCEPTED'), moved()], { occurrence: FOURTH, transparency: 'free' });
    assert.deepEqual(later.blocks.map(stampOf), [STORED_STAMP, STORED_STAMP, STORED_STAMP]);
  });

  it('free/busy on every occurrence reaches the edited ones that had the series\' value', async () => {
    const { blocks } = await change([invited(), moved(), moved('NEEDS-ACTION', 'TRANSP:TRANSPARENT').map(l => l.replace(/20270204/g, '20270211'))], { series: true, transparency: 'free' });
    assert.deepEqual(blocks.map(b => property(b, 'TRANSP')), Array(3).fill('TRANSP:TRANSPARENT'));
    assert.deepEqual(blocks.map(stampOf), Array(3).fill(STORED_STAMP));
    const back = await change([invited('ACCEPTED', 'TRANSP:TRANSPARENT'), moved('ACCEPTED', 'TRANSP:OPAQUE')], { series: true, clearFields: ['transparency'] });
    assert.deepEqual(back.blocks.map(b => property(b, 'TRANSP')), [undefined, 'TRANSP:OPAQUE']);
  });

  it('a reminder on one occurrence: a new block with it, and no stamp moved', async () => {
    const { blocks, result } = await change([invited()], { occurrence: FOURTH, reminders: [{ amount: 30, unit: 'minutes', when: 'before' }] });
    assert.deepEqual(blocks.map(b => b.includes('BEGIN:VALARM')), [false, true]);
    assert.deepEqual(blocks.map(stampOf), [STORED_STAMP, STORED_STAMP]);
    assert.equal(result.reminders!.of, 'occurrence');
  });

  it('a reminder on every occurrence reaches the edited ones with none of their own, under one id', async () => {
    const it = server([invited(), moved(), moved('NEEDS-ACTION', ...alarm(5, 'theirs')).map(l => l.replace(/20270204/g, '20270211'))]);
    let sent = '';
    const { client } = it;
    const inner = (client as any).client;
    const update = inner.updateCalendarObject;
    inner.updateCalendarObject = (p: any) => { sent = p.calendarObject.data; return update(p); };
    await client.updateCalendarEvent(UID, { series: true, reminders: [{ amount: 30, unit: 'minutes', when: 'before' }] } as any);
    const ids = eventBlocks(sent.replace(/\r\n[ \t]/g, '')).map(b => b.slice(b.indexOf('BEGIN:VALARM')).find(l => l.startsWith('UID:')));
    assert.equal(ids[0], ids[1]);
    assert.equal(ids[2], 'UID:theirs');
    assert.deepEqual(written(it).map(stampOf), Array(3).fill(STORED_STAMP));
  });

  it('hands back each reminder removed, an edited occurrence\'s own copy included', async () => {
    const { result } = await change([invited('ACCEPTED', ...alarm(10, 'a')), moved('ACCEPTED', ...alarm(10, 'b'))], { series: true, reminders: [], replaceReminders: true });
    assert.deepEqual(result.reminders!.removed.map(raw => /UID:(\w+)/.exec(raw)![1]), ['a', 'b']);
  });

  it('a block the server drops is no failure only where it said what the series does', async () => {
    const same = moved().map(line => line.replace('T100000', 'T090000'));
    assert.equal((await change([invited(), same], { series: true, transparency: 'free' }, { onWrite: dropsBlock })).result.unconfirmed, undefined);
    assert.match((await change([invited(), moved()], { series: true, transparency: 'free' }, { onWrite: dropsBlock })).result.unconfirmed?.failure ?? 'taken as done', /^Not confirmed: the update of every occurrence/);
  });

  const other = `${LOGIN}=x`;
  const storedOtherwise: Record<string, [string[], (sent: string) => string]> = {
    'a line of its description moved to its location': [
      invited('ACCEPTED', 'DESCRIPTION:Agenda\\nRoom 2', 'LOCATION:Level 3'), sent => sent.replace('Agenda\\nRoom 2', 'Agenda').replace('Level 3', 'Room 2\\nLevel 3'),
    ],
    'the start of its answer moved to the end of the address': [
      inserted(SERIES, `ATTENDEE;PARTSTAT=x=accepted:mailto:${LOGIN}`), sent => sent.replace(`x=accepted:mailto:${LOGIN}`, `accepted:mailto:${other}`),
    ],
  };
  for (const [name, [block, as]] of Object.entries(storedOtherwise)) {
    it(`one stored with ${name} is not confirmed`, async () => {
      const onWrite: OnWrite = (land, sent) => { assert.notEqual(as(sent), sent); land(as(sent)); return { status: 204 }; };
      const { result } = await change([block], { series: true, transparency: 'free' }, { onWrite, addresses: [LOGIN, other] });
      assert.match(result.unconfirmed?.failure ?? 'taken as done', /^Not confirmed: the update of every occurrence/);
    });
  }

  it('writes nothing where the values are already there', async () => {
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) {
      const { it, result } = await change([invited()], { ...scope, transparency: 'busy' });
      assert.equal(it.writes.length, 0);
      assert.equal(result.unchanged!.of, 'series' in scope ? 'series' : 'occurrence');
    }
  });

  it('refuses anything else, notify included, and the part the app does not offer', async () => {
    const it = server([invited()]);
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) {
      for (const more of [{ title: 'x' }, { notify: false }, { start: '2027-01-28T10:00:00' }, { participants: [] }, { recurrenceRule: { frequency: 'daily' } }]) {
        await assert.rejects(it.client.updateCalendarEvent(UID, { ...scope, transparency: 'free', ...more } as any), /is organised by someone else, so only its transparency and reminders can be changed/);
      }
    }
    await assert.rejects(it.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, transparency: 'free' } as any), /one occurrence and every later one of an invitation cannot be changed: use occurrence for one or series for all/);
    await assert.rejects(it.client.updateCalendarEvent(UID, { transparency: 'free' } as any), /Pass series: true for every occurrence; or occurrence for one: /);
    assert.equal(it.writes.length, 0);
  });

  it('one the server did not keep is put back, and a lost answer is told without a word of mail', async () => {
    const undone = server([invited()], { onWrite: firstStoredAs(sent => sent.replace('TRANSP:TRANSPARENT', 'TRANSP:OPAQUE')) });
    await assert.rejects(undone.client.updateCalendarEvent(UID, { occurrence: FOURTH, transparency: 'free' } as any), /could not be changed, because after the write the calendar server does not hold the change\. The series was put back as it was\.$/);
    const partly = server([invited()], { onWrite: (land, sent) => { land(sent.replace('SUMMARY:Planning', 'SUMMARY:Other')); return { status: 204 }; } });
    const { unconfirmed } = await partly.client.updateCalendarEvent(UID, { series: true, transparency: 'free' } as any);
    assert.match(unconfirmed!.failure, /^Not confirmed: the update of every occurrence of "Planning" was sent/);
    assert.doesNotMatch(unconfirmed!.failure, /mailed/);
  });
});

describe('answering a repeating invitation', () => {
  const answers = async (blocks: string[][], scope: { occurrence?: string; series?: boolean }, response = 'accepted', options: Partial<SeriesServerOptions> = {}) => {
    const it = server(blocks, options);
    const result = await it.client.respondToCalendarEvent(UID, response, scope);
    return { it, result, blocks: it.writes.length > 0 ? written(it) : [] };
  };

  it('one occurrence: a block of its own with the answer, every block stamped, no number raised', async () => {
    const { it, result, blocks } = await answers([invited('NEEDS-ACTION', ...alarm(10)), moved()], { occurrence: FOURTH }, 'tentative');
    assert.deepEqual(blocks.map(answerOf), ['NEEDS-ACTION', 'NEEDS-ACTION', 'TENTATIVE']);
    assert.deepEqual(blocks.map(stampOf), Array(3).fill('DTSTAMP:now'));
    assert.deepEqual(blocks.map(b => property(b, 'SEQUENCE')), Array(3).fill('SEQUENCE:3'));
    assert.ok(blocks[2].includes('BEGIN:VALARM'), 'an answer keeps the reminder');
    assert.match(property(blocks[2], 'ATTENDEE')!, /;PARTSTAT=TENTATIVE;RSVP=FALSE;X-SEQUENCE=3;X-DTSTAMP=\w+:/);
    assert.ok(isMailing(it));
    assert.deepEqual(result, { answered: [LOGIN], brokenCollections: undefined });
  });

  it('all of it: the series and each edited occurrence not answered by itself', async () => {
    const alone = moved('TENTATIVE').map(l => l.replace(/20270204/g, '20270211'));
    const { blocks, result } = await answers([invited(), moved(), alone], { series: true });
    assert.deepEqual(blocks.map(answerOf), ['ACCEPTED', 'ACCEPTED', 'TENTATIVE']);
    assert.deepEqual(blocks.map(stampOf), Array(3).fill('DTSTAMP:now'));
    assert.equal(result.keptAnswers, 1);
    // One that has the series' own earlier answer was not answered by itself.
    assert.deepEqual((await answers([invited('ACCEPTED'), moved('ACCEPTED')], { series: true }, 'declined')).blocks.map(answerOf), ['DECLINED', 'DECLINED']);
  });

  it('the answer already given writes nothing', async () => {
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) {
      const { it, result } = await answers([invited('ACCEPTED')], scope);
      assert.deepEqual([it.writes.length, result.unchanged], [0, true]);
    }
  });

  it('a cancelled series is not answered; a cancelled occurrence stops only an answer to itself', async () => {
    const cancelled = moved('NEEDS-ACTION', 'STATUS:CANCELLED');
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) await assert.rejects(answers([invited('NEEDS-ACTION', 'STATUS:CANCELLED')], scope), /has been cancelled by its organizer/);
    await assert.rejects(answers([invited(), cancelled], { occurrence: FIFTH }), /^InvalidInputError: occurrence "2027-02-04T09:00:00" of "Planning" has been cancelled by its organizer/);
    assert.deepEqual((await answers([invited(), cancelled], { series: true })).blocks.map(answerOf), ['ACCEPTED', 'NEEDS-ACTION']);
    assert.equal(answerOf((await answers([invited(), cancelled], { occurrence: FOURTH })).blocks[2]), 'ACCEPTED');
  });

  it('one that has ended, or lists this account nowhere it could answer, is refused', async () => {
    const now = Date.parse('2027-01-29T00:00:00Z');
    await assert.rejects(answers([invited()], { occurrence: FOURTH }, 'accepted', { now }), /has already ended/);
    assert.equal((await answers([invited()], { occurrence: FIFTH }, 'accepted', { now })).blocks.length, 2);
    await assert.rejects(answers([SERIES, moved()], { series: true }), /some of its occurrences only, so it has no answer for all of them\. Answer those with occurrence\./);
    await assert.rejects(answers([SERIES, moved()], { occurrence: FOURTH }), /does not list this account among its attendees/);
  });

  it('a scope is needed on a repeating event, and refused on any other', async () => {
    await assert.rejects(answers([invited()], {}), /so the call must say which part of it is answered\. Pass series: true for every occurrence; or occurrence for one: [^;]*\. Nothing was answered\./);
    await assert.rejects(answers([invited()], { series: true, occurrence: FOURTH }), /^InvalidInputError: series and occurrence were both passed, and a call answers one part of a repeating event\./);
    const single = invited().filter(l => !/^(RRULE|EXDATE)/.test(l));
    await assert.rejects(answers([single], { series: true }), /series was passed, but "Planning" is not a repeating event\. Nothing was answered\. To answer this event, call again without series\./);
    await assert.rejects(answers([single], { occurrence: FOURTH }), /occurrence was passed, but "Planning" is not a repeating event/);
  });

  it('the tool takes the part named and hands it to the client', () => {
    const source = readFileSync(new URL('./index.ts', import.meta.url), 'utf8');
    const handler = source.slice(source.indexOf("case 'respond_to_calendar_event'"), source.indexOf("case 'set_email_memo'"));
    assert.match(handler, /const \{ eventId, response, occurrence, series \} = args/);
    assert.match(handler, /respondToCalendarEvent\(eventId, response, \{ occurrence, series \}\)/);
  });

  it('a record of edited occurrences alone is refused, and none is read as the series', async () => {
    const second = moved().map(line => line.replace(/20270204/g, '20270211'));
    for (const blocks of [[moved()], [moved(), second]]) {
      const it = server(blocks);
      for (const scope of [{ occurrence: FIFTH }, { series: true }]) await assert.rejects(it.client.respondToCalendarEvent(UID, 'accepted', scope), /^InvalidInputError: "Planning" is a repeating event, but .* cannot be answered here[^:]*: it is not one series with a single repeat rule on one main event/);
      assert.equal(it.writes.length, 0);
    }
  });

  it('a failed one is worded as an answer, and points to the tool that shows it', async () => {
    for (const [scope, look] of [[{ occurrence: FOURTH }, 'get_calendar_event and occurrence'], [{ series: true }, 'get_calendar_event']] as Array<[object, string]>) {
      for (const options of [{ onWrite: (() => ({ status: 502 })) as OnWrite }, { onWrite: ignores }, { onRead: unreadable }]) {
        const { result } = await answers([invited()], scope, 'accepted', options).catch((err: Error) => ({ result: { unconfirmed: { failure: err.message } } }));
        const { failure } = result.unconfirmed!;
        assert.ok(failure.includes(look), failure);
        assert.doesNotMatch(failure, /list_calendar_events|the update|update calendar event|change one/);
      }
    }
  });

  it('one not shown to be stored is told with the record from before, and nothing is written back', async () => {
    for (const scope of [{ occurrence: FOURTH }, { series: true }]) {
      const { it, result } = await answers([invited()], scope, 'accepted', { onWrite: (land, sent) => { land(sent.replace(/PARTSTAT=ACCEPTED/g, 'PARTSTAT=DECLINED')); return { status: 204 }; } });
      assert.match(result.unconfirmed!.failure, /^Not (as asked|confirmed): [\s\S]*The organizer may already have been mailed about it/);
      assert.equal(result.unconfirmed!.previousICalendar, asRead([invited()]));
      assert.deepEqual([it.writes.length, result.answered], [1, undefined]);
    }
    const { result } = await answers([invited()], { series: true }, 'accepted', { onWrite: rewrites });
    assert.equal(result.unconfirmed, undefined);
  });
});

describe('a repeating invitation with extra dates', () => {
  const dated = (date: string) => invited('ACCEPTED', at('RDATE', `${date}T090000`));

  it('one the rule gives anyway is kept as stored by a write', async () => {
    const it = server([dated('20270211')]);
    await it.client.deleteCalendarEvent(UID, FOURTH);
    const [series, occurrence] = written(it);
    assert.equal(property(series, 'RDATE'), at('RDATE', '20270211T090000'));
    assert.equal(property(occurrence, 'RDATE'), undefined);
    const whole = server([dated('20270211')]);
    await whole.client.respondToCalendarEvent(UID, 'tentative', { series: true });
    assert.equal(property(written(whole)[0], 'RDATE'), at('RDATE', '20270211T090000'));
  });

  it('one the server hides behind another moved to its start is still found, and answered', async () => {
    const onto = moved('TENTATIVE').map(line => line.replace('20270204T100000', '20270211T090000'));
    const it = server([dated('20270218'), onto]);
    const result = await it.client.respondToCalendarEvent(UID, 'declined', { occurrence: '2027-02-11T09:00:00' }).catch((err: Error) => err.message);
    assert.deepEqual(result, { answered: [LOGIN], brokenCollections: undefined });
    assert.deepEqual(written(it).map(answerOf), ['ACCEPTED', 'TENTATIVE', 'DECLINED']);
  });

  it('one that adds a date is refused as before', async () => {
    const it = server([dated('20270212')]);
    for (const call of [it.client.deleteCalendarEvent(UID, FOURTH), it.client.deleteCalendarEvent(UID, undefined, undefined, { series: true }), it.client.respondToCalendarEvent(UID, 'tentative', { series: true })]) {
      await assert.rejects(call, /it lists extra occurrence dates/);
    }
    assert.equal(it.writes.length, 0);
  });
});

describe('a repeating event whose parts name different organizers', () => {
  it('is not written to', async () => {
    const it = server([invited(), moved().map(line => line.replace('boss@', 'other@'))]);
    for (const call of [it.client.deleteCalendarEvent(UID, FOURTH), it.client.updateCalendarEvent(UID, { series: true, transparency: 'free' } as any), it.client.respondToCalendarEvent(UID, 'accepted', { occurrence: FOURTH })]) {
      await assert.rejects(call, /someone else organises it, or part of it, and its parts do not all name the same organizer/);
    }
    assert.equal(it.writes.length, 0);
  });
});

describe('the approval prompt for a repeating invitation', () => {
  const prompt = async (tool: string, input: object, blocks = [invited('ACCEPTED')], now?: number) => {
    const { client, writes } = server(blocks, now === undefined ? {} : { now });
    const unused = () => { throw new Error('not used'); };
    const [{ text }] = await approvalPreview({ tool, input: JSON.stringify({ eventId: UID, ...input }) }, { mail: unused, contacts: unused, calendar: () => client } as any);
    assert.deepEqual(writes, []);
    const { permissionDecision, updatedInput } = JSON.parse(text).hookSpecificOutput;
    return { asks: permissionDecision === 'ask', shown: updatedInput as Record<string, string> };
  };
  const ORGANIZER = 'Boss <boss@example.invalid>';

  it('of a delete asks, naming the scope and that the organizer may be mailed', async () => {
    const one = await prompt('delete_calendar_event', { occurrence: FOURTH });
    assert.equal(one.asks, true);
    assert.deepEqual([one.shown['1_delete'], one.shown['2_when'], one.shown['4_may_email']], ['one occurrence of Planning', '2027-01-28T09:00:00', `${ORGANIZER}, the organizer`]);
    assert.equal(one.shown['3_deletes_by'], 'declining it: it stays stored, and list_calendar_events still lists it');
    assert.equal(one.shown['3_email'], 'yes by default: that occurrence is of an invitation you received and has not ended');
    const all = await prompt('delete_calendar_event', { series: true });
    assert.equal(all.asks, true);
    assert.deepEqual([all.shown['2_when'], all.shown['4_may_email']], ['every occurrence, the first on 2027-01-07T09:00:00', `${ORGANIZER}, the organizer`]);
    const quiet = await prompt('delete_calendar_event', { series: true }, [invited()]);
    assert.deepEqual([quiet.shown['3_email'], quiet.shown['4_may_email']], ['no by default: you have not answered this invitation as a whole', undefined]);
  });

  it('of an answer names the scope, who is mailed and the occurrences that keep their own', async () => {
    const one = await prompt('respond_to_calendar_event', { occurrence: FOURTH, response: 'declined' });
    assert.equal(one.asks, true);
    assert.deepEqual([one.shown['2_when'], one.shown['4_would_email']], ['one occurrence, on 2027-01-28T09:00:00', ORGANIZER]);
    const all = await prompt('respond_to_calendar_event', { series: true, response: 'declined' }, [invited(), moved('TENTATIVE')]);
    assert.equal(all.asks, true);
    assert.deepEqual([all.shown['2_when'], all.shown['5_keep_their_answer']], ['every occurrence, the first on 2027-01-07T09:00:00', '1 occurrence you answered separately']);
    const same = await prompt('respond_to_calendar_event', { series: true, response: 'accepted' });
    assert.equal(same.shown['3_no_change'], 'nothing will be written: that answer is already given');
    assert.equal(same.shown['4_would_email'], undefined);
  });

  it('of a change to this account\'s own copy says no one is mailed', async () => {
    for (const input of [{ occurrence: FOURTH }, { series: true }]) {
      const { shown } = await prompt('update_calendar_event', { ...input, transparency: 'free' });
      assert.equal(shown['3_email'], 'no by default: this changes only your copy of an invitation you received');
      assert.equal(shown['4_may_email'], undefined);
    }
    assert.match((await prompt('update_calendar_event', { series: true, title: 'x' })).shown['3_refused'], /only its transparency and reminders can be changed/);
  });
});

describe('a repeating invitation no part of which can be written to', () => {
  it('is refused with no word of a part to pass', async () => {
    const it = server([invited('ACCEPTED', 'EXRULE:FREQ=MONTHLY')]);
    const mixed = server([invited(), moved().map(line => line.replace('boss@', 'other@'))]);
    for (const { client } of [it, mixed]) {
      for (const call of [client.updateCalendarEvent(UID, { title: 'x' } as any), client.deleteCalendarEvent(UID), client.respondToCalendarEvent(UID, 'accepted')]) {
        const { message } = await call.then(() => assert.fail('taken'), (err: Error) => err);
        assert.match(message, /whole or in part, and no other parameter allows it/);
        assert.doesNotMatch(message, /use occurrence|only its transparency/);
      }
    }
    for (const call of [mixed.client.updateCalendarEvent(UID, { fromOccurrence: FOURTH, transparency: 'free' } as any), mixed.client.deleteCalendarEvent(UID, undefined, undefined, { fromOccurrence: FOURTH })]) {
      await assert.rejects(call, /its parts do not all name the same organizer\. Nothing was (changed|deleted)\.$/);
    }
  });
});
