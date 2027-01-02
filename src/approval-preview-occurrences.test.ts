// What the approval prompt says of an answer, a change and a delete to a part of a repeating event.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { approvalPreview, assertPreviewMatches } from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import type { CalendarEvent, SchedulingFacts } from './caldav-types.js';
import type { SchedulingReason, WritePlan } from './caldav-write-results.js';

const ORGANIZER = { name: 'Boss', email: 'boss@example.com' };
const EVENT = { id: 'e1', url: 'u', title: 'Review', start: '2027-01-12T12:00', end: '2027-01-12T13:00', organizer: ORGANIZER } as CalendarEvent;
const RECEIVED: SchedulingFacts = { role: 'received', mailed: [], silent: [], ended: false };
const PLAN: WritePlan = { notify: true, role: 'received', ended: false, endKnown: true, guests: [], unreadableGuests: 0 };
const AT = '2027-01-19T12:00:00';

const notUsed = (): never => { throw new Error('not looked in'); };
function sources(plan: Partial<WritePlan> | Error, scheduling = RECEIVED, onPlan: () => void = () => {}): PreviewSources {
  const answer = async (): Promise<WritePlan> => {
    onPlan();
    if (plan instanceof Error) throw plan;
    return { ...PLAN, ...plan };
  };
  return {
    mail: notUsed,
    contacts: notUsed,
    tasks: notUsed,
    calendar: () => ({
      findCalendarObjectByUID: async () => ({ matches: [], addressed: false, unreadable: [], brokenCollections: [] }),
      getCalendarEventById: async () => ({ event: EVENT, scheduling }),
      planCalendarUpdate: answer, planCalendarDelete: answer, planCalendarResponse: answer,
      planCalendarCreate: notUsed, getCalendars: notUsed,
    }),
  };
}
async function shown(verb: 'update' | 'delete' | 'respond_to', input: object, from: PreviewSources): Promise<Record<string, string>> {
  const [item] = await approvalPreview({ tool: `${verb}_calendar_event`, input: JSON.stringify({ eventId: 'e1', ...input }) }, from);
  return JSON.parse(item.text).hookSpecificOutput.updatedInput;
}

describe('the prompt for an answer to a repeating invitation', () => {
  const answer = (input: object, plan: Partial<WritePlan> | Error) => shown('respond_to', { response: 'accepted', ...input }, sources(plan));

  it('names the occurrence the plan found, or the one asked for where there is no plan', async () => {
    const planned = await answer({ occurrence: '2027-01-19T01:00:00Z' }, { occurrence: { on: AT, title: 'Review of plans' } });
    assert.equal(planned['1_answer'], 'Review of plans');
    assert.equal(planned['2_when'], `one occurrence, on ${AT}`);
    const unplanned = await answer({ occurrence: '2027-01-19T01:00:00Z' }, new Error('offline'));
    assert.equal(unplanned['1_answer'], 'Review');
    assert.equal(unplanned['2_when'], 'one occurrence, on 2027-01-19T01:00:00Z');
  });

  it('says every occurrence, planned or not', async () => {
    const planned = await answer({ series: true }, { series: { firstStart: { before: AT, after: AT } } });
    assert.equal(planned['2_when'], `every occurrence, the first on ${AT}`);
    const unplanned = await answer({ series: true }, new Error('offline'));
    assert.equal(unplanned['2_when'], 'every occurrence, the first on 2027-01-12T12:00 to 2027-01-12T13:00');
  });

  it('counts the occurrences that keep an answer of their own', async () => {
    const kept = async (keptAnswers?: number) => (await answer({ series: true }, { keptAnswers }))['5_keep_their_answer'];
    assert.equal(await kept(1), '1 occurrence you answered separately');
    assert.equal(await kept(2), '2 occurrences you answered separately');
    assert.equal(await kept(), undefined);
  });

  it('plans nothing for an answer that names no part of the series', async () => {
    let plans = 0;
    await shown('respond_to', { response: 'accepted' }, sources({}, RECEIVED, () => { plans++; }));
    assert.equal(plans, 0);
  });
});

describe('the prompt for a change or a delete', () => {
  it('words why the server does or does not mail for an invitation you received', async () => {
    const words: Array<[SchedulingReason, boolean, string]> = [
      ['answered', true, 'yes by default: you have answered this invitation and its last occurrence has not ended'],
      ['answered-end-unknown', true, 'yes by default: you have answered this invitation, and whether its last occurrence has ended cannot be told'],
      ['occurrence-answered', true, 'yes by default: you have answered an occurrence of this invitation that is neither cancelled nor known to have ended'],
      ['no-occurrence-answered', false, 'no by default: you have answered no occurrence of this invitation that is neither cancelled nor ended'],
      ['occurrence-end-unknown', true, 'yes by default: that occurrence is of an invitation you received, and whether it has ended cannot be told'],
      ['cancelled', false, 'no by default: its organizer has cancelled it'],
      ['no-reply', false, 'no by default: the calendar server sends no reply about it'],
    ];
    for (const [reason, notify, expected] of words) {
      const plan = { notify, outcome: { notify, source: 'default' as const, reason, role: 'received' as const } };
      assert.equal((await shown('delete', { series: true }, sources(plan)))['3_email'], expected);
    }
  });

  it('names the organizer as who it may email only where it is for a part of the series', async () => {
    const mayEmail = async (input: object) => (await shown('delete', input, sources({})))['4_may_email'];
    assert.equal(await mayEmail({ occurrence: AT }), 'Boss <boss@example.com>, the organizer');
    assert.equal(await mayEmail({ series: true }), 'Boss <boss@example.com>, the organizer');
    assert.equal(await mayEmail({}), undefined);
  });

  it('cannot tell who an unplanned delete of one received occurrence emails, though the invitation lists no guest', async () => {
    const unplanned = await shown('delete', { occurrence: AT }, sources(new Error('offline')));
    assert.equal(unplanned['3_email'], 'cannot tell: the server could not plan this write now');
  });

  it('says the later occurrences move only where the series\' start does', async () => {
    const cut = { at: AT, ends: { until: '2027-01-12T12:00:00' }, parts: { exclusions: 0, edited: 0 } };
    const moves = async (after: string, from: object) =>
      (await shown('update', { fromOccurrence: AT }, sources({ series: { firstStart: { before: AT, after }, from: { ...cut, ...from } } })))['3_later_ones_move'];
    assert.equal(await moves(AT, { now: '2027-01-20T12:00:00' }), undefined, 'the occurrence was moved before, and this change moves nothing');
    assert.equal(await moves('2027-01-19T09:00:00', { keeps: { what: ['start'], under: '2027-01-19T09:00:00' } }),
      `the series' start for this occurrence, ${AT}, becomes 2027-01-19T09:00:00, and the later ones move with it`);
    assert.equal(await moves('2027-01-19T09:00:00', { keeps: { what: ['title'], under: '2027-01-19T09:00:00' } }), undefined);
  });

  it('gives the seconds of a start daylight saving skips', async () => {
    const skippedStart = { falls: '2027-10-03T03:00:30', clock: '2027-10-03T02:00:30', zone: 'Australia/Sydney' };
    const { '3_starts': starts } = await shown('update', { occurrence: AT }, sources({ skippedStart, occurrence: { on: AT, title: '' } }));
    assert.equal(starts, '2027-10-03T03:00:30, because daylight saving skips 02:00:30 that day in Australia/Sydney');
  });
});

it('a call whose series is not true or false is refused by that name when its approval is checked', async () => {
  for (const tool of ['update_calendar_event', 'respond_to_calendar_event']) {
    await assert.rejects(assertPreviewMatches(tool, { eventId: 'e1', series: 'maybe' }, { '1_change': 'Review' }, sources({})),
      /^InvalidInputError: series must be true or false/);
  }
});
