import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { extractVEvent, normalizeMasterVEventFirst, removeExceptionVEvents } from './ical-components.js';
import { replaceICalProperty } from './ical-properties.js';
import { removeOrphanedVTimezones } from './ical-vtimezone.js';

describe('removeOrphanedVTimezones', () => {
  it('removes VTIMEZONE with no references', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Rome',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'DTSTART:20260401T100000Z',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = removeOrphanedVTimezones(data);
    assert.ok(!result.includes('VTIMEZONE'));
    assert.ok(!result.includes('Europe/Rome'));
  });

  it('preserves VTIMEZONE with references', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Rome',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'DTSTART;TZID=Europe/Rome:20260401T100000',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = removeOrphanedVTimezones(data);
    assert.ok(result.includes('VTIMEZONE'));
    assert.ok(result.includes('Europe/Rome'));
  });

  it('leaves data unchanged when a bare BEGIN:VTIMEZONE line carries a trailing U+2028 line separator and never gets a closing END:VTIMEZONE', () => {
    // A U+2028 is not a line break, so the marker names a component 'VTIMEZONE\u2028X', not a
    // VTIMEZONE: none is recognised anywhere in this resource, so there is nothing to sweep. Read
    // up to the separator instead, it would open an unclosed VTIMEZONE and be refused.
    const data = [
      'BEGIN:VCALENDAR', 'VERSION:2.0',
      'BEGIN:VTIMEZONE\u2028X',
      'BEGIN:VEVENT', 'UID:sep@fm', 'DTSTART:20260101T000000Z', 'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    assert.equal(removeOrphanedVTimezones(data), data);
  });

  it('leaves data unchanged when a bare BEGIN:VTIMEZONE line carries a lone CR and never gets a closing END:VTIMEZONE', () => {
    // As the U+2028 case above, with a bare CR (no following LF) inside one physical line: the
    // marker names 'VTIMEZONE\rX', not a VTIMEZONE.
    const data = [
      'BEGIN:VCALENDAR', 'VERSION:2.0',
      'BEGIN:VTIMEZONE\rX',
      'BEGIN:VEVENT', 'UID:cr2@fm', 'DTSTART:20260101T000000Z', 'END:VEVENT',
      'END:VCALENDAR',
    ].join('\r\n');
    assert.equal(removeOrphanedVTimezones(data), data);
  });
});

describe('removeExceptionVEvents', () => {
  it('removes only orphaned exception VEVENTs', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:rec@fm',
      'DTSTART:20260401T100000Z',
      'RRULE:FREQ=WEEKLY',
      'SUMMARY:Master',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:rec@fm',
      'RECURRENCE-ID:20260408T100000Z',
      'SUMMARY:Exception 1',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:rec@fm',
      'RECURRENCE-ID:20260415T100000Z',
      'SUMMARY:Exception 2',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const orphaned = [new Date('2026-04-08T10:00:00Z')];
    const result = removeExceptionVEvents(data, orphaned);
    assert.ok(result.includes('SUMMARY:Master'));
    assert.ok(!result.includes('Exception 1'));
    assert.ok(result.includes('Exception 2'));
  });

  it('reads a RECURRENCE-ID written last in its block, with trailing whitespace', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT', 'UID:rec@fm', 'DTSTART:20260401T100000Z', 'RRULE:FREQ=WEEKLY', 'SUMMARY:Master', 'END:VEVENT',
      'BEGIN:VEVENT', 'UID:rec@fm', 'SUMMARY:Exception 1', 'RECURRENCE-ID:20260408T100000Z ', 'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    const result = removeExceptionVEvents(data, [new Date('2026-04-08T10:00:00Z')]);
    assert.ok(result.includes('SUMMARY:Master'));
    assert.ok(!result.includes('Exception 1'));
  });

  it('never touches master VEVENT', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:rec@fm',
      'SUMMARY:Master',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = removeExceptionVEvents(data, [new Date()]);
    assert.ok(result.includes('SUMMARY:Master'));
  });

  it('removes an exception that comes before the master in a wrapped payload', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:rec@fm',
      'RECURRENCE-ID:20260408T100000Z',
      'SUMMARY:Exception 1',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:rec@fm',
      'RRULE:FREQ=WEEKLY',
      'SUMMARY:Master',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const result = removeExceptionVEvents(data, [new Date('2026-04-08T10:00:00Z')]);
    assert.equal(result, [
      'BEGIN:VCALENDAR',
      'BEGIN:VEVENT',
      'UID:rec@fm',
      'RRULE:FREQ=WEEKLY',
      'SUMMARY:Master',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n'));
  });
});

describe('VEVENT extraction consistency', () => {
  it('extractVEvent and replaceICalProperty agree on VEVENT boundaries', () => {
    const multiVevent = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Rome',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:master@fm',
      'SUMMARY:Master',
      'END:VEVENT',
      'BEGIN:VEVENT',
      'UID:master@fm',
      'RECURRENCE-ID:20260408T100000Z',
      'SUMMARY:Exception',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');

    const extracted = extractVEvent(multiVevent)!;
    assert.ok(extracted.includes('SUMMARY:Master'));
    assert.ok(!extracted.includes('SUMMARY:Exception'));

    // replaceICalProperty should operate on the same first VEVENT
    const patched = replaceICalProperty(multiVevent, 'SUMMARY', 'SUMMARY:Updated');
    assert.ok(patched.includes('SUMMARY:Updated'));
    assert.ok(patched.includes('SUMMARY:Exception')); // Second VEVENT untouched
  });
});

describe('normalizeMasterVEventFirst', () => {
  const exception = 'BEGIN:VEVENT\nUID:u1\nRECURRENCE-ID:20260327T093000Z\nDTSTART:20260327T110000Z\nSUMMARY:Moved instance\nEND:VEVENT';
  const master = 'BEGIN:VEVENT\nUID:u1\nDTSTART:20260320T093000Z\nRRULE:FREQ=WEEKLY\nSUMMARY:Weekly\nEND:VEVENT';

  it('moves the master VEVENT ahead of an exception-first ordering', () => {
    const data = `BEGIN:VCALENDAR\n${exception}\n${master}\nEND:VCALENDAR`;
    const out = normalizeMasterVEventFirst(data);
    const firstVevent = out.match(/BEGIN:VEVENT[\s\S]*?END:VEVENT/)?.[0] || '';
    assert.ok(/^RRULE/m.test(firstVevent), 'master (RRULE, no RECURRENCE-ID) should now be first');
    assert.ok(out.includes('Moved instance'), 'exception must be preserved');
  });

  it('leaves master-first payloads untouched', () => {
    const data = `BEGIN:VCALENDAR\n${master}\n${exception}\nEND:VCALENDAR`;
    assert.equal(normalizeMasterVEventFirst(data), data);
  });

  it('leaves single-VEVENT payloads untouched', () => {
    const data = `BEGIN:VCALENDAR\n${master}\nEND:VCALENDAR`;
    assert.equal(normalizeMasterVEventFirst(data), data);
  });
});

describe('removeOrphanedVTimezones quoted/folded references', () => {
  it('keeps a VTIMEZONE referenced via a quoted TZID parameter', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Custom/Zone',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART;TZID="Custom/Zone":20260320T093000',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    const out = removeOrphanedVTimezones(data);
    assert.ok(out.includes('BEGIN:VTIMEZONE'), 'referenced VTIMEZONE must not be removed');
  });

  it('keeps a VTIMEZONE whose reference is split across a folded line', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:America/Argentina/ComodRivadavia',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART;TZID=America/Argentina/Comod',
      ' Rivadavia:20260320T093000',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    const out = removeOrphanedVTimezones(data);
    assert.ok(out.includes('BEGIN:VTIMEZONE'), 'folded reference must still count');
  });

  it('still removes a genuinely orphaned VTIMEZONE', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Unused/Zone',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART:20260320T093000Z',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    const out = removeOrphanedVTimezones(data);
    assert.ok(!out.includes('BEGIN:VTIMEZONE'));
  });
});

// ---- a `;TZID=` that is not a TZID PARAMETER is not a reference (#187) ----
//
// The orphan scan used to ask whether the literal text `;TZID=<name>` appeared anywhere outside
// the VTIMEZONE blocks. iCalendar has one parser for this - `extractTzidParam`, which knows
// where a property's parameters stop and its value starts, and which quoted spans are opaque -
// and the substring test disagreed with it in both directions a payload can exploit. Calendar
// content is attacker-authored (anyone who can send an invitation writes a DESCRIPTION), so the
// disagreement is reachable by anyone who wants a block kept that nothing refers to.
describe('removeOrphanedVTimezones counts only real TZID parameters', () => {
  function icalWith(eventLines: string[]): string {
    return [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Paris',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:u1',
      ...eventLines,
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
  }

  it('drops a block named only inside another parameter\'s quoted value', () => {
    const out = removeOrphanedVTimezones(icalWith([
      'DTSTART;X-FOO=";TZID=Europe/Paris":20260320T093000Z',
    ]));
    assert.ok(!out.includes('BEGIN:VTIMEZONE'), 'a quoted parameter value is not a TZID parameter');
  });

  it('drops a block named only inside a property value', () => {
    const out = removeOrphanedVTimezones(icalWith([
      'DTSTART:20260320T093000Z',
      'DESCRIPTION:Rendezvous set with DTSTART;TZID=Europe/Paris by the other client',
    ]));
    assert.ok(!out.includes('BEGIN:VTIMEZONE'), 'text inside a property value is not a TZID parameter');
  });

  it('keeps a block a real quoted TZID parameter refers to', () => {
    const out = removeOrphanedVTimezones(icalWith([
      'DTSTART;TZID="Europe/Paris":20260320T093000',
    ]));
    assert.ok(out.includes('BEGIN:VTIMEZONE'), 'a quoted TZID parameter is a reference');
    assert.ok(out.includes('TZID:Europe/Paris'));
  });

  it('keeps a block referenced from a property other than DTSTART/DTEND', () => {
    const out = removeOrphanedVTimezones(icalWith([
      'DTSTART:20260320T093000Z',
      'RECURRENCE-ID;TZID=Europe/Paris:20260320T093000',
    ]));
    assert.ok(out.includes('BEGIN:VTIMEZONE'));
  });

  // ONLY A SURROUNDING PAIR IS A WRAPPER. A quote inside the name is part of the name, so
  // stripping every quote instead of the two at the ends would make a reference stop matching
  // the block it names and silently delete a referenced VTIMEZONE. The name is malformed -
  // RFC 5545 §3.1 admits no DQUOTE inside a param-value - which is exactly why it is here:
  // the payload is attacker-authored and the comparison has to stay an exact one either way.
  it('treats a quote inside the zone name as part of the name, not as a wrapper', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Zo"ne"X',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART;TZID=Zo"ne"X:20260320T093000',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    assert.ok(removeOrphanedVTimezones(data).includes('BEGIN:VTIMEZONE'));
  });

  // A block this scan cannot name is left alone rather than deleted. It has no TZID to compare,
  // so "no reference found" says nothing about it, and the fail-safe direction for a write path
  // is to keep what it does not understand.
  it('keeps a VTIMEZONE that carries no TZID at all', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'X-LIC-LOCATION:Somewhere',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART:20260320T093000Z',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    assert.ok(removeOrphanedVTimezones(data).includes('BEGIN:VTIMEZONE'));
  });

  // A block's OWN lines can carry a ;TZID= parameter too (an X- property inside a STANDARD/
  // DAYLIGHT sub-component, say) — that must never count as a reference to the block itself, or
  // every VTIMEZONE would look self-referencing and none would ever be swept as orphaned.
  it('does not let a VTIMEZONE\'s own internal ;TZID= parameter count as a reference to itself', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Paris',
      'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0100', 'TZOFFSETTO:+0100',
      'X-SELF;TZID=Europe/Paris:1',
      'END:STANDARD',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART:20260320T093000Z',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    assert.ok(!removeOrphanedVTimezones(data).includes('BEGIN:VTIMEZONE'), 'a block\'s own line must not keep it alive');
  });

  // The exactness the substring test did not have in the other direction either: `Europe/Pari`
  // is a prefix of the block's TZID, and `;TZID=Europe/Paris` contains `;TZID=Europe/Pari`, so
  // a block for the SHORTER name was kept by a reference that names the longer one.
  it('does not let a longer zone name keep a block named by its prefix', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Pari',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART;TZID=Europe/Paris:20260320T093000',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    assert.ok(!removeOrphanedVTimezones(data).includes('BEGIN:VTIMEZONE'));
  });

  it('keeps a block whose stored TZID value carries a trailing space, matched against a reference naming the trimmed zone', () => {
    const data = [
      'BEGIN:VCALENDAR',
      'BEGIN:VTIMEZONE',
      'TZID:Europe/Paris ',
      'END:VTIMEZONE',
      'BEGIN:VEVENT',
      'UID:u1',
      'DTSTART;TZID=Europe/Paris:20260320T093000',
      'END:VEVENT',
      'END:VCALENDAR',
    ].join('\n');
    assert.ok(removeOrphanedVTimezones(data).includes('BEGIN:VTIMEZONE'));
  });
});
