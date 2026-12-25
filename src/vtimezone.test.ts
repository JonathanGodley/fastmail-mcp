import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  MAX_VTIMEZONE_SPAN_DAYS, abbreviationFormatterCacheSize, bisectTransition, findTransitions, generateVTimezone, yearlyZoneRule,
  type YearlyChange, type ZoneRule,
} from './vtimezone.js';
import { InvalidInputError, resolveCalendarInstantMs, utcMsFromComponents, zoneOffsetMsAt } from './coerce.js';

function utc(iso: string): number {
  return Date.parse(iso);
}

function expectedUtcStamp(ms: number): string {
  const d = new Date(ms);
  const pad = (n: number, w = 2) => String(n).padStart(w, '0');
  return `${pad(d.getUTCFullYear(), 4)}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}` +
    `T${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}${pad(d.getUTCSeconds())}Z`;
}

/** Unfold RFC 5545 continuation lines back into one logical line each. */
function unfold(block: string): string[] {
  return block.split('\r\n').reduce<string[]>((lines, raw) => {
    if (raw.startsWith(' ') && lines.length > 0) lines[lines.length - 1] += raw.slice(1);
    else lines.push(raw);
    return lines;
  }, []);
}

interface ParsedObservance {
  kind: string;
  dtstart: string;
  from: string;
  to: string;
  name: string;
}

/** Every STANDARD/DAYLIGHT sub-component in a generated block, in order. */
function observances(block: string): ParsedObservance[] {
  const result: ParsedObservance[] = [];
  let current: Partial<ParsedObservance> | null = null;
  for (const line of unfold(block)) {
    if (line === 'BEGIN:STANDARD' || line === 'BEGIN:DAYLIGHT') {
      current = { kind: line.slice('BEGIN:'.length) };
    } else if (current) {
      if (line.startsWith('DTSTART:')) current.dtstart = line.slice('DTSTART:'.length);
      else if (line.startsWith('TZOFFSETFROM:')) current.from = line.slice('TZOFFSETFROM:'.length);
      else if (line.startsWith('TZOFFSETTO:')) current.to = line.slice('TZOFFSETTO:'.length);
      else if (line.startsWith('TZNAME:')) current.name = line.slice('TZNAME:'.length);
      else if (line === 'END:STANDARD' || line === 'END:DAYLIGHT') {
        result.push(current as ParsedObservance);
        current = null;
      }
    }
  }
  return result;
}

describe('generateVTimezone', () => {
  it('holds one abbreviation formatter per zone, not one per spelling of it', () => {
    const variants = ['America/Argentina/Jujuy', 'america/argentina/jujuy', 'AMERICA/ARGENTINA/JUJUY', 'America/ARGENTINA/jujuy'];
    const t = Date.UTC(2026, 0, 1);
    const before = abbreviationFormatterCacheSize();
    generateVTimezone(variants[0], t, t + 3600000);
    assert.equal(abbreviationFormatterCacheSize(), before + 1, 'the first spelling was not cached');
    for (const zone of variants) generateVTimezone(zone, t, t + 3600000);
    assert.equal(abbreviationFormatterCacheSize(), before + 1, 'a case variant of a cached zone added a formatter');
  });

  it('wraps a TZID matching the zone passed in, BEGIN to END', () => {
    const block = generateVTimezone('Asia/Hong_Kong', utc('2026-06-01T00:00:00+08:00'), utc('2026-06-02T00:00:00+08:00'));
    const lines = unfold(block);
    assert.equal(lines[0], 'BEGIN:VTIMEZONE');
    assert.equal(lines[1], 'TZID:Asia/Hong_Kong');
    assert.equal(lines[lines.length - 1], 'END:VTIMEZONE');
  });

  // The definitions that list their changes are tested on New York around 2007, when its dates
  // changed: before the first change under the new dates, no yearly rule covers a span there.
  it('emits the DAYLIGHT onset for America/New_York crossing the March 2007 transition', () => {
    const block = generateVTimezone('America/New_York', utc('2007-03-01T00:00:00-05:00'), utc('2007-04-01T00:00:00-04:00'));
    const daylight = observances(block).find(o => o.kind === 'DAYLIGHT' && o.dtstart === '20070311T020000');
    assert.ok(daylight, block);
    assert.equal(daylight!.from, '-0500');
    assert.equal(daylight!.to, '-0400');
  });

  it('detects a transition even when the span itself is under a day — an overnight event straddling the March transition', () => {
    // A sub-day span, unlike the month-wide spans the other transition tests use: the day loop
    // never samples inside it, so this pins the tail check that catches the transition anyway.
    const block = generateVTimezone(
      'America/New_York',
      utc('2007-03-10T23:00:00-05:00'),
      utc('2007-03-11T05:00:00-04:00'),
    );
    const obs = observances(block);
    assert.equal(obs.length, 2, block);
    assert.ok(obs.some(o => o.kind === 'STANDARD' && o.to === '-0500'), block);
    assert.ok(obs.some(o => o.kind === 'DAYLIGHT' && o.dtstart === '20070311T020000' && o.to === '-0400'), block);
  });

  it('emits the STANDARD onset for America/New_York crossing the October 2006 fall-back', () => {
    const block = generateVTimezone('America/New_York', utc('2006-10-20T00:00:00-04:00'), utc('2007-03-20T00:00:00-04:00'));
    const standard = observances(block).find(o => o.kind === 'STANDARD' && o.dtstart === '20061029T020000');
    assert.ok(standard, block);
    assert.equal(standard!.from, '-0400');
    assert.equal(standard!.to, '-0500');
  });

  it('emits a single STANDARD +0800 observance for Asia/Hong_Kong, which has had no DST since 1979', () => {
    const block = generateVTimezone('Asia/Hong_Kong', utc('2026-06-01T00:00:00+08:00'), utc('2026-06-02T00:00:00+08:00'));
    const obs = observances(block);
    assert.equal(obs.length, 1);
    assert.equal(obs[0].kind, 'STANDARD');
    assert.equal(obs[0].from, '+0800');
    assert.equal(obs[0].to, '+0800');
  });

  it('adds no extra observance for a sub-day span with no transition — the day-loop never runs, only the tail check does', () => {
    // Unlike the exact-24h Hong Kong span above (whose single day-loop iteration lands exactly
    // on toMs, so the tail check's own guard skips it), every offset comparison in this 3-hour
    // span happens in the tail check, and a zone with no DST guarantees the two it compares are
    // equal.
    const block = generateVTimezone('Asia/Hong_Kong', utc('2026-06-01T00:00:00+08:00'), utc('2026-06-01T03:00:00+08:00'));
    assert.equal(observances(block).length, 1, block);
  });

  it('finds no transitions and emits no bogus observance for a span entirely after Sydney\'s October change (#166)', () => {
    // Both ends of this span are already past the spring-forward: findTransitions itself must
    // report none, not just generateVTimezone folding a spurious one away downstream.
    const from = utc('2026-10-03T17:00:00Z');
    const to = utc('2026-10-05T17:00:00Z');
    assert.equal(findTransitions('Australia/Sydney', from, to).length, 0);
    const block = generateVTimezone('America/New_York', utc('2007-02-01T17:00:00Z'), utc('2007-02-03T17:00:00Z'));
    assert.equal(observances(block).length, 1, block);
  });

  it('formats a half-hour offset as +0530 for Asia/Kolkata, a fixed-offset zone', () => {
    const block = generateVTimezone('Asia/Kolkata', utc('2026-06-01T00:00:00+05:30'), utc('2026-06-02T00:00:00+05:30'));
    const obs = observances(block);
    assert.equal(obs.length, 1);
    assert.equal(obs[0].from, '+0530');
    assert.equal(obs[0].to, '+0530');
  });

  it('emits the STANDARD onset for Europe/London crossing the October clock change, offset +0000/+0100', () => {
    const block = generateVTimezone('Europe/London', utc('2026-10-01T00:00:00+01:00'), utc('2026-11-01T00:00:00+00:00'));
    const standard = observances(block).find(o => o.kind === 'STANDARD' && o.dtstart === '19961027T020000');
    assert.ok(standard, block);
    assert.equal(standard!.from, '+0100');
    assert.equal(standard!.to, '+0000');
  });

  it('yields both parts of a yearly rule for a span that crosses no transition', () => {
    const block = generateVTimezone('Australia/Sydney', utc('2026-11-01T00:00:00+11:00'), utc('2026-11-02T00:00:00+11:00'));
    assert.deepEqual(observances(block).map(o => o.kind), ['STANDARD', 'DAYLIGHT']);
  });

  it('sets TZUNTIL to the span end, in UTC', () => {
    const spanEndMs = utc('2026-11-02T00:00:00+11:00');
    const block = generateVTimezone('Australia/Sydney', utc('2026-11-01T00:00:00+11:00'), spanEndMs);
    assert.ok(block.includes(`TZUNTIL:${expectedUtcStamp(spanEndMs)}`), block);
  });

  it('names every observance (present), without pinning ICU\'s own spelling of it', () => {
    const block = generateVTimezone(
      'Australia/Sydney',
      utc('2026-09-20T00:00:00+10:00'),
      utc('2026-10-20T00:00:00+11:00'),
    );
    for (const obs of observances(block)) {
      assert.ok(obs.name && obs.name.length > 0, block);
    }
  });

  it('folds a long TZID line at 75 octets, per RFC 5545 §3.1 (shared foldICalLine, #166)', () => {
    // No real IANA zone name is remotely this long; the fold itself is `ical-fold.ts`'s own
    // unit-tested responsibility (shared with caldav-client.ts), so this only needs to prove the
    // generator actually wires its output through it, with a continuation line to show for it.
    // `zoneOffsetMsAt` throws on a name ICU cannot resolve, so the fake name is aliased to UTC
    // for the length of the call.
    const zone = 'Fake/' + 'x'.repeat(200);
    const OriginalDateTimeFormat = Intl.DateTimeFormat;
    function AliasingDateTimeFormat(locale?: string | string[], options?: Intl.DateTimeFormatOptions) {
      return new OriginalDateTimeFormat(locale, options?.timeZone === zone ? { ...options, timeZone: 'UTC' } : options);
    }
    Intl.DateTimeFormat = AliasingDateTimeFormat as unknown as typeof Intl.DateTimeFormat;
    let block: string;
    try {
      block = generateVTimezone(zone, utc('2026-06-01T00:00:00Z'), utc('2026-06-01T01:00:00Z'));
    } finally {
      Intl.DateTimeFormat = OriginalDateTimeFormat;
    }
    const lines = block.split('\r\n');
    for (const line of lines) {
      assert.ok(Buffer.byteLength(line, 'utf8') <= 75, line);
    }
    assert.ok(lines.some(l => l.startsWith(' ')), block);
  });

  it('labels a lone observance DAYLIGHT when it is the higher of the two offsets a prior transition set up, even with no transition IN the span', () => {
    // New York went to daylight saving on 6 January 1974, outside this span. Classifying by
    // `to`-offsets alone sees one distinct value here and calls the zone fixed-offset,
    // mislabelling this DAYLIGHT observance STANDARD.
    const block = generateVTimezone('America/New_York', utc('1974-02-01T00:00:00-04:00'), utc('1974-02-02T00:00:00-04:00'));
    const obs = observances(block);
    assert.equal(obs.length, 1, block);
    assert.equal(obs[0].dtstart, '19740106T020000');
    assert.equal(obs[0].kind, 'DAYLIGHT');
    assert.equal(obs[0].to, '-0400');
  });

  it('labels every Pacific/Apia observance STANDARD across its 2011 date-line move, the three-or-more-offsets labelling limit (#166)', () => {
    // See generateVTimezone's own "two known limits" comment for why: this zone crosses FOUR
    // distinct offsets in this window (-1100, -1000, +1400, +1300), so the lowest-offset-reversion
    // check the labelling relies on never fires here. -1000 and +1400 were both real DST periods,
    // so labelling them STANDARD is wrong in the real world — this test pins that wrong label
    // deliberately, as a known limit, and should flip to expect DAYLIGHT on the observances whose
    // TZOFFSETTO is -1000 or +1400 (three of them) if that limit is ever lifted.
    const block = generateVTimezone('Pacific/Apia', utc('2011-03-01T00:00:00Z'), utc('2012-06-01T00:00:00Z'));
    const obs = observances(block);
    assert.ok(obs.length > 0, block);
    assert.ok(obs.every(o => o.kind === 'STANDARD'), block);
  });

  it('keeps Europe/Moscow STANDARD across its 2011 permanent step from +0300 to +0400', () => {
    // Moscow abolished its fall-back after 2011's spring-forward: the offset touches exactly two
    // values, the same shape a real DST cycle has, but never reverts. The lookback window (a
    // year plus a day before the span) stays after 2010's last REAL fall-back (31 Oct 2010), so
    // only the permanent step is in range — nothing here reverts +0400 back to +0300.
    const block = generateVTimezone('Europe/Moscow', utc('2011-12-01T00:00:00Z'), utc('2011-12-02T00:00:00Z'));
    const obs = observances(block);
    assert.equal(obs.length, 1, block);
    assert.equal(obs[0].kind, 'STANDARD', block);
    assert.equal(obs[0].to, '+0400');
  });

  it('keeps Asia/Pyongyang STANDARD across its 2018 permanent step from +0830 to +0900', () => {
    // Pyongyang reversed its 2015 shift to +08:30 in 2018, moving back to +09:00 permanently.
    // The lookback window stays after the 2015 change, so only the 2018 step is in range, and it
    // never reverts either.
    const block = generateVTimezone('Asia/Pyongyang', utc('2018-06-01T00:00:00Z'), utc('2018-06-02T00:00:00Z'));
    const obs = observances(block);
    assert.equal(obs.length, 1, block);
    assert.equal(obs[0].kind, 'STANDARD', block);
    assert.equal(obs[0].to, '+0900');
  });

  it('refuses a span starting in year 1, whose 366-day lookback reaches into year 0', () => {
    // `Date.UTC(1, 0, 15)` is NOT year 1 — JS maps a year in 0..99 to 1900+n, so that call is
    // 1901-01-15. `utcMsFromComponents` (shared with the production constant) defeats the same
    // mapping, giving a genuine year-1 instant whose 366-day lookback reaches into year 0.
    const spanStart = utcMsFromComponents(1, 1, 15, 0, 0, 0); // 0001-01-15
    assert.throws(
      () => generateVTimezone('UTC', spanStart, spanStart + 1000),
      InvalidInputError,
    );
  });

  it('does not refuse an 1850 span, whose lookback stays comfortably after the boundary', () => {
    // Pins that the guard above is a real boundary rather than something that rejects every early
    // date. This is a comfortable case, not an edge one: the actual boundary for a span start is 3
    // January of year 2 (pinned exactly in the test below), far earlier than this 1850 fixture.
    const spanStart = utcMsFromComponents(1850, 1, 15, 0, 0, 0);
    assert.doesNotThrow(() => generateVTimezone('UTC', spanStart, spanStart + 1000));
  });

  it('pins the exact UTC boundary the thrown message states: accepts 0002-01-03T00:00:00Z, refuses one second earlier', () => {
    // MIN_LOOKBACK_START_MS and LOOKBACK_MS are arithmetic, not directly asserted elsewhere; this
    // pins the boundary they produce against the exact instant the thrown message names.
    const accepted = utc('0002-01-03T00:00:00Z');
    assert.doesNotThrow(() => generateVTimezone('UTC', accepted, accepted + 1000));
    const refused = utc('0002-01-02T23:59:59Z');
    assert.throws(
      () => generateVTimezone('UTC', refused, refused + 1000),
      /Cannot write a time zone definition this far back: the event must start on or after 3 January of year 2 \(UTC\)\./,
    );
  });

  it('refuses a span of 101 years (#166)', () => {
    // findTransitions samples once per day and generateVTimezone emits one observance per
    // transition found — both linear in the span itself, which is caller-controlled up to a
    // DTEND in year 9999 (validateAndFormatICalDate's own ceiling). MAX_VTIMEZONE_SPAN_DAYS
    // bounds that before either cost is paid.
    const spanStart = utcMsFromComponents(2000, 1, 1, 0, 0, 0);
    const spanEnd = utcMsFromComponents(2101, 1, 1, 0, 0, 0);
    assert.throws(() => generateVTimezone('Australia/Sydney', spanStart, spanEnd), InvalidInputError);
  });

  it('does not refuse a span of 99 years', () => {
    // Guards against an over-tight constant: a span comfortably inside the limit must still
    // succeed.
    const spanStart = utcMsFromComponents(2000, 1, 1, 0, 0, 0);
    const spanEnd = utcMsFromComponents(2099, 1, 1, 0, 0, 0);
    assert.doesNotThrow(() => generateVTimezone('Australia/Sydney', spanStart, spanEnd));
  });

  it('pins the exact MAX_VTIMEZONE_SPAN_DAYS boundary the thrown message states: 36600 days is accepted, 36601 is refused', () => {
    const DAY_MS = 24 * 60 * 60 * 1000;
    const spanStart = utcMsFromComponents(2000, 1, 1, 0, 0, 0);
    assert.doesNotThrow(() => generateVTimezone('UTC', spanStart, spanStart + 36600 * DAY_MS));
    assert.throws(
      () => generateVTimezone('UTC', spanStart, spanStart + 36600 * DAY_MS + 1000),
      /Event spans 36601 days; a time zone definition can cover at most 36600 days\. Shorten the event\./,
    );
  });

  it('pins the exact year-10000 boundary the thrown message states: accepts 9999-12-31T23:59:59Z, refuses 10000-01-01T00:00:00Z', () => {
    // MAX_VTIMEZONE_SPAN_DAYS bounds the span's LENGTH only; nothing else bounded the span's END
    // instant, so a short span whose end still lands at or after year 10000 would otherwise reach
    // toUtcStamp and print a 5-digit year, which RFC 5545's fixed-4-digit-year DATE-TIME form
    // cannot represent (#166).
    const spanStart = utcMsFromComponents(9999, 12, 30, 0, 0, 0);
    const accepted = utcMsFromComponents(9999, 12, 31, 23, 59, 59);
    assert.doesNotThrow(() => generateVTimezone('UTC', spanStart, accepted));
    const refused = utcMsFromComponents(10000, 1, 1, 0, 0, 0);
    assert.throws(
      () => generateVTimezone('UTC', spanStart, refused),
      /Cannot write a time zone definition this far ahead: the event must end before year 10000 \(UTC\)\./,
    );
  });

  it('gives Sydney\'s STANDARD and DAYLIGHT observances distinct TZNAMEs, each a plausible shape (#166)', () => {
    const block = generateVTimezone(
      'Australia/Sydney',
      utc('2026-09-20T00:00:00+10:00'),
      utc('2026-10-20T00:00:00+11:00'),
    );
    const obs = observances(block);
    assert.equal(obs.length, 2, block);
    for (const o of obs) {
      assert.ok(/^[A-Za-z]+$/.test(o.name) || /^GMT[+-]\d+(:\d{2})?$/.test(o.name), `unexpected TZNAME shape: ${o.name}`);
    }
    assert.notEqual(obs[0].name, obs[1].name, block);
  });

  it('pins the initial observance\'s DTSTART for a New York span entirely after the October 2006 fallback', () => {
    // A span with no transition of its own still has to find the RIGHT prior onset by scanning
    // backwards — this pins that onset to the exact date/offsets rather than just its count.
    const block = generateVTimezone('America/New_York', utc('2006-11-10T00:00:00-05:00'), utc('2007-03-20T00:00:00-04:00'));
    const obs = observances(block);
    assert.equal(obs.length, 2, block);
    assert.equal(obs[0].dtstart, '20061029T020000', block);
    assert.equal(obs[0].from, '-0400');
    assert.equal(obs[0].to, '-0500');
  });

  it('finds both transitions in a five-month span crossing New York\'s October 2006 and March 2007 changes', () => {
    const block = generateVTimezone('America/New_York', utc('2006-10-20T00:00:00-04:00'), utc('2007-03-20T00:00:00-04:00'));
    // In force at the start, October fallback, March springforward.
    assert.deepEqual(observances(block).map(o => [o.kind, o.dtstart, o.from, o.to]), [
      ['DAYLIGHT', '20060402T020000', '-0500', '-0400'],
      ['STANDARD', '20061029T020000', '-0400', '-0500'],
      ['DAYLIGHT', '20070311T020000', '-0500', '-0400'],
    ]);
  });

  it('formats Africa/Monrovia\'s pre-1972 -00:44:30 offset with seconds, per the utc-offset ABNF', () => {
    // Liberia ran 44 minutes 30 seconds behind UTC until 1972 — one of the few IANA zones whose
    // historical offset is not a whole minute.
    const block = generateVTimezone('Africa/Monrovia', utc('1970-06-01T00:00:00Z'), utc('1970-06-02T00:00:00Z'));
    const obs = observances(block);
    assert.equal(obs.length, 1, block);
    assert.equal(obs[0].to, '-004430', block);
  });
});

describe('findTransitions', () => {
  it('returns the right transition for a fractional toMs, because findTransitions floors it before bisectTransition\'s precondition check (#166)', () => {
    // Sydney's 2026 spring-forward instant is 2026-10-03T16:00:00Z (+10:00 -> +11:00); toMs here
    // is half a second past it. This pins that findTransitions' whole-second floor on toMs keeps
    // bisectTransition's own whole-second precondition satisfied end to end, rather than letting a
    // fractional bound reach it and be rejected.
    const fromMs = Date.parse('2026-10-03T12:00:00Z');
    const toMs = Date.parse('2026-10-03T16:00:00Z') + 500;
    const transitions = findTransitions('Australia/Sydney', fromMs, toMs);
    assert.equal(transitions.length, 1, JSON.stringify(transitions));
    assert.equal(transitions[0].utcMs, Date.parse('2026-10-03T16:00:00Z'));
    assert.equal(transitions[0].fromOffsetMs, 10 * 3600 * 1000);
    assert.equal(transitions[0].toOffsetMs, 11 * 3600 * 1000);
  });
});

describe('bisectTransition', () => {
  // findTransitions always floors before calling in, so nothing exercises this check through that
  // path. Pinned directly here instead. Bounds sit an hour either side of Sydney's real 2026
  // spring-forward transition rather than tight against it (unlike the findTransitions test above):
  // with the check removed, bounds tight against a transition bisect forever once the gap narrows
  // to a fractional (1, 2) seconds, while these wider bounds return without hanging
  // — keep them wide if these tests are ever changed, or a red run here hangs instead of failing.
  const wholeSecondMs = Date.parse('2026-10-03T16:00:00Z');
  const lowOffsetMs = 10 * 3600 * 1000;

  it('refuses a fractional low bound', () => {
    assert.throws(
      () => bisectTransition('Australia/Sydney', wholeSecondMs - 3600000 + 0.7, wholeSecondMs + 3600000, lowOffsetMs),
      /Timezone transition bisection requires whole-second bounds\./,
    );
  });

  it('refuses a fractional high bound', () => {
    assert.throws(
      () => bisectTransition('Australia/Sydney', wholeSecondMs - 3600000, wholeSecondMs + 3600000 + 0.7, lowOffsetMs),
      /Timezone transition bisection requires whole-second bounds\./,
    );
  });
});

describe('yearlyZoneRule', () => {
  const DAY_MS = 24 * 60 * 60 * 1000;
  const HOUR_MS = 60 * 60 * 1000;

  /**
   * The offset a rule gives at each instant, worked out here from the rule alone: every date a
   * change can fall on is tried, so nothing is shared with the arithmetic under test.
   */
  function offsetsByRule(rule: ZoneRule, fromMs: number, toMs: number): { onsets: number[]; at: (ms: number) => number } {
    if (rule.changes === undefined) return { onsets: [], at: () => rule.offsetMs };
    const all: Array<{ ms: number; before: number; after: number }> = [];
    for (let year = new Date(fromMs).getUTCFullYear() - 2; year <= new Date(toMs).getUTCFullYear() + 1; year++) {
      for (const change of rule.changes) {
        const days = [0, 1, 2, 3, 4, 5, 6].map(n => new Date(Date.UTC(year, change.month - 1, change.firstDay + n)))
          .filter(d => d.getUTCDay() === change.weekday);
        assert.equal(days.length, 1);
        assert.equal(days[0].getUTCMonth(), change.month - 1);
        all.push({ ms: days[0].getTime() + change.wallSecond * 1000 - change.fromOffsetMs, before: change.fromOffsetMs, after: change.toOffsetMs });
      }
    }
    all.sort((a, b) => a.ms - b.ms);
    all.slice(1).forEach((change, i) => assert.equal(change.before, all[i].after));
    let next = 0;
    return {
      onsets: all.map(change => change.ms).filter(ms => ms > fromMs && ms <= toMs),
      // Asked in ascending order only.
      at: ms => {
        while (next < all.length && all[next].ms <= ms) next++;
        return all[next - 1].after;
      },
    };
  }

  /** The first instant at which the rule and the runtime disagree. */
  function firstDisagreement(zone: string, rule: ZoneRule, fromMs: number, toMs: number): string | undefined {
    const { onsets, at } = offsetsByRule(rule, fromMs, toMs);
    const samples = [fromMs, toMs];
    for (let ms = fromMs; ms < toMs; ms += 7 * DAY_MS) samples.push(ms);
    for (const ms of onsets) samples.push(ms - 1000, ms);
    const wrong = samples.sort((a, b) => a - b).find(ms => at(ms) !== zoneOffsetMsAt(ms, zone));
    return wrong === undefined ? undefined : new Date(wrong).toISOString();
  }

  const FROM = utc('2027-01-01T00:00:00Z');
  const CENTURY_ON = FROM + MAX_VTIMEZONE_SPAN_DAYS * DAY_MS;
  const change = (month: number, weekday: number, firstDay: number, hour: number, from: number, to: number) =>
    ({ month, weekday, firstDay, wallSecond: hour * 3600, fromOffsetMs: from * HOUR_MS, toOffsetMs: to * HOUR_MS });

  for (const [zone, ...changes] of [
    ['Australia/Sydney', change(4, 0, 1, 3, 11, 10), change(10, 0, 1, 2, 10, 11)],
    ['America/New_York', change(3, 0, 8, 2, -5, -4), change(11, 0, 1, 2, -4, -5)],
    ['Europe/London', change(3, 0, 25, 1, 0, 1), change(10, 0, 25, 2, 1, 0)],
  ] as Array<[string, YearlyChange, YearlyChange]>) {
    it(`reads the same rule for ${zone} from an hour as from a century`, () => {
      assert.equal(firstDisagreement(zone, { changes }, FROM, CENTURY_ON), undefined, 'the runtime follows another rule');
      assert.deepEqual(yearlyZoneRule(zone, FROM, FROM + HOUR_MS), { changes });
      assert.deepEqual(yearlyZoneRule(zone, FROM, CENTURY_ON), { changes });
    });
  }

  it('reads one offset for a zone that never changes', () => {
    assert.deepEqual(yearlyZoneRule('Asia/Hong_Kong', FROM, CENTURY_ON), { offsetMs: 8 * HOUR_MS });
  });

  it('finds the rule of a span that ends before the rule changes, and none for one that crosses the change', () => {
    // The United States moved from April and October to March and November in 2007.
    const NEW_YORK = 'America/New_York';
    const old: ZoneRule = { changes: [change(4, 0, 1, 2, -5, -4), change(10, 0, 25, 2, -4, -5)] };
    const [start, lastDay] = [utc('2000-01-01T00:00:00Z'), utc('2006-12-31T00:00:00Z')];
    assert.equal(firstDisagreement(NEW_YORK, old, start, lastDay), undefined, 'the runtime follows another rule');
    assert.deepEqual(yearlyZoneRule(NEW_YORK, start, lastDay), old);
    assert.equal(yearlyZoneRule(NEW_YORK, start, utc('2007-03-11T07:00:00Z')), null);
    assert.deepEqual(yearlyZoneRule(NEW_YORK, start, utc('2007-03-11T06:59:59Z')), old);
  });

  it('takes the last week of the month where a short span leaves the seven days open', () => {
    // On the 30th and the 29th of October, before the rule changed in 2007.
    const rule = yearlyZoneRule('America/New_York', utc('2005-01-01T00:00:00Z'), utc('2006-12-31T00:00:00Z'));
    assert.deepEqual(rule, { changes: [change(4, 0, 1, 2, -5, -4), change(10, 0, 25, 2, -4, -5)] });
  });

  it('finds none where the changes only look alike: another month, no way back, or another offset', () => {
    const dates = (zone: string, from: string, to: string) =>
      findTransitions(zone, utc(from), utc(to)).map(x => new Date(x.utcMs + x.fromOffsetMs).toISOString().slice(0, 10));
    // Sydney's daylight saving began on 27 August for the 2000 Olympics.
    const olympics = ['1999-01-01T00:00:00Z', '2001-01-01T00:00:00Z'] as const;
    assert.deepEqual(dates('Australia/Sydney', ...olympics), ['1999-03-28', '1999-10-31', '2000-03-26', '2000-08-27']);
    assert.equal(yearlyZoneRule('Australia/Sydney', utc(olympics[0]), utc(olympics[1])), null);
    // Apia moved across the date line in the middle of its daylight saving, from -10 to +14 and then +13.
    const dateLine = ['2011-10-01T00:00:00Z', '2012-05-01T00:00:00Z'] as const;
    assert.equal(dates('Pacific/Apia', ...dateLine).length, 2);
    assert.equal(yearlyZoneRule('Pacific/Apia', utc(dateLine[0]), utc(dateLine[1])), null);
    // Inuvik changed on its usual day in April 1979, but by two hours and for good.
    const twoHours = ['1977-01-01T00:00:00Z', '1979-06-01T00:00:00Z'] as const;
    assert.deepEqual(dates('America/Inuvik', ...twoHours), ['1977-04-24', '1977-10-30', '1978-04-30', '1978-10-29', '1979-04-29']);
    assert.equal(yearlyZoneRule('America/Inuvik', utc(twoHours[0]), utc(twoHours[1])), null);
  });

  it('finds none for a change made once, or one that moves with the lunar year', () => {
    assert.equal(findTransitions('Europe/Moscow', utc('2014-06-01T00:00:00Z'), utc('2015-06-01T00:00:00Z')).length, 1);
    assert.equal(yearlyZoneRule('Europe/Moscow', utc('2014-06-01T00:00:00Z'), utc('2015-06-01T00:00:00Z')), null);
    // Past years, which a later release of the zone data does not rewrite.
    const [start, end] = [utc('2013-01-01T00:00:00Z'), utc('2018-01-01T00:00:00Z')];
    assert.ok(findTransitions('Africa/Casablanca', start, end).length > 10);
    assert.equal(yearlyZoneRule('Africa/Casablanca', start, end), null);
  });

  it('reads a rule at the end of the year 9999', () => {
    const start = utc('9999-12-30T00:00:00Z');
    const rule = yearlyZoneRule('Australia/Sydney', start, start + DAY_MS);
    assert.deepEqual(rule, { changes: [change(4, 0, 1, 3, 11, 10), change(10, 0, 1, 2, 10, 11)] });
  });
});

describe('the definition written for a zone with a rule', () => {
  const DAY_MS = 24 * 60 * 60 * 1000;
  const WEEKDAYS = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'];
  // A weekly hour from 9:00 on Monday 11 January 2027 in the zone, as the web app's were made.
  const nine = (zone: string) => resolveCalendarInstantMs('2027-01-11T09:00:00', zone);
  const century = (start: number) => start + MAX_VTIMEZONE_SPAN_DAYS * DAY_MS;
  const forever = (zone: string, start = nine(zone)) => generateVTimezone(zone, start, century(start), '\r\n', true);

  const offsetMs = (text: string) => {
    const [, sign, h, m, s] = /^([+-])(\d\d)(\d\d)(\d\d)?$/.exec(text)!;
    return (sign === '-' ? -1 : 1) * (Number(h) * 3600 + Number(m) * 60 + Number(s ?? 0)) * 1000;
  };
  const clockMs = (text: string) => utc(text.replace(/^(....)(..)(..T..)(..)(..)$/, '$1-$2-$3:$4:$5Z'));

  /**
   * What a definition says, read from its text alone: every change up to `toMs`, each date its
   * rule allows found by trying every day of the month.
   */
  function changesWritten(definition: string, toMs: number): Array<{ ms: number; from: number; to: number }> {
    const changes: Array<{ ms: number; from: number; to: number }> = [];
    for (const [, body] of unfold(definition).join('\n').matchAll(/BEGIN:(?:STANDARD|DAYLIGHT)\n([^]*?)\nEND:/g)) {
      const of = (name: string) => new RegExp(`^${name}:(.*)$`, 'm').exec(body)?.[1];
      const [start, from, to] = [clockMs(of('DTSTART')!), offsetMs(of('TZOFFSETFROM')!), offsetMs(of('TZOFFSETTO')!)];
      changes.push({ ms: start - from, from, to });
      const rule = of('RRULE');
      if (!rule) continue;
      const parts = Object.fromEntries(rule.split(';').map(part => part.split('=')));
      const { FREQ, BYMONTH, BYDAY, BYMONTHDAY, ...other } = parts;
      assert.deepEqual([FREQ, other], ['YEARLY', {}]);
      const [, nth, weekday] = /^(-?\d)?(..)$/.exec(BYDAY)!;
      assert.notEqual(nth === undefined, BYMONTHDAY === undefined, rule);
      for (let year = new Date(start).getUTCFullYear(); year <= new Date(toMs).getUTCFullYear() + 1; year++) {
        const length = new Date(Date.UTC(year, Number(BYMONTH), 0)).getUTCDate();
        const days = Array.from({ length }, (_, i) => i + 1)
          .filter(d => WEEKDAYS[new Date(Date.UTC(year, Number(BYMONTH) - 1, d)).getUTCDay()] === weekday);
        const day = nth ? days.at(Number(nth) < 0 ? Number(nth) : Number(nth) - 1)! : days.find(d => BYMONTHDAY.split(',').includes(String(d)))!;
        const ms = Date.UTC(year, Number(BYMONTH) - 1, day) + start % DAY_MS;
        // RFC 5545 counts DTSTART as the first; a rule that misses it would add a change.
        if (year === new Date(start).getUTCFullYear()) assert.equal(ms, start, rule);
        else changes.push({ ms: ms - from, from, to });
      }
    }
    return changes.sort((a, b) => a.ms - b.ms);
  }

  /** The first instant, from the definition's first change to `toMs`, where it and the runtime disagree. */
  function firstWrong(zone: string, definition: string, toMs: number): string | undefined {
    const changes = changesWritten(definition, toMs);
    const samples: number[] = [];
    for (let ms = changes[0].ms; ms < toMs; ms += 7 * DAY_MS) samples.push(ms);
    for (const { ms } of changes) samples.push(ms - 1000, ms);
    let next = 0;
    const wrong = samples.filter(ms => ms >= changes[0].ms && ms <= toMs).sort((a, b) => a - b).find(ms => {
      while (next < changes.length && changes[next].ms <= ms) next++;
      return changes[next - 1].to !== zoneOffsetMsAt(ms, zone);
    });
    return wrong === undefined ? undefined : new Date(wrong).toISOString();
  }

  // Each definition is written for one year and then held against the runtime for a century, as a
  // century's scan takes a quarter of a second a zone. Where it does not last, the one written for
  // the century must.
  it('gives the runtime\'s own offsets from its first date to the end of a century, in every zone', t => {
    const counts = { fixed: 0, yearly: 0 };
    const lists: string[] = [];
    for (const zone of Intl.supportedValuesOf('timeZone')) {
      const start = nine(zone);
      const end = century(start);
      let definition = generateVTimezone(zone, start, start + 366 * DAY_MS);
      assert.ok(changesWritten(definition, start)[0].ms <= start, `${zone} starts too late`);
      assert.equal(firstWrong(zone, definition, start + 366 * DAY_MS), undefined, `${zone}, one year`);
      if (!definition.includes('X-LIC-LOCATION:') || firstWrong(zone, definition, end) !== undefined) {
        definition = forever(zone);
        assert.equal(firstWrong(zone, definition, end), undefined, `${zone}, a century`);
      }
      if (!definition.includes('X-LIC-LOCATION:')) lists.push(zone);
      else counts[definition.includes('RRULE') ? 'yearly' : 'fixed']++;
    }
    t.diagnostic(`fixed ${counts.fixed}, yearly ${counts.yearly}, listed ${lists.length}: ${lists.join(', ')}`);
    assert.ok(counts.fixed > 200 && counts.yearly > 80, JSON.stringify(counts));
  });

  const part = (kind: string, from: string, to: string, start: string, rule?: string) =>
    [`BEGIN:${kind}`, 'TZNAME:n', `TZOFFSETFROM:${from}`, `TZOFFSETTO:${to}`, `DTSTART:${start}`, ...(rule ? [`RRULE:FREQ=YEARLY;${rule}`] : []), `END:${kind}`];
  const block = (zone: string, parts: string[][], until?: string) =>
    ['BEGIN:VTIMEZONE', `TZID:${zone}`, `X-LIC-LOCATION:${zone}`, ...(until ? [`TZUNTIL:${until}`] : []), ...parts.flat(), 'END:VTIMEZONE'];
  const unnamed = (definition: string) => unfold(definition).map(line => line.replace(/^TZNAME:.+/, 'TZNAME:n'));

  // The web app's own blocks, read 2026-12-25, but for its LAST-MODIFIED line, the names, and the
  // start dates marked: there the app starts one part in a year whose other change differed.
  const SYDNEY = [part('STANDARD', '+1100', '+1000', '20080406T030000', 'BYMONTH=4;BYDAY=1SU'), part('DAYLIGHT', '+1000', '+1100', '20081005T020000', 'BYMONTH=10;BYDAY=1SU')];
  const BLOCKS: Array<[string, string[][]]> = [
    ['Australia/Sydney', SYDNEY],
    ['America/New_York', [part('DAYLIGHT', '-0500', '-0400', '20070311T020000', 'BYMONTH=3;BYDAY=2SU'), part('STANDARD', '-0400', '-0500', '20071104T020000', 'BYMONTH=11;BYDAY=1SU')]],
    // The app's DAYLIGHT part starts on 29 March 1981.
    ['Europe/London', [part('DAYLIGHT', '+0000', '+0100', '19960331T010000', 'BYMONTH=3;BYDAY=-1SU'), part('STANDARD', '+0100', '+0000', '19961027T020000', 'BYMONTH=10;BYDAY=-1SU')]],
    ['Asia/Hong_Kong', [part('STANDARD', '+0800', '+0800', '20270111T090000')]],
    // The app's STANDARD part starts on 7 April 2019.
    ['America/Santiago', [part('STANDARD', '-0300', '-0400', '20230402T000000', 'BYMONTH=4;BYMONTHDAY=2,3,4,5,6,7,8;BYDAY=SU'),
      part('DAYLIGHT', '-0400', '-0300', '20230903T000000', 'BYMONTH=9;BYMONTHDAY=2,3,4,5,6,7,8;BYDAY=SU')]],
    ['Asia/Jerusalem', [part('DAYLIGHT', '+0200', '+0300', '20130329T020000', 'BYMONTH=3;BYMONTHDAY=23,24,25,26,27,28,29;BYDAY=FR'),
      part('STANDARD', '+0300', '+0200', '20131027T020000', 'BYMONTH=10;BYDAY=-1SU')]],
    ['America/Nuuk', [part('DAYLIGHT', '-0200', '-0100', '20240330T230000', 'BYMONTH=3;BYMONTHDAY=24,25,26,27,28,29,30;BYDAY=SA'),
      part('STANDARD', '-0100', '-0200', '20241027T000000', 'BYMONTH=10;BYDAY=-1SU')]],
  ];
  for (const [zone, parts] of BLOCKS) {
    it(`writes the web app's block for a series in ${zone} with no end`, () => {
      const expected = block(zone, parts);
      assert.equal(firstWrong(zone, expected.join('\r\n'), century(nine(zone))), undefined, 'the runtime follows another rule');
      assert.deepEqual(unnamed(forever(zone)), expected);
    });
  }

  it('bounds the same block where the event ends', () => {
    const start = nine('Australia/Sydney');
    assert.deepEqual(unnamed(generateVTimezone('Australia/Sydney', start, start + 60 * 60 * 1000)), block('Australia/Sydney', SYDNEY, '20270110T230000Z'));
    const hongKong = nine('Asia/Hong_Kong');
    assert.deepEqual(unnamed(generateVTimezone('Asia/Hong_Kong', hongKong, hongKong + 60 * 60 * 1000)),
      block('Asia/Hong_Kong', [part('STANDARD', '+0800', '+0800', '20270111T090000')], '20270111T020000Z'));
  });

  it('lists the changes one by one, with an end, where no rule holds for the whole span', () => {
    // The United States changed its dates in 2007.
    const start = utc('2005-01-10T14:00:00Z');
    const definition = forever('America/New_York', start);
    assert.equal(changesWritten(definition, century(start)).length, unfold(definition).filter(l => l.startsWith('DTSTART:')).length);
    assert.match(definition, /\r\nTZUNTIL:2105/);
    assert.doesNotMatch(definition, /RRULE|X-LIC-LOCATION/);
    assert.equal(firstWrong('America/New_York', definition, century(start)), undefined);
  });

  it('lists the change in force where the rule has not yet made one', () => {
    // On 1 February 2007 the winter time in force had begun under the old dates.
    const start = utc('2007-02-01T14:00:00Z');
    const definition = generateVTimezone('America/New_York', start, start + 1000);
    assert.deepEqual(observances(definition).map(o => o.dtstart), ['20061029T020000']);
    assert.doesNotMatch(definition, /RRULE/);
  });

  it('lists the change in force where others come between it and the rule', () => {
    // On 1 July 2015 Morocco was in the break it took from daylight saving for Ramadan. The changes
    // after that day fit two yearly dates, and the October one did come in 2014, but not in force.
    const start = utc('2015-07-01T12:00:00Z');
    const definition = generateVTimezone('Africa/Casablanca', start, start + 1000);
    assert.deepEqual(observances(definition).map(o => o.dtstart), ['20150614T030000']);
    assert.doesNotMatch(definition, /RRULE/);
  });

  it('starts a rule in 1970 at the earliest, and no more than a century before the event', () => {
    const starts = (zone: string, iso: string) => observances(generateVTimezone(zone, utc(iso), utc(iso) + 1000)).map(o => o.dtstart.slice(0, 4));
    assert.deepEqual(starts('America/New_York', '2300-06-01T00:00:00Z'), ['2200', '2200']);
    // New York kept these dates from 1967 to 1973.
    assert.equal(findTransitions('America/New_York', utc('1967-02-01T00:00:00Z'), utc('1973-12-01T00:00:00Z')).length, 14);
    assert.deepEqual(starts('America/New_York', '1972-06-01T00:00:00Z'), ['1970', '1970']);
  });

  it('writes no year past 9999 for a zone whose clock is already there', () => {
    const start = utc('9999-12-31T20:00:00Z');
    assert.deepEqual(observances(generateVTimezone('Asia/Tokyo', start, start + 1000)).map(o => o.dtstart), ['99981231T050000']);
  });

  it('names a part by its abbreviation where some English locale of the runtime has one, else by its offset', () => {
    const LOCALES = ['en-US', 'en-AU', 'en-GB', 'en-HK', 'en-IN', 'en-IE', 'en-ZA', 'en-NZ', 'en-CA'];
    const nameIn = (locale: string, zone: string, ms: number) =>
      new Intl.DateTimeFormat(locale, { timeZone: zone, timeZoneName: 'short' }).formatToParts(ms).find(p => p.type === 'timeZoneName')!.value;
    const expected = (zone: string, ms: number) =>
      LOCALES.map(l => nameIn(l, zone, ms)).find(n => /^[A-Za-z]+$/.test(n)) ?? nameIn('en-US', zone, ms);
    for (const [zone] of BLOCKS) {
      const start = nine(zone);
      // Two days on, the change has been made on every clock.
      for (const o of observances(generateVTimezone(zone, start, start + 1000))) {
        assert.equal(o.name, expected(zone, clockMs(o.dtstart) + 2 * DAY_MS), zone);
      }
    }
    assert.match(observances(forever('America/Santiago'))[0].name, /^GMT/);
  });
});
