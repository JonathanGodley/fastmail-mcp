// The CalDAV client against tsdav's real request and parse code, behind a fake server answering
// raw multistatus XML (src/testing/caldav-fake-server.ts). The caldav-client-*.test.ts files stub what
// tsdav returns; these tests cover what tsdav makes of the bytes a server sends.

import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { readCalendarObjects } from './caldav-dav-answers.js';
import { buildUnusableCopiesNote, calendarEventBody } from './response-formatters.js';
import {
  dataProp, etagProp, multistatus, resp, type FakeRequest, type FakeResource,
} from './testing/caldav-fake-server.js';
import { CALENDARS, ical, listWindow, PERSONAL, setup, WORK, XML } from './testing/caldav-wire-helpers.js';

describe('get_calendar_event names a record it matched and could not use (#239)', () => {
  const unusable = (id: string, copies: string) =>
    `The event id "${id}" matched a record this server could not use as this event: ${copies}. `
    + 'A retry helps only if the server failed to send the record whole.';

  it('get names the record it could not read instead of answering not found', async () => {
    const byUid = setup({ [WORK]: [{ href: `${WORK}solo.ics`, data: ical('solo@fm'), etag: '"e2"', query: 'nodata' }] });
    await assert.rejects(byUid.client.getCalendarEventById('solo@fm'), {
      name: 'Error',
      message: unusable('solo@fm', `"Work" ("${WORK}solo.ics")`),
    });
    const url = `${PERSONAL}real.ics`;
    const byUrl = setup({ [PERSONAL]: [{ href: url, data: ical('real@fm'), etag: '"ex"', fetch: 'nodata' }] });
    await assert.rejects(byUrl.client.getCalendarEventById(url), {
      name: 'Error',
      message: unusable(url, `"Personal" ("${url}")`),
    });
  });

  it('answers with the copy it could use and discloses the one it could not', async () => {
    const { client } = setup({
      [PERSONAL]: [{ href: `${PERSONAL}solo.ics`, data: ical('solo@fm', 'Personal copy'), etag: '"e1"' }],
      [WORK]: [{ href: `${WORK}solo.ics`, data: ical('solo@fm', 'Work copy'), etag: '"e2"', query: 'nodata' }],
    });
    const result = await client.getCalendarEventById('solo@fm');
    assert.equal(result.event.title, 'Personal copy');
    assert.equal(result.otherCopies, undefined);
    assert.deepEqual(result.unreadableCopies, [{ calendar: 'Work', url: `${WORK}solo.ics` }]);
    assert.deepEqual(calendarEventBody(result.event, result.otherCopies, result.unreadableCopies), {
      ...result.event,
      unreadableCopies: [{ calendar: 'Work', url: `${WORK}solo.ics` }],
    });
    assert.equal(
      buildUnusableCopiesNote(result.unreadableCopies),
      `\n\nNote: this event id also matched a record this server could not use as this event: "Work" ("${WORK}solo.ics"). `
      + 'The event above is a record it could use. update_calendar_event, delete_calendar_event and respond_to_calendar_event refuse this id while '
      + 'that record cannot be used.',
    );
  });

  // Matched by its url and answered, but with no UID it fails the writes' rule as well.
  it('does not disclose the answered record as an unusable copy of itself', async () => {
    const url = `${PERSONAL}nouid.ics`;
    const noUid = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'BEGIN:VEVENT', 'DTSTART:20260401T100000Z', 'SUMMARY:No UID',
      'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
    const { client } = setup({ [PERSONAL]: [{ href: url, data: noUid, etag: '"en"' }] });
    const result = await client.getCalendarEventById(url);
    assert.equal(result.event.title, 'No UID');
    assert.equal(result.unreadableCopies, undefined);
  });

  // A response whose href is the calendar's own names the collection, not a record.
  it('still answers not found when the only hit is the calendar itself', async () => {
    const url = `${PERSONAL}real.ics`;
    const { client } = setup({}, (request) => (request.url === PERSONAL && request.kind === 'multiget'
      ? { body: multistatus(resp('/dav/calendars/user/probe/personal/', etagProp('"ec"'))), contentType: XML }
      : undefined));
    await assert.rejects(client.getCalendarEventById(url), { message: /^Calendar event not found: / });
  });

  // The server matches UIDs case-insensitively; a record read whole under another UID is not a copy.
  it('does not name a record whose own UID differs from the id', async () => {
    const otherCase: FakeResource = { href: `${PERSONAL}upper.ics`, data: ical('SOLO@fm'), etag: '"eu"', query: 'noetag' };
    const alone = setup({ [PERSONAL]: [otherCase] });
    await assert.rejects(alone.client.getCalendarEventById('solo@fm'), { message: /^Calendar event not found: "solo@fm"/ });
    const beside = setup({
      [PERSONAL]: [otherCase],
      [WORK]: [{ href: `${WORK}solo.ics`, data: ical('solo@fm', 'Work copy'), etag: '"e2"' }],
    });
    const result = await beside.client.getCalendarEventById('solo@fm');
    assert.equal(result.event.title, 'Work copy');
    assert.equal(result.unreadableCopies, undefined);
    // The writes keep refusing on it: they cannot rule out a copy they could not write safely.
    await assert.rejects(beside.client.deleteCalendarEvent('solo@fm'));
    assert.equal(beside.dav.deleteCalendarObject.mock.callCount(), 0);
  });

  // A record the caller's url addresses is named whatever UID it holds.
  it('names the addressed record that came back without its entity tag', async () => {
    const url = `${PERSONAL}real.ics`;
    const { client } = setup({ [PERSONAL]: [{ href: url, data: ical('real@fm'), etag: '"ex"', fetch: 'noetag' }] });
    await assert.rejects(client.getCalendarEventById(url), { message: unusable(url, `"Personal" ("${url}")`) });
  });

  // A url the server put in its answer that lies outside the calendar asked is not named.
  it('names no url outside the calendar the record was read from', async () => {
    for (const stray of ['/dav/calendars/user/probe/personal/stray.ics', 'https://elsewhere.invalid/dav/calendars/user/probe/work/x.ics']) {
      const strayAnswer = (request: FakeRequest) => (request.url === WORK && request.kind === 'multiget'
        ? { body: multistatus(resp(stray, etagProp('"es"'))), contentType: XML }
        : undefined);
      const workCopy = { href: `${WORK}solo.ics`, data: ical('solo@fm', 'Work copy'), etag: '"e2"' };
      const alone = setup({ [WORK]: [workCopy] }, strayAnswer);
      await assert.rejects(alone.client.getCalendarEventById('solo@fm'), {
        message: unusable('solo@fm', '"Work" (at an address outside that calendar)'),
      }, stray);
      const beside = setup({
        [PERSONAL]: [{ href: `${PERSONAL}solo.ics`, data: ical('solo@fm', 'Personal copy'), etag: '"e1"' }],
        [WORK]: [workCopy],
      }, strayAnswer);
      const result = await beside.client.getCalendarEventById('solo@fm');
      assert.deepEqual(result.unreadableCopies, [{ calendar: 'Work' }], stray);
      assert.equal(
        buildUnusableCopiesNote(result.unreadableCopies).includes('"Work" (at an address outside that calendar)'),
        true,
        stray,
      );
    }
  });

  it('has no note when every match could be used', () => {
    assert.equal(buildUnusableCopiesNote(undefined), '');
    assert.equal(buildUnusableCopiesNote([]), '');
    const event = { id: 'solo@fm', title: 'Solo' } as Parameters<typeof calendarEventBody>[0];
    assert.deepEqual(calendarEventBody(event, undefined, []), event);
  });

  it('writes two copies as records in the note', () => {
    assert.equal(
      buildUnusableCopiesNote([{ calendar: 'Personal', url: `${PERSONAL}solo.ics` }, { calendar: 'Work' }]),
      `\n\nNote: this event id also matched 2 records this server could not use as this event: "Personal" ("${PERSONAL}solo.ics"), `
      + '"Work" (at an address outside that calendar). The event above is a record it could use. update_calendar_event, '
      + 'delete_calendar_event and respond_to_calendar_event refuse this id while those records cannot be used.',
    );
  });

  it('writes a record it could not use and a misdirected one in a note each', () => {
    const refuse = 'The event above is a record it could use. update_calendar_event, delete_calendar_event and respond_to_calendar_event refuse this id while';
    const misdirectedNote = '\n\nNote: asked about this event id, the server answered the read of a calendar with a record at an address that was not asked for or is not inside that calendar: '
      + `"Work" (at an address not inside that calendar). ${refuse} the server answers like that.`;
    assert.equal(
      buildUnusableCopiesNote([{ calendar: 'Work', misdirected: true }, { calendar: 'Personal', url: `${PERSONAL}solo.ics` }]),
      `\n\nNote: this event id also matched a record this server could not use as this event: "Personal" ("${PERSONAL}solo.ics"). ${refuse} that record cannot be used.${misdirectedNote}`,
    );
    assert.equal(buildUnusableCopiesNote([{ calendar: 'Work', misdirected: true }]), misdirectedNote);
  });

  it('names a copy matched by an id that came with surrounding whitespace', async () => {
    const { client } = setup({ [WORK]: [{ href: `${WORK}solo.ics`, data: ical('solo@fm'), etag: '"e2"', query: 'noetag' }] });
    await assert.rejects(client.getCalendarEventById('  solo@fm  '), { message: unusable('solo@fm', `"Work" ("${WORK}solo.ics")`) });
  });
});

describe('an empty getetag is a missing entity tag (#274)', () => {
  const url = `${PERSONAL}solo.ics`;
  const path = new URL(url).pathname;
  const deletedWith = (dav: any) => dav.deleteCalendarObject.mock.calls.map((c: any) => c.arguments[0].calendarObject.etag);
  /** One record, each `[href, getetag element]` an entry for it in the answer that carries its data. */
  const serving = (...entries: Array<[href: string, getetag: string]>) => setup(
    { [PERSONAL]: [{ href: url, data: ical('solo@fm') }] },
    request => (request.kind === 'multiget'
      ? { body: multistatus(entries.map(([href, getetag]) => resp(href, getetag + dataProp(ical('solo@fm')))).join('')) }
      : undefined),
  );
  const PATHS = [['its UID', 'solo@fm'], ['its url', url]];

  for (const [by, id] of PATHS) {
    it(`refuses to delete a record found by ${by} and sends nothing`, async () => {
      const { client, dav } = setup({ [PERSONAL]: [{ href: url, data: ical('solo@fm'), etag: '' }] });
      const outcome = await client.deleteCalendarEvent(id).then(() => undefined, (err: Error) => err);
      assert.deepEqual(deletedWith(dav), []);
      assert.ok(outcome?.message.includes(url), `the refusal names the record: ${outcome?.message}`);
    });

    for (const getetag of ['<d:getetag/>', '<d:getetag> </d:getetag>', '<d:getetag xml:lang="en"/>', '<d:getetag><![CDATA[ ]]></d:getetag>',
      '<d:getetag><d:x>"e"</d:x></d:getetag>', '<d:getetag/><d:getetag/>', '<d:getetag>"e"</d:getetag><d:getetag/>']) {
      it(`refuses ${getetag} on a record found by ${by}`, async () => {
        const { client, dav } = serving([path, getetag]);
        await assert.rejects(client.deleteCalendarEvent(id), (err: Error) => err.message.includes(url));
        assert.deepEqual(deletedWith(dav), []);
      });
    }

    for (const [getetag, sent] of [
      [etagProp('"e1"'), '"e1"'],
      [etagProp('W/"x"'), 'W/"x"'],
      [etagProp('"123"'), '"123"'],
      [etagProp('123'), '123'],
      [etagProp('true'), 'true'],
      ['<d:getetag><![CDATA["c"]]></d:getetag>', '"c"'],
    ]) {
      it(`sends the etag of ${getetag} on a record found by ${by}`, async () => {
        const { client, dav } = serving([path, getetag]);
        await assert.doesNotReject(client.deleteCalendarEvent(id));
        assert.deepEqual(deletedWith(dav), [sent]);
      });
    }

    it(`pairs each entry with its own etag where an answer gives a record found by ${by} twice`, async () => {
      const [empty, real]: Array<[string, string]> = [[url, '<d:getetag/>'], [path, etagProp('"e1"')]];
      for (const entries of [[empty, real], [real, empty]]) {
        const { client, dav } = serving(...entries);
        await assert.doesNotReject(client.deleteCalendarEvent(id));
        assert.deepEqual(deletedWith(dav), ['"e1"']);
      }
    });
  }

  for (const [by, id] of PATHS) {
    it(`does not answer get_calendar_event with a record found by ${by}, and names it`, async () => {
      const { client } = setup({ [PERSONAL]: [{ href: url, data: ical('solo@fm'), etag: '' }] });
      await assert.rejects(client.getCalendarEventById(id), {
        message: `The event id "${id}" matched a record this server could not use as this event: "Personal" ("${url}"). `
          + 'A retry helps only if the server failed to send the record whole.',
      });
    });
  }

  it('still lists the event', async () => {
    const { client } = setup({ [PERSONAL]: [{ href: url, data: ical('solo@fm', 'Solo'), etag: '' }] });
    assert.deepEqual((await listWindow(client)).events.map(e => [e.title, e.url]), [['Solo', url]]);
  });

  // tsdav keeps the second spelling of the collection because it filters an absolute href as sent.
  const COLLECTION = [new URL(PERSONAL).pathname, PERSONAL.replace('caldav.', 'CALDAV.')];
  const etagsRead = async (hrefs: string[], getetags: string[], options: Parameters<typeof readCalendarObjects>[2]) => {
    const { dav } = setup({}, () => ({ body: multistatus(hrefs.map((href, i) => resp(href, getetags[i] + dataProp(ical('solo@fm')))).join('')) }));
    return (await readCalendarObjects(dav as any, CALENDARS[0], options)).map(o => [o.url, o.etag]);
  };

  const expanded = { expand: true, timeRange: { start: '2026-03-01T00:00:00Z', end: '2026-05-30T00:00:00Z' } };

  it('gives no object of an expanded read the etag of an entry tsdav dropped', async () => {
    assert.deepEqual(await etagsRead(COLLECTION, ['<d:getetag/>', etagProp('"e1"')], expanded), [[PERSONAL, '"e1"']]);
    assert.deepEqual(await etagsRead(COLLECTION, [etagProp('"e1"'), '<d:getetag/>'], expanded), [[PERSONAL, undefined]]);
  });

  it('counts the collection\'s own entry in a read by url, where tsdav drops none', async () => {
    assert.deepEqual(await etagsRead([COLLECTION[0], path], ['<d:getetag/>', etagProp('"e1"')], { objectUrls: [url] }), [[PERSONAL, undefined], [url, '"e1"']]);
  });

  it('keeps every real etag however its href is spelled', async () => {
    const hrefs = [path, url, 'solo.ics', './x/../solo.ics', `${path}/`, path.replace('solo', 's%6flo'), path.replace('solo', 's%6Flo'), path.replace('solo', 'SOLO'),
      path.replace('solo', 'sö lo'), `${path}?a=1&amp;b=%20`, url.replace('https://caldav.', 'HTTPS://CALDAV.'), url.replace('.invalid/', '.invalid:443/'),
      url.replace('.invalid/', '.invalid:8443/'), url.replace('caldav.', 'other.'), `//other.example.invalid${path}`, path];
    const etags = hrefs.map((_, i) => `"e${i}"`);
    for (const options of [expanded, { objectUrls: [url] }]) {
      assert.deepEqual((await etagsRead(hrefs, etags.map(etagProp), options)).map(([, etag]) => etag), etags);
    }
  });

  it('gives no etag from a getetag whose text is split across CDATA sections', async () => {
    assert.deepEqual(await etagsRead([path], ['<d:getetag><![CDATA["e]]><![CDATA[1"]]></d:getetag>'], { objectUrls: [url] }), [[url, undefined]]);
  });

  it('pairs the entries of an answer in which one has no href, which tsdav reads as the calendar\'s own', async () => {
    const answer = [resp('', etagProp('"e1"')).replace('<d:href></d:href>', ''), resp(path, etagProp('"e2"'))].join('');
    const read = async (options: Parameters<typeof readCalendarObjects>[2]) =>
      (await readCalendarObjects(setup({}, () => ({ body: multistatus(answer) })).dav as any, CALENDARS[0], options)).map(o => [o.url, o.etag]);
    assert.deepEqual(await read(expanded), [[url, '"e2"']]);
    assert.deepEqual(await read({ objectUrls: [url] }), [[PERSONAL, '"e1"'], [url, '"e2"']]);
  });

  // What another version of tsdav could return for an answer holding a.ics, then b.ics.
  const cdata = (etag: string) => `<d:getetag><![CDATA[${etag}]]></d:getetag>`;
  type Objects = Array<{ url: string; etag?: string }>;
  const mismatched = async (getetags: string[], change: (objects: Objects) => Objects) => {
    const { dav } = setup({}, () => ({ body: multistatus(['a', 'b'].map((name, i) => resp(`${name}.ics`, getetags[i] + dataProp(ical(name)))).join('')) }));
    const read = dav.fetchCalendarObjects;
    (dav as any).fetchCalendarObjects = async (p: any) => change(await read(p) as Objects);
    return (await readCalendarObjects(dav as any, CALENDARS[0], { objectUrls: [url] })).map(o => [o.url, o.etag]);
  };

  for (const [name, getetags] of [
    ['two CDATA etags', [cdata('"A"'), cdata('"B"')]],
    ['a CDATA etag, then a text one', [cdata('"A"'), etagProp('"B"')]],
    ['an empty etag, then a text one', ['<d:getetag/>', etagProp('"B"')]],
    ['a text etag, then an empty one', [etagProp('"A"'), '<d:getetag/>']],
  ] as Array<[string, string[]]>) {
    it(`gives no etag where an entry has no object: ${name}`, async () => {
      assert.deepEqual(await mismatched(getetags, objects => objects.slice(1)), [[`${PERSONAL}b.ics`, undefined]]);
    });
  }

  it('gives no etag where the counts differ, even to an object at its own entry\'s index', async () => {
    assert.deepEqual(await mismatched([etagProp('"A"'), etagProp('"B"')], objects => objects.slice(0, 1)), [[`${PERSONAL}a.ics`, undefined]]);
  });

  it('gives no etag to an object whose url is not its entry\'s', async () => {
    assert.deepEqual(await mismatched([cdata('"A"'), cdata('"B"')], objects => [...objects].reverse()), [[`${PERSONAL}b.ics`, undefined], [`${PERSONAL}a.ics`, undefined]]);
  });

  // The original's cut is refused, so the new series is to be removed again on the etag its read gave.
  const splitRefused = async (etag: string) => {
    const block = (...lines: string[]) => ['BEGIN:VEVENT', 'UID:s@fm', ...lines, 'SUMMARY:Daily', 'END:VEVENT'];
    const day = (n: number) => `2026040${n}T1`;
    const vcal = (...blocks: string[][]) => ['BEGIN:VCALENDAR', 'VERSION:2.0', ...blocks.flat(), 'END:VCALENDAR'].join('\r\n');
    const store: Record<string, FakeResource[]> = { [PERSONAL]: [{
      href: `${PERSONAL}s.ics`,
      data: vcal(block(`DTSTART:${day(1)}00000Z`, `DTEND:${day(1)}10000Z`, 'RRULE:FREQ=DAILY;COUNT=5')),
      expandedData: vcal(...[1, 2, 3, 4, 5].map(n => block(`RECURRENCE-ID:${day(n)}00000Z`, `DTSTART:${day(n)}00000Z`, `DTEND:${day(n)}10000Z`))),
      etag: '"e1"',
    }] };
    const { client, dav } = setup(store);
    (dav as any).createCalendarObject = async (p: any) => {
      store[PERSONAL].push({ href: `${PERSONAL}${p.filename}`, data: p.iCalString, etag });
      return { ok: true, status: 201, headers: new Headers() };
    };
    (dav as any).updateCalendarObject = async () => ({ ok: false, status: 412, statusText: 'Precondition Failed', headers: new Headers() });
    (dav as any).deleteCalendarObject = mock.fn(async (p: any) => {
      store[PERSONAL] = store[PERSONAL].filter(o => o.href !== p.calendarObject.url);
      return { ok: true, status: 204, headers: new Headers() };
    });
    const outcome = await client.updateCalendarEvent('s@fm', { fromOccurrence: '2026-04-03T10:00:00Z', title: 'Longer' })
      .then(result => result.unconfirmed?.failure, (err: Error) => err.message);
    return { outcome, sent: deletedWith(dav) };
  };

  it('does not remove a new series whose read gave an empty getetag', async () => {
    const { outcome, sent } = await splitRefused('');
    assert.deepEqual(sent, []);
    assert.match(outcome!, /was to be removed again, and whether it is still there is unknown/);
  });

  it('removes a new series on the etag its read gave', async () => {
    for (const etag of ['"e2"', 'W/"x"', '"123"', '123']) {
      const { outcome, sent } = await splitRefused(etag);
      assert.deepEqual(sent, [etag]);
      assert.match(outcome!, /^Nothing was changed: .* was removed again\./);
    }
  });
});
