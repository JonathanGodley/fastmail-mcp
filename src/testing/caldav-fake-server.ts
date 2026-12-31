// A fake CalDAV server that answers tsdav's real requests with raw multistatus XML, so a test
// drives tsdav's own parse instead of stubbing what it returns. Test-only (see mock-calls.ts).
//
// Every value here is synthetic: hosts under `.invalid`, invented UIDs and paths.

import { mock } from 'node:test';
import {
  calendarMultiGet, createCalendarObject, deleteCalendarObject, fetchCalendarObjects, fetchCalendars, makeCalendar, propfind, updateCalendarObject,
} from 'tsdav';
import { makeMockDAVClient } from './caldav-mock.js';

/**
 * How one resource answers a read that carries its data:
 * - `ok`: etag and calendar-data in a 200 propstat;
 * - `nodata`: calendar-data in a 403 propstat, which tsdav drops;
 * - `emptydata`: an empty calendar-data element in the 200 propstat;
 * - `noetag`: getetag in a 404 propstat;
 * - `raw`: `rawData` as bare text in calendar-data, so tsdav applies its own type coercion;
 * - `omit`: no response for the resource at all;
 * - `404`: a response holding only a 404 status (the HTTP status of the answer stays 207).
 */
export type FakeAnswerMode = 'ok' | 'nodata' | 'emptydata' | 'noetag' | 'raw' | 'omit' | '404';

export interface FakeResource {
  /** Absolute url. */
  href: string;
  /** The stored iCalendar, which a UID query matches against. */
  data: string;
  etag?: string;
  /** What a time-range query with expand returns as this resource's data; `data` when absent. */
  expandedData?: string;
  /** How it answers a read that a query started (the multiget after a UID query, or an expand query). */
  query?: FakeAnswerMode;
  /** How it answers a multiget for its own href that no query started. */
  fetch?: FakeAnswerMode;
  rawData?: string;
}

export interface FakeCollection {
  /** Absolute url. */
  href: string;
  displayName: string;
  /** What it declares it can hold; no component set in the answer when absent. */
  components?: string[];
}

/** The calendar home, by absolute url, and what it lists. */
export interface FakeHome {
  href: string;
  collections: FakeCollection[];
}

export interface FakeRequest {
  /** The request url, which for a REPORT is the calendar's url. */
  url: string;
  kind: 'query' | 'multiget' | 'propfind' | 'mkcalendar' | 'put' | 'delete';
  /** The component a query filters on. */
  component?: string;
  /** The body of a write, and the condition it carries. */
  body?: string;
  ifMatch?: string | null;
  ifNoneMatch?: string | null;
  /** The UID text-match of a UID query. */
  uid?: string;
  /** Whether a query asked for calendar-data expanded over a time range. */
  expand: boolean;
  /** The start and end that expansion covers, in milliseconds. */
  range?: [number, number];
  /** The hrefs a multiget asked for, as sent. */
  hrefs: string[];
}

/**
 * Replaces the answer to one request. `body` replaces the multistatus; `status` the HTTP status
 * (207 otherwise); `contentType` the header (`null` sends none).
 */
export interface FakeOverride {
  body?: string;
  status?: number;
  contentType?: string | null;
}

export interface FakeCalDAVServer {
  fetch: typeof globalThis.fetch;
  /** Every request the server received, in order. */
  requests: FakeRequest[];
  home?: FakeHome;
}

const NULL_BODY_STATUSES = new Set([101, 103, 204, 205, 304]);

/** The UID of each block of a kind, lower-cased, as a UID filter within that component compares them. */
function storedUids(data: string, component: string): string[] {
  const uids: string[] = [];
  const open: string[] = [];
  for (const line of data.replace(/\r?\n[ \t]/g, '').split(/\r?\n/)) {
    const [, name, value] = /^(BEGIN|END|UID):(.*)$/i.exec(line) ?? [];
    if (name?.toUpperCase() === 'BEGIN') open.push(value.trim().toUpperCase());
    else if (name?.toUpperCase() === 'END') open.pop();
    else if (name && open.at(-1) === component) uids.push(value.trim().toLowerCase());
  }
  return uids;
}

function xmlEscape(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}

function xmlUnescape(s: string): string {
  return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&');
}

export function multistatus(inner: string): string {
  return '<?xml version="1.0" encoding="utf-8"?>'
    + `<d:multistatus xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav">${inner}</d:multistatus>`;
}

/** One `<d:response>` carrying `props` in a propstat of `status`, plus any further propstat. */
export function resp(href: string, props: string, status = '200 OK', extraPropstat = ''): string {
  return `<d:response><d:href>${href}</d:href><d:propstat><d:prop>${props}</d:prop>`
    + `<d:status>HTTP/1.1 ${status}</d:status></d:propstat>${extraPropstat}</d:response>`;
}

export const etagProp = (etag: string) => `<d:getetag>${xmlEscape(etag)}</d:getetag>`;
export const dataProp = (data: string) => `<c:calendar-data><![CDATA[${data}]]></c:calendar-data>`;

function answerWithData(path: string, o: FakeResource, mode: FakeAnswerMode, data: string): string {
  if (mode === 'omit') return '';
  if (mode === '404') return `<d:response><d:href>${path}</d:href><d:status>HTTP/1.1 404 Not Found</d:status></d:response>`;
  const etagOk = mode !== 'noetag' && o.etag !== undefined;
  const ok: string[] = [];
  const bad: string[] = [];
  if (etagOk) ok.push(etagProp(o.etag!));
  else bad.push('<d:getetag/>');
  if (mode === 'nodata') bad.push('<c:calendar-data/>');
  else if (mode === 'emptydata') ok.push('<c:calendar-data/>');
  else if (mode === 'raw') ok.push(`<c:calendar-data>${xmlEscape(o.rawData ?? '')}</c:calendar-data>`);
  else ok.push(dataProp(data));
  let r = `<d:response><d:href>${path}</d:href>`;
  if (ok.length) r += `<d:propstat><d:prop>${ok.join('')}</d:prop><d:status>HTTP/1.1 200 OK</d:status></d:propstat>`;
  if (bad.length) {
    r += `<d:propstat><d:prop>${bad.join('')}</d:prop>`
      + `<d:status>HTTP/1.1 ${mode === 'nodata' ? '403 Forbidden' : '404 Not Found'}</d:status></d:propstat>`;
  }
  return r + '</d:response>';
}

function collectionEntry(c: FakeCollection): string {
  const comps = (c.components ?? []).map(name => `<c:comp name="${name}"/>`).join('');
  return resp(xmlEscape(new URL(c.href).pathname + new URL(c.href).search),
    `<d:resourcetype><d:collection/><c:calendar/></d:resourcetype><d:displayname>${xmlEscape(c.displayName)}</d:displayname>`
    + (c.components ? `<c:supported-calendar-component-set>${comps}</c:supported-calendar-component-set>` : ''));
}

function homeListing(home: FakeHome): string {
  return resp(xmlEscape(new URL(home.href).pathname), '<d:resourcetype><d:collection/></d:resourcetype>') + home.collections.map(collectionEntry).join('');
}

/** The key `store` holds the calendar at `url` under, whichever of the two is spelled with a last slash or a query. */
function storeKey(store: Record<string, FakeResource[]>, url: string): string {
  const bare = url.split('?')[0].replace(/\/$/, '');
  return [url, bare, `${bare}/`].find(key => key in store) ?? url;
}

function applyWrite({ kind, url, body = '', ifMatch, ifNoneMatch }: FakeRequest, store: Record<string, FakeResource[]>, home: FakeHome, etag: string): number {
  if (kind === 'mkcalendar') {
    const displayName = xmlUnescape(/<d:displayname>([\s\S]*?)<\/d:displayname>/.exec(body)?.[1] ?? '');
    home.collections.push({ href: url, displayName, components: [...body.matchAll(/<c:comp name="(\w+)"/g)].map(m => m[1]) });
    return 201;
  }
  const objects = (store[storeKey(store, new URL('.', url).href)] ??= []);
  const at = objects.findIndex(o => o.href === url);
  const held = objects[at];
  if (held ? (ifNoneMatch === '*' || (ifMatch && ifMatch !== held.etag)) : ifMatch) return 412;
  if (kind === 'delete') {
    if (!held) return 404;
    objects.splice(at, 1);
    return 204;
  }
  const stored = { href: url, data: body, etag };
  objects.splice(held ? at : objects.length, 1, stored);
  return held ? 204 : 201;
}

function parseQuery(url: string, body: string): FakeRequest {
  const component = /<c:comp-filter name="VCALENDAR">\s*<c:comp-filter name="(\w+)"/.exec(body)?.[1];
  const match = /<c:text-match[^>]*>([\s\S]*?)<\/c:text-match>/.exec(body);
  const uid = match ? xmlUnescape(match[1]) : undefined;
  const bounds = /<c:expand start="(\d{4})(\d\d)(\d\d)T(\d\d)(\d\d)(\d\d)Z" end="(\d{4})(\d\d)(\d\d)T(\d\d)(\d\d)(\d\d)Z"/.exec(body)?.slice(1).map(Number);
  const utc = ([y, mo, d, h, mi, sec]: number[]) => Date.UTC(y, mo - 1, d, h, mi, sec);
  return { url, kind: 'query', component, uid, expand: body.includes('expand'), ...(bounds && { range: [utc(bounds.slice(0, 6)), utc(bounds.slice(6))] }), hrefs: [] };
}

function isMatch({ data }: FakeResource, { component = '', uid }: FakeRequest): boolean {
  return data.toUpperCase().split(/\r?\n/).includes(`BEGIN:${component}`)
    && (uid === undefined || storedUids(data, component).includes(uid.toLowerCase()));
}

const WRITES: Record<string,'mkcalendar' | 'put' | 'delete'> = { MKCALENDAR: 'mkcalendar', PUT: 'put', DELETE: 'delete' };

/**
 * A fake server over `store`, keyed by calendar url, with or without its last slash. A query
 * answers only resources that hold the component it filters on. A UID query answers each such resource where the
 * UID of one of those components matches case-insensitively, as Fastmail does; a query without a UID answers every
 * one in the calendar whatever its time range, with data when it asked for expand. A
 * multiget answers each href asked for, or a 404 response for an unknown one. With `home`, a
 * PROPFIND of its url lists it, one of a collection in it gives its name where that is asked for,
 * and MKCALENDAR, PUT and DELETE change `home` and `store`, the last two under their conditions.
 *
 * `override(request, n)`, where `n` counts requests from 0, replaces the answer to that request;
 * a write is done all the same.
 */
export function makeFakeCalDAVServer(
  store: Record<string, FakeResource[]>,
  override?: (request: FakeRequest, n: number) => FakeOverride | undefined,
  home?: FakeHome,
): FakeCalDAVServer {
  const requests: FakeRequest[] = [];
  // Resources the last UID query matched, so the multiget it starts answers in `query` mode.
  const viaQuery = new Set<FakeResource>();
  const path = (href: string) => new URL(href).pathname + new URL(href).search;

  const fetch = async (input: string | URL | Request, init?: RequestInit): Promise<Response> => {
    const url = String(input instanceof Request ? input.url : input);
    const body = String(init?.body ?? '');
    const objects = store[storeKey(store, url)] ?? [];
    const out: string[] = [];
    let request: FakeRequest;
    let wrote: number | undefined;
    const write = home && WRITES[init?.method ?? ''];
    if (write) {
      const headers = new Headers(init?.headers);
      request = { url, kind: write, expand: false, hrefs: [], body, ifMatch: headers.get('if-match'), ifNoneMatch: headers.get('if-none-match') };
      wrote = applyWrite(request, store, home, `"w${requests.length}"`);
    } else if (body.includes('calendar-query')) {
      request = parseQuery(url, body);
      for (const o of objects.filter(held => isMatch(held, request))) {
        if (request.uid !== undefined) {
          out.push(resp(xmlEscape(path(o.href)), etagProp(o.etag ?? '"e"')));
          viaQuery.add(o);
        } else if (request.expand) {
          out.push(answerWithData(xmlEscape(path(o.href)), o, o.query ?? 'ok', o.expandedData ?? o.data));
        } else {
          out.push(resp(xmlEscape(path(o.href)), etagProp(o.etag ?? '"e"')));
        }
      }
    } else if (body.includes('calendar-multiget')) {
      const hrefs = [...body.matchAll(/<d:href>([\s\S]*?)<\/d:href>/g)].map(m => m[1]);
      request = { url, kind: 'multiget', expand: false, hrefs };
      for (const h of hrefs) {
        const o = objects.find(x => xmlEscape(path(x.href)) === h);
        if (!o) {
          out.push(`<d:response><d:href>${h}</d:href><d:status>HTTP/1.1 404 Not Found</d:status></d:response>`);
          continue;
        }
        const mode = (viaQuery.has(o) ? o.query : o.fetch) ?? 'ok';
        viaQuery.delete(o);
        out.push(answerWithData(h, o, mode, o.data));
      }
    } else if (home && init?.method === 'PROPFIND' && [home, ...home.collections].some(c => c.href === url)) {
      request = { url, kind: 'propfind', expand: false, hrefs: [] };
      if (url === home.href) out.push(homeListing(home));
      else if (body.includes('displayname')) out.push(collectionEntry(home.collections.find(c => c.href === url)!));
    } else {
      throw new Error(`fake CalDAV server: unexpected request to ${url}`);
    }
    const n = requests.length;
    requests.push(request);
    const replaced = override?.(request, n);
    const status = replaced?.status ?? wrote ?? 207;
    const contentType = replaced && 'contentType' in replaced ? replaced.contentType : 'application/xml; charset=utf-8';
    const text = replaced?.body ?? multistatus(out.join(''));
    const response = new Response(NULL_BODY_STATUSES.has(status) ? null : text, {
      status,
      headers: contentType === null || contentType === undefined ? {} : { 'content-type': contentType },
    });
    // A constructed Response has an empty url; a fetched one carries the request's.
    Object.defineProperty(response, 'url', { value: url });
    return response;
  };
  return { fetch: fetch as typeof globalThis.fetch, requests, home };
}

/**
 * A DAVClient stand-in whose reads are tsdav's real `fetchCalendarObjects` and
 * `calendarMultiGet` against `server`. The server is the client's `fetchOverride`, and each read
 * merges the caller's params over it exactly as DAVClient's own methods do, so a `fetch` the
 * production code passes per call still wins. Discovery answers `calendars`, unless the server has
 * a `home`: then it is tsdav's real `fetchCalendars` over that listing, and `calendars` is not read,
 * and the writes, `makeCalendar` and `propfind` are tsdav's own too.
 */
export function makeFakeServerDAVClient<Calendar, Rest extends object & { login?: never; fetchCalendars?: never }>(
  calendars: Calendar[],
  server: FakeCalDAVServer,
  rest: Rest,
) {
  const fetchOverride = server.fetch;
  const client = makeMockDAVClient(calendars, {
    fetchOverride,
    fetchCalendarObjects: mock.fn(async (p: Parameters<typeof fetchCalendarObjects>[0]) =>
      fetchCalendarObjects({ fetch: fetchOverride, ...p })),
    calendarMultiGet: mock.fn(async (p: Parameters<typeof calendarMultiGet>[0]) =>
      calendarMultiGet({ fetch: fetchOverride, ...p })),
    ...rest,
  });
  if (server.home) {
    const url = server.home.href;
    const account = { accountType: 'caldav' as const, serverUrl: url, rootUrl: url, principalUrl: url, homeUrl: url };
    Object.assign(client, {
      account,
      fetchCalendars: mock.fn(async (p: Parameters<typeof fetchCalendars>[0]) => fetchCalendars({ fetch: fetchOverride, account, ...p })),
      makeCalendar: (p: Parameters<typeof makeCalendar>[0]) => makeCalendar({ fetch: fetchOverride, ...p }),
      propfind: (p: Parameters<typeof propfind>[0]) => propfind({ fetch: fetchOverride, ...p }),
      createCalendarObject: (p: Parameters<typeof createCalendarObject>[0]) => createCalendarObject({ fetch: fetchOverride, ...p }),
      updateCalendarObject: (p: Parameters<typeof updateCalendarObject>[0]) => updateCalendarObject({ fetch: fetchOverride, ...p }),
      deleteCalendarObject: (p: Parameters<typeof deleteCalendarObject>[0]) => deleteCalendarObject({ fetch: fetchOverride, ...p }),
    });
  }
  return client;
}
