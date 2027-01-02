// The members of `CalDAVCalendarClient` that the area modules use. Each module picks its own few
// from here, so that none of them imports the class.

import type { DAVCalendar, DAVCalendarObject, DAVClient } from 'tsdav';
import type { CapturedDavAnswer, DiscoveredCalendars } from './caldav-collections.js';
import type { CalendarObjectLookup, CalendarObjectMatch, CalendarQueryFilters } from './caldav-dav-answers.js';
import type { IsOwn } from './caldav-invitation.js';
import type { OccurrenceCheck, SettledOccurrence } from './caldav-occurrence-check.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import type { ProvenOccurrence } from './caldav-occurrence-resolve.js';
import type { RuledSeries } from './caldav-occurrence-series.js';
import type { ExpandedSeries, RecordBeside, ShownOccurrences } from './caldav-series-clock.js';
import type { SeriesCut } from './caldav-series-cut.js';
import type { SeriesWrite } from './caldav-series-people.js';
import type { AskedOfSeries, FromOccurrence, PeopleGate, SeriesPeopleRequest, WholeSeriesRequest } from './caldav-series-types.js';
import type { storesSeriesAs } from './caldav-stored-state.js';
import type { TaskRecord } from './caldav-task-records.js';
import type { BrokenCollections, CalDAVConfig } from './caldav-types.js';
import type { DeleteCalendarEventResult, JudgedWrite, RespondToCalendarEventResult, SeriesMail, UpdateCalendarEventResult, UpdateEventFields } from './caldav-write-results.js';
import type { EventWriteAction, OccurrenceAction } from './caldav-write-scope.js';
import type { InvalidInputError } from './coerce.js';

export interface CalendarClientMembers {
  config: CalDAVConfig;
  client: DAVClient | null;
  calendars: DAVCalendar[] | null;
  serverUrl(): string;
  getClient(): Promise<DAVClient>;
  discoverCalendars(): Promise<DiscoveredCalendars>;
  listCalendarHome(client: DAVClient): Promise<DiscoveredCalendars & { answer: CapturedDavAnswer | undefined }>;
  assertCalendarHomeReachable(): Promise<void>;
  discoverTaskLists(client: DAVClient): Promise<{ all: DAVCalendar[]; lists: DAVCalendar[]; brokenCollections: BrokenCollections }>;
  queryTasks(client: DAVClient, lists: DAVCalendar[], filters: CalendarQueryFilters): Promise<TaskRecord[]>;
  taskAtUrl(client: DAVClient, text: string, lists: DAVCalendar[]): Promise<TaskRecord | undefined>;
  findCalendarObjectByUID(eventId: string): Promise<CalendarObjectLookup>;
  updateWholeSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields, asked: AskedOfSeries, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult>;
  deleteWholeSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, notify: boolean | undefined, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult>;
  cutFault(...args: Parameters<CalendarClientMembers['cutGate']>): Promise<string | undefined>;
  cutGate(client: DAVClient, collectionUrl: string, data: string, action: 'update-from' | 'delete-from'): Promise<PeopleGate>;
  cutAtOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, named: unknown, action: 'update-from' | 'delete-from',
    configuredZone: string,
  ): Promise<{
    cut: SeriesCut; series: RuledSeries; refuse: (reason: string) => InvalidInputError;
    own: Map<string, string> | undefined; told: FromOccurrence; now: { now?: string };
  }>;
  updateFromOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields, asked: AskedOfSeries, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult>;
  removeNewSeries(client: DAVClient, created: Pick<CalendarObjectMatch, 'calendar' | 'object'>, held?: DAVCalendarObject): Promise<boolean>;
  deleteFromOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, named: unknown, notify: boolean | undefined, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult>;
  proveOccurrence(
    client: DAVClient, match: CalendarObjectMatch, occurrence: unknown, action: OccurrenceAction, eventId: string, configuredZone: string,
    givesEnd?: boolean,
  ): Promise<ProvenOccurrence>;
  expandAround(
    client: DAVClient, match: CalendarObjectMatch, keys: OccurrenceKey[], seriesStart: OccurrenceKey, configuredZone: string,
    record?: string, target?: string,
  ): Promise<ShownOccurrences | { unusable: string }>;
  expandAtNewStart(
    client: DAVClient, match: CalendarObjectMatch, newStart: OccurrenceKey, display: string, seriesStart: OccurrenceKey,
    configuredZone: string,
  ): Promise<ShownOccurrences & { atClock: Map<string, string> } | { unusable: string }>;
  expandAfter(
    client: DAVClient, match: CalendarObjectMatch, windows: Array<{ start: string; end: string }>, seriesStart: OccurrenceKey,
    configuredZone: string, written: string | undefined, target?: string,
  ): Promise<{ shown: Map<string, string>; record: string } | { unusable: string }>;
  expandWindows(
    client: DAVClient, match: CalendarObjectMatch, windows: Array<{ start: string; end: string }>, seriesStart: OccurrenceKey,
    configuredZone: string, beside: RecordBeside, target?: string,
  ): Promise<ShownOccurrences & { record: string } | { unusable: string }>;
  seriesPeopleRefusal(...args: Parameters<CalendarClientMembers['seriesPeopleGate']>): Promise<string | undefined>;
  seriesPeopleGate(client: DAVClient, collectionUrl: string, data: string, write: SeriesWrite, action?: string): Promise<PeopleGate>;
  datesReading(client: DAVClient, collectionUrl: string, data: string): Promise<string>;
  wholeSeriesFault(...args: Parameters<CalendarClientMembers['wholeSeriesGate']>): Promise<string | undefined>;
  wholeSeriesGate(client: DAVClient, collectionUrl: string, data: string, write: SeriesWrite, action?: string): Promise<PeopleGate>;
  nowMs(): number;
  seriesPeopleRequest(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, own: Map<string, string> | undefined, notifyArg: boolean | undefined,
    participants?: UpdateEventFields['participants'],
  ): Promise<SeriesPeopleRequest>;
  updateOneOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields,
    parsed: Pick<AskedOfSeries, 'reminders' | 'rule' | 'endsRepeat' | 'notify'> & { replaceReminders: boolean | undefined },
    dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult>;
  settleOccurrenceWrite(
    client: DAVClient, match: CalendarObjectMatch, data: string, verb: 'change' | 'delete' | 'answer', mail: SeriesMail,
    check: () => Promise<OccurrenceCheck>, look?: string,
  ): Promise<SettledOccurrence>;
  updateReceivedOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, fields: UpdateEventFields,
    asked: Pick<AskedOfSeries, 'reminders'> & { replaceReminders: boolean | undefined }, own: Map<string, string>, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult>;
  updateReceivedSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, fields: UpdateEventFields,
    asked: Pick<WholeSeriesRequest, 'reminders' | 'replaceReminders'>, own: Map<string, string>, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult>;
  declineOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, occurrence: unknown, notify: boolean | undefined,
    own: Map<string, string>, dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult>;
  refuseUnscopedAnswer(client: DAVClient, match: CalendarObjectMatch, title: string): Promise<never>;
  answerSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, title: string, partstat: string, of: 'series' | { occurrence: unknown },
    own: Map<string, string>, dryRun: boolean,
  ): Promise<Omit<RespondToCalendarEventResult, 'brokenCollections'>>;
  settleReceivedSeries(
    client: DAVClient, match: CalendarObjectMatch, title: string, data: string, mail: SeriesMail, isOwn: IsOwn, verb: 'update' | 'answer',
  ): Promise<string | undefined>;
  settleReceivedOccurrence(
    client: DAVClient, match: CalendarObjectMatch, title: string, proven: ProvenOccurrence, block: string, data: string, mail: SeriesMail,
    isOwn: IsOwn, action: EventWriteAction, configuredZone: string,
  ): Promise<string | undefined>;
  readRecord(client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>): Promise<{ held?: DAVCalendarObject; gone?: true }>;
  judgeWrite(
    client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>, before: string | undefined, written: string | undefined,
    send: () => Promise<unknown>,
    options: { readsRefusal?: boolean; trustsSuccess?: boolean; noun?: 'series' | 'event'; holds?: typeof storesSeriesAs; op?: string },
  ): Promise<JudgedWrite>;
  sendEventWrite(
    client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>, before: string | undefined, written: string | undefined,
    send: () => Promise<unknown>, warning: string,
  ): Promise<void>;
  settleSeriesWrite(
    client: DAVClient, match: CalendarObjectMatch, title: string, written: string | undefined, send: () => Promise<unknown>,
    mail: SeriesMail, options?: { verb: 'update' | 'delete' | 'answer'; reach: string; holds?: typeof storesSeriesAs; look?: string },
  ): Promise<string | undefined>;
  restoreRecord(
    client: DAVClient, match: CalendarObjectMatch, put: (obj: DAVCalendarObject) => Promise<unknown>,
    record: { before: string; written: string }, answer: unknown,
  ): Promise<string | undefined>;
  schedulingAddresses(client: DAVClient, collectionUrl: string, action?: string): Promise<Map<string, string>>;
  ownAddressTest(client: DAVClient, collectionUrl: string, data: string, action?: string): Promise<((key: string) => boolean) | undefined>;
  expandSeries(client: DAVClient, calendar: DAVCalendar, url: string, timeRange: { start: string; end: string }): Promise<ExpandedSeries>;
  deleteOneOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, occurrence: unknown, notify: boolean | undefined, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult>;
  findAnotherOccurrence(
    client: DAVClient, match: CalendarObjectMatch, proven: ProvenOccurrence, title: string, configuredZone: string,
  ): Promise<{ shown: Map<string, string>; windows: Array<{ start: string; end: string }> }>;
}
