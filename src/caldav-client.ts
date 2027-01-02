// The calendar client. Each method runs the function of the same name in an area module, which is
// given the client and reaches the other methods through it, so that a stub on the client takes effect.

import type { DAVCalendar, DAVCalendarObject, DAVClient } from 'tsdav';
import { ownAddressTest, schedulingAddresses } from './caldav-addresses.js';
import type { CapturedDavAnswer, DiscoveredCalendars } from './caldav-collections.js';
import { assertCalendarHomeReachable, discoverCalendars, getCalendars, getClient, listCalendarHome } from './caldav-connection.js';
import type { CalendarObjectLookup, CalendarObjectMatch, CalendarQueryFilters, DryRunOptions } from './caldav-dav-answers.js';
import { createCalendarEvent, planCalendarCreate } from './caldav-event-create.js';
import type { NewEventFields } from './caldav-event-create.js';
import { deleteCalendarEvent, deleteOneOccurrence } from './caldav-event-delete.js';
import { findCalendarObjectByUID } from './caldav-event-lookup.js';
import { getCalendarEventById, getCalendarEvents } from './caldav-event-read.js';
import { updateCalendarEvent } from './caldav-event-update.js';
import { expandAfter, expandAround, expandAtNewStart, expandSeries, expandWindows, findAnotherOccurrence, proveOccurrence } from './caldav-expand.js';
import { cutAtOccurrence, deleteFromOccurrence, removeNewSeries, updateFromOccurrence } from './caldav-from-occurrence.js';
import type { IsOwn } from './caldav-invitation.js';
import type { OccurrenceCheck, SettledOccurrence } from './caldav-occurrence-check.js';
import type { OccurrenceKey } from './caldav-occurrence-key.js';
import type { ProvenOccurrence } from './caldav-occurrence-resolve.js';
import { settleOccurrenceWrite, updateOneOccurrence } from './caldav-occurrence-update.js';
import { declineOccurrence, settleReceivedOccurrence, settleReceivedSeries, updateReceivedOccurrence, updateReceivedSeries } from './caldav-received-write.js';
import { judgeWrite, readRecord, restoreRecord, sendEventWrite, settleSeriesWrite } from './caldav-record-write.js';
import { answerSeries, refuseUnscopedAnswer, respondToCalendarEvent } from './caldav-respond.js';
import type { ExpandedSeries, RecordBeside, ShownOccurrences } from './caldav-series-clock.js';
import { cutFault, cutGate, datesReading, seriesPeopleGate, seriesPeopleRefusal, seriesPeopleRequest, wholeSeriesFault, wholeSeriesGate } from './caldav-series-gates.js';
import type { SeriesWrite } from './caldav-series-people.js';
import type { AskedOfSeries, PeopleGate, SeriesPeopleRequest, WholeSeriesRequest } from './caldav-series-types.js';
import { deleteWholeSeries, updateWholeSeries } from './caldav-series-update.js';
import type { storesSeriesAs } from './caldav-stored-state.js';
import type { TaskList, TaskRecord } from './caldav-task-records.js';
import { createTask, createTaskList, deleteTask, discoverTaskLists, findTask, listTaskLists, queryTasks, readTasks, replaceTask, resolveTaskList, taskAtUrl } from './caldav-tasks.js';
import type { BrokenCollections, CalDAVConfig, CalendarEventQueryResult, CalendarListResult } from './caldav-types.js';
import type { CalendarEventResult, CreateCalendarEventResult, DeleteCalendarEventResult, JudgedWrite, RespondToCalendarEventResult, SeriesMail, UpdateCalendarEventResult, UpdateEventFields, WritePlan } from './caldav-write-results.js';
import type { EventWriteAction, OccurrenceAction } from './caldav-write-scope.js';

export class CalDAVCalendarClient {
  config: CalDAVConfig;
  client: DAVClient | null = null;
  calendars: DAVCalendar[] | null = null;

  constructor(config: CalDAVConfig) {
    this.config = config;
  }

  serverUrl(): string {
    return this.config.serverUrl || 'https://caldav.fastmail.com';
  }

  async getClient(): Promise<DAVClient> {
    return getClient(this);
  }

  async discoverCalendars(): Promise<DiscoveredCalendars> {
    return discoverCalendars(this);
  }

  async listCalendarHome(client: DAVClient): Promise<DiscoveredCalendars & { answer: CapturedDavAnswer | undefined }> {
    return listCalendarHome(client);
  }

  async assertCalendarHomeReachable(): Promise<void> {
    return assertCalendarHomeReachable(this);
  }

  async discoverTaskLists(client: DAVClient): Promise<{ all: DAVCalendar[]; lists: DAVCalendar[]; brokenCollections: BrokenCollections }> {
    return discoverTaskLists(this, client);
  }

  async listTaskLists(): Promise<{ lists: TaskList[]; brokenCollections?: BrokenCollections }> {
    return listTaskLists(this);
  }

  async resolveTaskList(listId: unknown): Promise<{ list: TaskList; brokenCollections?: BrokenCollections }> {
    return resolveTaskList(this, listId);
  }

  async createTaskList(name: unknown): Promise<{ list: TaskList; brokenCollections?: BrokenCollections }> {
    return createTaskList(this, name);
  }

  async readTasks(listId?: unknown): Promise<{ lists: TaskList[]; tasks: TaskRecord[]; brokenCollections?: BrokenCollections }> {
    return readTasks(this, listId);
  }

  async queryTasks(client: DAVClient, lists: DAVCalendar[], filters: CalendarQueryFilters): Promise<TaskRecord[]> {
    return queryTasks(client, lists, filters);
  }

  async findTask(taskId: unknown): Promise<{ task: TaskRecord; brokenCollections?: BrokenCollections }> {
    return findTask(this, taskId);
  }

  async taskAtUrl(client: DAVClient, text: string, lists: DAVCalendar[]): Promise<TaskRecord | undefined> {
    return taskAtUrl(client, text, lists);
  }

  async createTask(list: TaskList, uid: string, data: string): Promise<{ url: string }> {
    return createTask(this, list, uid, data);
  }

  async replaceTask(task: TaskRecord, data: string): Promise<void> {
    return replaceTask(this, task, data);
  }

  async deleteTask(task: TaskRecord): Promise<{ previousICalendar: string }> {
    return deleteTask(this, task);
  }

  async getCalendars(): Promise<CalendarListResult> {
    return getCalendars(this);
  }

  async getCalendarEvents(
    calendarId?: string, limit?: number, startDate?: string, endDate?: string, position?: number,
  ): Promise<CalendarEventQueryResult> {
    return getCalendarEvents(this, calendarId, limit, startDate, endDate, position);
  }

  async findCalendarObjectByUID(eventId: string): Promise<CalendarObjectLookup> {
    return findCalendarObjectByUID(this, eventId);
  }

  async getCalendarEventById(eventId: string, occurrence?: unknown, found?: CalendarObjectLookup): Promise<CalendarEventResult> {
    return getCalendarEventById(this, eventId, occurrence, found);
  }

  async createCalendarEvent(event: NewEventFields): Promise<CreateCalendarEventResult> {
    return createCalendarEvent(this, event);
  }

  async updateCalendarEvent(eventId: string, given: UpdateEventFields, options?: DryRunOptions): Promise<UpdateCalendarEventResult> {
    return updateCalendarEvent(this, eventId, given, options);
  }

  async updateWholeSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields, asked: AskedOfSeries, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    return updateWholeSeries(this, client, match, eventId, given, asked, dryRun, brokenCollections);
  }

  async deleteWholeSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, notify: boolean | undefined, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult> {
    return deleteWholeSeries(this, client, match, eventId, notify, dryRun, brokenCollections);
  }

  async cutFault(...args: Parameters<CalDAVCalendarClient['cutGate']>): Promise<string | undefined> {
    return cutFault(this, ...args);
  }

  async cutGate(client: DAVClient, collectionUrl: string, data: string, action: 'update-from' | 'delete-from'): Promise<PeopleGate> {
    return cutGate(this, client, collectionUrl, data, action);
  }

  async cutAtOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, named: unknown, action: 'update-from' | 'delete-from',
    configuredZone: string,
  ) {
    return cutAtOccurrence(this, client, match, eventId, named, action, configuredZone);
  }

  async updateFromOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields, asked: AskedOfSeries, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    return updateFromOccurrence(this, client, match, eventId, given, asked, dryRun, brokenCollections);
  }

  async removeNewSeries(client: DAVClient, created: Pick<CalendarObjectMatch, 'calendar' | 'object'>, held?: DAVCalendarObject): Promise<boolean> {
    return removeNewSeries(this, client, created, held);
  }

  async deleteFromOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, named: unknown, notify: boolean | undefined, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult> {
    return deleteFromOccurrence(this, client, match, eventId, named, notify, dryRun, brokenCollections);
  }

  async proveOccurrence(
    client: DAVClient, match: CalendarObjectMatch, occurrence: unknown, action: OccurrenceAction, eventId: string, configuredZone: string,
    givesEnd?: boolean,
  ): Promise<ProvenOccurrence> {
    return proveOccurrence(this, client, match, occurrence, action, eventId, configuredZone, givesEnd);
  }

  async expandAround(
    client: DAVClient, match: CalendarObjectMatch, keys: OccurrenceKey[], seriesStart: OccurrenceKey, configuredZone: string,
    record?: string, target?: string,
  ): Promise<ShownOccurrences | { unusable: string }> {
    return expandAround(this, client, match, keys, seriesStart, configuredZone, record, target);
  }

  async expandAtNewStart(
    client: DAVClient, match: CalendarObjectMatch, newStart: OccurrenceKey, display: string, seriesStart: OccurrenceKey,
    configuredZone: string,
  ): Promise<ShownOccurrences & { atClock: Map<string, string> } | { unusable: string }> {
    return expandAtNewStart(this, client, match, newStart, display, seriesStart, configuredZone);
  }

  async expandAfter(
    client: DAVClient, match: CalendarObjectMatch, windows: Array<{ start: string; end: string }>, seriesStart: OccurrenceKey,
    configuredZone: string, written: string | undefined, target?: string,
  ): Promise<{ shown: Map<string, string>; record: string } | { unusable: string }> {
    return expandAfter(this, client, match, windows, seriesStart, configuredZone, written, target);
  }

  async expandWindows(
    client: DAVClient, match: CalendarObjectMatch, windows: Array<{ start: string; end: string }>, seriesStart: OccurrenceKey,
    configuredZone: string, beside: RecordBeside, target?: string,
  ): Promise<ShownOccurrences & { record: string } | { unusable: string }> {
    return expandWindows(this, client, match, windows, seriesStart, configuredZone, beside, target);
  }

  async seriesPeopleRefusal(...args: Parameters<CalDAVCalendarClient['seriesPeopleGate']>): Promise<string | undefined> {
    return seriesPeopleRefusal(this, ...args);
  }

  async seriesPeopleGate(client: DAVClient, collectionUrl: string, data: string, write: SeriesWrite, action?: string): Promise<PeopleGate> {
    return seriesPeopleGate(this, client, collectionUrl, data, write, action);
  }

  async datesReading(client: DAVClient, collectionUrl: string, data: string): Promise<string> {
    return datesReading(this, client, collectionUrl, data);
  }

  async wholeSeriesFault(...args: Parameters<CalDAVCalendarClient['wholeSeriesGate']>): Promise<string | undefined> {
    return wholeSeriesFault(this, ...args);
  }

  async wholeSeriesGate(client: DAVClient, collectionUrl: string, data: string, write: SeriesWrite, action?: string): Promise<PeopleGate> {
    return wholeSeriesGate(this, client, collectionUrl, data, write, action);
  }

  nowMs(): number {
    return (this.config.now ?? Date.now)();
  }

  async seriesPeopleRequest(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, own: Map<string, string> | undefined, notifyArg: boolean | undefined,
    participants?: UpdateEventFields['participants'],
  ): Promise<SeriesPeopleRequest> {
    return seriesPeopleRequest(this, client, match, eventId, own, notifyArg, participants);
  }

  async updateOneOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, given: UpdateEventFields,
    parsed: Pick<AskedOfSeries, 'reminders' | 'rule' | 'endsRepeat' | 'notify'> & { replaceReminders: boolean | undefined },
    dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    return updateOneOccurrence(this, client, match, eventId, given, parsed, dryRun, brokenCollections);
  }

  async settleOccurrenceWrite(
    client: DAVClient, match: CalendarObjectMatch, data: string, verb: 'change' | 'delete' | 'answer', mail: SeriesMail,
    check: () => Promise<OccurrenceCheck>, look?: string,
  ): Promise<SettledOccurrence> {
    return settleOccurrenceWrite(this, client, match, data, verb, mail, check, look);
  }

  async updateReceivedOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, fields: UpdateEventFields,
    asked: Pick<AskedOfSeries, 'reminders'> & { replaceReminders: boolean | undefined }, own: Map<string, string>, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    return updateReceivedOccurrence(this, client, match, eventId, fields, asked, own, dryRun, brokenCollections);
  }

  async updateReceivedSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, fields: UpdateEventFields,
    asked: Pick<WholeSeriesRequest, 'reminders' | 'replaceReminders'>, own: Map<string, string>, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<UpdateCalendarEventResult> {
    return updateReceivedSeries(this, client, match, eventId, fields, asked, own, dryRun, brokenCollections);
  }

  async declineOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, occurrence: unknown, notify: boolean | undefined,
    own: Map<string, string>, dryRun: boolean, brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult> {
    return declineOccurrence(this, client, match, eventId, occurrence, notify, own, dryRun, brokenCollections);
  }

  async refuseUnscopedAnswer(client: DAVClient, match: CalendarObjectMatch, title: string): Promise<never> {
    return refuseUnscopedAnswer(this, client, match, title);
  }

  async answerSeries(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, title: string, partstat: string, of: 'series' | { occurrence: unknown },
    own: Map<string, string>, dryRun: boolean,
  ): Promise<Omit<RespondToCalendarEventResult, 'brokenCollections'>> {
    return answerSeries(this, client, match, eventId, title, partstat, of, own, dryRun);
  }

  settleReceivedSeries(
    client: DAVClient, match: CalendarObjectMatch, title: string, data: string, mail: SeriesMail, isOwn: IsOwn, verb: 'update' | 'answer',
  ): Promise<string | undefined> {
    return settleReceivedSeries(this, client, match, title, data, mail, isOwn, verb);
  }

  async settleReceivedOccurrence(
    client: DAVClient, match: CalendarObjectMatch, title: string, proven: ProvenOccurrence, block: string, data: string, mail: SeriesMail,
    isOwn: IsOwn, action: EventWriteAction, configuredZone: string,
  ): Promise<string | undefined> {
    return settleReceivedOccurrence(this, client, match, title, proven, block, data, mail, isOwn, action, configuredZone);
  }

  async readRecord(client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>): Promise<{ held?: DAVCalendarObject; gone?: true }> {
    return readRecord(client, match);
  }

  async judgeWrite(
    client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>, before: string | undefined, written: string | undefined,
    send: () => Promise<unknown>,
    options: { readsRefusal?: boolean; trustsSuccess?: boolean; noun?: 'series' | 'event'; holds?: typeof storesSeriesAs; op?: string },
  ): Promise<JudgedWrite> {
    return judgeWrite(this, client, match, before, written, send, options);
  }

  async sendEventWrite(
    client: DAVClient, match: Pick<CalendarObjectMatch, 'calendar' | 'object'>, before: string | undefined, written: string | undefined,
    send: () => Promise<unknown>, warning: string,
  ): Promise<void> {
    return sendEventWrite(this, client, match, before, written, send, warning);
  }

  async settleSeriesWrite(
    client: DAVClient, match: CalendarObjectMatch, title: string, written: string | undefined, send: () => Promise<unknown>,
    mail: SeriesMail, options?: { verb: 'update' | 'delete' | 'answer'; reach: string; holds?: typeof storesSeriesAs; look?: string },
  ): Promise<string | undefined> {
    return settleSeriesWrite(this, client, match, title, written, send, mail, options);
  }

  async restoreRecord(
    client: DAVClient, match: CalendarObjectMatch, put: (obj: DAVCalendarObject) => Promise<unknown>,
    record: { before: string; written: string }, answer: unknown,
  ): Promise<string | undefined> {
    return restoreRecord(this, client, match, put, record, answer);
  }

  async respondToCalendarEvent(
    eventId: string, response: unknown, options?: { occurrence?: unknown; series?: unknown } & DryRunOptions,
  ): Promise<RespondToCalendarEventResult> {
    return respondToCalendarEvent(this, eventId, response, options);
  }

  async schedulingAddresses(client: DAVClient, collectionUrl: string, action?: string): Promise<Map<string, string>> {
    return schedulingAddresses(client, collectionUrl, action);
  }

  async planCalendarCreate<T extends { email: string }>(calendarId: string, participants: T[]): Promise<T[]> {
    return planCalendarCreate(this, calendarId, participants);
  }

  /** What `updateCalendarEvent` would send, with nothing written: the approval preview's source. */
  async planCalendarUpdate(eventId: string, fields: UpdateEventFields, found?: CalendarObjectLookup): Promise<WritePlan> {
    return (await this.updateCalendarEvent(eventId, fields, { dryRun: true, found })).plan!;
  }

  /** What a `deleteCalendarEvent` would do, with nothing deleted. */
  async planCalendarDelete(eventId: string, notify: unknown, series?: unknown, occurrence?: unknown, fromOccurrence?: unknown, found?: CalendarObjectLookup): Promise<WritePlan> {
    return (await this.deleteCalendarEvent(eventId, occurrence, notify, { series, fromOccurrence, dryRun: true, found })).plan!;
  }

  /** What an answer to a part of a repeating invitation would do, with nothing written; undefined for one to an event that does not repeat. */
  async planCalendarResponse(eventId: string, response: unknown, scope: { occurrence?: unknown; series?: unknown }, found?: CalendarObjectLookup): Promise<WritePlan | undefined> {
    return (await this.respondToCalendarEvent(eventId, response, { ...scope, dryRun: true, found })).plan;
  }

  async ownAddressTest(client: DAVClient, collectionUrl: string, data: string, action?: string): Promise<((key: string) => boolean) | undefined> {
    return ownAddressTest(this, client, collectionUrl, data, action);
  }

  async expandSeries(client: DAVClient, calendar: DAVCalendar, url: string, timeRange: { start: string; end: string }): Promise<ExpandedSeries> {
    return expandSeries(client, calendar, url, timeRange);
  }

  async deleteCalendarEvent(
    eventId: string, occurrence?: unknown, notify?: unknown, options?: { series?: unknown; fromOccurrence?: unknown } & DryRunOptions,
  ): Promise<DeleteCalendarEventResult> {
    return deleteCalendarEvent(this, eventId, occurrence, notify, options);
  }

  async deleteOneOccurrence(
    client: DAVClient, match: CalendarObjectMatch, eventId: string, occurrence: unknown, notify: boolean | undefined, dryRun: boolean,
    brokenCollections: BrokenCollections,
  ): Promise<DeleteCalendarEventResult> {
    return deleteOneOccurrence(this, client, match, eventId, occurrence, notify, dryRun, brokenCollections);
  }

  async findAnotherOccurrence(
    client: DAVClient, match: CalendarObjectMatch, proven: ProvenOccurrence, title: string, configuredZone: string,
  ): Promise<{ shown: Map<string, string>; windows: Array<{ start: string; end: string }> }> {
    return findAnotherOccurrence(this, client, match, proven, title, configuredZone);
  }
}
