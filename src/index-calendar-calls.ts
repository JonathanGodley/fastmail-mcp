import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import { McpError, ErrorCode } from '@modelcontextprotocol/sdk/types.js';
import { buildEtcGmtZoneNote, buildMalformedStructureNote } from './caldav-event-display.js';
import { describeCreateCalendarEventResult, updateCalendarEventContent, deleteCalendarEventContent } from './caldav-write-text.js';
import { coerceRecurrenceRule } from './ical-recurrence-rule.js';
import { buildBrokenCollectionNote, calendarEventBody, buildAmbiguousEventNote, buildUnusableCopiesNote } from './response-formatters.js';
import { toolJson, clampLimit, coerceParticipants, coerceStringArrayStrict } from './coerce.js';
import { assertICalTextLimits } from './ical-limits.js';
import { listCalendarEventsTool } from './calendar-list-handler.js';
import { initializeCalDAVClient } from './index-clients.js';

export async function callCalendarTool(
  name: string, args: Record<string, unknown>,
): Promise<CallToolResult | undefined> {
  switch (name) {
    // Calendar operations use CalDAV directly.
    // JMAP Calendars: spec not yet finalized, Fastmail has not enabled JMAP calendar support.
    // Existing JMAP calendar code in contacts-calendar.ts has known bugs and must not be used.
    // When Fastmail enables JMAP calendars: re-enable the path, fix to match finalized spec,
    // do a parity pass with CalDAV implementation, and test against live Fastmail.
    // CalDAV tests should be structured so they can serve as a basis for JMAP tests later.

    case 'list_calendars': {
      const davClient = initializeCalDAVClient();
      if (!davClient) {
        throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
      }
      // A collection that failed to list has no name and no type to put in a row, so it is
      // reported in a trailing note rather than a JSON field a caller could ignore (#136).
      const { calendars, brokenCollections } = await davClient.getCalendars();
      return {
        content: [{ type: 'text', text: `${toolJson(calendars)}${buildBrokenCollectionNote(brokenCollections, 'read')}` }],
      };
    }

    case 'list_calendar_events': {
      const { limit } = args as any;
      const davClient = initializeCalDAVClient();
      if (!davClient) {
        throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
      }
      return { content: await listCalendarEventsTool(args, clampLimit(limit, 50, 100), davClient) };
    }

    case 'get_calendar_event': {
      const { eventId, occurrence } = args as any;
      if (eventId == null) {
        throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
      }
      const davClient = initializeCalDAVClient();
      if (!davClient) {
        throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
      }
      const { event, otherCopies, addressedByUrl, addressCollision, unreadableCopies, brokenCollections } = await davClient.getCalendarEventById(eventId, occurrence);
      // The `otherCopies` merge lives in calendarEventBody rather than here: it is a branch,
      // and a branch in this switch has no test harness (#101).
      const body = calendarEventBody(event, otherCopies, unreadableCopies);
      return {
        content: [{ type: 'text', text: `${toolJson(body)}${buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision)}${buildUnusableCopiesNote(unreadableCopies)}${buildEtcGmtZoneNote([event])}${buildMalformedStructureNote([event])}${buildBrokenCollectionNote(brokenCollections, 'read')}` }],
      };
    }

    case 'create_calendar_event': {
      const { calendarId, title, description, start, end, location, timeZone, transparency, notify, reminders, recurrenceRule } = args as any;
      // Coerce BEFORE the size guard below, so it measures the real array rather than a
      // lenient client's JSON string, which would slip through unmeasured.
      const participants = coerceParticipants((args as any).participants);
      // Bound the text before anything serializes it. See ical-limits.ts.
      assertICalTextLimits({ title, description, location, participants });
      if (!calendarId || !title || !start || !end) {
        throw new McpError(ErrorCode.InvalidParams, 'calendarId, title, start, and end are required');
      }
      const davClient = initializeCalDAVClient();
      if (!davClient) {
        throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
      }
      const result = await davClient.createCalendarEvent({
        calendarId, title, description, start, end, location, participants, timeZone, transparency, notify, reminders, recurrenceRule,
      });
      return { content: [{ type: 'text', text: `Calendar event created. Event ID: ${result.eventId}.${describeCreateCalendarEventResult(result)}${buildBrokenCollectionNote(result.brokenCollections, 'create')}` }] };
    }

    case 'update_calendar_event': {
      const { eventId, title, description, start, end, location, timeZone, transparency, notify, reminders, replaceReminders, occurrence, fromOccurrence, series, moveSeriesTo, recurrenceRule } = args as any;
      // Same coercion, ordering and bound as create_calendar_event. An omitted
      // participants stays undefined ("leave the attendees alone").
      const participants = coerceParticipants((args as any).participants);
      assertICalTextLimits({ title, description, location, participants });
      const clearFields = coerceStringArrayStrict((args as any).clearFields, 'clearFields');
      if (eventId == null) {
        throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
      }
      const hasClearFields = Array.isArray(clearFields) && clearFields.length > 0;
      // timeZone and notify count as fields here so a call with only one reaches
      // updateCalendarEvent's own rejection, or for notify: true its one valid use,
      // instead of this generic message masking it.
      if (title === undefined && description === undefined && start === undefined && end === undefined && location === undefined && participants === undefined && timeZone === undefined && transparency === undefined && notify === undefined && reminders === undefined && replaceReminders === undefined && coerceRecurrenceRule(recurrenceRule) === undefined && !hasClearFields) {
        throw new McpError(ErrorCode.InvalidParams, 'At least one field to update must be provided (title, description, start, end, location, participants, timeZone, transparency, reminders, recurrenceRule, clearFields, or notify)');
      }
      const davClient = initializeCalDAVClient();
      if (!davClient) {
        throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
      }
      const fields = { title, description, start, end, location, participants, clearFields, timeZone, transparency, notify, reminders, replaceReminders, occurrence, fromOccurrence, series, moveSeriesTo, recurrenceRule };
      const result = await davClient.updateCalendarEvent(eventId, fields);
      return { content: updateCalendarEventContent(result, buildBrokenCollectionNote(result.brokenCollections, 'write')) };
    }

    case 'delete_calendar_event': {
      const { eventId, occurrence, fromOccurrence, series, notify } = args as any;
      if (eventId == null) {
        throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
      }
      const davClient = initializeCalDAVClient();
      if (!davClient) {
        throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
      }
      const deleted = await davClient.deleteCalendarEvent(eventId, occurrence, notify, { series, fromOccurrence });
      return { content: deleteCalendarEventContent(deleted, buildBrokenCollectionNote(deleted.brokenCollections, 'write')) };
    }

    case 'respond_to_calendar_event': {
      const { eventId, response, occurrence, series } = args as any;
      if (eventId == null) {
        throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
      }
      const davClient = initializeCalDAVClient();
      if (!davClient) {
        throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
      }
      const { brokenCollections, ...answer } = await davClient.respondToCalendarEvent(eventId, response, { occurrence, series });
      return { content: [{ type: 'text', text: `${toolJson(answer)}${buildBrokenCollectionNote(brokenCollections, 'write')}` }] };
    }
  }
}
