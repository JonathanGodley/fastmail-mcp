import { coerceBool, echoCallerText, InvalidInputError } from './coerce.js';

/** What a write refusal says this server will not do; `respond` answers an invitation (#198). */
export type EventWriteAction = 'update' | 'delete' | 'respond';

export const actionVerb = (action: EventWriteAction) => (action === 'respond' ? 'answer' : action);

/** The part of a repeating event a write is for, by the parameter that says so (#146); an answer takes no `fromOccurrence`. */
export type SeriesScope = 'series' | 'occurrence' | 'fromOccurrence';

/** Each part a call can name, and how: the one list every refusal about the scope reads. */
const scopeChoices = (action: EventWriteAction): Array<{ scope: SeriesScope; pass: string }> => [
  { scope: 'series', pass: 'series: true for every occurrence' },
  {
    scope: 'occurrence',
    pass: `occurrence for one: the recurrenceId of that occurrence's list_calendar_events row${rowHint(action)}`,
  },
  ...(action === 'respond' ? [] : [{ scope: 'fromOccurrence' as const, pass: 'fromOccurrence, with that recurrenceId, for one other than the first and every later one' }]),
];

/** The part of a repeating event the call names, undefined for none; two are refused whatever the event is. */
export function writeScope(action: EventWriteAction, args: { series?: unknown; occurrence?: unknown; fromOccurrence?: unknown }): SeriesScope | undefined {
  const named: SeriesScope[] = [
    ...(coerceBool(args.series, 'series') ? ['series' as const] : []),
    // `null` reads as absent (docs/conventions.md, lenient input coercion).
    ...(['occurrence', 'fromOccurrence'] as const).filter(name => args[name] !== undefined && args[name] !== null),
  ];
  if (named.length > 1) {
    throw new InvalidInputError(
      `${named.join(' and ')} were ${named.length === 2 ? 'both' : 'all'} passed, and a call ${ACTION_DOES[action]} one part of a repeating event. `
      + `Pass only one: ${scopeChoices(action).map(c => c.pass).join('; or ')}.${nothingDone(action)}`,
    );
  }
  return named[0];
}

/**
 * The refusal a write raises on a repeating event when the call does not say which part of it is
 * meant (#146). `refused` holds why a scope would be refused for this series, so a caller is never
 * sent to a parameter the next call refuses. `note` is said only where some scope is open.
 */
export function recurringSeriesRefusal(
  action: EventWriteAction,
  title: string,
  refused: Partial<Record<SeriesScope, string>> = {},
  note = '',
): InvalidInputError {
  // The unescaped title is attacker-choosable text (docs/conventions.md, untrusted values in
  // prose), so it goes through the shared echo inside its double quotes.
  const name = `"${echoCallerText(title)}"`;
  const choices = scopeChoices(action);
  const open = choices.filter(c => refused[c.scope] === undefined);
  const closed = choices.filter(c => refused[c.scope] !== undefined).map(c => `${c.scope} would be refused: ${refused[c.scope]!.replace(FROM_ADVICE, '')}. `).join('');
  const done = OCCURRENCE_DONE[action];
  return new InvalidInputError(
    (open.length > 0
      ? `${name} is a repeating event, so the call must say which part of it is ${done}. Pass ${open.map(c => c.pass).join('; or ')}. ${closed}`
      : `${name} is a repeating event that cannot be ${done} here, whole or in part, and no other parameter allows it. ${closed}`)
    + `${open.length > 0 ? note : ''}Nothing was ${done}. get_calendar_event still works on this id and is read-only.`,
  );
}

/** The refusal of a `series` write this server will not make on this series; `reason` is a clause of its own words. */
export function wholeSeriesRefusal(action: EventWriteAction, title: string, reason: string): InvalidInputError {
  return new InvalidInputError(
    `"${echoCallerText(title)}" is a repeating event, but all of it cannot be ${OCCURRENCE_DONE[action]} here in one call: ${reason}.${nothingDone(action)}`,
  );
}

export function notASeries(action: EventWriteAction, title: string): InvalidInputError {
  return new InvalidInputError(
    `series was passed, but "${echoCallerText(title)}" is not a repeating event.${nothingDone(action)} To ${action === 'update' ? 'change' : actionVerb(action)} this event, call again without series`
    + `${action === 'update' ? '; to make it repeat, pass recurrenceRule without series' : ''}.`,
  );
}

/** What a call does with the occurrence it names: `-from` is that one and every later one, named as `fromOccurrence`. */
export type OccurrenceAction = 'delete' | 'update' | 'respond' | 'read' | 'delete-from' | 'update-from';

export const OCCURRENCE_DONE: Record<OccurrenceAction, string> = { 'delete': 'deleted', 'update': 'changed', 'respond': 'answered', 'read': 'read', 'delete-from': 'deleted', 'update-from': 'changed' };
const ACTION_DOES: Record<EventWriteAction, string> = { update: 'changes', delete: 'deletes', respond: 'answers' };
export const reachesLater = (action: OccurrenceAction) => action.endsWith('-from');
export const occurrenceParam = (action: OccurrenceAction) => (reachesLater(action) ? 'fromOccurrence' : 'occurrence');
/** What a refusal ends its first sentence with; a read leaves nothing to reassure about. */
export const nothingDone = (action: OccurrenceAction) => (action === 'read' ? '' : ` Nothing was ${OCCURRENCE_DONE[action]}.`);
export const rowHint = (action: OccurrenceAction) => (reachesLater(action) ? ''
  : ', or its start for the first occurrence, whose row has no recurrenceId');

/** Left out where a refusal lists every part, open or not. */
export const FROM_ADVICE = ': use occurrence for one or series for all';
