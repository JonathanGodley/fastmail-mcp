// Reading one unfolded iCalendar content line, shared by `caldav-client.ts` and
// `calendar-reminders.ts`. Not in `caldav-client.ts`, which imports `calendar-reminders.ts`: that
// would be an import cycle.

/**
 * The first colon outside quotes: the parameter/value boundary. A quoted parameter value can
 * hold colons (DELEGATED-FROM="mailto:boss@example.com").
 */
export function findValueBoundary(line: string): number {
  let inQuote = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      inQuote = !inQuote;
    } else if (ch === ':' && !inQuote) {
      return i;
    }
  }
  return -1;
}

/** A property line split at its unquoted semicolons up to the value: `head` is [name, ...params]. */
export function splitPropertyLine(text: string): { head: string[]; value: string } | undefined {
  const boundary = findValueBoundary(text);
  if (boundary === -1) return undefined;
  const head: string[] = [];
  let current = '';
  let inQuote = false;
  for (const ch of text.slice(0, boundary)) {
    if (ch === '"') inQuote = !inQuote;
    if (ch === ';' && !inQuote) {
      head.push(current);
      current = '';
    } else {
      current += ch;
    }
  }
  head.push(current);
  return { head, value: text.slice(boundary + 1) };
}
