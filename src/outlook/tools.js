import { z } from 'zod';

/** Parses an optional ISO date string, defaulting to `fallback` when absent. */
function parseDateOrDefault(value, fallback) {
  return value ? new Date(value) : fallback;
}

/** Wraps a JSON-serializable result as MCP tool content. */
function asToolResult(value) {
  return { content: [{ type: 'text', text: JSON.stringify(value, null, 2) }] };
}

/**
 * Registers the calendar/email tools on an MCP server instance. Shared
 * between the stdio entry point (src/index.js, for Claude Code/Desktop) and
 * the HTTP entry point (src/httpServer.js, for remote/browser clients) so
 * both expose identical tool behaviour.
 * @param {import('@modelcontextprotocol/sdk/server/mcp.js').McpServer} server
 * @param {import('./outlookService.js').OutlookCalendarService} calendar
 */
export function registerTools(server, calendar) {
  server.tool(
    'list_events',
    'Lists calendar events (recurring events expanded) between two dates. ' +
      'Defaults to the next 7 days if no range is given.',
    {
      startDate: z.string().optional().describe('ISO date/time, e.g. 2026-12-09. Defaults to now.'),
      endDate: z.string().optional().describe('ISO date/time. Defaults to 7 days after startDate.'),
    },
    async ({ startDate, endDate }) => {
      const start = parseDateOrDefault(startDate, new Date());
      const end = parseDateOrDefault(endDate, new Date(start.getTime() + 7 * 24 * 60 * 60 * 1000));
      const events = await calendar.listEvents(start, end);
      return asToolResult(events);
    }
  );

  server.tool(
    'search_events',
    'Searches events (within an optional date range, default next 90 days) whose title or ' +
      'location contains the given text (case-insensitive).',
    {
      query: z.string().describe('Text to search for in event title/location.'),
      startDate: z.string().optional().describe('ISO date/time. Defaults to now.'),
      endDate: z.string().optional().describe('ISO date/time. Defaults to 90 days after startDate.'),
    },
    async ({ query, startDate, endDate }) => {
      const start = parseDateOrDefault(startDate, new Date());
      const end = parseDateOrDefault(endDate, new Date(start.getTime() + 90 * 24 * 60 * 60 * 1000));
      const events = await calendar.listEvents(start, end);
      const needle = query.toLowerCase();
      const matches = events.filter(
        e => e.title.toLowerCase().includes(needle) || e.location?.toLowerCase().includes(needle)
      );
      return asToolResult(matches);
    }
  );

  server.tool(
    'create_event',
    'Creates a new appointment on the Outlook calendar. Returns the created event including its id.',
    {
      subject: z.string().describe('Event title.'),
      startDate: z.string().describe('ISO date/time the event starts.'),
      endDate: z.string().optional().describe('ISO date/time the event ends. For all-day events, omit and set allDay instead.'),
      location: z.string().optional(),
      body: z.string().optional().describe('Event description/notes.'),
      allDay: z.boolean().optional().describe('Marks this as an all-day event.'),
    },
    async ({ subject, startDate, endDate, location, body, allDay }) => {
      const created = await calendar.createEvent({
        subject,
        start: new Date(startDate),
        end: endDate ? new Date(endDate) : undefined,
        location,
        body,
        allDay,
      });
      return asToolResult(created);
    }
  );

  server.tool(
    'update_event',
    'Updates fields on an existing calendar appointment (found via the id returned by list_events/search_events/create_event). ' +
      'Only the fields provided are changed.',
    {
      id: z.string().describe('The event id (EntryID) to update.'),
      subject: z.string().optional(),
      startDate: z.string().optional().describe('New ISO start date/time.'),
      endDate: z.string().optional().describe('New ISO end date/time.'),
      location: z.string().optional(),
      body: z.string().optional(),
    },
    async ({ id, subject, startDate, endDate, location, body }) => {
      const updated = await calendar.updateEvent({
        id,
        subject,
        start: startDate ? new Date(startDate) : undefined,
        end: endDate ? new Date(endDate) : undefined,
        location,
        body,
      });
      return asToolResult(updated);
    }
  );

  server.tool(
    'delete_event',
    'Permanently deletes a calendar appointment (found via the id returned by list_events/search_events). ' +
      'Confirm with the user before calling this - it cannot be undone through this tool.',
    { id: z.string().describe('The event id (EntryID) to delete.') },
    async ({ id }) => asToolResult(await calendar.deleteEvent(id))
  );

  server.tool(
    'compose_email_draft',
    'Creates a draft email in the Outlook Drafts folder via the signed-in account. ' +
      'This NEVER sends the email - it only saves a draft for the human to review and send themselves from Outlook. ' +
      'There is no way to make this tool actually transmit an email.',
    {
      to: z.string().describe('Recipient email address.'),
      subject: z.string(),
      body: z.string(),
    },
    async ({ to, subject, body }) => asToolResult(await calendar.composeEmailDraft({ to, subject, body }))
  );
}
