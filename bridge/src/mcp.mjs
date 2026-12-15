import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { M365BrowserSession } from './browser.mjs';
import {
  listTeamsChats,
  readTeamsChat,
  draftOrSendTeamsMessage,
} from './teams.mjs';
import {
  listOutlookEmails,
  searchOutlookEmails,
  readOutlookEmail,
  draftOrSendOutlookEmail,
} from './outlook-mail.mjs';
import {
  listCalendarEvents,
  createOrDraftCalendarEvent,
} from './outlook-calendar.mjs';
import { tryExtensionRpc } from './relay-client.mjs';

function ok(data) {
  return {
    content: [{ type: 'text', text: JSON.stringify(data, null, 2) }],
  };
}

function fail(err) {
  return {
    isError: true,
    content: [
      {
        type: 'text',
        text: JSON.stringify(
          { error: err instanceof Error ? err.message : String(err) },
          null,
          2
        ),
      },
    ],
  };
}

async function runWithRelayFallback(method, params, playwrightFallback) {
  const relayed = await tryExtensionRpc(method, params);
  if (relayed.used) {
    return { _transport: 'extension-relay', ...relayed.data };
  }
  const result = await playwrightFallback();
  return { _transport: 'playwright', ...result };
}

export async function startMcpServer({ headless = true } = {}) {
  const session = new M365BrowserSession({ headless, keepAlive: true });

  const server = new McpServer({
    name: 'm365-lite',
    version: '2.0.0',
  });

  server.tool(
    'm365_status',
    'Check whether Microsoft Teams and Outlook Web are connected (via Chrome Extension Relay if active, or persistent Playwright profile).',
    {},
    async () => {
      try {
        return ok(
          await runWithRelayFallback('m365_status', {}, () => session.checkStatus())
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'teams_list_chats',
    'List recent Microsoft Teams 1:1 and Group chats from the chat rail.',
    {
      limit: z.number().int().min(1).max(60).optional().default(20),
      query: z.string().optional().default('').describe('Optional substring filter on chat name or preview'),
    },
    async ({ limit, query }) => {
      try {
        return ok(
          await runWithRelayFallback('teams_list_chats', { limit, query }, () =>
            listTeamsChats(session, { limit, query })
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'teams_read_chat',
    'Open a Teams 1:1 or Group chat by name and return the latest messages.',
    {
      chatName: z.string().min(1).describe('Name (or partial match) of the chat or group chat'),
      limit: z.number().int().min(1).max(60).optional().default(20),
    },
    async ({ chatName, limit }) => {
      try {
        return ok(
          await runWithRelayFallback('teams_read_chat', { chatName, limit }, () =>
            readTeamsChat(session, { chatName, limit })
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'teams_send_message',
    'Draft (default) or send a message in a Teams 1:1 or Group chat. Keep confirmSend=false unless the user explicitly approved sending.',
    {
      chatName: z.string().min(1),
      message: z.string().min(1),
      confirmSend: z
        .boolean()
        .optional()
        .default(false)
        .describe('False (default) prepares draft only; true clicks Send.'),
    },
    async ({ chatName, message, confirmSend }) => {
      try {
        return ok(
          await runWithRelayFallback(
            'teams_send_message',
            { chatName, message, confirmSend },
            () => draftOrSendTeamsMessage(session, { chatName, message, confirmSend })
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'mail_list_emails',
    'List recent emails from Outlook Web (inbox, drafts, or sent).',
    {
      folder: z.enum(['inbox', 'drafts', 'sent']).optional().default('inbox'),
      unreadOnly: z.boolean().optional().default(false),
      limit: z.number().int().min(1).max(50).optional().default(20),
    },
    async ({ folder, unreadOnly, limit }) => {
      try {
        return ok(
          await runWithRelayFallback(
            'mail_list_emails',
            { folder, unreadOnly, limit },
            () => listOutlookEmails(session, { folder, unreadOnly, limit })
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'mail_search_emails',
    'Search emails in Outlook Web by keyword, sender, or subject.',
    {
      query: z.string().min(1),
      limit: z.number().int().min(1).max(40).optional().default(15),
    },
    async ({ query, limit }) => {
      try {
        return ok(
          await runWithRelayFallback('mail_search_emails', { query, limit }, () =>
            searchOutlookEmails(session, { query, limit })
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'mail_read_email',
    'Open an email thread in Outlook Web and extract its subject and message bodies.',
    {
      convId: z.string().optional().default('').describe('Conversation ID from mail_list_emails / mail_search_emails'),
      query: z.string().optional().default('').describe('Fallback text match on subject or sender'),
      index: z.number().int().min(0).optional().default(0).describe('Fallback row index (0 = top email)'),
    },
    async ({ convId, query, index }) => {
      try {
        return ok(
          await runWithRelayFallback('mail_read_email', { convId, query, index }, () =>
            readOutlookEmail(session, { convId, query, index })
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'mail_draft_or_send',
    'Create a real Draft in Outlook Web (default) or send an email immediately when confirmSend=true.',
    {
      to: z.string().min(1).describe('Recipient email address(es), comma-separated'),
      cc: z.string().optional().default(''),
      subject: z.string().min(1),
      body: z.string().min(1),
      confirmSend: z
        .boolean()
        .optional()
        .default(false)
        .describe('False (default) saves a Draft in Outlook; true clicks Send.'),
    },
    async ({ to, cc, subject, body, confirmSend }) => {
      try {
        return ok(
          await runWithRelayFallback(
            'mail_draft_or_send',
            { to, cc, subject, body, confirmSend },
            () => draftOrSendOutlookEmail(session, { to, cc, subject, body, confirmSend })
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'calendar_list_events',
    'List visible events from Outlook Web Calendar.',
    {
      view: z.enum(['day', 'workweek', 'week', 'month']).optional().default('week'),
      limit: z.number().int().min(1).max(100).optional().default(40),
    },
    async ({ view, limit }) => {
      try {
        return ok(
          await runWithRelayFallback('calendar_list_events', { view, limit }, () =>
            listCalendarEvents(session, { view, limit })
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'calendar_create_event',
    'Prepare a draft calendar event (default) or save/send invite in Outlook Web when confirmSave=true.',
    {
      title: z.string().min(1),
      startIso: z.string().min(1).describe('ISO 8601 start datetime, e.g. 2026-12-05T10:00:00+07:00'),
      endIso: z.string().min(1).describe('ISO 8601 end datetime, e.g. 2026-12-05T11:00:00+07:00'),
      attendees: z.array(z.string()).optional().default([]),
      location: z.string().optional().default(''),
      body: z.string().optional().default(''),
      confirmSave: z
        .boolean()
        .optional()
        .default(false)
        .describe('False (default) prepares form/deeplink without saving; true clicks Save/Send.'),
    },
    async ({ title, startIso, endIso, attendees, location, body, confirmSave }) => {
      try {
        return ok(
          await runWithRelayFallback(
            'calendar_create_event',
            { title, startIso, endIso, attendees, location, body, confirmSave },
            () =>
              createOrDraftCalendarEvent(session, {
                title,
                startIso,
                endIso,
                attendees,
                location,
                body,
                confirmSave,
              })
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  server.tool(
    'm365_debug_dom',
    'Inspect detected DOM landmarks on Teams, Outlook Mail, or Outlook Calendar for troubleshooting selectors.',
    {
      target: z.enum(['teams', 'mail', 'calendar']).optional().default('teams'),
    },
    async ({ target }) => {
      try {
        return ok(
          await runWithRelayFallback('m365_debug_dom', { target }, () =>
            session.debugDom(target)
          )
        );
      } catch (err) {
        return fail(err);
      }
    }
  );

  const cleanup = async () => {
    await session.close();
    process.exit(0);
  };
  process.on('SIGINT', cleanup);
  process.on('SIGTERM', cleanup);

  const transport = new StdioServerTransport();
  await server.connect(transport);
}

if (import.meta.url === `file://${process.argv[1]}`) {
  const headed = process.argv.includes('--headed');
  startMcpServer({ headless: !headed }).catch((err) => {
    console.error('[m365-lite mcp] fatal:', err);
    process.exit(1);
  });
}
