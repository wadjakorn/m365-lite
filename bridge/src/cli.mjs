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
import { startMcpServer } from './mcp.mjs';

function parseArgs(argv) {
  const positionals = [];
  const flags = {};
  for (let i = 0; i < argv.length; i++) {
    const token = argv[i];
    if (token.startsWith('--')) {
      const eq = token.indexOf('=');
      if (eq !== -1) {
        flags[token.slice(2, eq)] = token.slice(eq + 1);
      } else {
        const key = token.slice(2);
        const next = argv[i + 1];
        if (next && !next.startsWith('--')) {
          flags[key] = next;
          i++;
        } else {
          flags[key] = true;
        }
      }
    } else {
      positionals.push(token);
    }
  }
  return { positionals, flags };
}

function printHelp() {
  console.log(`m365-lite — Local Browser Bridge CLI & MCP Server (Teams + Outlook Mail & Calendar)

Usage:
  m365-lite login                                   Open Chrome to sign in once (Teams + Outlook)
  m365-lite status                                  Check auth status for Teams & Outlook
  m365-lite mcp [--headed]                          Start MCP stdio server for AI agents

  m365-lite teams chats [--query "..."] [--limit 20]
  m365-lite teams read --chat "..." [--limit 20]
  m365-lite teams send --chat "..." --message "..." [--send]

  m365-lite mail list [--folder inbox|drafts|sent] [--unread] [--limit 20]
  m365-lite mail search --query "..." [--limit 15]
  m365-lite mail read [--conv-id "..."] [--query "..."] [--index 0]
  m365-lite mail compose --to "..." [--cc "..."] --subject "..." --body "..." [--send]

  m365-lite calendar list [--view day|workweek|week|month]
  m365-lite calendar create --title "..." --start ISO --end ISO [--attendees "a@x,b@x"] [--location "..."] [--body "..."] [--save]

  m365-lite debug [teams|mail|calendar]             Dump detected DOM landmarks

Global flags:
  --headed     Show browser window while running command
`);
}

export async function runCli(argv = process.argv.slice(2)) {
  const { positionals, flags } = parseArgs(argv);
  const [group, action] = positionals;

  if (!group || group === 'help' || flags.help || flags.h) {
    printHelp();
    return;
  }

  const headless = !flags.headed;

  if (group === 'mcp') {
    await startMcpServer({ headless });
    return;
  }

  const session = new M365BrowserSession({ headless, keepAlive: false });

  try {
    let result;

    if (group === 'login') {
      await session.interactiveLogin();
      console.log(JSON.stringify({ ok: true, message: 'Login session closed & saved.' }, null, 2));
      return;
    }

    if (group === 'status') {
      result = await session.checkStatus();
    } else if (group === 'debug') {
      result = await session.debugDom(action || 'teams');
    } else if (group === 'teams') {
      if (action === 'chats' || action === 'list') {
        result = await listTeamsChats(session, {
          limit: flags.limit ? Number(flags.limit) : 20,
          query: flags.query || '',
        });
      } else if (action === 'read') {
        result = await readTeamsChat(session, {
          chatName: flags.chat || positionals[2],
          limit: flags.limit ? Number(flags.limit) : 20,
        });
      } else if (action === 'send' || action === 'draft') {
        result = await draftOrSendTeamsMessage(session, {
          chatName: flags.chat,
          message: flags.message,
          confirmSend: Boolean(flags.send),
        });
      } else {
        throw new Error(`Unknown teams subcommand: ${action || '(missing)'}`);
      }
    } else if (group === 'mail') {
      if (action === 'list') {
        result = await listOutlookEmails(session, {
          folder: flags.folder || 'inbox',
          unreadOnly: Boolean(flags.unread),
          limit: flags.limit ? Number(flags.limit) : 20,
        });
      } else if (action === 'search') {
        result = await searchOutlookEmails(session, {
          query: flags.query || positionals[2],
          limit: flags.limit ? Number(flags.limit) : 15,
        });
      } else if (action === 'read') {
        result = await readOutlookEmail(session, {
          convId: flags['conv-id'] || '',
          query: flags.query || '',
          index: flags.index !== undefined ? Number(flags.index) : 0,
        });
      } else if (action === 'compose' || action === 'draft' || action === 'send') {
        result = await draftOrSendOutlookEmail(session, {
          to: flags.to,
          cc: flags.cc || '',
          subject: flags.subject || '',
          body: flags.body || '',
          confirmSend: Boolean(flags.send),
        });
      } else {
        throw new Error(`Unknown mail subcommand: ${action || '(missing)'}`);
      }
    } else if (group === 'calendar') {
      if (action === 'list') {
        result = await listCalendarEvents(session, {
          view: flags.view || 'week',
          limit: flags.limit ? Number(flags.limit) : 40,
        });
      } else if (action === 'create' || action === 'draft') {
        const attendees = flags.attendees
          ? String(flags.attendees)
              .split(',')
              .map((s) => s.trim())
              .filter(Boolean)
          : [];
        result = await createOrDraftCalendarEvent(session, {
          title: flags.title,
          startIso: flags.start,
          endIso: flags.end,
          attendees,
          location: flags.location || '',
          body: flags.body || '',
          confirmSave: Boolean(flags.save),
        });
      } else {
        throw new Error(`Unknown calendar subcommand: ${action || '(missing)'}`);
      }
    } else {
      throw new Error(`Unknown command: ${group}. Run "m365-lite help".`);
    }

    console.log(JSON.stringify(result, null, 2));
  } finally {
    await session.close();
  }
}
