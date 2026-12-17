import { M365BrowserSession } from './browser.mjs';
import {
  listTeamsChats,
  readTeamsChat,
  draftOrSendTeamsMessage,
} from './teams.mjs';
import {
  listOutlookFolders,
  createOutlookFolder,
  listOutlookEmails,
  groupOutlookEmails,
  manageOutlookEmails,
  searchOutlookEmails,
  readOutlookEmail,
  replyOrForwardOutlookEmail,
  draftOrSendOutlookEmail,
} from './outlook-mail.mjs';
import {
  listCalendarEvents,
  createOrDraftCalendarEvent,
} from './outlook-calendar.mjs';
import { startMcpServer } from './mcp.mjs';
import { startRelayServer, DEFAULT_RELAY_PORT } from './relay.mjs';
import { tryExtensionRpc } from './relay-client.mjs';
import {
  detectChromeExtensionIds,
  disableAutoStart,
  enableAutoStart,
  getServiceStatus,
  installNativeMessagingHost,
  readRelayLogs,
  restartRelayService,
  startRelayService,
  stopRelayService,
  uninstallNativeMessagingHost,
} from './service.mjs';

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
  console.log(`m365-lite — Local Browser Bridge CLI, MCP Server & Extension Relay

Usage:
  m365-lite relay [--port 3865]                     Start Local Relay in foreground
  m365-lite service <install|uninstall|start|stop|restart|status|enable-autostart|disable-autostart|logs> [--json]
  m365-lite login                                   Open Chrome to sign in once (for Playwright fallback)
  m365-lite status                                  Check connection / auth status for Teams & Outlook
  m365-lite mcp [--headed]                          Start MCP stdio server for AI agents

  m365-lite teams chats [--query "..."] [--limit 20]
  m365-lite teams read --chat "..." [--limit 20]
  m365-lite teams send --chat "..." --message "..." [--send]

  m365-lite mail list [--folder inbox|drafts|sent|<custom>] [--unread] [--limit 20]
  m365-lite mail search --query "..." [--limit 15]
  m365-lite mail read [--conv-id "..."] [--query "..."] [--index 0]
  m365-lite mail folders
  m365-lite mail create-folder --name "Invoices"
  m365-lite mail group [--by sender|domain|subject|category|read_status] [--folder inbox] [--unread] [--limit 40]
  m365-lite mail manage --action mark_read|mark_unread|archive|delete|flag|unflag|pin|unpin|move|categorize (--conv-ids "id1,id2" | --query "...") [--folder "..."] [--category "..."] [--limit 10] [--dry-run]
  m365-lite mail reply|reply-all|forward (--conv-id "..." | --query "..." | --index 0) [--to "..."] --body "..." [--send]
  m365-lite mail compose --to "..." [--cc "..."] --subject "..." --body "..." [--send]

  m365-lite calendar list [--view day|workweek|week|month]
  m365-lite calendar create --title "..." --start ISO --end ISO [--attendees "a@x,b@x"] [--location "..."] [--body "..."] [--save]

  m365-lite debug [teams|mail|calendar]             Dump detected DOM landmarks

Global flags:
  --headed     Show browser window while running Playwright fallback
  --no-relay   Bypass Local Relay and force Playwright directly
`);
}

// Human-readable service summary (use --json for the raw object).
function printServiceSummary(res) {
  const svc = res.service && typeof res.service === 'object' ? { ...res, ...res.service } : res;
  const mark = (v) => (v ? 'yes' : 'no');
  if (svc.ok === false && svc.error) console.log(`Error:          ${svc.error}`);
  if (svc.running !== undefined) {
    console.log(`Relay:          ${svc.running ? `running on 127.0.0.1:${svc.port ?? ''}` : 'stopped'}`);
  }
  if (svc.autostart !== undefined) console.log(`Start on login: ${mark(svc.autostart)}`);
  if (svc.nativeHostInstalled !== undefined) console.log(`Native Helper:  ${mark(svc.nativeHostInstalled)}`);
  if (svc.extensionConnected !== undefined) {
    console.log(`Extension:      ${svc.extensionConnected ? 'connected' : 'not connected (open Teams/Outlook + enable Local Relay in Settings)'}`);
  }
  if (Array.isArray(svc.installedClis)) console.log(`AI CLIs:        ${svc.installedClis.join(', ') || 'none'}`);
  if (svc.logFile) console.log(`Log:            ${svc.logFile}`);
  if (Array.isArray(svc.lines)) console.log(svc.lines.join('\n'));
}

async function callWithRelay(method, params, fallbackFn, forceNoRelay = false) {
  if (!forceNoRelay) {
    const relayed = await tryExtensionRpc(method, params);
    if (relayed.used) {
      return { _transport: 'extension-relay', ...relayed.data };
    }
  }
  const result = await fallbackFn();
  return { _transport: 'playwright', ...result };
}

export async function runCli(argv = process.argv.slice(2)) {
  const { positionals, flags } = parseArgs(argv);
  const [group, action] = positionals;

  if (!group || group === 'help' || flags.help || flags.h) {
    printHelp();
    return;
  }

  if (group === 'service') {
    const port = flags.port ? Number(flags.port) : DEFAULT_RELAY_PORT;
    let res;
    if (action === 'status' || !action) {
      res = await getServiceStatus({ port });
    } else if (action === 'start') {
      res = await startRelayService({ port });
    } else if (action === 'stop') {
      res = await stopRelayService({ port });
    } else if (action === 'restart') {
      res = await restartRelayService({ port });
    } else if (action === 'enable-autostart') {
      res = await enableAutoStart({ port });
    } else if (action === 'disable-autostart') {
      res = await disableAutoStart({ port });
    } else if (action === 'logs') {
      res = readRelayLogs(flags.lines ? Number(flags.lines) : 40);
    } else if (action === 'detect-ext') {
      res = { ok: true, extensionIds: detectChromeExtensionIds() };
    } else if (action === 'install') {
      const ids = flags['extension-id']
        ? String(flags['extension-id']).split(',').map((s) => s.trim()).filter(Boolean)
        : [];
      const nativeRes = installNativeMessagingHost({ extensionIds: ids });
      const autoRes = flags['no-autostart'] ? null : await enableAutoStart({ port });
      const startRes = flags['no-start'] ? null : await startRelayService({ port });
      res = { ok: true, nativeHost: nativeRes, autostart: autoRes?.autostart ?? false, service: startRes };
    } else if (action === 'uninstall') {
      const stopRes = await stopRelayService({ port });
      const autoRes = await disableAutoStart({ port });
      const nativeRes = uninstallNativeMessagingHost();
      res = { ok: true, stopped: stopRes.stopped, autostart: autoRes.autostart, nativeHost: nativeRes };
    } else {
      throw new Error(`Unknown service action: ${action}`);
    }
    if (!flags.json && (flags.pretty || process.stdout.isTTY)) {
      printServiceSummary(res);
    } else {
      console.log(JSON.stringify(res, null, 2));
    }
    return;
  }

  if (group === 'relay') {
    const port = flags.port ? Number(flags.port) : DEFAULT_RELAY_PORT;
    const relay = await startRelayServer({ port });
    let shuttingDown = false;
    const shutdown = async () => {
      if (shuttingDown) {
        process.exit(1);
      }
      shuttingDown = true;
      console.error("\n[m365-relay] Shutting down...");
      await relay.close();
      process.exit(0);
    };
    process.on('SIGINT', shutdown);
    process.on('SIGTERM', shutdown);
    return;
  }

  const headless = !flags.headed;
  const forceNoRelay = Boolean(flags['no-relay']);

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
      result = await callWithRelay('m365_status', {}, () => session.checkStatus(), forceNoRelay);
    } else if (group === 'debug') {
      const target = action || 'teams';
      result = await callWithRelay('m365_debug_dom', { target }, () => session.debugDom(target), forceNoRelay);
    } else if (group === 'teams') {
      if (action === 'chats' || action === 'list') {
        const params = {
          limit: flags.limit ? Number(flags.limit) : 20,
          query: flags.query || '',
        };
        result = await callWithRelay('teams_list_chats', params, () => listTeamsChats(session, params), forceNoRelay);
      } else if (action === 'read') {
        const params = {
          chatName: flags.chat || positionals[2],
          limit: flags.limit ? Number(flags.limit) : 20,
        };
        result = await callWithRelay('teams_read_chat', params, () => readTeamsChat(session, params), forceNoRelay);
      } else if (action === 'send' || action === 'draft') {
        const params = {
          chatName: flags.chat,
          message: flags.message,
          confirmSend: Boolean(flags.send),
        };
        result = await callWithRelay(
          'teams_send_message',
          params,
          () => draftOrSendTeamsMessage(session, params),
          forceNoRelay
        );
      } else {
        throw new Error(`Unknown teams subcommand: ${action || '(missing)'}`);
      }
    } else if (group === 'mail') {
      if (action === 'list') {
        const params = {
          folder: flags.folder || 'inbox',
          unreadOnly: Boolean(flags.unread),
          limit: flags.limit ? Number(flags.limit) : 20,
        };
        result = await callWithRelay('mail_list_emails', params, () => listOutlookEmails(session, params), forceNoRelay);
      } else if (action === 'search') {
        const params = {
          query: flags.query || positionals[2],
          limit: flags.limit ? Number(flags.limit) : 15,
        };
        result = await callWithRelay('mail_search_emails', params, () => searchOutlookEmails(session, params), forceNoRelay);
      } else if (action === 'read') {
        const params = {
          convId: flags['conv-id'] || '',
          query: flags.query || '',
          index: flags.index !== undefined ? Number(flags.index) : 0,
        };
        result = await callWithRelay('mail_read_email', params, () => readOutlookEmail(session, params), forceNoRelay);
      } else if (action === 'folders') {
        result = await callWithRelay('mail_list_folders', {}, () => listOutlookFolders(session), forceNoRelay);
      } else if (action === 'create-folder') {
        const params = { name: flags.name || positionals[2] };
        result = await callWithRelay(
          'mail_create_folder',
          params,
          () => createOutlookFolder(session, params),
          forceNoRelay
        );
      } else if (action === 'group') {
        const params = {
          folder: flags.folder || 'inbox',
          groupBy: flags['group-by'] || flags.by || 'sender',
          unreadOnly: Boolean(flags.unread),
          flaggedOnly: Boolean(flags.flagged),
          hasAttachment: Boolean(flags.attachment),
          senderFilter: flags.sender || '',
          subjectFilter: flags.subject || '',
          limit: flags.limit ? Number(flags.limit) : 40,
        };
        result = await callWithRelay(
          'mail_group_emails',
          params,
          () => groupOutlookEmails(session, params),
          forceNoRelay
        );
      } else if (action === 'manage') {
        const convIds = flags['conv-ids']
          ? String(flags['conv-ids']).split(',').map((x) => x.trim()).filter(Boolean)
          : flags['conv-id']
            ? [String(flags['conv-id']).trim()]
            : [];
        const params = {
          action: flags.action || positionals[2],
          convIds,
          query: flags.query || '',
          limit: flags.limit ? Number(flags.limit) : 10,
          targetFolder: flags.folder || flags.to || '',
          category: flags.category || '',
          dryRun: Boolean(flags['dry-run']),
        };
        result = await callWithRelay(
          'mail_manage_emails',
          params,
          () => manageOutlookEmails(session, params),
          forceNoRelay
        );
      } else if (action === 'reply' || action === 'reply-all' || action === 'forward') {
        const mode = action === 'reply-all' ? 'reply_all' : action;
        const params = {
          convId: flags['conv-id'] || '',
          query: flags.query || '',
          index: flags.index !== undefined ? Number(flags.index) : 0,
          mode,
          to: flags.to || '',
          body: flags.body || '',
          confirmSend: Boolean(flags.send),
        };
        result = await callWithRelay(
          'mail_reply_or_forward',
          params,
          () => replyOrForwardOutlookEmail(session, params),
          forceNoRelay
        );
      } else if (action === 'compose' || action === 'draft' || action === 'send') {
        const params = {
          to: flags.to,
          cc: flags.cc || '',
          subject: flags.subject || '',
          body: flags.body || '',
          confirmSend: Boolean(flags.send),
        };
        result = await callWithRelay(
          'mail_draft_or_send',
          params,
          () => draftOrSendOutlookEmail(session, params),
          forceNoRelay
        );
      } else {
        throw new Error(`Unknown mail subcommand: ${action || '(missing)'}`);
      }
    } else if (group === 'calendar') {
      if (action === 'list') {
        const params = {
          view: flags.view || 'week',
          limit: flags.limit ? Number(flags.limit) : 40,
        };
        result = await callWithRelay('calendar_list_events', params, () => listCalendarEvents(session, params), forceNoRelay);
      } else if (action === 'create' || action === 'draft') {
        const attendees = flags.attendees
          ? String(flags.attendees)
              .split(',')
              .map((s) => s.trim())
              .filter(Boolean)
          : [];
        const params = {
          title: flags.title,
          startIso: flags.start,
          endIso: flags.end,
          attendees,
          location: flags.location || '',
          body: flags.body || '',
          confirmSave: Boolean(flags.save),
        };
        result = await callWithRelay(
          'calendar_create_event',
          params,
          () => createOrDraftCalendarEvent(session, params),
          forceNoRelay
        );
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
