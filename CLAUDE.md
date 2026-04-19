# M365-CLI

Microsoft 365 CLI: Teams, Outlook, Calendar from your terminal. Built with TypeScript, Microsoft Graph API, and MSAL authentication.

## Tech Stack

- **Runtime:** Node.js 22+
- **Language:** TypeScript 5.7 (strict, ESM)
- **CLI framework:** Commander.js
- **Auth:** @azure/msal-node (device code flow, persistent token cache)
- **API:** @microsoft/microsoft-graph-client (Graph API v1.0)
- **Output:** Chalk, cli-table3 for formatted terminal output

## Project Structure

```
M365-CLI/
  src/
    index.ts              # CLI entry point, Commander setup
    auth/
      msal.ts             # MSAL config, device code auth, token cache
    graph/
      client.ts           # Graph client factory, paginated fetch helpers
      teams.ts            # Teams: teams, channels, messages, chats, presence
      mail.ts             # Mail: inbox, send, reply, forward, delete
      calendar.ts         # Calendar: today, week, create, accept, decline
      user.ts             # User profile
    commands/
      auth.ts             # m365 auth setup|login|status|logout
      teams.ts            # m365 teams list|channels|read|send|chats|chat-send|presence
      mail.ts             # m365 mail inbox|read|send|reply|forward|delete
      calendar.ts         # m365 cal today|week|read|create|accept|decline|delete
      status.ts           # m365 status (unified dashboard)
    utils/
      config.ts           # Persistent config (Conf), delta token storage
      format.ts           # Table output, date formatting, HTML stripping
      errors.ts           # Error handler wrapper with JSON mode
    types/
      index.ts            # Graph API response type definitions
  skills/
    SKILL.md              # Claude Code skill definition
```

## Commands

```bash
npm run dev              # Run via tsx
npm run build            # Compile TypeScript
npm start                # Run compiled
npm test                 # Run tests (vitest)

# CLI usage
m365 auth setup --client-id <id>
m365 auth login
m365 status
m365 mail inbox --unread
m365 cal today
m365 teams list
```

## Architecture Decisions

- **Single graph client module** (`graph/client.ts`): All HTTP/Graph calls go through one place. Domain modules (`teams.ts`, `mail.ts`, etc.) never import `fetch` directly.
- **Device code auth**: Best fit for CLI, no browser redirect needed. Tokens persist to `~/.m365-cli/token-cache.json` with file permissions `0o600`.
- **`--json` root flag**: Global flag, not per-command. Enables machine-readable output for AI agent consumption.
- **Error wrapper**: `handleError()` catches all errors and outputs them as JSON `{ error, code }` in JSON mode, or formatted to stderr in human mode.
- **Pagination**: `fetchAll()` automatically follows `@odata.nextLink` up to a configurable max depth.

## Entra ID App Registration

To use this CLI, register an app in Entra ID:
1. Go to https://entra.microsoft.com > App registrations > New
2. Name: "M365 CLI"
3. Supported accounts: "Accounts in any organizational directory" (multi-tenant)
4. Redirect URI: leave blank
5. After creation: Authentication > "Allow public client flows" = Yes
6. API permissions > Microsoft Graph > Delegated: User.Read, Mail.ReadWrite, Mail.Send, Calendars.ReadWrite, Team.ReadBasic.All, ChannelMessage.Send, Chat.ReadWrite, Presence.Read, offline_access
