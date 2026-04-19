---
name: m365-cli
description: Microsoft 365 CLI for Teams, Outlook, and Calendar access from the terminal
---

# M365 CLI

A TypeScript CLI that connects to Microsoft 365 via Graph API. Manage Teams messages, Outlook mail, and Calendar events from your terminal.

## Prerequisites

- Node.js 20+
- An Entra ID app registration with public client flow enabled
- Scopes: User.Read, Mail.ReadWrite, Mail.Send, Calendars.ReadWrite, Team.ReadBasic.All, ChannelMessage.Send, Chat.ReadWrite, Presence.Read

## Setup

```bash
m365 auth setup --client-id <YOUR_ENTRA_APP_CLIENT_ID>
m365 auth login
```

## Command Groups

| Group | Commands |
|-------|---------|
| `auth` | setup, login, status, logout |
| `status` | Quick dashboard: presence + unread + next meeting |
| `mail` | inbox, read, send, reply, forward, delete |
| `cal` | today, week, read, create, accept, decline, delete |
| `teams` | list, channels, read, send, chats, chat-read, chat-send, presence |

## Usage Examples

```bash
# Check everything at a glance
m365 status

# Read your inbox (top 10 unread)
m365 mail inbox --unread

# Send an email
m365 mail send --to colleague@company.com --subject "Update" --body "Here's the latest."

# Today's calendar
m365 cal today

# Create a Teams meeting
m365 cal create --subject "Sprint Review" --start "2026-04-20T14:00" --duration 60 --teams

# List your teams
m365 teams list

# Send a channel message
m365 teams send <team-id> <channel-id> "Build is green."
```

## For AI Agents

When using this CLI from an AI agent:
- Always pass `--json` for machine-parseable output
- Check process exit code for success/failure
- Errors in JSON mode return `{ "error": "...", "code": "..." }`
- IDs in JSON output can be passed to subsequent commands

```bash
m365 --json mail inbox --unread
m365 --json cal today
m365 --json teams list
```
