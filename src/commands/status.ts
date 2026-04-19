import { Command } from "commander";
import chalk from "chalk";
import { initMsal, getToken } from "../auth/msal.js";
import { getConfig } from "../utils/config.js";
import { handleError } from "../utils/errors.js";
import { getMe } from "../graph/user.js";
import { getPresence, listChats } from "../graph/teams.js";
import { listInbox } from "../graph/mail.js";
import { listEventsToday } from "../graph/calendar.js";
import { formatDate, truncate, stripHtml } from "../utils/format.js";

function ensureAuth(): void {
  const clientId = getConfig("clientId");
  const tenantId = getConfig("tenantId");
  if (!clientId) throw new Error("Not configured. Run `m365 auth setup` first.");
  initMsal(clientId, tenantId);
}

export function registerStatusCommand(program: Command): void {
  // m365 status
  program
    .command("status")
    .description("Quick overview: presence, unread mail, next meeting")
    .action(
      handleError(async (_opts: unknown, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.opts().json;

        // Validate auth
        await getToken();

        // Fetch everything in parallel
        const [me, presence, inbox, events] = await Promise.all([
          getMe().catch(() => null),
          getPresence().catch(() => null),
          listInbox(50, true).catch(() => []),
          listEventsToday().catch(() => []),
        ]);

        if (isJson) {
          console.log(
            JSON.stringify(
              {
                user: me,
                presence,
                unreadCount: inbox.length,
                todayEvents: events.length,
                nextEvent: events[0] ?? null,
              },
              null,
              2
            )
          );
          return;
        }

        console.log();

        // User
        if (me) {
          console.log(
            `  ${chalk.bold(me.displayName)}  ${chalk.dim(me.mail ?? me.userPrincipalName)}`
          );
        }

        // Presence
        if (presence) {
          const color =
            presence.availability === "Available"
              ? chalk.green
              : presence.availability === "Busy"
              ? chalk.red
              : presence.availability === "DoNotDisturb"
              ? chalk.magenta
              : chalk.yellow;
          console.log(`  ${color("●")} ${presence.availability} (${presence.activity})`);
        }

        console.log();

        // Unread mail
        const unread = inbox.length;
        if (unread > 0) {
          console.log(`  ${chalk.blue("✉")}  ${chalk.bold(String(unread))} unread emails`);
          // Show top 3
          inbox.slice(0, 3).forEach((m) => {
            const from = m.from?.emailAddress?.name ?? m.from?.emailAddress?.address ?? "unknown";
            console.log(
              `     ${chalk.dim(formatDate(m.receivedDateTime))}  ${from}: ${truncate(m.subject, 40)}`
            );
          });
        } else {
          console.log(`  ${chalk.green("✉")}  Inbox zero.`);
        }

        console.log();

        // Today's events
        if (events.length > 0) {
          console.log(`  ${chalk.yellow("📅")}  ${events.length} events today`);
          events.slice(0, 5).forEach((e) => {
            const time = e.isAllDay
              ? "All day"
              : new Date(e.start.dateTime).toLocaleTimeString(undefined, {
                  hour: "2-digit",
                  minute: "2-digit",
                });
            const teamsTag = e.isOnlineMeeting ? chalk.blue(" [Teams]") : "";
            console.log(`     ${chalk.dim(time)}  ${e.subject}${teamsTag}`);
          });
        } else {
          console.log(`  ${chalk.green("📅")}  No meetings today.`);
        }

        console.log();
      })
    );
}
