import { Command } from "commander";
import chalk from "chalk";
import { initMsal } from "../auth/msal.js";
import { getConfig } from "../utils/config.js";
import { handleError } from "../utils/errors.js";
import { outputTable, formatDate, truncate, success, outputObject } from "../utils/format.js";
import {
  listEventsToday,
  listEventsWeek,
  getEvent,
  createEvent,
  deleteEvent,
  acceptEvent,
  declineEvent,
} from "../graph/calendar.js";

function ensureAuth(): void {
  const clientId = getConfig("clientId");
  const tenantId = getConfig("tenantId");
  if (!clientId) throw new Error("Not configured. Run `m365 auth setup` first.");
  initMsal(clientId, tenantId);
}

function formatTime(iso: string): string {
  const d = new Date(iso);
  return d.toLocaleTimeString(undefined, { hour: "2-digit", minute: "2-digit" });
}

function formatEventDay(iso: string): string {
  const d = new Date(iso);
  return d.toLocaleDateString(undefined, { weekday: "short", month: "short", day: "numeric" });
}

export function registerCalendarCommands(program: Command): void {
  const cal = program.command("cal").description("Outlook calendar operations");

  // m365 cal today
  cal
    .command("today")
    .description("Show today's events")
    .action(
      handleError(async (_opts: unknown, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const events = await listEventsToday();

        if (events.length === 0) {
          console.log(chalk.dim("  No events today."));
          return;
        }

        outputTable(
          ["Time", "Event", "Location", "Meeting"],
          events.map((e) => {
            const start = formatTime(e.start.dateTime);
            const end = formatTime(e.end.dateTime);
            const time = e.isAllDay ? "All day" : `${start} - ${end}`;
            return [
              time,
              truncate(e.subject, 35),
              truncate(e.location?.displayName ?? "", 20),
              e.isOnlineMeeting ? chalk.blue("Teams") : "",
            ];
          }),
          { json: isJson }
        );
      })
    );

  // m365 cal week
  cal
    .command("week")
    .description("Show this week's events")
    .action(
      handleError(async (_opts: unknown, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const events = await listEventsWeek();

        if (events.length === 0) {
          console.log(chalk.dim("  No events this week."));
          return;
        }

        outputTable(
          ["Day", "Time", "Event", "Location"],
          events.map((e) => {
            const start = formatTime(e.start.dateTime);
            const end = formatTime(e.end.dateTime);
            const time = e.isAllDay ? "All day" : `${start} - ${end}`;
            return [
              formatEventDay(e.start.dateTime),
              time,
              truncate(e.subject, 35),
              truncate(e.location?.displayName ?? "", 20),
            ];
          }),
          { json: isJson }
        );
      })
    );

  // m365 cal read <id>
  cal
    .command("read <eventId>")
    .description("View event details")
    .action(
      handleError(async (eventId: string, _opts: unknown, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const event = await getEvent(eventId);

        if (isJson) {
          console.log(JSON.stringify(event, null, 2));
          return;
        }

        console.log();
        outputObject({
          "Subject": event.subject,
          "Start": `${formatEventDay(event.start.dateTime)} ${formatTime(event.start.dateTime)}`,
          "End": formatTime(event.end.dateTime),
          "Location": event.location?.displayName ?? "none",
          "Organizer": event.organizer?.emailAddress?.name ?? "unknown",
          "Online": event.isOnlineMeeting ? "Yes (Teams)" : "No",
          "Attendees": event.attendees?.map((a) => a.emailAddress.address).join(", ") ?? "none",
        });
        if (event.bodyPreview) {
          console.log();
          console.log(chalk.dim(event.bodyPreview));
        }
        console.log();
      })
    );

  // m365 cal create --subject <s> --start <dt> --duration <min> [--attendees <a...>] [--location <l>] [--teams]
  cal
    .command("create")
    .description("Create a calendar event")
    .requiredOption("--subject <subject>", "Event subject")
    .requiredOption("--start <datetime>", "Start date/time (e.g. 2026-04-20T14:00)")
    .option("--duration <minutes>", "Duration in minutes", "60")
    .option("--attendees <addresses...>", "Attendee email addresses")
    .option("--location <location>", "Location name")
    .option("--body <text>", "Event description")
    .option("--teams", "Create as a Teams meeting")
    .option("--timezone <tz>", "Time zone", "UTC")
    .action(
      handleError(async (opts: {
        subject: string;
        start: string;
        duration: string;
        attendees?: string[];
        location?: string;
        body?: string;
        teams?: boolean;
        timezone: string;
      }) => {
        ensureAuth();
        const startDate = new Date(opts.start);
        const endDate = new Date(startDate.getTime() + parseInt(opts.duration) * 60000);

        const event = await createEvent(
          opts.subject,
          startDate.toISOString(),
          endDate.toISOString(),
          opts.timezone,
          {
            attendees: opts.attendees,
            location: opts.location,
            body: opts.body,
            isOnlineMeeting: opts.teams,
          }
        );

        success(`Event created: ${event.subject}`);
        if (event.onlineMeetingUrl) {
          console.log(chalk.dim(`  Teams link: ${event.onlineMeetingUrl}`));
        }
      })
    );

  // m365 cal accept <id>
  cal
    .command("accept <eventId>")
    .description("Accept a calendar event")
    .option("--comment <text>", "Optional comment")
    .action(
      handleError(async (eventId: string, opts: { comment?: string }) => {
        ensureAuth();
        await acceptEvent(eventId, opts.comment);
        success("Event accepted.");
      })
    );

  // m365 cal decline <id>
  cal
    .command("decline <eventId>")
    .description("Decline a calendar event")
    .option("--comment <text>", "Optional comment")
    .action(
      handleError(async (eventId: string, opts: { comment?: string }) => {
        ensureAuth();
        await declineEvent(eventId, opts.comment);
        success("Event declined.");
      })
    );

  // m365 cal delete <id>
  cal
    .command("delete <eventId>")
    .description("Delete a calendar event")
    .option("--confirm", "Skip confirmation")
    .action(
      handleError(async (eventId: string, opts: { confirm?: boolean }) => {
        ensureAuth();
        if (!opts.confirm) {
          console.error(chalk.red("✗"), "Use --confirm to delete.");
          return;
        }
        await deleteEvent(eventId);
        success("Event deleted.");
      })
    );
}
