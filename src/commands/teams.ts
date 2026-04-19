import { Command } from "commander";
import chalk from "chalk";
import { initMsal } from "../auth/msal.js";
import { getConfig } from "../utils/config.js";
import { handleError } from "../utils/errors.js";
import { outputTable, truncate, formatDate, stripHtml, success, error } from "../utils/format.js";
import {
  listJoinedTeams,
  listChannels,
  listChannelMessages,
  sendChannelMessage,
  listChats,
  listChatMessages,
  sendChatMessage,
  getPresence,
} from "../graph/teams.js";

function ensureAuth(): void {
  const clientId = getConfig("clientId");
  const tenantId = getConfig("tenantId");
  if (!clientId) throw new Error("Not configured. Run `m365 auth setup` first.");
  initMsal(clientId, tenantId);
}

export function registerTeamsCommands(program: Command): void {
  const teams = program.command("teams").description("Microsoft Teams operations");

  // m365 teams list
  teams
    .command("list")
    .description("List your teams")
    .action(
      handleError(async (_opts: unknown, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const items = await listJoinedTeams();

        outputTable(
          ["Name", "ID", "Archived"],
          items.map((t) => [
            t.displayName,
            chalk.dim(t.id),
            t.isArchived ? chalk.yellow("Yes") : "",
          ]),
          { json: isJson }
        );
      })
    );

  // m365 teams channels <teamId>
  teams
    .command("channels <teamId>")
    .description("List channels in a team")
    .action(
      handleError(async (teamId: string, _opts: unknown, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const items = await listChannels(teamId);

        outputTable(
          ["Channel", "ID", "Type"],
          items.map((c) => [
            c.displayName,
            chalk.dim(c.id),
            c.membershipType ?? "standard",
          ]),
          { json: isJson }
        );
      })
    );

  // m365 teams read <teamId> <channelId>
  teams
    .command("read <teamId> <channelId>")
    .description("Read recent messages from a channel")
    .option("-n, --count <n>", "Number of messages", "10")
    .action(
      handleError(async (teamId: string, channelId: string, opts: { count: string }, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const messages = await listChannelMessages(teamId, channelId, parseInt(opts.count));

        outputTable(
          ["Time", "From", "Message"],
          messages
            .filter((m) => m.body?.content)
            .map((m) => [
              formatDate(m.createdDateTime),
              m.from?.user?.displayName ?? chalk.dim("system"),
              truncate(stripHtml(m.body.content), 60),
            ]),
          { json: isJson }
        );
      })
    );

  // m365 teams send <teamId> <channelId> <message>
  teams
    .command("send <teamId> <channelId> <message>")
    .description("Send a message to a channel")
    .action(
      handleError(async (teamId: string, channelId: string, message: string) => {
        ensureAuth();
        await sendChannelMessage(teamId, channelId, message);
        success("Message sent.");
      })
    );

  // m365 teams chats
  teams
    .command("chats")
    .description("List recent chats")
    .option("-n, --count <n>", "Number of chats", "20")
    .action(
      handleError(async (opts: { count: string }, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const chats = await listChats(parseInt(opts.count));

        outputTable(
          ["Type", "Topic", "Last Updated", "ID"],
          chats.map((c) => [
            c.chatType,
            c.topic ?? chalk.dim("(untitled)"),
            formatDate(c.lastUpdatedDateTime),
            chalk.dim(c.id),
          ]),
          { json: isJson }
        );
      })
    );

  // m365 teams chat-read <chatId>
  teams
    .command("chat-read <chatId>")
    .description("Read messages from a chat")
    .option("-n, --count <n>", "Number of messages", "10")
    .action(
      handleError(async (chatId: string, opts: { count: string }, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const messages = await listChatMessages(chatId, parseInt(opts.count));

        outputTable(
          ["Time", "From", "Message"],
          messages
            .filter((m) => m.body?.content)
            .map((m) => [
              formatDate(m.createdDateTime),
              m.from?.user?.displayName ?? chalk.dim("system"),
              truncate(stripHtml(m.body.content), 60),
            ]),
          { json: isJson }
        );
      })
    );

  // m365 teams chat-send <chatId> <message>
  teams
    .command("chat-send <chatId> <message>")
    .description("Send a message to a chat")
    .action(
      handleError(async (chatId: string, message: string) => {
        ensureAuth();
        await sendChatMessage(chatId, message);
        success("Message sent.");
      })
    );

  // m365 teams presence
  teams
    .command("presence")
    .description("Show your current presence status")
    .action(
      handleError(async (_opts: unknown, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const presence = await getPresence();

        if (isJson) {
          console.log(JSON.stringify(presence, null, 2));
        } else {
          const color =
            presence.availability === "Available"
              ? chalk.green
              : presence.availability === "Busy"
              ? chalk.red
              : chalk.yellow;
          console.log(`  Status: ${color(presence.availability)}`);
          console.log(`  Activity: ${presence.activity}`);
        }
      })
    );
}
