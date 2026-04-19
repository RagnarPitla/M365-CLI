import { Command } from "commander";
import chalk from "chalk";
import { initMsal } from "../auth/msal.js";
import { getConfig } from "../utils/config.js";
import { handleError } from "../utils/errors.js";
import {
  outputTable,
  truncate,
  formatDate,
  stripHtml,
  success,
  error,
  outputObject,
} from "../utils/format.js";
import {
  listInbox,
  getMessage,
  sendMail,
  replyToMessage,
  forwardMessage,
  deleteMessage,
  markAsRead,
} from "../graph/mail.js";

function ensureAuth(): void {
  const clientId = getConfig("clientId");
  const tenantId = getConfig("tenantId");
  if (!clientId) throw new Error("Not configured. Run `m365 auth setup` first.");
  initMsal(clientId, tenantId);
}

export function registerMailCommands(program: Command): void {
  const mail = program.command("mail").description("Outlook mail operations");

  // m365 mail inbox
  mail
    .command("inbox")
    .description("Show recent inbox messages")
    .option("-n, --count <n>", "Number of messages", "10")
    .option("-u, --unread", "Show unread only")
    .action(
      handleError(async (opts: { count: string; unread?: boolean }, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const messages = await listInbox(parseInt(opts.count), opts.unread ?? false);

        outputTable(
          ["", "Time", "From", "Subject"],
          messages.map((m) => [
            m.isRead ? " " : chalk.blue("*"),
            formatDate(m.receivedDateTime),
            truncate(m.from?.emailAddress?.name ?? m.from?.emailAddress?.address ?? "", 20),
            truncate(m.subject, 45) + (m.hasAttachments ? chalk.dim(" [+]") : ""),
          ]),
          { json: isJson }
        );

        if (!isJson) {
          const unreadCount = messages.filter((m) => !m.isRead).length;
          if (unreadCount > 0) {
            console.log(chalk.dim(`\n  ${unreadCount} unread`));
          }
        }
      })
    );

  // m365 mail read <id>
  mail
    .command("read <messageId>")
    .description("Read a specific email")
    .action(
      handleError(async (messageId: string, _opts: unknown, cmd: Command) => {
        ensureAuth();
        const isJson = cmd.parent?.parent?.opts().json;
        const msg = await getMessage(messageId);

        // Mark as read
        if (!msg.isRead) {
          await markAsRead(messageId);
        }

        if (isJson) {
          console.log(JSON.stringify(msg, null, 2));
          return;
        }

        console.log();
        outputObject({
          "From": msg.from?.emailAddress
            ? `${msg.from.emailAddress.name} <${msg.from.emailAddress.address}>`
            : "unknown",
          "To": msg.toRecipients
            ?.map((r) => r.emailAddress.address)
            .join(", ") ?? "",
          "Date": formatDate(msg.receivedDateTime),
          "Subject": msg.subject,
          "Attachments": msg.hasAttachments ? "Yes" : "No",
        });
        console.log();
        console.log(stripHtml(msg.body?.content ?? msg.bodyPreview ?? ""));
        console.log();
      })
    );

  // m365 mail send --to <addr> --subject <subj> --body <body>
  mail
    .command("send")
    .description("Send an email")
    .requiredOption("--to <addresses...>", "Recipient email addresses")
    .requiredOption("--subject <subject>", "Email subject")
    .requiredOption("--body <body>", "Email body")
    .option("--html", "Send body as HTML")
    .action(
      handleError(async (opts: {
        to: string[];
        subject: string;
        body: string;
        html?: boolean;
      }) => {
        ensureAuth();
        await sendMail(opts.to, opts.subject, opts.body, opts.html ? "HTML" : "Text");
        success(`Email sent to ${opts.to.join(", ")}`);
      })
    );

  // m365 mail reply <id> --body <text>
  mail
    .command("reply <messageId>")
    .description("Reply to an email")
    .requiredOption("--body <text>", "Reply text")
    .action(
      handleError(async (messageId: string, opts: { body: string }) => {
        ensureAuth();
        await replyToMessage(messageId, opts.body);
        success("Reply sent.");
      })
    );

  // m365 mail forward <id> --to <addr> [--body <text>]
  mail
    .command("forward <messageId>")
    .description("Forward an email")
    .requiredOption("--to <addresses...>", "Forward to these addresses")
    .option("--body <text>", "Comment to include", "")
    .action(
      handleError(async (messageId: string, opts: { to: string[]; body: string }) => {
        ensureAuth();
        await forwardMessage(messageId, opts.to, opts.body);
        success(`Forwarded to ${opts.to.join(", ")}`);
      })
    );

  // m365 mail delete <id>
  mail
    .command("delete <messageId>")
    .description("Delete an email")
    .option("--confirm", "Skip confirmation")
    .action(
      handleError(async (messageId: string, opts: { confirm?: boolean }) => {
        ensureAuth();
        if (!opts.confirm) {
          error("Use --confirm to delete. This action cannot be undone.");
          return;
        }
        await deleteMessage(messageId);
        success("Email deleted.");
      })
    );
}
