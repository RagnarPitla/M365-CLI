#!/usr/bin/env node

import { Command } from "commander";
import chalk from "chalk";
import dotenv from "dotenv";
import { registerAuthCommands } from "./commands/auth.js";
import { registerTeamsCommands } from "./commands/teams.js";
import { registerMailCommands } from "./commands/mail.js";
import { registerCalendarCommands } from "./commands/calendar.js";
import { registerStatusCommand } from "./commands/status.js";

dotenv.config();

const BANNER = `
${chalk.bold.blue("M365 CLI")} ${chalk.dim("v0.1.0")}
${chalk.dim("Microsoft Teams + Outlook from your terminal")}
`;

const program = new Command();

program
  .name("m365")
  .description("Microsoft 365 CLI: Teams, Outlook, Calendar from your terminal")
  .version("0.1.0")
  .option("--json", "Output results as JSON (for agents and piping)")
  .hook("preAction", () => {
    // Could add telemetry, auth checks, etc. here
  });

// Register all command groups
registerAuthCommands(program);
registerTeamsCommands(program);
registerMailCommands(program);
registerCalendarCommands(program);
registerStatusCommand(program);

// Default action: show banner + help
program.action(() => {
  console.log(BANNER);
  console.log(chalk.bold("  Quick start:"));
  console.log(`    ${chalk.cyan("m365 auth setup")} --client-id <YOUR_APP_ID>`);
  console.log(`    ${chalk.cyan("m365 auth login")}`);
  console.log(`    ${chalk.cyan("m365 status")}`);
  console.log();
  console.log(chalk.bold("  Commands:"));
  console.log(`    ${chalk.cyan("m365 auth")}     Authenticate with Microsoft 365`);
  console.log(`    ${chalk.cyan("m365 status")}   Presence, unread mail, next meeting`);
  console.log(`    ${chalk.cyan("m365 mail")}     Outlook inbox, send, reply, search`);
  console.log(`    ${chalk.cyan("m365 cal")}      Calendar: today, week, create events`);
  console.log(`    ${chalk.cyan("m365 teams")}    Teams: channels, messages, chats`);
  console.log();
  console.log(chalk.dim("  Add --json to any command for machine-readable output."));
  console.log(chalk.dim("  Run m365 <command> --help for detailed usage."));
  console.log();
});

program.parse();
