import { Command } from "commander";
import chalk from "chalk";
import { initMsal, loginWithDeviceCode, getAccountInfo, logout, SCOPES } from "../auth/msal.js";
import { getConfig, setConfig } from "../utils/config.js";
import { handleError } from "../utils/errors.js";
import { success, error, info, outputObject } from "../utils/format.js";

export function registerAuthCommands(program: Command): void {
  const auth = program.command("auth").description("Authenticate with Microsoft 365");

  // m365 auth setup --client-id <id> [--tenant-id <id>]
  auth
    .command("setup")
    .description("Configure your Entra ID app credentials")
    .requiredOption("--client-id <id>", "Application (client) ID from Entra ID")
    .option("--tenant-id <id>", "Tenant ID or 'common' for multi-tenant", "common")
    .action(
      handleError(async (opts: { clientId: string; tenantId: string }) => {
        setConfig("clientId", opts.clientId);
        setConfig("tenantId", opts.tenantId);
        success(`Credentials saved.`);
        info(`Client ID: ${opts.clientId}`);
        info(`Tenant: ${opts.tenantId}`);
        console.log();
        info(`Next: run ${chalk.bold("m365 auth login")} to authenticate.`);
      })
    );

  // m365 auth login
  auth
    .command("login")
    .description("Sign in with device code flow")
    .action(
      handleError(async () => {
        const clientId = getConfig("clientId");
        const tenantId = getConfig("tenantId");

        if (!clientId) {
          error("No client ID configured. Run `m365 auth setup --client-id <id>` first.");
          return;
        }

        initMsal(clientId, tenantId);
        info("Starting device code authentication...");

        const result = await loginWithDeviceCode();
        console.log();
        success(`Signed in as ${chalk.bold(result.account?.username ?? "unknown")}`);
      })
    );

  // m365 auth status
  auth
    .command("status")
    .description("Show current authentication status")
    .action(
      handleError(async (_opts: unknown, cmd: Command) => {
        const clientId = getConfig("clientId");
        const tenantId = getConfig("tenantId");
        const isJson = cmd.parent?.parent?.opts().json;

        if (!clientId) {
          if (isJson) {
            console.log(JSON.stringify({ configured: false, authenticated: false }));
          } else {
            error("Not configured. Run `m365 auth setup --client-id <id>` first.");
          }
          return;
        }

        const account = await getAccountInfo();

        const status = {
          configured: true,
          authenticated: !!account,
          clientId,
          tenant: tenantId,
          account: account?.username ?? "none",
          name: account?.name ?? "none",
          scopes: SCOPES.join(", "),
        };

        if (isJson) {
          console.log(JSON.stringify(status, null, 2));
        } else {
          console.log();
          outputObject({
            "Configured": chalk.green("Yes"),
            "Authenticated": account ? chalk.green("Yes") : chalk.red("No"),
            "Client ID": clientId,
            "Tenant": tenantId,
            "Account": account?.username ?? chalk.dim("not signed in"),
            "Name": account?.name ?? chalk.dim("n/a"),
          });
          console.log();
        }
      })
    );

  // m365 auth logout
  auth
    .command("logout")
    .description("Clear stored tokens and sign out")
    .action(
      handleError(async () => {
        await logout();
        success("Signed out. Token cache cleared.");
      })
    );
}
