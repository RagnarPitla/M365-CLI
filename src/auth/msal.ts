import {
  PublicClientApplication,
  Configuration,
  AccountInfo,
  AuthenticationResult,
  DeviceCodeRequest,
} from "@azure/msal-node";
import { readFileSync, writeFileSync, mkdirSync, existsSync } from "node:fs";
import { join } from "node:path";
import { homedir } from "node:os";

const CONFIG_DIR = join(homedir(), ".m365-cli");
const TOKEN_CACHE_PATH = join(CONFIG_DIR, "token-cache.json");
const ACCOUNT_PATH = join(CONFIG_DIR, "account.json");

const SCOPES = [
  "User.Read",
  "Mail.ReadWrite",
  "Mail.Send",
  "Calendars.ReadWrite",
  "Team.ReadBasic.All",
  "Channel.ReadBasic.All",
  "ChannelMessage.Send",
  "ChannelMessage.Read.All",
  "Chat.ReadWrite",
  "Presence.Read",
  "offline_access",
];

let pca: PublicClientApplication | null = null;

function ensureConfigDir(): void {
  if (!existsSync(CONFIG_DIR)) {
    mkdirSync(CONFIG_DIR, { recursive: true, mode: 0o700 });
  }
}

function loadCachePlugin() {
  return {
    beforeCacheAccess: async (context: { tokenCache: { deserialize: (data: string) => void } }) => {
      if (existsSync(TOKEN_CACHE_PATH)) {
        const data = readFileSync(TOKEN_CACHE_PATH, "utf-8");
        context.tokenCache.deserialize(data);
      }
    },
    afterCacheAccess: async (context: { tokenCache: { serialize: () => string }; cacheHasChanged: boolean }) => {
      if (context.cacheHasChanged) {
        ensureConfigDir();
        writeFileSync(TOKEN_CACHE_PATH, context.tokenCache.serialize(), { mode: 0o600 });
      }
    },
  };
}

export function initMsal(clientId: string, tenantId: string = "common"): PublicClientApplication {
  ensureConfigDir();

  const config: Configuration = {
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
    },
    cache: {
      cachePlugin: loadCachePlugin(),
    },
  };

  pca = new PublicClientApplication(config);
  return pca;
}

export function getMsal(): PublicClientApplication {
  if (!pca) {
    throw new Error("MSAL not initialized. Run `m365 auth login` first.");
  }
  return pca;
}

function saveAccount(account: AccountInfo): void {
  ensureConfigDir();
  writeFileSync(ACCOUNT_PATH, JSON.stringify(account, null, 2), { mode: 0o600 });
}

function loadAccount(): AccountInfo | null {
  if (!existsSync(ACCOUNT_PATH)) return null;
  try {
    return JSON.parse(readFileSync(ACCOUNT_PATH, "utf-8"));
  } catch {
    return null;
  }
}

export async function loginWithDeviceCode(): Promise<AuthenticationResult> {
  const app = getMsal();

  const request: DeviceCodeRequest = {
    scopes: SCOPES,
    deviceCodeCallback: (response) => {
      console.log();
      console.log(response.message);
      console.log();
    },
  };

  const result = await app.acquireTokenByDeviceCode(request);
  if (!result) throw new Error("Authentication failed: no result returned.");

  if (result.account) {
    saveAccount(result.account);
  }

  return result;
}

export async function getToken(): Promise<string> {
  const app = getMsal();
  const savedAccount = loadAccount();

  // Try silent acquisition first (uses cached/refresh tokens)
  if (savedAccount) {
    try {
      const result = await app.acquireTokenSilent({
        scopes: SCOPES,
        account: savedAccount,
      });
      return result.accessToken;
    } catch {
      // Silent failed, token expired and refresh failed
    }
  }

  // Try any cached account
  const accounts = await app.getTokenCache().getAllAccounts();
  if (accounts.length > 0) {
    try {
      const result = await app.acquireTokenSilent({
        scopes: SCOPES,
        account: accounts[0],
      });
      if (result.account) saveAccount(result.account);
      return result.accessToken;
    } catch {
      // All silent attempts failed
    }
  }

  throw new Error(
    "No valid session. Run `m365 auth login` to authenticate."
  );
}

export async function getAccountInfo(): Promise<AccountInfo | null> {
  return loadAccount();
}

export async function logout(): Promise<void> {
  ensureConfigDir();
  const files = [TOKEN_CACHE_PATH, ACCOUNT_PATH];
  for (const f of files) {
    if (existsSync(f)) {
      writeFileSync(f, "", { mode: 0o600 });
    }
  }
  pca = null;
}

export { SCOPES, CONFIG_DIR };
