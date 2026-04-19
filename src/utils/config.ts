import Conf from "conf";

interface M365Config {
  clientId: string;
  tenantId: string;
  defaultTeam: string;
  defaultChannel: string;
  jsonOutput: boolean;
  deltaTokens: Record<string, string>;
}

const config = new Conf<M365Config>({
  projectName: "m365-cli",
  defaults: {
    clientId: "",
    tenantId: "common",
    defaultTeam: "",
    defaultChannel: "",
    jsonOutput: false,
    deltaTokens: {},
  },
});

export function getConfig<K extends keyof M365Config>(key: K): M365Config[K] {
  return config.get(key);
}

export function setConfig<K extends keyof M365Config>(key: K, value: M365Config[K]): void {
  config.set(key, value);
}

export function getAllConfig(): M365Config {
  return config.store;
}

// Delta token helpers for tracking "what's new"
export function getDeltaToken(resource: string): string | undefined {
  const tokens = config.get("deltaTokens");
  return tokens[resource];
}

export function setDeltaToken(resource: string, token: string): void {
  const tokens = config.get("deltaTokens");
  tokens[resource] = token;
  config.set("deltaTokens", tokens);
}

export { config };
