import { homedir } from "node:os";
import { join } from "node:path";
import { chmod, mkdir, readFile, writeFile } from "node:fs/promises";

export type AccountConfig = {
  /** Short id used in tool calls and token storage. */
  id: string;
  /** Human-readable label shown by list_accounts. */
  label?: string;
  /** Optional hint shown during login. Not sent to Microsoft. */
  loginHint?: string;
  /** Addresses this account is allowed to send as. */
  senders: string[];
  /** Friendly name shown next to each sender, keyed by address (case-insensitive). */
  senderNames?: Record<string, string>;
  /** Signature appended to outgoing mail unless a tool call opts out. */
  signature?: string;
  /** Sender used when a tool call omits `from`. Defaults to senders[0]. */
  defaultSender?: string;
};

export type Config = {
  /** Application (client) ID of the Entra app registration. */
  clientId: string;
  /** OAuth authority tenant: "common", "consumers", "organizations", or a tenant id. */
  tenant: string;
  /** Delegated scopes requested at login. */
  scopes: string[];
  accounts: AccountConfig[];
};

export const DEFAULT_SCOPES = [
  "offline_access",
  "User.Read",
  "Mail.ReadWrite",
  "Mail.Send",
  "Contacts.ReadWrite",
];

export const DEFAULT_TENANT = "common";

export function stateDir(): string {
  const override = process.env.OUTLOOKLIVEMCP_HOME?.trim();
  return override && override.length > 0 ? override : join(homedir(), ".outlooklivemcp");
}

export function configPath(): string {
  const override = process.env.OUTLOOKLIVEMCP_CONFIG?.trim();
  return override && override.length > 0 ? override : join(stateDir(), "config.json");
}

export function tokensPath(): string {
  return join(stateDir(), "tokens.json");
}

export async function ensureStateDir(): Promise<void> {
  await mkdir(stateDir(), { recursive: true, mode: 0o700 });
}

export class ConfigError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ConfigError";
  }
}

function isPlaceholderClientId(value: string): boolean {
  return (
    value.length === 0 ||
    /^PASTE/i.test(value) ||
    /^YOUR/i.test(value) ||
    value === "00000000-0000-0000-0000-000000000000"
  );
}

export async function loadConfig(): Promise<Config> {
  const path = configPath();
  let raw: string;
  try {
    raw = await readFile(path, "utf8");
  } catch (error) {
    const code = (error as NodeJS.ErrnoException).code;
    if (code === "ENOENT") {
      throw new ConfigError(
        `No config found at ${path}.\n` +
          `Run "outlooklivemcp init" to create one, then add your Application (client) ID.`,
      );
    }
    throw error;
  }

  let parsed: unknown;
  try {
    parsed = JSON.parse(raw);
  } catch (error) {
    throw new ConfigError(`Config at ${path} is not valid JSON: ${(error as Error).message}`);
  }

  const obj = parsed as Partial<Config>;
  const clientId = (process.env.OUTLOOKLIVEMCP_CLIENT_ID?.trim() || obj.clientId || "").trim();
  const tenant = (process.env.OUTLOOKLIVEMCP_TENANT?.trim() || obj.tenant || DEFAULT_TENANT).trim();

  if (isPlaceholderClientId(clientId)) {
    throw new ConfigError(
      `Config at ${path} has no usable clientId.\n` +
        `Register an app in Microsoft Entra ID, then put its Application (client) ID in ${path}.`,
    );
  }

  const accounts = Array.isArray(obj.accounts) ? obj.accounts : [];
  if (accounts.length === 0) {
    throw new ConfigError(`Config at ${path} defines no accounts. Add at least one account.`);
  }

  const seen = new Set<string>();
  for (const account of accounts) {
    if (!account || typeof account.id !== "string" || account.id.trim() === "") {
      throw new ConfigError(`Every account in ${path} needs a non-empty "id".`);
    }
    if (seen.has(account.id)) {
      throw new ConfigError(`Duplicate account id "${account.id}" in ${path}.`);
    }
    seen.add(account.id);
    if (!Array.isArray(account.senders) || account.senders.length === 0) {
      throw new ConfigError(
        `Account "${account.id}" in ${path} needs at least one entry in "senders".`,
      );
    }
  }

  return {
    clientId,
    tenant,
    scopes: Array.isArray(obj.scopes) && obj.scopes.length > 0 ? obj.scopes : DEFAULT_SCOPES,
    accounts,
  };
}

export function accountFor(config: Config, accountId?: string): AccountConfig {
  if (!accountId) {
    const first = config.accounts[0];
    if (!first) throw new ConfigError("No accounts configured.");
    return first;
  }
  const found = config.accounts.find((a) => a.id === accountId);
  if (!found) {
    const available = config.accounts.map((a) => a.id).join(", ");
    throw new ConfigError(`Unknown account "${accountId}". Configured accounts: ${available}.`);
  }
  return found;
}

export function senderNameFor(account: AccountConfig, address: string): string | undefined {
  const map = account.senderNames;
  if (!map) return undefined;
  const direct = Object.keys(map).find((key) => key.toLowerCase() === address.toLowerCase());
  return direct ? map[direct] : undefined;
}

export function senderFor(account: AccountConfig, from?: string): string {
  const allowed = account.senders.map((s) => s.toLowerCase());
  if (!from) {
    const fallback = account.defaultSender ?? account.senders[0];
    if (!fallback) throw new ConfigError(`Account "${account.id}" has no senders configured.`);
    return fallback;
  }
  const normalized = from.trim().toLowerCase();
  if (!allowed.includes(normalized)) {
    throw new ConfigError(
      `"${from}" is not an allowed sender for account "${account.id}". ` +
        `Allowed: ${account.senders.join(", ")}.`,
    );
  }
  return from.trim();
}

const TEMPLATE: Config = {
  clientId: "PASTE-APPLICATION-CLIENT-ID",
  tenant: DEFAULT_TENANT,
  scopes: DEFAULT_SCOPES,
  accounts: [
    {
      id: "personal",
      label: "My mailbox",
      // The Microsoft account you will sign in with.
      loginHint: "you@outlook.com",
      // Addresses this mailbox is allowed to send as. For a personal account
      // with a personalized domain, list that alias here.
      senders: ["you@outlook.com"],
      // Optional friendly name shown next to the From address.
      senderNames: { "you@outlook.com": "My Name" },
      // Appended to every outgoing message unless a tool call passes signature:false.
      signature: "My Name\nexample.com",
      defaultSender: "you@outlook.com",
    },
  ],
};

export async function writeTemplateConfig(force = false): Promise<string> {
  await ensureStateDir();
  const path = configPath();
  if (!force) {
    try {
      await readFile(path, "utf8");
      throw new ConfigError(`Config already exists at ${path}. Use --force to overwrite it.`);
    } catch (error) {
      if (!(error instanceof ConfigError) && (error as NodeJS.ErrnoException).code !== "ENOENT") {
        throw error;
      }
      if (error instanceof ConfigError) throw error;
    }
  }
  await writeFile(path, `${JSON.stringify(TEMPLATE, null, 2)}\n`, "utf8");
  await chmod(path, 0o600);
  return path;
}
