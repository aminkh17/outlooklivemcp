import { chmod, readFile, rename, writeFile } from "node:fs/promises";
import { ensureStateDir, tokensPath, type AccountConfig, type Config } from "./config.js";

const AUTHORITY = "https://login.microsoftonline.com";
const GRAPH = "https://graph.microsoft.com/v1.0";
const EXPIRY_SKEW_MS = 120_000;

export class AuthError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "AuthError";
  }
}

export type StoredToken = {
  accountId: string;
  /** UPN returned by GET /me at login time. */
  username: string;
  accessToken: string;
  refreshToken: string;
  /** Epoch milliseconds. */
  expiresAt: number;
  scope: string;
  tokenType: string;
  updatedAt: number;
};

type TokenFile = {
  version: 1;
  accounts: Record<string, StoredToken>;
};

type DeviceCodeResponse = {
  device_code: string;
  user_code: string;
  verification_uri: string;
  expires_in: number;
  interval: number;
  message: string;
};

type TokenResponse = {
  token_type: string;
  scope: string;
  expires_in: number;
  access_token: string;
  refresh_token?: string;
};

type OAuthErrorBody = {
  error?: string;
  error_description?: string;
};

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

async function readTokenFile(): Promise<TokenFile> {
  try {
    const raw = await readFile(tokensPath(), "utf8");
    const parsed = JSON.parse(raw) as TokenFile;
    if (!parsed || typeof parsed !== "object" || typeof parsed.accounts !== "object") {
      return { version: 1, accounts: {} };
    }
    return parsed;
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === "ENOENT") {
      return { version: 1, accounts: {} };
    }
    throw error;
  }
}

async function writeTokenFile(file: TokenFile): Promise<void> {
  await ensureStateDir();
  const path = tokensPath();
  const tmp = `${path}.${process.pid}.tmp`;
  await writeFile(tmp, `${JSON.stringify(file, null, 2)}\n`, { mode: 0o600 });
  await rename(tmp, path);
  await chmod(path, 0o600);
}

export async function getStoredToken(accountId: string): Promise<StoredToken | undefined> {
  const file = await readTokenFile();
  return file.accounts[accountId];
}

export async function listStoredTokens(): Promise<StoredToken[]> {
  const file = await readTokenFile();
  return Object.values(file.accounts);
}

export async function saveStoredToken(token: StoredToken): Promise<void> {
  const file = await readTokenFile();
  file.accounts[token.accountId] = token;
  await writeTokenFile(file);
}

export async function removeStoredToken(accountId: string): Promise<void> {
  const file = await readTokenFile();
  delete file.accounts[accountId];
  await writeTokenFile(file);
}

function tokenEndpoint(config: Config): string {
  return `${AUTHORITY}/${encodeURIComponent(config.tenant)}/oauth2/v2.0/token`;
}

function deviceCodeEndpoint(config: Config): string {
  return `${AUTHORITY}/${encodeURIComponent(config.tenant)}/oauth2/v2.0/devicecode`;
}

async function postForm(url: string, form: Record<string, string>): Promise<Response> {
  return fetch(url, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams(form),
  });
}

async function readJson<T>(response: Response): Promise<T> {
  const text = await response.text();
  try {
    return JSON.parse(text) as T;
  } catch {
    throw new AuthError(`Expected JSON from ${response.url}, got: ${text.slice(0, 300)}`);
  }
}

async function fetchUsername(accessToken: string): Promise<string> {
  const response = await fetch(`${GRAPH}/me?$select=userPrincipalName,mail,displayName`, {
    headers: { authorization: `Bearer ${accessToken}` },
  });
  if (!response.ok) {
    const body = await response.text();
    throw new AuthError(`Login succeeded but GET /me failed (${response.status}): ${body.slice(0, 300)}`);
  }
  const me = (await response.json()) as {
    userPrincipalName?: string;
    mail?: string | null;
    displayName?: string;
  };
  return me.mail || me.userPrincipalName || me.displayName || "unknown";
}

/**
 * Interactive device-code login. Prints instructions through `log`
 * (callers must send these to stderr, never stdout).
 */
export async function loginWithDeviceCode(
  config: Config,
  account: AccountConfig,
  log: (message: string) => void,
): Promise<StoredToken> {
  const scope = config.scopes.join(" ");
  const start = await postForm(deviceCodeEndpoint(config), {
    client_id: config.clientId,
    scope,
  });

  if (!start.ok) {
    const body = await readJson<OAuthErrorBody>(start);
    throw new AuthError(
      `Device code request failed (${start.status}): ${body.error ?? "unknown"} — ${
        body.error_description ?? ""
      }`,
    );
  }

  const device = await readJson<DeviceCodeResponse>(start);
  log("");
  log(`Sign in for account "${account.id}"${account.loginHint ? ` (${account.loginHint})` : ""}:`);
  log("");
  log(`  1. Open ${device.verification_uri}`);
  log(`  2. Enter code: ${device.user_code}`);
  log("");
  log(device.message);
  log("");

  const deadline = Date.now() + device.expires_in * 1000;
  let intervalMs = Math.max(device.interval, 2) * 1000;

  while (Date.now() < deadline) {
    await sleep(intervalMs);
    const response = await postForm(tokenEndpoint(config), {
      grant_type: "urn:ietf:params:oauth:grant-type:device_code",
      client_id: config.clientId,
      device_code: device.device_code,
    });

    if (response.ok) {
      const token = await readJson<TokenResponse>(response);
      return persistToken(config, account, token);
    }

    const body = await readJson<OAuthErrorBody>(response);
    switch (body.error) {
      case "authorization_pending":
        continue;
      case "slow_down":
        intervalMs += 5000;
        continue;
      case "authorization_declined":
        throw new AuthError("Login was declined in the browser.");
      case "expired_token":
        throw new AuthError("The device code expired before login completed. Try again.");
      case "bad_verification_code":
        throw new AuthError("Microsoft rejected the device code. Try again.");
      default:
        throw new AuthError(
          `Login failed: ${body.error ?? response.status} — ${body.error_description ?? ""}`,
        );
    }
  }

  throw new AuthError("Timed out waiting for the device-code login to complete.");
}

async function persistToken(
  config: Config,
  account: AccountConfig,
  token: TokenResponse,
): Promise<StoredToken> {
  if (!token.refresh_token) {
    throw new AuthError(
      "Microsoft did not return a refresh token. Ensure the app requests the offline_access scope.",
    );
  }
  const username = await fetchUsername(token.access_token);
  const stored: StoredToken = {
    accountId: account.id,
    username,
    accessToken: token.access_token,
    refreshToken: token.refresh_token,
    expiresAt: Date.now() + token.expires_in * 1000,
    scope: token.scope,
    tokenType: token.token_type,
    updatedAt: Date.now(),
  };
  await saveStoredToken(stored);
  return stored;
}

async function refreshToken(
  config: Config,
  account: AccountConfig,
  current: StoredToken,
): Promise<StoredToken> {
  const response = await postForm(tokenEndpoint(config), {
    grant_type: "refresh_token",
    client_id: config.clientId,
    refresh_token: current.refreshToken,
    scope: config.scopes.join(" "),
  });

  if (!response.ok) {
    const body = await readJson<OAuthErrorBody>(response);
    if (body.error === "invalid_grant" || body.error === "interaction_required") {
      throw new AuthError(
        `Session for account "${account.id}" expired. Run: outlooklivemcp login --account ${account.id}`,
      );
    }
    throw new AuthError(
      `Token refresh failed for "${account.id}": ${body.error ?? response.status} — ${
        body.error_description ?? ""
      }`,
    );
  }

  const token = await readJson<TokenResponse>(response);
  const stored: StoredToken = {
    accountId: account.id,
    username: current.username,
    accessToken: token.access_token,
    refreshToken: token.refresh_token ?? current.refreshToken,
    expiresAt: Date.now() + token.expires_in * 1000,
    scope: token.scope,
    tokenType: token.token_type,
    updatedAt: Date.now(),
  };
  await saveStoredToken(stored);
  return stored;
}

const inflight = new Map<string, Promise<StoredToken>>();

/**
 * Returns a valid access token, refreshing it when close to expiry.
 * Concurrent callers for the same account share a single refresh.
 */
export async function getAccessToken(
  config: Config,
  account: AccountConfig,
  forceRefresh = false,
): Promise<string> {
  const current = await getStoredToken(account.id);
  if (!current) {
    throw new AuthError(
      `Account "${account.id}" is not signed in. Run: outlooklivemcp login --account ${account.id}`,
    );
  }

  const stillValid = current.expiresAt - EXPIRY_SKEW_MS > Date.now();
  if (stillValid && !forceRefresh) {
    return current.accessToken;
  }

  const existing = inflight.get(account.id);
  if (existing) {
    return (await existing).accessToken;
  }

  const pending = refreshToken(config, account, current).finally(() => {
    inflight.delete(account.id);
  });
  inflight.set(account.id, pending);
  return (await pending).accessToken;
}
