#!/usr/bin/env node
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  AuthError,
  listStoredTokens,
  loginWithDeviceCode,
  removeStoredToken,
} from "./auth.js";
import {
  ConfigError,
  accountFor,
  configPath,
  loadConfig,
  stateDir,
  tokensPath,
  writeTemplateConfig,
} from "./config.js";
import { Graph } from "./graph.js";
import { allRoutes, SERVER_NAME, SERVER_VERSION } from "./mcp.js";
import { callDaemon, daemonLogPath, daemonSocketPath } from "./rpc.js";
import { formatError } from "./result.js";
import { log } from "./log.js";

function flag(name: string): string | undefined {
  const exact = process.argv.indexOf(`--${name}`);
  if (exact >= 0) {
    const value = process.argv[exact + 1];
    if (value && !value.startsWith("--")) return value;
  }
  const prefix = `--${name}=`;
  const inline = process.argv.find((arg) => arg.startsWith(prefix));
  return inline ? inline.slice(prefix.length) : undefined;
}

function has(name: string): boolean {
  return process.argv.includes(`--${name}`);
}

function say(message = ""): void {
  process.stderr.write(`${message}\n`);
}

const HELP = `outlooklivemcp — MCP server for a personal Outlook.com mailbox

Usage:
  outlooklivemcp [serve]                 Start the MCP server on stdio (default).
                                      Tool calls are served by a shared daemon
                                      that starts on demand.
  outlooklivemcp init [--force]          Write a template config file
  outlooklivemcp login [--account id]    Sign in with the device-code flow
  outlooklivemcp logout [--account id]   Remove stored tokens for an account
  outlooklivemcp accounts                Show configured accounts and login state
  outlooklivemcp whoami [--account id]   Call GET /me and print the profile
  outlooklivemcp config                  Show resolved config and token paths
  outlooklivemcp status                  Show daemon health
  outlooklivemcp stop-daemon             Stop the shared daemon
  outlooklivemcp help                    Show this help

Environment:
  OUTLOOKLIVEMCP_HOME      Override the state directory (default ~/.outlooklivemcp)
  OUTLOOKLIVEMCP_CONFIG    Override the config file path
  OUTLOOKLIVEMCP_CLIENT_ID Override the app registration client id
  OUTLOOKLIVEMCP_TENANT    Override the OAuth tenant (default common)
  OUTLOOKLIVEMCP_DEBUG=1   Verbose logging to stderr

State:
  Config:  ${configPath()}
  Tokens:  ${tokensPath()}
  Socket:  ${daemonSocketPath}
  Log:     ${daemonLogPath}
`;

// ------------------------------------------------------------------ serve

async function cmdServe(): Promise<void> {
  const routes = allRoutes();

  const server = new McpServer(
    { name: SERVER_NAME, version: SERVER_VERSION },
    {
      instructions: [
        "This server gives access to a personal Outlook.com mailbox over Microsoft Graph.",
        "Call list_accounts first to see which accounts are configured and signed in.",
        "Every tool accepts an optional `account` id; omit it to use the default account.",
        `Allowed senders are enforced server-side; send_mail rejects any From address outside the configured senders.`,
        "Use create_draft to prepare an email for review — it lands in the Drafts folder and is not sent. " +
          "Review it with get_message or in Outlook, then send it with send_draft.",
        "Outgoing mail gets the account's configured signature appended automatically; pass signature:false to skip it.",
        "Message and contact ids are opaque Graph ids. Use list_/search_ tools to obtain them.",
        "Prefer search_messages over paging through list_messages when looking for something specific.",
      ].join("\n"),
    },
  );

  for (const [name, definition] of Object.entries(routes)) {
    server.registerTool(
      name,
      {
        title: definition.title,
        description: definition.description,
        inputSchema: definition.schema,
        annotations: definition.annotations,
      },
      async (args: Record<string, unknown> | undefined) => {
        try {
          const result = await callDaemon(name, args ?? {});
          return { content: [{ type: "text", text: JSON.stringify(result, null, 2) }] };
        } catch (error) {
          log.debug("Tool error:", error instanceof Error ? error.stack : String(error));
          return {
            isError: true,
            content: [{ type: "text", text: formatError(error) }],
          };
        }
      },
    );
  }

  const transport = new StdioServerTransport();
  await server.connect(transport);
  log.info(`ready — ${Object.keys(routes).length} tools via shared daemon at ${daemonSocketPath}`);
}

// ------------------------------------------------------------------ CLI

async function cmdInit(): Promise<void> {
  const path = await writeTemplateConfig(has("force"));
  say(`Wrote config template to ${path}`);
  say("Add your Application (client) ID, then run: outlooklivemcp login --account info");
}

async function cmdLogin(): Promise<void> {
  const config = await loadConfig();
  const account = accountFor(config, flag("account"));
  const token = await loginWithDeviceCode(config, account, say);
  say("");
  say(`Signed in as ${token.username} for account "${account.id}".`);
  say(`Token expires at ${new Date(token.expiresAt).toISOString()} (auto-refreshed).`);
  say("The shared daemon picks up the new token on its next tool call.");
}

async function cmdLogout(): Promise<void> {
  const config = await loadConfig();
  const account = accountFor(config, flag("account"));
  await removeStoredToken(account.id);
  say(`Removed stored tokens for "${account.id}".`);
}

async function cmdAccounts(): Promise<void> {
  const config = await loadConfig();
  const tokens = await listStoredTokens();
  const byId = new Map(tokens.map((token) => [token.accountId, token]));

  say(`Config: ${configPath()}`);
  say(`Tokens: ${tokensPath()}`);
  say(`Tenant: ${config.tenant}`);
  say("");

  for (const account of config.accounts) {
    const token = byId.get(account.id);
    const status = token
      ? `signed in as ${token.username} (expires ${new Date(token.expiresAt).toISOString()})`
      : "not signed in";
    say(`- ${account.id}${account.label ? ` (${account.label})` : ""}: ${status}`);
    say(`    senders: ${account.senders.join(", ")}`);
    if (account.senderNames) {
      say(`    names: ${JSON.stringify(account.senderNames)}`);
    }
    say(`    signature: ${account.signature ? "configured" : "none"}`);
  }
}

async function cmdWhoami(): Promise<void> {
  const config = await loadConfig();
  const account = accountFor(config, flag("account"));
  const graph = new Graph(config, account);
  const me = await graph.get("/me");
  process.stdout.write(`${JSON.stringify(me, null, 2)}\n`);
}

async function cmdConfig(): Promise<void> {
  const config = await loadConfig();
  say(`Config file: ${configPath()}`);
  say(`Token file:  ${tokensPath()}`);
  say(`Socket:      ${daemonSocketPath}`);
  say(`Log:         ${daemonLogPath}`);
  say(`Client id:   ${config.clientId}`);
  say(`Tenant:      ${config.tenant}`);
  say(`Scopes:      ${config.scopes.join(" ")}`);
  say(`Accounts:    ${config.accounts.map((account) => account.id).join(", ")}`);
}

async function cmdStatus(): Promise<void> {
  const http = await import("node:http");
  try {
    const body = await new Promise<string>((resolve, reject) => {
      const req = http.request(
        { socketPath: daemonSocketPath, path: "/health", method: "GET", timeout: 2000 },
        (res) => {
          let data = "";
          res.on("data", (chunk) => (data += chunk));
          res.on("end", () => resolve(data));
        },
      );
      req.on("error", reject);
      req.on("timeout", () => req.destroy(new Error("timeout")));
      req.end();
    });
    say(body);
  } catch (error) {
    say(`Daemon is not running (${error instanceof Error ? error.message : String(error)}).`);
    say("It starts automatically on the next tool call.");
  }
}

async function cmdStopDaemon(): Promise<void> {
  // The daemon exits when its socket goes away; sending SIGTERM is cleaner.
  const { execFileSync } = await import("node:child_process");
  try {
    const pid = execFileSync("pgrep", ["-f", "outlook/dist/daemon.js"], { encoding: "utf8" }).trim();
    if (!pid) {
      say("Daemon is not running.");
      return;
    }
    for (const line of pid.split("\n")) {
      if (line.trim()) process.kill(Number(line.trim()), "SIGTERM");
    }
    say("Stopped the shared daemon. It restarts on the next tool call.");
  } catch {
    say("Daemon is not running.");
  }
}

async function main(): Promise<void> {
  const command = process.argv[2] ?? "serve";

  switch (command) {
    case "serve":
      await cmdServe();
      break;
    case "init":
      await cmdInit();
      break;
    case "login":
      await cmdLogin();
      break;
    case "logout":
      await cmdLogout();
      break;
    case "accounts":
      await cmdAccounts();
      break;
    case "whoami":
      await cmdWhoami();
      break;
    case "config":
      await cmdConfig();
      break;
    case "status":
      await cmdStatus();
      break;
    case "stop-daemon":
      await cmdStopDaemon();
      break;
    case "help":
    case "--help":
    case "-h":
      process.stdout.write(HELP);
      break;
    default:
      log.error(`Unknown command "${command}".`);
      process.stdout.write(HELP);
      process.exitCode = 1;
  }
}

main().catch((error: unknown) => {
  if (error instanceof ConfigError || error instanceof AuthError) {
    log.error(error.message);
  } else if (error instanceof Error) {
    log.error(error.stack ?? error.message);
  } else {
    log.error(String(error));
  }
  process.exit(1);
});
