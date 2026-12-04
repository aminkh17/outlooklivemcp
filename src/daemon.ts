#!/usr/bin/env node
import fs from "node:fs";
import http from "node:http";
import { z } from "zod";
import { ConfigError, configPath, ensureStateDir, loadConfig, stateDir } from "./config.js";
import { createContext, type ToolContext } from "./context.js";
import { formatError } from "./result.js";
import { allRoutes, SERVER_NAME, SERVER_VERSION } from "./mcp.js";
import { daemonSocketPath } from "./rpc.js";
import { log } from "./log.js";

const STARTUP_HEALTH_PROBE_MS = 800;
const SHUTDOWN_GRACE_MS = 5_000;
const MAX_REQUEST_BYTES = 1_048_576;
const DEFAULT_IDLE_TIMEOUT_SECONDS = 600;

const routes = allRoutes();

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function idleTimeoutSeconds(): number {
  const override = Number(process.env.OUTLOOKLIVEMCP_IDLE_TIMEOUT);
  if (Number.isFinite(override) && override > 0) return override;
  // Light synchronous read: the timer runs in sync context, so avoid awaiting.
  try {
    const raw = fs.readFileSync(configPath(), "utf8");
    const parsed = JSON.parse(raw) as { daemonIdleTimeoutSeconds?: unknown };
    if (typeof parsed.daemonIdleTimeoutSeconds === "number" && parsed.daemonIdleTimeoutSeconds > 0) {
      return parsed.daemonIdleTimeoutSeconds;
    }
  } catch {
    // Config may be broken or absent; fall back to the default.
  }
  return DEFAULT_IDLE_TIMEOUT_SECONDS;
}

let ctx: ToolContext | null = null;
let socketInode: number | null = null;
let idleTimer: NodeJS.Timeout | null = null;
let inFlight = 0;
let shuttingDown = false;

/**
 * Rebuild the context on every request so config.json changes (senders,
 * signature, client id) apply without restarting the daemon or any session.
 */
async function freshContext(): Promise<ToolContext> {
  ctx = createContext(await loadConfig());
  return ctx;
}

// ---------------------------------------------------------------- dispatch

async function dispatch(method: string, params: Record<string, unknown>): Promise<unknown> {
  const activeCtx = await freshContext();
  const selected = routes[method];
  if (!selected) {
    const known = Object.keys(routes).sort().join(", ");
    throw new Error(`Unknown tool "${method}". Available: ${known}.`);
  }

  const parsed = z.object(selected.schema).safeParse(params ?? {});
  if (!parsed.success) {
    const issue = parsed.error.issues[0];
    const path = issue?.path?.length ? `${issue.path.join(".")}: ` : "";
    throw new Error(`Invalid arguments for ${method} — ${path}${issue?.message ?? "validation failed"}`);
  }

  return selected.handler(activeCtx, parsed.data as Record<string, unknown>);
}

// ---------------------------------------------------------------- lifecycle

function armIdleTimer(): void {
  if (idleTimer) {
    clearTimeout(idleTimer);
    idleTimer = null;
  }
  if (shuttingDown || inFlight > 0) return;

  idleTimer = setTimeout(() => {
    idleTimer = null;
    if (inFlight > 0) {
      armIdleTimer();
      return;
    }
    void shutdown("idle timeout");
  }, idleTimeoutSeconds() * 1000);
}

function removeSocket(): void {
  try {
    const stats = fs.statSync(daemonSocketPath);
    if (socketInode === null || stats.ino === socketInode) fs.unlinkSync(daemonSocketPath);
  } catch {
    // Socket already gone.
  }
}

async function shutdown(reason: string): Promise<void> {
  if (shuttingDown) return;
  shuttingDown = true;

  if (idleTimer) {
    clearTimeout(idleTimer);
    idleTimer = null;
  }

  log.info(`Shutting down (${reason})`);

  await Promise.race([
    new Promise<void>((resolve) => server.close(() => resolve())),
    delay(SHUTDOWN_GRACE_MS),
  ]);
  removeSocket();
  process.exit(0);
}

// ---------------------------------------------------------------- HTTP

function sendJson(res: http.ServerResponse, status: number, value: unknown): void {
  const body = JSON.stringify(value);
  res.writeHead(status, {
    "content-type": "application/json",
    "content-length": Buffer.byteLength(body),
    connection: "close",
  });
  res.end(body);
}

function readBody(req: http.IncomingMessage): Promise<string> {
  return new Promise((resolve, reject) => {
    const chunks: Buffer[] = [];
    let size = 0;

    req.on("data", (chunk: Buffer) => {
      size += chunk.length;
      if (size > MAX_REQUEST_BYTES) {
        reject(new Error("Request body is too large."));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on("end", () => resolve(Buffer.concat(chunks).toString("utf8")));
    req.on("error", reject);
  });
}

type RpcRequest = { method?: unknown; params?: unknown };

async function handleRequest(req: http.IncomingMessage, res: http.ServerResponse): Promise<void> {
  if (req.method === "GET" && req.url === "/health") {
    let signedIn: string[] = [];
    try {
      const { listStoredTokens } = await import("./auth.js");
      signedIn = (await listStoredTokens()).map((token) => token.accountId);
    } catch {
      // Health should not fail on token-file problems.
    }
    sendJson(res, 200, {
      ok: true,
      name: SERVER_NAME,
      version: SERVER_VERSION,
      pid: process.pid,
      uptimeSeconds: Math.round(process.uptime()),
      tools: Object.keys(routes).length,
      signedIn,
    });
    return;
  }

  if (req.method !== "POST" || req.url !== "/rpc") {
    sendJson(res, 404, { ok: false, error: "Not found." });
    return;
  }

  // Count the request and pause the idle timer before reading the body, so an
  // idle shutdown can never race a request that has already connected.
  inFlight += 1;
  if (idleTimer) {
    clearTimeout(idleTimer);
    idleTimer = null;
  }

  try {
    let body: string;
    try {
      body = await readBody(req);
    } catch (error) {
      sendJson(res, 400, { ok: false, error: errorMessage(error) });
      return;
    }

    let request: RpcRequest;
    try {
      request = JSON.parse(body) as RpcRequest;
    } catch {
      sendJson(res, 400, { ok: false, error: "Request body must be JSON." });
      return;
    }

    if (typeof request?.method !== "string" || !request.method) {
      sendJson(res, 400, { ok: false, error: 'Request "method" must be a non-empty string.' });
      return;
    }
    const params =
      request.params && typeof request.params === "object" && !Array.isArray(request.params)
        ? (request.params as Record<string, unknown>)
        : {};

    try {
      const result = await dispatch(request.method, params);
      sendJson(res, 200, { ok: true, result });
    } catch (error) {
      log.debug(`RPC ${request.method} failed: ${error instanceof Error ? error.stack : String(error)}`);
      // Config and auth errors are user-actionable; return them as plain text.
      sendJson(res, 200, { ok: false, error: formatError(error) });
    }
  } catch (error) {
    log.error("Unhandled request error:", errorMessage(error));
    if (!res.headersSent) sendJson(res, 500, { ok: false, error: "Internal daemon error." });
    else res.destroy();
  } finally {
    inFlight -= 1;
    armIdleTimer();
  }
}

const server = http.createServer((req, res) => {
  void handleRequest(req, res).catch((error) => {
    log.error("Unhandled request error:", errorMessage(error));
    if (!res.headersSent) sendJson(res, 500, { ok: false, error: "Internal daemon error." });
    else res.destroy();
  });
});

// ---------------------------------------------------------------- startup

function probeExistingDaemon(timeoutMs: number): Promise<boolean> {
  return new Promise((resolve) => {
    let settled = false;
    const finish = (value: boolean): void => {
      if (settled) return;
      settled = true;
      resolve(value);
    };

    const req = http.get(
      { socketPath: daemonSocketPath, path: "/health", timeout: timeoutMs },
      (res) => {
        res.resume();
        finish(res.statusCode === 200);
      },
    );
    req.on("timeout", () => {
      req.destroy();
      finish(false);
    });
    req.on("error", () => finish(false));
  });
}

async function listen(): Promise<void> {
  if (fs.existsSync(daemonSocketPath)) {
    let alive = false;
    for (let attempt = 0; attempt < 5; attempt += 1) {
      alive = await probeExistingDaemon(STARTUP_HEALTH_PROBE_MS);
      if (alive) break;
      await delay(200);
    }
    if (alive) {
      log.info("Another Outlook daemon is already listening; exiting");
      process.exit(0);
    }
    log.warn("Removing stale daemon socket");
    try {
      fs.unlinkSync(daemonSocketPath);
    } catch {
      // Another daemon removed it first.
    }
  }

  await new Promise<void>((resolve, reject) => {
    const onError = (error: Error): void => {
      server.off("listening", onListening);
      reject(error);
    };
    const onListening = (): void => {
      server.off("error", onError);
      resolve();
    };
    server.once("error", onError);
    server.once("listening", onListening);
    server.listen(daemonSocketPath);
  });

  try {
    fs.chmodSync(daemonSocketPath, 0o600);
    socketInode = fs.statSync(daemonSocketPath).ino;
  } catch (error) {
    log.warn("Could not secure daemon socket permissions:", errorMessage(error));
  }
}

async function main(): Promise<void> {
  await ensureStateDir();

  try {
    ctx = createContext(await loadConfig());
  } catch (error) {
    if (error instanceof ConfigError) {
      log.error(`Config problem — ${error.message}`);
    } else {
      log.error("Could not load config at startup:", errorMessage(error));
    }
    process.exit(1);
  }

  process.on("SIGINT", () => void shutdown("SIGINT"));
  process.on("SIGTERM", () => void shutdown("SIGTERM"));
  process.on("unhandledRejection", (reason) => {
    log.error("Unhandled rejection:", errorMessage(reason));
  });

  await listen();
  log.info(
    `Outlook daemon listening on ${daemonSocketPath} (pid ${process.pid}, ${Object.keys(routes).length} tools, state ${stateDir()})`,
  );
  armIdleTimer();
}

main().catch((error) => {
  log.error("Fatal daemon error:", error instanceof Error ? error.stack : String(error));
  removeSocket();
  process.exit(1);
});
