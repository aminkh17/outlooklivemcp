import { spawn } from "node:child_process";
import fs from "node:fs";
import http from "node:http";
import path from "node:path";
import { stateDir } from "./config.js";
import { log } from "./log.js";

const socketPath = path.join(stateDir(), "daemon.sock");
const lockPath = path.join(stateDir(), "daemon.lock");
const logPath = path.join(stateDir(), "daemon.log");
const daemonEntry = path.join(path.dirname(new URL(import.meta.url).pathname), "daemon.js");

const HEALTH_TIMEOUT_MS = 800;
const START_TIMEOUT_MS = 20_000;
const RPC_TIMEOUT_MS = 150_000;

class DaemonUnavailableError extends Error {}

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function httpRequest(
  method: "GET" | "POST",
  urlPath: string,
  body: string | undefined,
  timeoutMs: number,
): Promise<{ status: number; body: string }> {
  return new Promise((resolve, reject) => {
    const headers: Record<string, string | number> = { connection: "close" };
    if (body !== undefined) {
      headers["content-type"] = "application/json";
      headers["content-length"] = Buffer.byteLength(body);
    }

    const req = http.request(
      { socketPath, path: urlPath, method, headers, timeout: timeoutMs },
      (res) => {
        let data = "";
        res.setEncoding("utf8");
        res.on("data", (chunk: string) => {
          data += chunk;
        });
        res.on("end", () => resolve({ status: res.statusCode ?? 0, body: data }));
      },
    );

    req.on("error", (error) => reject(new DaemonUnavailableError(error.message)));
    req.on("timeout", () => req.destroy(new DaemonUnavailableError("Outlook daemon request timed out")));
    if (body !== undefined) req.write(body);
    req.end();
  });
}

async function isHealthy(): Promise<boolean> {
  try {
    const response = await httpRequest("GET", "/health", undefined, HEALTH_TIMEOUT_MS);
    if (response.status !== 200) return false;
    const parsed = JSON.parse(response.body) as { ok?: boolean };
    return parsed.ok === true;
  } catch {
    return false;
  }
}

async function waitForHealth(timeoutMs: number): Promise<boolean> {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (await isHealthy()) return true;
    await delay(200);
  }
  return false;
}

function rotateLog(): void {
  try {
    const stats = fs.statSync(logPath);
    if (stats.size > 5_000_000) fs.renameSync(logPath, `${logPath}.old`);
  } catch {
    // No log yet.
  }
}

function spawnDaemon(): void {
  if (!fs.existsSync(daemonEntry)) {
    throw new Error(`Outlook daemon entry not found at ${daemonEntry}. Run "npm run build".`);
  }

  fs.mkdirSync(stateDir(), { recursive: true });
  rotateLog();

  const logFd = fs.openSync(logPath, "a");
  try {
    const child = spawn(process.execPath, [daemonEntry], {
      detached: true,
      stdio: ["ignore", logFd, logFd],
      env: process.env,
    });
    child.unref();
  } finally {
    fs.closeSync(logFd);
  }
}

async function removeStaleLock(): Promise<void> {
  try {
    const stats = fs.statSync(lockPath);
    if (Date.now() - stats.mtimeMs > START_TIMEOUT_MS) fs.unlinkSync(lockPath);
  } catch {
    // Lock already gone.
  }
}

function acquireLock(): boolean {
  try {
    fs.mkdirSync(stateDir(), { recursive: true });
    fs.writeFileSync(lockPath, `${process.pid} ${Date.now()}`, { flag: "wx", mode: 0o600 });
    return true;
  } catch {
    return false;
  }
}

/**
 * Make sure exactly one daemon owns the token store, starting it on demand.
 * Any number of MCP sessions then share it over the socket.
 */
export async function ensureDaemon(): Promise<void> {
  if (await isHealthy()) return;
  if (!fs.existsSync(daemonEntry)) {
    throw new Error(`Outlook daemon entry not found at ${daemonEntry}. Run "npm run build".`);
  }

  let ownsLock = acquireLock();
  if (!ownsLock) {
    // A lock left behind by a crashed process would otherwise stall every
    // caller for the full start timeout.
    await removeStaleLock();
    ownsLock = acquireLock();
  }

  if (!ownsLock) {
    // Another MCP process is starting the daemon; wait for it.
    if (await waitForHealth(START_TIMEOUT_MS)) return;
    await removeStaleLock();
    ownsLock = acquireLock();
    if (!ownsLock) {
      if (await isHealthy()) return;
      throw new Error(`Outlook daemon did not start. See ${logPath}.`);
    }
  }

  try {
    if (!(await isHealthy())) spawnDaemon();
    if (!(await waitForHealth(START_TIMEOUT_MS))) {
      throw new Error(`Outlook daemon did not start. See ${logPath}.`);
    }
  } finally {
    if (ownsLock) {
      try {
        fs.unlinkSync(lockPath);
      } catch {
        // Lock already removed.
      }
    }
  }
}

async function rpcCall<T>(method: string, params: Record<string, unknown>, timeoutMs: number): Promise<T> {
  const response = await httpRequest("POST", "/rpc", JSON.stringify({ method, params }), timeoutMs);
  if (response.status !== 200) {
    throw new Error(`Outlook daemon HTTP ${response.status}: ${response.body}`);
  }

  let parsed: { ok?: boolean; result?: T; error?: string };
  try {
    parsed = JSON.parse(response.body) as { ok?: boolean; result?: T; error?: string };
  } catch {
    throw new Error("Invalid response from Outlook daemon.");
  }

  if (!parsed.ok) throw new Error(parsed.error ?? "Unknown Outlook daemon error.");
  return parsed.result as T;
}

export type CallDaemonOptions = {
  /** Override the socket timeout for slow operations. */
  timeoutMs?: number;
  /** Set false for non-idempotent calls that must not be replayed. */
  retry?: boolean;
};

/**
 * Call a method on the shared daemon, starting it if needed. A single daemon
 * owns the token store and refreshes it, so any number of MCP sessions can
 * share one login without racing each other.
 */
export async function callDaemon<T>(
  method: string,
  params: Record<string, unknown> = {},
  options: CallDaemonOptions = {},
): Promise<T> {
  try {
    return await rpcCall<T>(method, params, options.timeoutMs ?? RPC_TIMEOUT_MS);
  } catch (error) {
    if (options.retry === false || !(error instanceof DaemonUnavailableError)) throw error;
    log.debug("Outlook daemon is not reachable, starting it");
    await ensureDaemon();
    return rpcCall<T>(method, params, options.timeoutMs ?? RPC_TIMEOUT_MS);
  }
}

export { socketPath as daemonSocketPath, logPath as daemonLogPath };
