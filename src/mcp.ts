import { accountRoutes } from "./tools/account.js";
import { contactRoutes } from "./tools/contacts.js";
import { mailRoutes } from "./tools/mail.js";
import type { RouteTable } from "./routes.js";

/** Every tool the server exposes, shared by the MCP layer and the daemon. */
export function allRoutes(): RouteTable {
  return { ...accountRoutes, ...mailRoutes, ...contactRoutes };
}

export const SERVER_NAME = "outlooklivemcp";
export const SERVER_VERSION = "0.2.0";
