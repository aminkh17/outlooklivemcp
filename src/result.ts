import { AuthError } from "./auth.js";
import { ConfigError } from "./config.js";
import { GraphError } from "./graph.js";

export type ToolResult = {
  content: { type: "text"; text: string }[];
  isError?: boolean;
};

export function jsonResult(data: unknown): ToolResult {
  return {
    content: [{ type: "text", text: JSON.stringify(data, null, 2) }],
  };
}

export function errorResult(message: string): ToolResult {
  return {
    isError: true,
    content: [{ type: "text", text: message }],
  };
}

export function formatError(error: unknown): string {
  if (error instanceof GraphError) {
    const parts = [`Microsoft Graph returned ${error.status}${error.code ? ` (${error.code})` : ""}.`, error.message];
    if (error.status === 403) {
      parts.push(
        "This usually means the app is missing a delegated permission or the user has not consented. " +
          "Re-run the login for this account and accept the requested scopes.",
      );
    }
    if (error.status === 404) {
      parts.push("The requested message, contact, or folder was not found in this account.");
    }
    return parts.join("\n");
  }
  if (error instanceof AuthError) return error.message;
  if (error instanceof ConfigError) return error.message;
  if (error instanceof Error) return error.message;
  return String(error);
}

/** Wraps a tool handler so failures become readable tool errors, not crashes. */
export function guarded<Args>(
  fn: (args: Args) => Promise<unknown>,
): (args: Args) => Promise<ToolResult> {
  return async (args: Args) => {
    try {
      return jsonResult(await fn(args));
    } catch (error) {
      return errorResult(formatError(error));
    }
  };
}
