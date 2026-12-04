import type { z } from "zod";
import type { ToolContext } from "./context.js";

/** ZodRawShape — the same shape `registerTool` accepts as inputSchema. */
export type RouteSchema = z.ZodRawShape;

export type RouteAnnotations = {
  readOnlyHint?: boolean;
  destructiveHint?: boolean;
  idempotentHint?: boolean;
};

/** Handlers are stored untyped; `route()` type-checks them against the schema. */
/* eslint-disable-next-line @typescript-eslint/no-explicit-any */
export type AnyHandler = (ctx: ToolContext, args: any) => Promise<unknown>;

export type Route = {
  title: string;
  description: string;
  annotations?: RouteAnnotations;
  schema: RouteSchema;
  handler: AnyHandler;
};

/**
 * Declares one tool. The schema drives both MCP input validation (client side)
 * and daemon-side re-validation, and the handler's `args` are inferred from it.
 */
export function route<S extends RouteSchema>(
  name: string,
  definition: {
    title: string;
    description: string;
    annotations?: RouteAnnotations;
    schema: S;
    handler: (ctx: ToolContext, args: z.output<z.ZodObject<S>>) => Promise<unknown>;
  },
): [string, Route] {
  return [name, definition as unknown as Route];
}

export type RouteTable = Record<string, Route>;
