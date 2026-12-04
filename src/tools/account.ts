import { z } from "zod";
import type { ToolContext } from "../context.js";
import { route, type RouteTable } from "../routes.js";
import { listStoredTokens } from "../auth.js";

const accountArg = z
  .string()
  .optional()
  .describe("Account id from list_accounts. Defaults to the first configured account.");

export const accountRoutes: RouteTable = Object.fromEntries([
  route("list_accounts", {
    title: "List accounts",
    description:
      "List the configured mail accounts, their allowed From addresses, display names, signature state, and whether each one is signed in.",
    annotations: { readOnlyHint: true },
    schema: {},
    async handler(ctx) {
      const tokens = await listStoredTokens();
      const byId = new Map(tokens.map((token) => [token.accountId, token]));

      return {
        defaultAccount: ctx.config.accounts[0]?.id,
        accounts: ctx.config.accounts.map((account) => {
          const token = byId.get(account.id);
          return {
            id: account.id,
            label: account.label,
            senders: account.senders,
            senderNames: account.senderNames,
            hasSignature: Boolean(account.signature),
            defaultSender: account.defaultSender ?? account.senders[0],
            signedIn: Boolean(token),
            username: token?.username,
            tokenExpiresAt: token ? new Date(token.expiresAt).toISOString() : undefined,
          };
        }),
      };
    },
  }),

  route("get_my_profile", {
    title: "Get my profile",
    description:
      "Return the Microsoft Graph profile for an account: display name, user principal name, and mail address.",
    annotations: { readOnlyHint: true },
    schema: { account: accountArg },
    async handler(ctx, { account }) {
      const graph = ctx.graph(account);
      const me = await graph.get<{
        id: string;
        displayName?: string;
        mail?: string | null;
        userPrincipalName?: string;
      }>("/me", { $select: "id,displayName,mail,userPrincipalName" });

      return {
        id: me.id,
        displayName: me.displayName,
        mail: me.mail,
        userPrincipalName: me.userPrincipalName,
        configuredSenders: ctx.account(account).senders,
      };
    },
  }),
]);
