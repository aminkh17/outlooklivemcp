import { z } from "zod";
import type { ToolContext } from "../context.js";
import { route, type RouteTable } from "../routes.js";
import { senderFor, senderNameFor } from "../config.js";
import { appendSignature } from "../signature.js";

export const WELL_KNOWN_FOLDERS = [
  "inbox",
  "drafts",
  "sentitems",
  "deleteditems",
  "junkemail",
  "archive",
  "outbox",
  "conversationhistory",
  "msgfolderroot",
  "scheduled",
  "searchfolders",
] as const;

const MESSAGE_SELECT = [
  "id",
  "conversationId",
  "subject",
  "from",
  "sender",
  "toRecipients",
  "ccRecipients",
  "receivedDateTime",
  "sentDateTime",
  "isRead",
  "isDraft",
  "hasAttachments",
  "bodyPreview",
  "parentFolderId",
  "webLink",
].join(",");

const accountArg = z
  .string()
  .optional()
  .describe("Account id from list_accounts. Defaults to the first configured account.");

const folderArg = z
  .string()
  .optional()
  .describe(
    "Folder id or well-known name: inbox, drafts, sentitems, deleteditems, junkemail, archive, outbox.",
  );

const signatureArg = z
  .boolean()
  .optional()
  .describe(
    "Append the account's configured signature to the message. Defaults to true. Set false to send without it.",
  );

type GraphRecipient = { emailAddress?: { address?: string; name?: string } };

type GraphMessage = {
  id: string;
  conversationId?: string;
  subject?: string;
  from?: GraphRecipient;
  sender?: GraphRecipient;
  toRecipients?: GraphRecipient[];
  ccRecipients?: GraphRecipient[];
  receivedDateTime?: string;
  sentDateTime?: string;
  isRead?: boolean;
  isDraft?: boolean;
  hasAttachments?: boolean;
  bodyPreview?: string;
  parentFolderId?: string;
  webLink?: string;
  body?: { contentType?: string; content?: string };
};

function addressList(recipients: GraphRecipient[] | undefined): { address: string; name?: string }[] {
  return (recipients ?? [])
    .map((r) => ({
      address: r.emailAddress?.address ?? "",
      name: r.emailAddress?.name,
    }))
    .filter((r) => r.address.length > 0);
}

function summarizeMessage(message: GraphMessage) {
  return {
    id: message.id,
    conversationId: message.conversationId,
    subject: message.subject ?? "(no subject)",
    from: message.from?.emailAddress?.address,
    fromName: message.from?.emailAddress?.name,
    to: addressList(message.toRecipients),
    cc: addressList(message.ccRecipients),
    received: message.receivedDateTime,
    sent: message.sentDateTime,
    isRead: message.isRead,
    isDraft: message.isDraft,
    hasAttachments: message.hasAttachments,
    preview: message.bodyPreview,
    folderId: message.parentFolderId,
    webLink: message.webLink,
  };
}

function folderPath(folder: string | undefined, suffix: string): string {
  if (!folder) return `/me/${suffix}`;
  return `/me/mailFolders/${encodeURIComponent(folder)}/${suffix}`;
}

function escapeSearch(query: string): string {
  // Graph requires the search expression to be double-quoted.
  return `"${query.replace(/"/g, " ")}"`;
}

function recipients(addresses: string[] | undefined): GraphRecipient[] | undefined {
  if (!addresses || addresses.length === 0) return undefined;
  return addresses.map((address) => ({ emailAddress: { address } }));
}

/** Builds the Graph message object shared by send_mail and create_draft. */
function buildMessage(
  ctx: ToolContext,
  args: {
    account?: string;
    from?: string;
    to?: string[];
    cc?: string[];
    bcc?: string[];
    subject?: string;
    body?: string;
    html?: boolean;
    signature?: boolean;
  },
): { accountId: string; sender: string; senderName?: string; message: Record<string, unknown>; signatureAppended: boolean } {
  const accountConfig = ctx.account(args.account);
  const sender = senderFor(accountConfig, args.from);
  const senderName = senderNameFor(accountConfig, sender);

  const isHtml = args.html ?? false;
  const rawBody = args.body ?? "";
  const signatureAppended = args.signature !== false && Boolean(accountConfig.signature);
  const finalBody = signatureAppended
    ? appendSignature(rawBody, isHtml, accountConfig.signature)
    : rawBody;

  const fromAddress: Record<string, unknown> = { address: sender };
  if (senderName) fromAddress.name = senderName;

  const message: Record<string, unknown> = {
    subject: args.subject ?? "(no subject)",
    from: { emailAddress: fromAddress },
    body: { contentType: isHtml ? "HTML" : "Text", content: finalBody },
    toRecipients: recipients(args.to) ?? [],
  };
  const cc = recipients(args.cc);
  if (cc) message.ccRecipients = cc;
  const bcc = recipients(args.bcc);
  if (bcc) message.bccRecipients = bcc;

  return { accountId: accountConfig.id, sender, senderName, message, signatureAppended };
}

export const mailRoutes: RouteTable = Object.fromEntries([
  route("list_mail_folders", {
    title: "List mail folders",
    description:
      "List the mailbox folders with item and unread counts. Use a folder id with list_messages to read that folder.",
    annotations: { readOnlyHint: true },
    schema: {
      account: accountArg,
      includeChildren: z
        .boolean()
        .optional()
        .describe("Also list child folders (subfolders). Defaults to false."),
    },
    async handler(ctx, { account, includeChildren }) {
      const graph = ctx.graph(account);
      const top = await graph.get<{ value: any[] }>("/me/mailFolders", {
        $top: 200,
        $select: "id,displayName,parentFolderId,totalItemCount,unreadItemCount,childFolderCount",
      });

      const folders = top.value.map((folder) => ({
        id: folder.id,
        name: folder.displayName,
        parentId: folder.parentFolderId,
        total: folder.totalItemCount,
        unread: folder.unreadItemCount,
        childCount: folder.childFolderCount,
        children: undefined as { id: string; name: string }[] | undefined,
      }));

      if (includeChildren) {
        for (const folder of folders) {
          if (!folder.childCount) continue;
          const children = await graph.get<{ value: any[] }>(
            `/me/mailFolders/${encodeURIComponent(folder.id)}/childFolders`,
            { $top: 200, $select: "id,displayName,parentFolderId,totalItemCount,unreadItemCount" },
          );
          folder.children = children.value.map((child) => ({
            id: child.id,
            name: child.displayName,
          }));
        }
      }

      return { count: folders.length, folders };
    },
  }),

  route("list_messages", {
    title: "List messages",
    description:
      "List messages in a folder, newest first. Returns compact summaries with ids for get_message.",
    annotations: { readOnlyHint: true },
    schema: {
      account: accountArg,
      folder: folderArg,
      top: z.number().int().min(1).max(100).optional().describe("Page size, 1-100. Defaults to 20."),
      skip: z.number().int().min(0).optional().describe("Number of messages to skip."),
      unreadOnly: z.boolean().optional().describe("Only return unread messages."),
      since: z
        .string()
        .optional()
        .describe("ISO 8601 date. Only return messages received on or after it."),
    },
    async handler(ctx, { account, folder, top, skip, unreadOnly, since }) {
      const graph = ctx.graph(account);
      const filters: string[] = [];
      if (unreadOnly) filters.push("isRead eq false");
      if (since) filters.push(`receivedDateTime ge ${since}`);

      const result = await graph.get<{ value: GraphMessage[]; "@odata.nextLink"?: string }>(
        folderPath(folder ?? "inbox", "messages"),
        {
          $top: top ?? 20,
          $skip: skip,
          $select: MESSAGE_SELECT,
          $orderby: "receivedDateTime desc",
          $filter: filters.length > 0 ? filters.join(" and ") : undefined,
        },
      );

      return {
        count: result.value.length,
        hasMore: Boolean(result["@odata.nextLink"]),
        messages: result.value.map(summarizeMessage),
      };
    },
  }),

  route("search_messages", {
    title: "Search messages",
    description:
      "Search the mailbox using Microsoft Graph's server-side search (matches subject, body, and sender).",
    annotations: { readOnlyHint: true },
    schema: {
      account: accountArg,
      query: z.string().min(1).describe("Search text, for example: invoice or from:linkedin"),
      folder: folderArg,
      top: z.number().int().min(1).max(100).optional().describe("Max results, 1-100. Defaults to 20."),
    },
    async handler(ctx, { account, query, folder, top }) {
      const graph = ctx.graph(account);
      const result = await graph.get<{ value: GraphMessage[]; "@odata.nextLink"?: string }>(
        folderPath(folder, "messages"),
        {
          $search: escapeSearch(query),
          $top: top ?? 20,
          $select: MESSAGE_SELECT,
        },
      );

      return {
        query,
        count: result.value.length,
        hasMore: Boolean(result["@odata.nextLink"]),
        messages: result.value.map(summarizeMessage),
      };
    },
  }),

  route("get_message", {
    title: "Get message",
    description:
      "Read one message in full, including its body. Use list_messages or search_messages to find the id.",
    annotations: { readOnlyHint: true },
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Message id."),
      format: z
        .enum(["text", "html"])
        .optional()
        .describe("Preferred body format. The stored body is returned as-is if it differs."),
      includeAttachments: z
        .boolean()
        .optional()
        .describe("Include attachment metadata (name, type, size). Defaults to false."),
    },
    async handler(ctx, { account, id, format, includeAttachments }) {
      const graph = ctx.graph(account);
      const message = await graph.get<GraphMessage>(`/me/messages/${encodeURIComponent(id)}`, {
        $select: `${MESSAGE_SELECT},body,internetMessageId,importance`,
      });

      let attachments:
        | { id: string; name: string; contentType: string; size: number; isInline: boolean }[]
        | undefined;

      if (includeAttachments) {
        const list = await graph.get<{ value: any[] }>(
          `/me/messages/${encodeURIComponent(id)}/attachments`,
          { $select: "id,name,contentType,size,isInline" },
        );
        attachments = list.value.map((a) => ({
          id: a.id,
          name: a.name,
          contentType: a.contentType,
          size: a.size,
          isInline: a.isInline,
        }));
      }

      return {
        ...summarizeMessage(message),
        internetMessageId: (message as any).internetMessageId,
        importance: (message as any).importance,
        bodyContentType: message.body?.contentType,
        body: message.body?.content,
        requestedFormat: format,
        attachments,
      };
    },
  }),

  route("send_mail", {
    title: "Send mail",
    description:
      "Send a new message now. The From address must be one of the senders configured for the account. " +
      "The account signature is appended unless signature is false. Use create_draft instead to prepare a message for review.",
    schema: {
      account: accountArg,
      from: z
        .string()
        .optional()
        .describe("Sender address. Must be in the account's configured senders."),
      to: z.array(z.string().min(3)).min(1).describe("Recipient addresses."),
      cc: z.array(z.string().min(3)).optional().describe("Cc addresses."),
      bcc: z.array(z.string().min(3)).optional().describe("Bcc addresses."),
      subject: z.string().describe("Subject line."),
      body: z.string().describe("Message body."),
      html: z.boolean().optional().describe("Treat the body as HTML. Defaults to false (plain text)."),
      signature: signatureArg,
      saveToSentItems: z
        .boolean()
        .optional()
        .describe("Store a copy in Sent Items. Defaults to true."),
    },
    async handler(ctx, args) {
      const { sender, senderName, message, signatureAppended } = buildMessage(ctx, args);
      const graph = ctx.graph(args.account);

      await graph.post("/me/sendMail", {
        message,
        saveToSentItems: args.saveToSentItems ?? true,
      });

      return {
        sent: true,
        from: sender,
        fromName: senderName,
        to: args.to ?? [],
        cc: args.cc ?? [],
        bcc: args.bcc ?? [],
        subject: args.subject,
        signatureAppended,
        savedToSentItems: args.saveToSentItems ?? true,
      };
    },
  }),

  route("create_draft", {
    title: "Create draft",
    description:
      "Create an email draft in the Drafts folder for review. It is not sent. The From address must be one " +
      "of the account's configured senders, and the account signature is appended unless signature is false. " +
      "Review it in Outlook, then send with send_draft.",
    schema: {
      account: accountArg,
      from: z
        .string()
        .optional()
        .describe("Sender address. Must be in the account's configured senders."),
      to: z.array(z.string().min(3)).optional().describe("Recipient addresses. Can be added later."),
      cc: z.array(z.string().min(3)).optional().describe("Cc addresses."),
      bcc: z.array(z.string().min(3)).optional().describe("Bcc addresses."),
      subject: z.string().describe("Subject line."),
      body: z.string().describe("Message body."),
      html: z.boolean().optional().describe("Treat the body as HTML. Defaults to false (plain text)."),
      signature: signatureArg,
    },
    async handler(ctx, args) {
      const { sender, senderName, message, signatureAppended } = buildMessage(ctx, args);
      const graph = ctx.graph(args.account);

      // Creating inside the well-known Drafts folder marks the message as a draft.
      const created = await graph.post<GraphMessage>("/me/mailFolders/drafts/messages", message);

      return {
        created: true,
        draftId: created.id,
        folder: "Drafts",
        from: sender,
        fromName: senderName,
        to: args.to ?? [],
        cc: args.cc ?? [],
        bcc: args.bcc ?? [],
        subject: args.subject,
        signatureAppended,
        webLink: created.webLink,
        nextStep: "Review it in Outlook or with get_message, then send it with send_draft.",
      };
    },
  }),

  route("update_draft", {
    title: "Update draft",
    description:
      "Change fields on an existing draft. Only the fields you pass are changed. Resaving the body replaces " +
      "the signature according to the signature argument.",
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Draft message id."),
      from: z
        .string()
        .optional()
        .describe("Sender address. Must be in the account's configured senders."),
      to: z.array(z.string().min(3)).optional().describe("Replaces the recipient list."),
      cc: z.array(z.string().min(3)).optional().describe("Replaces the cc list."),
      bcc: z.array(z.string().min(3)).optional().describe("Replaces the bcc list."),
      subject: z.string().optional().describe("New subject line."),
      body: z.string().optional().describe("New message body."),
      html: z.boolean().optional().describe("Treat the body as HTML. Defaults to false (plain text)."),
      signature: signatureArg,
    },
    async handler(ctx, args) {
      const graph = ctx.graph(args.account);
      const patch: Record<string, unknown> = {};

      if (args.subject !== undefined) patch.subject = args.subject;
      if (args.body !== undefined) {
        const isHtml = args.html ?? false;
        const signatureAppended = args.signature !== false && Boolean(ctx.account(args.account).signature);
        patch.body = {
          contentType: isHtml ? "HTML" : "Text",
          content: signatureAppended
            ? appendSignature(args.body, isHtml, ctx.account(args.account).signature)
            : args.body,
        };
      }
      if (args.from !== undefined) {
        const accountConfig = ctx.account(args.account);
        const sender = senderFor(accountConfig, args.from);
        const fromAddress: Record<string, unknown> = { address: sender };
        const senderName = senderNameFor(accountConfig, sender);
        if (senderName) fromAddress.name = senderName;
        patch.from = { emailAddress: fromAddress };
      }
      const to = recipients(args.to);
      if (to) patch.toRecipients = to;
      const cc = recipients(args.cc);
      if (cc) patch.ccRecipients = cc;
      const bcc = recipients(args.bcc);
      if (bcc) patch.bccRecipients = bcc;

      if (Object.keys(patch).length === 0) {
        throw new Error("Nothing to update. Pass at least one field to change.");
      }

      const updated = await graph.patch<GraphMessage>(
        `/me/messages/${encodeURIComponent(args.id as string)}`,
        patch,
      );
      return { updated: true, draftId: updated.id, subject: updated.subject, isDraft: updated.isDraft };
    },
  }),

  route("list_drafts", {
    title: "List drafts",
    description: "List the messages in the Drafts folder, newest first.",
    annotations: { readOnlyHint: true },
    schema: {
      account: accountArg,
      top: z.number().int().min(1).max(100).optional().describe("Page size, 1-100. Defaults to 20."),
      skip: z.number().int().min(0).optional().describe("Number of drafts to skip."),
    },
    async handler(ctx, { account, top, skip }) {
      const graph = ctx.graph(account);
      const result = await graph.get<{ value: GraphMessage[]; "@odata.nextLink"?: string }>(
        "/me/mailFolders/drafts/messages",
        {
          $top: top ?? 20,
          $skip: skip,
          $select: MESSAGE_SELECT,
          $orderby: "lastModifiedDateTime desc",
        },
      );
      return {
        count: result.value.length,
        hasMore: Boolean(result["@odata.nextLink"]),
        drafts: result.value.map(summarizeMessage),
      };
    },
  }),

  route("send_draft", {
    title: "Send draft",
    description:
      "Send an existing draft from the Drafts folder as-is. Review it first with get_message. " +
      "For a fresh message prefer send_mail or create_draft.",
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Draft message id."),
    },
    async handler(ctx, { account, id }) {
      const graph = ctx.graph(account);
      const draft = await graph.get<GraphMessage>(`/me/messages/${encodeURIComponent(id)}`, {
        $select: "id,subject,isDraft",
      });
      if (!draft.isDraft) {
        throw new Error(
          "That message is not a draft. send_draft only sends items from the Drafts folder.",
        );
      }
      await graph.post(`/me/messages/${encodeURIComponent(id)}/send`);
      return { sent: true, draftId: id, subject: draft.subject ?? "(no subject)" };
    },
  }),

  route("delete_draft", {
    title: "Delete draft",
    description: "Move a draft to Deleted Items without sending it.",
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Draft message id."),
    },
    async handler(ctx, { account, id }) {
      const graph = ctx.graph(account);
      await graph.delete(`/me/messages/${encodeURIComponent(id)}`);
      return { deleted: true, id };
    },
  }),

  route("reply_to_message", {
    title: "Reply to message",
    description:
      "Reply to a message immediately. The account signature is appended to the reply text. " +
      "Use create_draft to prepare a reply for review instead.",
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Message id to reply to."),
      comment: z.string().describe("Reply text. It is placed above the quoted original."),
      replyAll: z.boolean().optional().describe("Reply to all recipients. Defaults to false."),
      signature: signatureArg,
    },
    async handler(ctx, { account, id, comment, replyAll, signature }) {
      const graph = ctx.graph(account);
      const accountConfig = ctx.account(account);
      const finalComment =
        signature !== false ? appendSignature(comment, false, accountConfig.signature) : comment;
      const action = replyAll ? "replyAll" : "reply";
      await graph.post(`/me/messages/${encodeURIComponent(id)}/${action}`, {
        comment: finalComment,
      });
      return {
        replied: true,
        messageId: id,
        replyAll: Boolean(replyAll),
        signatureAppended: signature !== false && Boolean(accountConfig.signature),
      };
    },
  }),

  route("move_message", {
    title: "Move message",
    description: "Move a message to another folder. Use list_mail_folders to find folder ids.",
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Message id."),
      destination: z
        .string()
        .min(1)
        .describe("Destination folder id or well-known name such as archive or deleteditems."),
    },
    async handler(ctx, { account, id, destination }) {
      const graph = ctx.graph(account);
      const moved = await graph.post<{ id: string; parentFolderId: string }>(
        `/me/messages/${encodeURIComponent(id)}/move`,
        { destinationId: destination },
      );
      return { moved: true, id: moved.id, folderId: moved.parentFolderId };
    },
  }),

  route("mark_message_read", {
    title: "Mark message read or unread",
    description: "Set the read state of a message.",
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Message id."),
      isRead: z.boolean().describe("true to mark read, false to mark unread."),
    },
    async handler(ctx, { account, id, isRead }) {
      const graph = ctx.graph(account);
      await graph.patch(`/me/messages/${encodeURIComponent(id)}`, { isRead });
      return { id, isRead };
    },
  }),

  route("delete_message", {
    title: "Delete message",
    description: "Move a message to Deleted Items.",
    annotations: { destructiveHint: true },
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Message id."),
    },
    async handler(ctx, { account, id }) {
      const graph = ctx.graph(account);
      await graph.delete(`/me/messages/${encodeURIComponent(id)}`);
      return { deleted: true, id };
    },
  }),
]);
