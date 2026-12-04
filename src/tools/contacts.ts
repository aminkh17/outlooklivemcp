import { z } from "zod";
import type { ToolContext } from "../context.js";
import { route, type RouteTable } from "../routes.js";

const CONTACT_SELECT = [
  "id",
  "displayName",
  "givenName",
  "surname",
  "emailAddresses",
  "businessPhones",
  "mobilePhone",
  "homePhones",
  "companyName",
  "jobTitle",
  "department",
  "officeLocation",
  "personalNotes",
  "createdDateTime",
  "lastModifiedDateTime",
].join(",");

const accountArg = z
  .string()
  .optional()
  .describe("Account id from list_accounts. Defaults to the first configured account.");

const folderArg = z
  .string()
  .optional()
  .describe("Contact folder id. Omit to use the default contacts folder.");

type GraphContact = {
  id: string;
  displayName?: string;
  givenName?: string;
  surname?: string;
  emailAddresses?: { address?: string; name?: string }[];
  businessPhones?: string[];
  mobilePhone?: string;
  homePhones?: string[];
  companyName?: string;
  jobTitle?: string;
  department?: string;
  officeLocation?: string;
  personalNotes?: string;
  createdDateTime?: string;
  lastModifiedDateTime?: string;
};

function summarizeContact(contact: GraphContact) {
  return {
    id: contact.id,
    displayName: contact.displayName,
    givenName: contact.givenName,
    surname: contact.surname,
    emails: (contact.emailAddresses ?? [])
      .map((e) => e.address)
      .filter((a): a is string => Boolean(a)),
    mobilePhone: contact.mobilePhone,
    businessPhones: contact.businessPhones ?? [],
    homePhones: contact.homePhones ?? [],
    companyName: contact.companyName,
    jobTitle: contact.jobTitle,
    department: contact.department,
    officeLocation: contact.officeLocation,
    notes: contact.personalNotes,
    created: contact.createdDateTime,
    modified: contact.lastModifiedDateTime,
  };
}

function contactCollection(folderId: string | undefined): string {
  return folderId
    ? `/me/contactFolders/${encodeURIComponent(folderId)}/contacts`
    : "/me/contacts";
}

type ContactInput = {
  givenName?: string;
  surname?: string;
  displayName?: string;
  emails?: string[];
  mobilePhone?: string;
  businessPhones?: string[];
  companyName?: string;
  jobTitle?: string;
  notes?: string;
};

function contactBody(input: ContactInput, requireDisplayName: boolean): Record<string, unknown> {
  const body: Record<string, unknown> = {};
  if (input.givenName !== undefined) body.givenName = input.givenName;
  if (input.surname !== undefined) body.surname = input.surname;
  if (input.emails !== undefined) {
    body.emailAddresses = input.emails.map((address) => ({ address, name: address }));
  }
  if (input.mobilePhone !== undefined) body.mobilePhone = input.mobilePhone;
  if (input.businessPhones !== undefined) body.businessPhones = input.businessPhones;
  if (input.companyName !== undefined) body.companyName = input.companyName;
  if (input.jobTitle !== undefined) body.jobTitle = input.jobTitle;
  if (input.notes !== undefined) body.personalNotes = input.notes;

  const derived = [input.givenName, input.surname].filter(Boolean).join(" ").trim();
  if (input.displayName !== undefined) {
    body.displayName = input.displayName;
  } else if (derived.length > 0) {
    body.displayName = derived;
  } else if (requireDisplayName) {
    const fallback = input.emails?.[0];
    if (!fallback) {
      throw new Error("Provide displayName, givenName/surname, or at least one email address.");
    }
    body.displayName = fallback;
  }

  return body;
}

const contactFields = {
  givenName: z.string().optional().describe("First name."),
  surname: z.string().optional().describe("Last name."),
  displayName: z.string().optional().describe("Display name. Derived from names when omitted."),
  emails: z.array(z.string().min(3)).optional().describe("Email addresses."),
  mobilePhone: z.string().optional().describe("Mobile phone."),
  businessPhones: z.array(z.string()).optional().describe("Business phone numbers."),
  companyName: z.string().optional().describe("Company name."),
  jobTitle: z.string().optional().describe("Job title."),
  notes: z.string().optional().describe("Free-form notes (stored as personalNotes)."),
};

export const contactRoutes: RouteTable = Object.fromEntries([
  route("list_contact_folders", {
    title: "List contact folders",
    description:
      "List contact folders. The default contacts folder is separate and is covered by list_contacts without a folder id.",
    annotations: { readOnlyHint: true },
    schema: { account: accountArg },
    async handler(ctx, { account }) {
      const graph = ctx.graph(account);
      const result = await graph.get<{
        value: { id: string; displayName: string; parentFolderId?: string }[];
      }>("/me/contactFolders", { $top: 100, $select: "id,displayName,parentFolderId" });
      return {
        count: result.value.length,
        folders: result.value.map((folder) => ({
          id: folder.id,
          name: folder.displayName,
          parentId: folder.parentFolderId,
        })),
      };
    },
  }),

  route("list_contacts", {
    title: "List contacts",
    description: "List contacts from the default folder or a specific contact folder.",
    annotations: { readOnlyHint: true },
    schema: {
      account: accountArg,
      folder: folderArg,
      top: z.number().int().min(1).max(200).optional().describe("Page size, 1-200. Defaults to 50."),
      skip: z.number().int().min(0).optional().describe("Number of contacts to skip."),
    },
    async handler(ctx, { account, folder, top, skip }) {
      const graph = ctx.graph(account);
      const result = await graph.get<{ value: GraphContact[]; "@odata.nextLink"?: string }>(
        contactCollection(folder),
        { $top: top ?? 50, $skip: skip, $select: CONTACT_SELECT },
      );
      return {
        count: result.value.length,
        hasMore: Boolean(result["@odata.nextLink"]),
        contacts: result.value.map(summarizeContact),
      };
    },
  }),

  route("search_contacts", {
    title: "Search contacts",
    description:
      "Search contacts by name, email, company, or phone across the default folder and all contact folders.",
    annotations: { readOnlyHint: true },
    schema: {
      account: accountArg,
      query: z.string().min(1).describe("Text to match, case-insensitive."),
      limit: z.number().int().min(1).max(100).optional().describe("Max matches. Defaults to 20."),
      scanLimit: z
        .number()
        .int()
        .min(50)
        .max(2000)
        .optional()
        .describe("Max contacts to scan across folders. Defaults to 500."),
    },
    async handler(ctx, { account, query, limit, scanLimit }) {
      const graph = ctx.graph(account);
      const needle = (query as string).trim().toLowerCase();
      const maxMatches = limit ?? 20;
      const maxScan = scanLimit ?? 500;

      const folders = await graph.get<{ value: { id: string; displayName: string }[] }>(
        "/me/contactFolders",
        { $top: 100, $select: "id,displayName" },
      );

      const sources: { name: string; path: string }[] = [
        { name: "Contacts", path: "/me/contacts" },
        ...folders.value.map((folder) => ({
          name: folder.displayName,
          path: `/me/contactFolders/${encodeURIComponent(folder.id)}/contacts`,
        })),
      ];

      const matches: { folder: string; contact: ReturnType<typeof summarizeContact> }[] = [];
      let scanned = 0;

      for (const source of sources) {
        if (scanned >= maxScan || matches.length >= maxMatches) break;
        const page = await graph.paginate<GraphContact>(
          source.path,
          { $top: 100, $select: CONTACT_SELECT },
          Math.min(200, maxScan - scanned),
        );
        scanned += page.items.length;

        for (const contact of page.items) {
          const haystack = [
            contact.displayName,
            contact.givenName,
            contact.surname,
            contact.companyName,
            contact.jobTitle,
            contact.mobilePhone,
            ...(contact.emailAddresses ?? []).map((e) => e.address),
            ...(contact.businessPhones ?? []),
          ]
            .filter(Boolean)
            .join(" ")
            .toLowerCase();

          if (haystack.includes(needle)) {
            matches.push({ folder: source.name, contact: summarizeContact(contact) });
            if (matches.length >= maxMatches) break;
          }
        }
      }

      return {
        query,
        scanned,
        truncatedScan: scanned >= maxScan,
        count: matches.length,
        matches,
      };
    },
  }),

  route("get_contact", {
    title: "Get contact",
    description: "Read one contact by id.",
    annotations: { readOnlyHint: true },
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Contact id."),
      folder: folderArg,
    },
    async handler(ctx, { account, id, folder }) {
      const graph = ctx.graph(account);
      const contact = await graph.get<GraphContact>(
        `${contactCollection(folder)}/${encodeURIComponent(id as string)}`,
        { $select: CONTACT_SELECT },
      );
      return summarizeContact(contact);
    },
  }),

  route("create_contact", {
    title: "Create contact",
    description: "Create a contact in the default folder or a specific contact folder.",
    schema: { account: accountArg, folder: folderArg, ...contactFields },
    async handler(ctx, args) {
      const { account, folder, ...fields } = args as typeof args & ContactInput;
      const graph = ctx.graph(account);
      const body = contactBody(fields, true);
      const created = await graph.post<GraphContact>(contactCollection(folder), body);
      return { created: true, contact: summarizeContact(created) };
    },
  }),

  route("update_contact", {
    title: "Update contact",
    description: "Update fields on an existing contact. Only the fields you pass are changed.",
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Contact id."),
      folder: folderArg,
      ...contactFields,
    },
    async handler(ctx, args) {
      const { account, id, folder, ...fields } = args as typeof args & ContactInput & { id: string };
      const graph = ctx.graph(account);
      const body = contactBody(fields, false);
      if (Object.keys(body).length === 0) {
        throw new Error("Nothing to update. Pass at least one field.");
      }
      const updated = await graph.patch<GraphContact>(
        `${contactCollection(folder)}/${encodeURIComponent(id)}`,
        body,
      );
      return { updated: true, contact: summarizeContact(updated) };
    },
  }),

  route("delete_contact", {
    title: "Delete contact",
    description: "Delete a contact.",
    annotations: { destructiveHint: true },
    schema: {
      account: accountArg,
      id: z.string().min(1).describe("Contact id."),
      folder: folderArg,
    },
    async handler(ctx, { account, id, folder }) {
      const graph = ctx.graph(account);
      await graph.delete(`${contactCollection(folder)}/${encodeURIComponent(id as string)}`);
      return { deleted: true, id };
    },
  }),
]);
