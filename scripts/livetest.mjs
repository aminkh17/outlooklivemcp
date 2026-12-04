// Live end-to-end test through the shared daemon.
// Usage: node scripts/livetest.mjs
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

const transport = new StdioClientTransport({ command: "node", args: ["dist/index.js", "serve"] });
const client = new Client({ name: "livetest", version: "1.0.0" });
await client.connect(transport);

const out = {};

const { tools } = await client.listTools();
out.toolCount = tools.length;
out.draftTools = tools.filter((t) => /draft/i.test(t.name)).map((t) => t.name);

const accounts = await client.callTool({ name: "list_accounts", arguments: {} });
const accountsData = JSON.parse(accounts.content[0].text);
out.accounts = accountsData.accounts.map((a) => ({
  id: a.id,
  signedIn: a.signedIn,
  hasSignature: a.hasSignature,
  senderNames: a.senderNames,
}));

const folders = await client.callTool({ name: "list_mail_folders", arguments: {} });
out.folderCount = JSON.parse(folders.content[0].text).count;

const inbox = await client.callTool({ name: "list_messages", arguments: { folder: "inbox", top: 2 } });
out.inbox = JSON.parse(inbox.content[0].text).messages.map((m) => m.subject);

const contacts = await client.callTool({ name: "list_contacts", arguments: { top: 2 } });
out.contacts = JSON.parse(contacts.content[0].text).count;

console.log(JSON.stringify(out, null, 2));
await client.close();
