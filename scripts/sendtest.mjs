// Sends a test message through a freshly spawned server (new build).
// Usage: node scripts/sendtest.mjs <to> <subject> <body>
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

const [to, subject, body] = process.argv.slice(2);
if (!to || !subject || !body) {
  console.error("usage: node scripts/sendtest.mjs <to> <subject> <body>");
  process.exit(1);
}

const transport = new StdioClientTransport({ command: "node", args: ["dist/index.js", "serve"] });
const client = new Client({ name: "sendtest", version: "1.0.0" });
await client.connect(transport);

const accounts = await client.callTool({ name: "list_accounts", arguments: {} });
console.log("accounts:", accounts.content[0].text);

const res = await client.callTool({
  name: "send_mail",
  arguments: { to: [to], subject, body },
});
console.log("send:", res.content[0].text);

const sent = await client.callTool({ name: "list_messages", arguments: { folder: "sentitems", top: 1 } });
console.log("sentitems[0]:", sent.content[0].text);

await client.close();
