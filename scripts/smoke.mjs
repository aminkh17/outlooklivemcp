// End-to-end smoke test of the MCP layer (no Graph calls).
// Usage: OUTLOOK_MCP_HOME=/tmp/outlook-test node scripts/smoke.mjs
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

const transport = new StdioClientTransport({
  command: "node",
  args: ["dist/index.js", "serve"],
  env: { ...process.env },
});

const client = new Client({ name: "smoke", version: "1.0.0" });
await client.connect(transport);

const { tools } = await client.listTools();
console.log(`TOOLS (${tools.length}):`);
for (const tool of tools) {
  console.log(`  ${tool.name} — ${tool.description?.split(".")[0] ?? ""}`);
}

const accounts = await client.callTool({ name: "list_accounts", arguments: {} });
console.log("\nlist_accounts ->");
console.log(accounts.content[0].text);

const rejected = await client.callTool({
  name: "send_mail",
  arguments: { to: ["someone@example.com"], subject: "x", body: "y", from: "evil@example.com" },
});
console.log("\nreject unlisted sender ->");
console.log(rejected.content[0].text);

const unauthenticated = await client.callTool({ name: "list_messages", arguments: {} });
console.log("\nunauthenticated call ->");
console.log(unauthenticated.content[0].text);

await client.close();
