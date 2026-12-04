// Tests the draft lifecycle: create -> list -> get -> update -> delete.
// Usage: node scripts/drafttest.mjs
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

const transport = new StdioClientTransport({ command: "node", args: ["dist/index.js", "serve"] });
const client = new Client({ name: "drafttest", version: "1.0.0" });
await client.connect(transport);

const step = async (label, promise) => {
  const res = await promise;
  const data = JSON.parse(res.content[0].text);
  console.log(`\n== ${label} ==`);
  console.log(JSON.stringify(data, null, 2));
  return data;
};

const created = await step("create_draft", client.callTool({
  name: "create_draft",
  arguments: {
    to: ["recipient@example.com"],
    subject: "Draft review test",
    body: "This draft was created by the outlook MCP for review.\n\nLine two of the body.",
  },
}));

await step("list_drafts (top 2)", client.callTool({
  name: "list_drafts",
  arguments: { top: 2 },
}));

await step("get_message on the draft", client.callTool({
  name: "get_message",
  arguments: { id: created.draftId },
}));

await step("update_draft (new subject)", client.callTool({
  name: "update_draft",
  arguments: { id: created.draftId, subject: "Draft review test (edited)" },
}));

await step("delete_draft", client.callTool({
  name: "delete_draft",
  arguments: { id: created.draftId },
}));

console.log("\nDraft lifecycle complete.");
await client.close();
