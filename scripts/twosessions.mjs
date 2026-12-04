import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StdioClientTransport } from "@modelcontextprotocol/sdk/client/stdio.js";

async function session(label, done) {
  const t = new StdioClientTransport({ command: "node", args: ["dist/index.js", "serve"] });
  const c = new Client({ name: label, version: "1.0.0" });
  await c.connect(t);
  const res = await c.callTool({ name: "list_mail_folders", arguments: {} });
  const count = JSON.parse(res.content[0].text).count;
  await c.close();
  done(label, count);
}

const results = [];
const done = (label, count) => {
  results.push(`${label}: ${count} folders`);
  if (results.length === 3) console.log(results.join("\n"));
};
await Promise.all([
  session("session-A", done),
  session("session-B", done),
  session("session-C", done),
]);
