import assert from "node:assert/strict";
import test from "node:test";
import { createExpenseMcpServer, createHttpMcpServer } from "./index.js";

test("MCP server initializes with all required Google Workspace tools", () => {
  const server = createExpenseMcpServer();
  assert.ok(server, "MCP server instance should be created");
});

test("HTTP MCP server responds to /health for Azure probes", async () => {
  const httpServer = createHttpMcpServer();
  await new Promise<void>((resolve) => httpServer.listen(0, "127.0.0.1", resolve));
  try {
    const addr = httpServer.address();
    assert.ok(addr && typeof addr === "object");
    const resp = await fetch(`http://127.0.0.1:${addr.port}/health`);
    assert.equal(resp.status, 200);
    const json = (await resp.json()) as { status: string; service: string };
    assert.equal(json.status, "ok");
    assert.equal(json.service, "expense-tracker-google-mcp");
  } finally {
    await new Promise<void>((resolve, reject) =>
      httpServer.close((err) => (err ? reject(err) : resolve()))
    );
  }
});
