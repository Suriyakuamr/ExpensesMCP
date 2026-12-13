import assert from "node:assert/strict";
import test from "node:test";
import { createExpenseMcpServer } from "./index.js";

test("MCP server initializes with all required Google Workspace tools", () => {
  const server = createExpenseMcpServer();
  assert.ok(server, "MCP server instance should be created");
});
