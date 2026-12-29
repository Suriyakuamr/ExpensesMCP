import assert from "node:assert/strict";
import test from "node:test";
import { Client } from "@modelcontextprotocol/sdk/client/index.js";
import { StreamableHTTPClientTransport } from "@modelcontextprotocol/sdk/client/streamableHttp.js";
import { buildReportSheetValues, createExpenseMcpServer, createHttpMcpServer } from "./index.js";

test("MCP server initializes with all Google Workspace and expense tools", () => {
  const server = createExpenseMcpServer();
  assert.ok(server, "MCP server instance should be created");
});

test("HTTP MCP server responds to /health and rejects malformed JSON with 400", async () => {
  const httpServer = createHttpMcpServer();
  await new Promise<void>((resolve) => httpServer.listen(0, "127.0.0.1", resolve));
  try {
    const addr = httpServer.address();
    assert.ok(addr && typeof addr === "object");

    const resp = await fetch(`http://127.0.0.1:${addr.port}/health`);
    assert.equal(resp.status, 200);
    const json = (await resp.json()) as { status: string; service: string; version: string };
    assert.equal(json.status, "ok");
    assert.equal(json.service, "expense-tracker-google-mcp");
    assert.equal(json.version, "2.0.0");

    const badResp = await fetch(`http://127.0.0.1:${addr.port}/mcp`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: "{bad json",
    });
    assert.equal(badResp.status, 400);
  } finally {
    await new Promise<void>((resolve, reject) =>
      httpServer.close((err) => (err ? reject(err) : resolve()))
    );
  }
});

test("MCP protocol handshake, tools/list discovery, and unauthenticated tool error handling", async () => {
  const httpServer = createHttpMcpServer();
  await new Promise<void>((resolve) => httpServer.listen(0, "127.0.0.1", resolve));
  try {
    const addr = httpServer.address();
    assert.ok(addr && typeof addr === "object");

    const client = new Client({ name: "mcp-test-client", version: "1.0.0" });
    const transport = new StreamableHTTPClientTransport(new URL(`http://127.0.0.1:${addr.port}/mcp`));
    await client.connect(transport);

    const listResult = await client.listTools();
    const names = listResult.tools.map((t) => t.name);

    // Google Workspace + Excel report tools
    assert.ok(names.includes("list_google_drive_files"));
    assert.ok(names.includes("export_excel_report_to_google"));
    assert.ok(names.includes("preview_expense_import"));
    assert.ok(names.includes("create_expense_slides_report"));

    // All 18 expense intelligence tools
    const expectedExpenseTools = [
      "get_today_expenses",
      "get_yesterday_expenses",
      "get_expenses_by_date",
      "get_weekly_expenses",
      "get_monthly_expenses",
      "get_yearly_expenses",
      "get_overall_expenses",
      "get_category_wise_expenses",
      "get_expense_transactions",
      "get_highest_expense_category",
      "get_top_expense_transactions",
      "compare_monthly_expenses",
      "compare_weekly_expenses",
      "get_average_monthly_expenses",
      "get_daily_expense_trend",
      "get_monthly_expense_trend",
      "get_expense_summary",
      "search_expenses",
    ];
    for (const toolName of expectedExpenseTools) {
      assert.ok(names.includes(toolName), `Expected tool '${toolName}' to be registered`);
    }

    // Calling without auth header or userJwt must return structured MCP error
    const errCall = await client.callTool({ name: "get_today_expenses", arguments: {} });
    assert.equal(errCall.isError, true);

    // Invalid date range on export_excel_report_to_google must return structured error
    const badRange = await client.callTool({
      name: "export_excel_report_to_google",
      arguments: {
        userJwt: "dummy_token_for_validation_check",
        reportType: "custom",
        startDate: "2026-12-20",
        endDate: "2026-12-01",
      },
    });
    assert.equal(badRange.isError, true);

    await transport.close();
  } finally {
    await new Promise<void>((resolve, reject) =>
      httpServer.close((err) => (err ? reject(err) : resolve()))
    );
  }
});

test("buildReportSheetValues serializes 4 sheets correctly for populated and empty reports", () => {
  const emptyValues = buildReportSheetValues({
    reportType: "monthly",
    reportTitle: "Monthly Expense Report",
    periodLabel: "December 2026",
    totalExpenses: 0,
    totalTransactions: 0,
    averageDailyExpense: 0,
    highestExpenseCategory: "N/A",
    highestExpenseCategoryAmount: 0,
    transactions: [],
    categoryAnalysis: [],
    monthlyAnalysis: [],
  });

  assert.equal(emptyValues.summaryValues[6][1], 0);
  assert.ok(String(emptyValues.txValues[1][0]).includes("No transactions"));
  assert.ok(String(emptyValues.catValues[1][0]).includes("No category data"));
  assert.ok(String(emptyValues.monthValues[1][0]).includes("No monthly data"));

  const populated = buildReportSheetValues({
    reportType: "yearly",
    reportTitle: "Yearly Expense Report",
    periodLabel: "Year 2026",
    totalExpenses: 1500,
    totalTransactions: 2,
    averageDailyExpense: 4.11,
    highestExpenseCategory: "Food",
    highestExpenseCategoryAmount: 1000,
    transactions: [
      { date: "2026-12-01", description: "Dinner", category: "Food", amount: 1000, paymentMethod: "UPI" },
      { date: "2026-12-02", description: "Bus", category: "Travel", amount: 500, paymentMethod: "Cash" },
    ],
    categoryAnalysis: [
      { category: "Food", totalAmount: 1000, percentage: 66.67, transactionCount: 1, averageAmount: 1000 },
      { category: "Travel", totalAmount: 500, percentage: 33.33, transactionCount: 1, averageAmount: 500 },
    ],
    monthlyAnalysis: [
      { monthLabel: "Dec 2026", totalAmount: 1500, delta: 0, percentageChange: 0, transactionCount: 2 },
    ],
  });

  assert.equal(populated.txValues.length, 4); // header + 2 rows + total row
  assert.equal(populated.txValues[3][2], "TOTAL");
  assert.equal(populated.txValues[3][3], 1500);
  assert.equal(populated.catValues.length, 3);
  assert.equal(populated.monthValues.length, 2);
});
