import { AsyncLocalStorage } from "node:async_hooks";
import { createServer, IncomingMessage, ServerResponse } from "node:http";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { google } from "googleapis";
import { z } from "zod";

const API_BASE_URL = (
  process.env.EXPENSE_API_URL ||
  "https://expenses-backend-ajbqe9aecgg3bmbn.southindia-01.azurewebsites.net"
).replace(/\/+$/, "");

const GOOGLE_CLIENT_ID = process.env.GOOGLE_CLIENT_ID || "";
const GOOGLE_CLIENT_SECRET = process.env.GOOGLE_CLIENT_SECRET || "";
const GOOGLE_REDIRECT_URI = process.env.GOOGLE_REDIRECT_URI || "";
const ALLOWED_ORIGIN = process.env.MCP_ALLOWED_ORIGIN || "*";

const authContext = new AsyncLocalStorage<{ bearerToken?: string }>();

const REPORT_SHEETS = [
  "Expense Summary",
  "Transactions",
  "Category Analysis",
  "Monthly Analysis",
] as const;

function resolveJwt(providedJwt?: string): string {
  const fromHeader = authContext.getStore()?.bearerToken;
  const token = (providedJwt || fromHeader || "").trim();
  if (!token) {
    throw new Error(
      "Authentication required. Provide an Authorization: Bearer <jwt> header (or userJwt in stdio mode)."
    );
  }
  return token;
}

function toolError(err: unknown) {
  const message = err instanceof Error ? err.message : String(err);
  return {
    isError: true as const,
    content: [{ type: "text" as const, text: JSON.stringify({ error: message }) }],
  };
}

function toolJson(data: unknown) {
  return {
    content: [{ type: "text" as const, text: JSON.stringify(data, null, 2) }],
  };
}

async function fetchBackendJson<T>(
  path: string,
  userJwt: string,
  init: RequestInit = {}
): Promise<T> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), 25000);
  try {
    const resp = await fetch(`${API_BASE_URL}${path}`, {
      ...init,
      signal: controller.signal,
      headers: {
        ...(init.headers || {}),
        Authorization: `Bearer ${userJwt}`,
      },
    });
    if (!resp.ok) {
      const errText = await resp.text();
      throw new Error(`Backend request failed (${resp.status}) on ${path}: ${errText}`);
    }
    return (await resp.json()) as T;
  } finally {
    clearTimeout(timer);
  }
}

async function callExpenseTool(
  backendToolName: string,
  args: Record<string, unknown>,
  providedJwt?: string
) {
  const jwt = resolveJwt(providedJwt);
  const data = await fetchBackendJson<unknown>(`/api/ai/tools/${backendToolName}`, jwt, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ arguments: args }),
  });
  return toolJson(data);
}

async function getAuthorizedGoogleClient(userJwt: string) {
  const tokenData = await fetchBackendJson<{
    accessToken: string;
    refreshToken?: string;
    expiresAt?: string;
  }>("/api/google/token", userJwt);

  if (!tokenData.accessToken) {
    throw new Error("Google access token is missing. Please reconnect your Google account.");
  }

  const oauth2Client =
    GOOGLE_CLIENT_ID && GOOGLE_CLIENT_SECRET
      ? new google.auth.OAuth2(GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET, GOOGLE_REDIRECT_URI || undefined)
      : new google.auth.OAuth2();

  oauth2Client.setCredentials({
    access_token: tokenData.accessToken,
    refresh_token: tokenData.refreshToken,
    expiry_date: tokenData.expiresAt ? new Date(tokenData.expiresAt).getTime() : undefined,
  });

  return oauth2Client;
}

function describeGoogleError(err: unknown, context: string): Error {
  const raw = err instanceof Error ? err.message : String(err);
  if (raw.includes("403") || raw.toLowerCase().includes("insufficient")) {
    return new Error(
      `Insufficient Google permissions while ${context}. Reconnect Google account to grant Drive & Sheets write scopes. Details: ${raw}`
    );
  }
  if (raw.includes("401") || raw.toLowerCase().includes("invalid credentials") || raw.toLowerCase().includes("expired")) {
    return new Error(`Google credentials expired or invalid while ${context}. Please reconnect your Google account.`);
  }
  return new Error(`Google API error while ${context}: ${raw}`);
}

export interface ExpenseToolReportData {
  reportType: string;
  reportTitle: string;
  periodLabel: string;
  startDate?: string;
  endDate?: string;
  totalExpenses: number;
  totalTransactions: number;
  averageDailyExpense: number;
  highestExpenseCategory: string;
  highestExpenseCategoryAmount: number;
  transactions: Array<{
    date: string;
    description: string;
    category: string;
    amount: number;
    paymentMethod: string;
  }>;
  categoryAnalysis: Array<{
    category: string;
    totalAmount: number;
    percentage: number;
    transactionCount: number;
    averageAmount: number;
  }>;
  monthlyAnalysis: Array<{
    monthLabel: string;
    totalAmount: number;
    delta: number;
    percentageChange: number;
    transactionCount: number;
  }>;
}

export function buildReportSheetValues(ds: ExpenseToolReportData) {
  const summaryValues = [
    [ds.reportTitle, "", ""],
    [`Generated: ${new Date().toISOString().slice(0, 16).replace("T", " ")} UTC`, "", ""],
    ["", "", ""],
    ["Metric", "Value", "Notes"],
    ["Report Title", ds.reportTitle, ""],
    ["Selected Period", ds.periodLabel, ds.reportType.toUpperCase()],
    ["Total Expenses", ds.totalExpenses, "INR"],
    ["Total Transactions", ds.totalTransactions, ds.totalTransactions === 0 ? "No records" : "Recorded entries"],
    ["Average Daily Expense", ds.averageDailyExpense, "INR"],
    ["Highest Expense Category", ds.highestExpenseCategory || "N/A", ds.highestExpenseCategoryAmount || 0],
  ];

  const txValues: Array<Array<string | number>> = [
    ["Date", "Description", "Category", "Amount", "Payment Method"],
  ];
  if (ds.transactions.length === 0) {
    txValues.push(["No transactions recorded for this period.", "", "", "", ""]);
  } else {
    for (const e of ds.transactions) {
      txValues.push([e.date, e.description || "", e.category || "Other", e.amount, e.paymentMethod || "UPI"]);
    }
    txValues.push(["", "", "TOTAL", ds.totalExpenses, ""]);
  }

  const catValues: Array<Array<string | number>> = [
    ["Category", "Total Amount", "% of Total", "Transaction Count", "Avg Amount"],
  ];
  if (ds.categoryAnalysis.length === 0) {
    catValues.push(["No category data for this period.", "", "", "", ""]);
  } else {
    for (const c of ds.categoryAnalysis) {
      catValues.push([c.category, c.totalAmount, c.percentage / 100, c.transactionCount, c.averageAmount]);
    }
  }

  const monthValues: Array<Array<string | number>> = [
    ["Month", "Total Expenses", "Monthly Comparison (Delta)", "% Change", "Transaction Count"],
  ];
  if (ds.monthlyAnalysis.length === 0) {
    monthValues.push(["No monthly data for this period.", "", "", "", ""]);
  } else {
    for (const m of ds.monthlyAnalysis) {
      monthValues.push([m.monthLabel, m.totalAmount, m.delta, m.percentageChange / 100, m.transactionCount]);
    }
  }

  return { summaryValues, txValues, catValues, monthValues };
}

function buildExpenseReportDatasetFromRaw(
  reportType: string,
  preview: {
    reportTitle: string;
    periodLabel: string;
    startDate?: string;
    endDate?: string;
    totalExpenses: number;
    totalTransactions: number;
    averageDailyExpense: number;
    highestExpenseCategory: string;
    highestExpenseCategoryAmount: number;
    categoryAnalysis: ExpenseToolReportData["categoryAnalysis"];
    monthlyAnalysis: ExpenseToolReportData["monthlyAnalysis"];
  },
  expenses: Array<{
    expenseDate: string;
    description: string;
    categoryName: string;
    amount: number;
    paymentMethod: string;
  }>
): ExpenseToolReportData {
  return {
    reportType,
    reportTitle: preview.reportTitle,
    periodLabel: preview.periodLabel,
    startDate: preview.startDate,
    endDate: preview.endDate,
    totalExpenses: preview.totalExpenses,
    totalTransactions: preview.totalTransactions,
    averageDailyExpense: preview.averageDailyExpense,
    highestExpenseCategory: preview.highestExpenseCategory,
    highestExpenseCategoryAmount: preview.highestExpenseCategoryAmount,
    categoryAnalysis: preview.categoryAnalysis || [],
    monthlyAnalysis: preview.monthlyAnalysis || [],
    transactions: expenses.map((e) => ({
      date: (e.expenseDate || "").slice(0, 10),
      description: e.description || "",
      category: e.categoryName || "Other",
      amount: e.amount,
      paymentMethod: e.paymentMethod || "UPI",
    })),
  };
}

const optionalJwt = z
  .string()
  .min(10)
  .optional()
  .describe("Optional JWT for stdio mode; HTTP clients should send Authorization: Bearer <jwt> header instead.");

export function createExpenseMcpServer() {
  const server = new McpServer({
    name: "expense-tracker-google-mcp",
    version: "2.0.0",
  });

  // =========================================================
  // A. Google Workspace & Report Export Tools (8 tools)
  // =========================================================

  server.tool(
    "list_google_drive_files",
    "List authorized Excel (.xlsx) and Google Sheets files in the authenticated user's Google Drive.",
    {
      userJwt: optionalJwt,
      query: z.string().optional().describe("Optional filename search filter"),
      pageSize: z.number().int().min(1).max(100).default(25),
    },
    async ({ userJwt, query, pageSize }) => {
      try {
        const jwt = resolveJwt(userJwt);
        const auth = await getAuthorizedGoogleClient(jwt);
        const drive = google.drive({ version: "v3", auth });

        const mimeFilter =
          "(mimeType='application/vnd.google-apps.spreadsheet' or mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')";
        const q = query
          ? `${mimeFilter} and trashed=false and name contains '${query.replace(/'/g, "\\'")}'`
          : `${mimeFilter} and trashed=false`;

        const res = await drive.files.list({
          q,
          pageSize,
          fields: "files(id, name, mimeType, modifiedTime, size, webViewLink)",
          orderBy: "modifiedTime desc",
        });

        return toolJson({ files: res.data.files || [] });
      } catch (err) {
        return toolError(describeGoogleError(err, "listing Drive files"));
      }
    }
  );

  server.tool(
    "get_spreadsheet_metadata",
    "Get sheet names and metadata for an authorized Google Spreadsheet.",
    {
      userJwt: optionalJwt,
      spreadsheetId: z.string().min(1),
    },
    async ({ userJwt, spreadsheetId }) => {
      try {
        const jwt = resolveJwt(userJwt);
        const auth = await getAuthorizedGoogleClient(jwt);
        const sheets = google.sheets({ version: "v4", auth });

        const res = await sheets.spreadsheets.get({
          spreadsheetId,
          fields: "spreadsheetId,properties.title,sheets.properties(sheetId,title,gridProperties)",
        });

        return toolJson(res.data);
      } catch (err) {
        return toolError(describeGoogleError(err, "reading spreadsheet metadata"));
      }
    }
  );

  server.tool(
    "read_spreadsheet",
    "Read cell values from a specified range in an authorized Google Spreadsheet.",
    {
      userJwt: optionalJwt,
      spreadsheetId: z.string().min(1),
      range: z.string().default("A1:N100"),
    },
    async ({ userJwt, spreadsheetId, range }) => {
      try {
        const jwt = resolveJwt(userJwt);
        const auth = await getAuthorizedGoogleClient(jwt);
        const sheets = google.sheets({ version: "v4", auth });

        const res = await sheets.spreadsheets.values.get({ spreadsheetId, range });
        return toolJson({ range: res.data.range, values: res.data.values || [] });
      } catch (err) {
        return toolError(describeGoogleError(err, "reading spreadsheet values"));
      }
    }
  );

  server.tool(
    "export_excel_report_to_google",
    "Generate a formatted 4-sheet Google Spreadsheet report (Expense Summary, Transactions, Category Analysis, Monthly Analysis) and verify Excel (.xlsx) export via Google Drive API.",
    {
      userJwt: optionalJwt,
      reportType: z.enum(["daily", "weekly", "monthly", "yearly", "category", "custom", "overall"]).default("monthly"),
      date: z.string().optional().describe("YYYY-MM-DD for daily/weekly reports"),
      year: z.number().int().optional(),
      month: z.number().int().min(1).max(12).optional(),
      startDate: z.string().optional().describe("YYYY-MM-DD for custom/category reports"),
      endDate: z.string().optional().describe("YYYY-MM-DD for custom/category reports"),
      categoryId: z.number().int().optional(),
    },
    async ({ userJwt, reportType, date, year, month, startDate, endDate, categoryId }) => {
      try {
        const jwt = resolveJwt(userJwt);
        if (startDate && endDate && endDate < startDate) {
          throw new Error("Invalid date range: endDate cannot be earlier than startDate.");
        }

        // 1. Fetch authoritative preview from backend (user-scoped via JWT)
        const preview = await fetchBackendJson<{
          reportTitle: string;
          periodLabel: string;
          startDate?: string;
          endDate?: string;
          totalExpenses: number;
          totalTransactions: number;
          averageDailyExpense: number;
          highestExpenseCategory: string;
          highestExpenseCategoryAmount: number;
          categoryAnalysis: ExpenseToolReportData["categoryAnalysis"];
          monthlyAnalysis: ExpenseToolReportData["monthlyAnalysis"];
        }>("/api/reports/preview", jwt, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ reportType, date, year, month, startDate, endDate, categoryId }),
        });

        // 2. Fetch matching expense transactions
        const params = new URLSearchParams();
        if (preview.startDate) params.set("startDate", preview.startDate.slice(0, 10));
        if (preview.endDate) params.set("endDate", preview.endDate.slice(0, 10));
        if (categoryId) params.set("categoryId", String(categoryId));

        const expenses = await fetchBackendJson<
          Array<{
            expenseDate: string;
            description: string;
            categoryName: string;
            amount: number;
            paymentMethod: string;
          }>
        >(`/api/expenses${params.toString() ? `?${params.toString()}` : ""}`, jwt);

        const dataset = buildExpenseReportDatasetFromRaw(reportType, preview, expenses);
        const { summaryValues, txValues, catValues, monthValues } = buildReportSheetValues(dataset);

        // 3. Create Google Spreadsheet with 4 formatted sheets
        const auth = await getAuthorizedGoogleClient(jwt);
        const sheets = google.sheets({ version: "v4", auth });
        const drive = google.drive({ version: "v3", auth });

        const created = await sheets.spreadsheets.create({
          requestBody: {
            properties: { title: `${dataset.reportTitle} — ${dataset.periodLabel}` },
            sheets: REPORT_SHEETS.map((title, idx) => ({
              properties: {
                sheetId: idx + 1,
                title,
                index: idx,
                gridProperties: { frozenRowCount: title === "Expense Summary" ? 4 : 1 },
              },
            })),
          },
        });

        const spreadsheetId = created.data.spreadsheetId!;
        const spreadsheetUrl =
          created.data.spreadsheetUrl || `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit`;

        await sheets.spreadsheets.values.batchUpdate({
          spreadsheetId,
          requestBody: {
            valueInputOption: "USER_ENTERED",
            data: [
              { range: "'Expense Summary'!A1:C10", values: summaryValues },
              { range: `'Transactions'!A1:E${txValues.length}`, values: txValues },
              { range: `'Category Analysis'!A1:E${catValues.length}`, values: catValues },
              { range: `'Monthly Analysis'!A1:E${monthValues.length}`, values: monthValues },
            ],
          },
        });

        // Style headers (non-fatal)
        await sheets.spreadsheets
          .batchUpdate({
            spreadsheetId,
            requestBody: {
              requests: [
                headerStyleReq(1, 3, 4, 3),
                headerStyleReq(2, 0, 1, 5),
                headerStyleReq(3, 0, 1, 5),
                headerStyleReq(4, 0, 1, 5),
              ],
            },
          })
          .catch(() => {});

        // 4. Verify export to Excel (.xlsx) via Drive API
        let exportVerified = false;
        try {
          const exp = await drive.files.export(
            {
              fileId: spreadsheetId,
              mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            },
            { responseType: "arraybuffer" }
          );
          const buf = exp.data as ArrayBuffer;
          exportVerified = Boolean(buf && buf.byteLength > 0);
        } catch {
          exportVerified = false;
        }

        return toolJson({
          success: true,
          spreadsheetId,
          spreadsheetUrl,
          reportType,
          periodLabel: dataset.periodLabel,
          totalExpenses: dataset.totalExpenses,
          totalTransactions: dataset.totalTransactions,
          sheetNames: [...REPORT_SHEETS],
          exportVerified,
        });
      } catch (err) {
        return toolError(describeGoogleError(err, "creating Google Sheets Excel report"));
      }
    }
  );

  server.tool(
    "preview_expense_import",
    "Export an authorized Google Drive Excel/Sheet file as .xlsx and run the backend import preview.",
    {
      userJwt: optionalJwt,
      fileId: z.string().min(1),
      fileName: z.string().default("drive_import.xlsx"),
      year: z.number().int().optional(),
    },
    async ({ userJwt, fileId, fileName, year }) => {
      try {
        const jwt = resolveJwt(userJwt);
        const auth = await getAuthorizedGoogleClient(jwt);
        const drive = google.drive({ version: "v3", auth });

        const meta = await drive.files.get({ fileId, fields: "name,mimeType" });
        const actualName = meta.data.name || fileName;
        const mime = meta.data.mimeType || "";

        let arrayBuffer: ArrayBuffer;
        if (mime === "application/vnd.google-apps.spreadsheet") {
          const exp = await drive.files.export(
            {
              fileId,
              mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            },
            { responseType: "arraybuffer" }
          );
          arrayBuffer = exp.data as ArrayBuffer;
        } else {
          const dl = await drive.files.get({ fileId, alt: "media" }, { responseType: "arraybuffer" });
          arrayBuffer = dl.data as ArrayBuffer;
        }

        const form = new FormData();
        const blob = new Blob([arrayBuffer], {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        });
        form.append("file", blob, actualName.endsWith(".xlsx") ? actualName : `${actualName}.xlsx`);

        const url = year ? `${API_BASE_URL}/api/import/preview?year=${year}` : `${API_BASE_URL}/api/import/preview`;
        const previewResp = await fetch(url, {
          method: "POST",
          headers: { Authorization: `Bearer ${jwt}` },
          body: form,
        });

        if (!previewResp.ok) {
          const err = await previewResp.text();
          throw new Error(`Preview failed (${previewResp.status}): ${err}`);
        }

        return toolJson(await previewResp.json());
      } catch (err) {
        return toolError(describeGoogleError(err, "previewing Drive import"));
      }
    }
  );

  server.tool(
    "import_expense_records",
    "Commit approved and mapped expense records to the user's database via backend transaction (prevents duplicates).",
    {
      userJwt: optionalJwt,
      fileName: z.string().min(1),
      fileHash: z.string().optional(),
      rows: z.array(
        z.object({
          sourceRow: z.number().int(),
          categoryId: z.number().int(),
          amount: z.number().positive(),
          expenseDate: z.string().describe("ISO date YYYY-MM-DD"),
          description: z.string(),
          paymentMethod: z.string().default("UPI"),
        })
      ),
    },
    async ({ userJwt, fileName, fileHash, rows }) => {
      try {
        const jwt = resolveJwt(userJwt);
        const result = await fetchBackendJson<unknown>("/api/import/confirm", jwt, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ fileName, fileHash, rows }),
        });
        return toolJson(result);
      } catch (err) {
        return toolError(err);
      }
    }
  );

  server.tool(
    "get_import_status",
    "Check import history or specific import job status for the authenticated user.",
    {
      userJwt: optionalJwt,
      importId: z.number().int().optional(),
    },
    async ({ userJwt, importId }) => {
      try {
        const jwt = resolveJwt(userJwt);
        const path = importId ? `/api/import/history/${importId}` : "/api/import/history";
        return toolJson(await fetchBackendJson<unknown>(path, jwt));
      } catch (err) {
        return toolError(err);
      }
    }
  );

  server.tool(
    "create_expense_slides_report",
    "Generate a Google Slides presentation summarizing the user's yearly and monthly expense breakdown.",
    {
      userJwt: optionalJwt,
      year: z.number().int().default(new Date().getFullYear()),
    },
    async ({ userJwt, year }) => {
      try {
        const jwt = resolveJwt(userJwt);
        const yearly = await fetchBackendJson<{
          year: number;
          totalAmount: number;
          highestSpendingMonth?: { monthName: string; total: number };
          categoryBreakdown: Array<{ categoryName: string; total: number }>;
        }>(`/api/dashboard/yearly?year=${year}`, jwt);

        const auth = await getAuthorizedGoogleClient(jwt);
        const slides = google.slides({ version: "v1", auth });

        const pres = await slides.presentations.create({
          requestBody: { title: `Expense Report ${yearly.year}` },
        });
        const presentationId = pres.data.presentationId!;

        const topCats = yearly.categoryBreakdown
          .slice(0, 6)
          .map((c) => `• ${c.categoryName}: ₹${c.total.toFixed(2)}`)
          .join("\n");

        const slideResp = await slides.presentations.batchUpdate({
          presentationId,
          requestBody: {
            requests: [
              { createSlide: { objectId: "summary_slide", insertionIndex: 1 } },
              {
                createShape: {
                  objectId: "summary_textbox",
                  shapeType: "TEXT_BOX",
                  elementProperties: {
                    pageObjectId: "summary_slide",
                    size: {
                      width: { magnitude: 500, unit: "PT" },
                      height: { magnitude: 260, unit: "PT" },
                    },
                    transform: { scaleX: 1, scaleY: 1, translateX: 60, translateY: 60, unit: "PT" },
                  },
                },
              },
              {
                insertText: {
                  objectId: "summary_textbox",
                  text: `Expense Summary (${yearly.year})\nTotal Spent: ₹${yearly.totalAmount.toFixed(2)}\nHighest Month: ${yearly.highestSpendingMonth?.monthName || "N/A"}\n\nTop Categories:\n${topCats || "No expenses recorded."}`,
                },
              },
            ],
          },
        });

        return toolJson({
          presentationId,
          url: `https://docs.google.com/presentation/d/${presentationId}/edit`,
          replies: slideResp.data.replies?.length || 0,
        });
      } catch (err) {
        return toolError(describeGoogleError(err, "creating Google Slides report"));
      }
    }
  );

  // =========================================================
  // B. Expense Intelligence MCP Tools (18 tools -> Backend)
  // =========================================================

  server.tool("get_today_expenses", "Get today's expenses summary and transactions.", { userJwt: optionalJwt },
    async ({ userJwt }) => callExpenseTool("GetTodayExpenses", {}, userJwt).catch(toolError));

  server.tool("get_yesterday_expenses", "Get yesterday's expenses summary and transactions.", { userJwt: optionalJwt },
    async ({ userJwt }) => callExpenseTool("GetYesterdayExpenses", {}, userJwt).catch(toolError));

  server.tool("get_expenses_by_date", "Get expenses recorded on a specific YYYY-MM-DD date.", {
    userJwt: optionalJwt,
    date: z.string().min(8),
    category: z.string().optional(),
  }, async ({ userJwt, date, category }) => callExpenseTool("GetExpensesByDate", { date, category }, userJwt).catch(toolError));

  server.tool("get_weekly_expenses", "Get weekly expenses (Monday-Sunday) with daily breakdown.", {
    userJwt: optionalJwt,
    referenceDate: z.string().optional(),
    category: z.string().optional(),
  }, async ({ userJwt, referenceDate, category }) => callExpenseTool("GetWeeklyExpenses", { referenceDate, category }, userJwt).catch(toolError));

  server.tool("get_monthly_expenses", "Get monthly expenses summary and previous month comparison.", {
    userJwt: optionalJwt,
    year: z.number().int().optional(),
    month: z.number().int().min(1).max(12).optional(),
    category: z.string().optional(),
  }, async ({ userJwt, year, month, category }) => callExpenseTool("GetMonthlyExpenses", { year, month, category }, userJwt).catch(toolError));

  server.tool("get_yearly_expenses", "Get yearly expenses summary with monthly breakdown.", {
    userJwt: optionalJwt,
    year: z.number().int().optional(),
    category: z.string().optional(),
  }, async ({ userJwt, year, category }) => callExpenseTool("GetYearlyExpenses", { year, category }, userJwt).catch(toolError));

  server.tool("get_overall_expenses", "Get overall all-time expenses summary.", { userJwt: optionalJwt },
    async ({ userJwt }) => callExpenseTool("GetOverallExpenses", {}, userJwt).catch(toolError));

  server.tool("get_category_wise_expenses", "Get category-wise spending totals and percentages.", {
    userJwt: optionalJwt,
    category: z.string().optional(),
    startDate: z.string().optional(),
    endDate: z.string().optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("GetCategoryWiseExpenses", args, userJwt).catch(toolError));

  server.tool("get_expense_transactions", "List expense transactions with optional filters.", {
    userJwt: optionalJwt,
    category: z.string().optional(),
    startDate: z.string().optional(),
    endDate: z.string().optional(),
    limit: z.number().int().min(1).max(50).optional(),
    sortByAmountDesc: z.boolean().optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("GetExpenseTransactions", args, userJwt).catch(toolError));

  server.tool("get_highest_expense_category", "Find the highest spending category or top N categories.", {
    userJwt: optionalJwt,
    startDate: z.string().optional(),
    endDate: z.string().optional(),
    topN: z.number().int().min(1).max(15).optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("GetHighestExpenseCategory", args, userJwt).catch(toolError));

  server.tool("get_top_expense_transactions", "Get the highest individual expense transactions.", {
    userJwt: optionalJwt,
    startDate: z.string().optional(),
    endDate: z.string().optional(),
    category: z.string().optional(),
    limit: z.number().int().min(1).max(25).optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("GetTopExpenseTransactions", args, userJwt).catch(toolError));

  server.tool("compare_monthly_expenses", "Compare spending between two months.", {
    userJwt: optionalJwt,
    year1: z.number().int().optional(),
    month1: z.number().int().min(1).max(12).optional(),
    year2: z.number().int().optional(),
    month2: z.number().int().min(1).max(12).optional(),
    category: z.string().optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("CompareMonthlyExpenses", args, userJwt).catch(toolError));

  server.tool("compare_weekly_expenses", "Compare this week's expenses with last week.", {
    userJwt: optionalJwt,
    category: z.string().optional(),
  }, async ({ userJwt, category }) => callExpenseTool("CompareWeeklyExpenses", { category }, userJwt).catch(toolError));

  server.tool("get_average_monthly_expenses", "Calculate average monthly spending.", {
    userJwt: optionalJwt,
    year: z.number().int().optional(),
    category: z.string().optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("GetAverageMonthlyExpenses", args, userJwt).catch(toolError));

  server.tool("get_daily_expense_trend", "Get daily expense trend for a date range.", {
    userJwt: optionalJwt,
    startDate: z.string().optional(),
    endDate: z.string().optional(),
    category: z.string().optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("GetDailyExpenseTrend", args, userJwt).catch(toolError));

  server.tool("get_monthly_expense_trend", "Get monthly spending trend over recent months or a year.", {
    userJwt: optionalJwt,
    monthsBack: z.number().int().min(1).max(24).optional(),
    year: z.number().int().optional(),
    category: z.string().optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("GetMonthlyExpenseTrend", args, userJwt).catch(toolError));

  server.tool("get_expense_summary", "Get a comprehensive expense summary for a date range.", {
    userJwt: optionalJwt,
    startDate: z.string().optional(),
    endDate: z.string().optional(),
    category: z.string().optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("GetExpenseSummary", args, userJwt).catch(toolError));

  server.tool("search_expenses", "Search recorded expenses by keyword.", {
    userJwt: optionalJwt,
    query: z.string().min(1),
    startDate: z.string().optional(),
    endDate: z.string().optional(),
    category: z.string().optional(),
    limit: z.number().int().min(1).max(50).optional(),
  }, async ({ userJwt, ...args }) => callExpenseTool("SearchExpenses", args, userJwt).catch(toolError));

  return server;
}

function headerStyleReq(sheetId: number, startRow: number, endRow: number, colCount: number) {
  return {
    repeatCell: {
      range: {
        sheetId,
        startRowIndex: startRow,
        endRowIndex: endRow,
        startColumnIndex: 0,
        endColumnIndex: colCount,
      },
      cell: {
        userEnteredFormat: {
          backgroundColor: { red: 0.216, green: 0.188, blue: 0.639 },
          textFormat: { bold: true, foregroundColor: { red: 1, green: 1, blue: 1 } },
        },
      },
      fields: "userEnteredFormat(backgroundColor,textFormat)",
    },
  };
}

function setCorsHeaders(res: ServerResponse) {
  res.setHeader("Access-Control-Allow-Origin", ALLOWED_ORIGIN);
  res.setHeader("Access-Control-Allow-Methods", "GET, POST, DELETE, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type, Authorization, Accept, mcp-session-id");
}

export function createHttpMcpServer() {
  return createServer(async (req: IncomingMessage, res: ServerResponse) => {
    setCorsHeaders(res);
    const url = req.url || "/";

    if (req.method === "OPTIONS") {
      res.writeHead(204);
      res.end();
      return;
    }

    if (url === "/health" || (url === "/" && req.method === "GET")) {
      res.writeHead(200, { "Content-Type": "application/json" });
      res.end(
        JSON.stringify({
          status: "ok",
          service: "expense-tracker-google-mcp",
          version: "2.0.0",
          apiBaseUrl: API_BASE_URL,
          googleOAuthConfigured: Boolean(GOOGLE_CLIENT_ID && GOOGLE_CLIENT_SECRET),
        })
      );
      return;
    }

    if (url.startsWith("/mcp")) {
      let parsedBody: unknown = undefined;
      if (req.method === "POST") {
        try {
          const chunks: Buffer[] = [];
          for await (const chunk of req) {
            chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
          }
          const raw = Buffer.concat(chunks).toString("utf8");
          if (raw.trim().length > 0) {
            parsedBody = JSON.parse(raw);
          }
        } catch {
          res.writeHead(400, { "Content-Type": "application/json" });
          res.end(JSON.stringify({ jsonrpc: "2.0", error: { code: -32700, message: "Invalid JSON body" } }));
          return;
        }
      }

      const authHeader = req.headers.authorization || "";
      const bearerToken = authHeader.toLowerCase().startsWith("bearer ")
        ? authHeader.slice(7).trim()
        : undefined;

      try {
        await authContext.run({ bearerToken }, async () => {
          const server = createExpenseMcpServer();
          const transport = new StreamableHTTPServerTransport({
            sessionIdGenerator: undefined,
          });
          res.on("close", () => {
            transport.close().catch(() => {});
            server.close().catch(() => {});
          });
          await server.connect(transport);
          await transport.handleRequest(req, res, parsedBody);
        });
      } catch (err) {
        if (!res.headersSent) {
          res.writeHead(500, { "Content-Type": "application/json" });
          res.end(
            JSON.stringify({
              error: err instanceof Error ? err.message : "Internal MCP server error",
            })
          );
        }
      }
      return;
    }

    res.writeHead(404, { "Content-Type": "application/json" });
    res.end(JSON.stringify({ error: "Not found" }));
  });
}

if (process.argv[1] && process.argv[1].endsWith("index.js")) {
  const useHttp =
    !process.argv.includes("--stdio") &&
    (Boolean(process.env.PORT) ||
      Boolean(process.env.WEBSITE_SITE_NAME) ||
      process.argv.includes("--http"));

  if (useHttp) {
    const port = Number(process.env.PORT || 8080);
    const httpServer = createHttpMcpServer();
    httpServer.listen(port, "0.0.0.0", () => {
      console.log(`ExpenseTracker MCP HTTP server v2.0 listening on port ${port} (/mcp, /health)`);
    });
  } else {
    const server = createExpenseMcpServer();
    const transport = new StdioServerTransport();
    await server.connect(transport);
  }
}
