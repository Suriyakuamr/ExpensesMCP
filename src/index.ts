import { createServer, IncomingMessage, ServerResponse } from "node:http";
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { StreamableHTTPServerTransport } from "@modelcontextprotocol/sdk/server/streamableHttp.js";
import { google } from "googleapis";
import { z } from "zod";

const API_BASE_URL =
  process.env.EXPENSE_API_URL ||
  "https://expenses-backend-ajbqe9aecgg3bmbn.southindia-01.azurewebsites.net";

async function getAuthorizedGoogleClient(userJwt: string) {
  const resp = await fetch(`${API_BASE_URL}/api/google/token`, {
    headers: { Authorization: `Bearer ${userJwt}` },
  });
  if (!resp.ok) {
    const errText = await resp.text();
    throw new Error(`Google authorization required or failed (${resp.status}): ${errText}`);
  }
  const tokenData = (await resp.json()) as {
    accessToken: string;
    refreshToken?: string;
    expiresAt?: string;
  };

  const oauth2Client = new google.auth.OAuth2();
  oauth2Client.setCredentials({
    access_token: tokenData.accessToken,
    refresh_token: tokenData.refreshToken,
  });
  return oauth2Client;
}

export function createExpenseMcpServer() {
  const server = new McpServer({
    name: "expense-tracker-google-mcp",
    version: "1.0.0",
  });

  // 1. list_google_drive_files
  server.tool(
    "list_google_drive_files",
    "List authorized Excel (.xlsx) and Google Sheets files in the authenticated user's Google Drive.",
    {
      userJwt: z.string().min(10).describe("Authenticated user's JWT from ExpenseTracker API"),
      query: z.string().optional().describe("Optional filename search filter"),
      pageSize: z.number().int().min(1).max(100).default(25),
    },
    async ({ userJwt, query, pageSize }) => {
      const auth = await getAuthorizedGoogleClient(userJwt);
      const drive = google.drive({ version: "v3", auth });

      const mimeFilter =
        "(mimeType='application/vnd.google-apps.spreadsheet' or mimeType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')";
      const q = query
        ? `${mimeFilter} and trashed=false and name contains '${query.replace(/'/g, "\\'")}'`
        : `${mimeFilter} and trashed=false`;

      const res = await drive.files.list({
        q,
        pageSize,
        fields: "files(id, name, mimeType, modifiedTime, size)",
        orderBy: "modifiedTime desc",
      });

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify({ files: res.data.files || [] }, null, 2),
          },
        ],
      };
    }
  );

  // 2. get_spreadsheet_metadata
  server.tool(
    "get_spreadsheet_metadata",
    "Get sheet names and metadata for an authorized Google Spreadsheet.",
    {
      userJwt: z.string().min(10),
      spreadsheetId: z.string().min(1),
    },
    async ({ userJwt, spreadsheetId }) => {
      const auth = await getAuthorizedGoogleClient(userJwt);
      const sheets = google.sheets({ version: "v4", auth });

      const res = await sheets.spreadsheets.get({
        spreadsheetId,
        fields: "spreadsheetId,properties.title,sheets.properties(sheetId,title,gridProperties)",
      });

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(res.data, null, 2),
          },
        ],
      };
    }
  );

  // 3. read_spreadsheet
  server.tool(
    "read_spreadsheet",
    "Read cell values from a specified range in an authorized Google Spreadsheet.",
    {
      userJwt: z.string().min(10),
      spreadsheetId: z.string().min(1),
      range: z.string().default("A1:N100"),
    },
    async ({ userJwt, spreadsheetId, range }) => {
      const auth = await getAuthorizedGoogleClient(userJwt);
      const sheets = google.sheets({ version: "v4", auth });

      const res = await sheets.spreadsheets.values.get({
        spreadsheetId,
        range,
      });

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify({ range: res.data.range, values: res.data.values || [] }, null, 2),
          },
        ],
      };
    }
  );

  // 4. preview_expense_import
  server.tool(
    "preview_expense_import",
    "Export an authorized Google Drive Excel/Sheet file as .xlsx and run the backend import preview (detects month columns, summary rows, and duplicate records).",
    {
      userJwt: z.string().min(10),
      fileId: z.string().min(1),
      fileName: z.string().default("drive_import.xlsx"),
      year: z.number().int().optional(),
    },
    async ({ userJwt, fileId, fileName, year }) => {
      const auth = await getAuthorizedGoogleClient(userJwt);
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
        headers: { Authorization: `Bearer ${userJwt}` },
        body: form,
      });

      if (!previewResp.ok) {
        const err = await previewResp.text();
        throw new Error(`Preview failed (${previewResp.status}): ${err}`);
      }

      const previewJson = await previewResp.json();
      return {
        content: [{ type: "text", text: JSON.stringify(previewJson, null, 2) }],
      };
    }
  );

  // 5. import_expense_records
  server.tool(
    "import_expense_records",
    "Commit approved and mapped expense records to the user's database via backend transaction (prevents duplicates).",
    {
      userJwt: z.string().min(10),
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
      const resp = await fetch(`${API_BASE_URL}/api/import/confirm`, {
        method: "POST",
        headers: {
          Authorization: `Bearer ${userJwt}`,
          "Content-Type": "application/json",
        },
        body: JSON.stringify({ fileName, fileHash, rows }),
      });

      if (!resp.ok) {
        const err = await resp.text();
        throw new Error(`Import confirm failed (${resp.status}): ${err}`);
      }

      const result = await resp.json();
      return {
        content: [{ type: "text", text: JSON.stringify(result, null, 2) }],
      };
    }
  );

  // 6. get_import_status
  server.tool(
    "get_import_status",
    "Check import history or specific import job status for the authenticated user.",
    {
      userJwt: z.string().min(10),
      importId: z.number().int().optional(),
    },
    async ({ userJwt, importId }) => {
      const url = importId
        ? `${API_BASE_URL}/api/import/history/${importId}`
        : `${API_BASE_URL}/api/import/history`;

      const resp = await fetch(url, {
        headers: { Authorization: `Bearer ${userJwt}` },
      });

      if (!resp.ok) {
        const err = await resp.text();
        throw new Error(`Failed to fetch import status (${resp.status}): ${err}`);
      }

      const data = await resp.json();
      return {
        content: [{ type: "text", text: JSON.stringify(data, null, 2) }],
      };
    }
  );

  // 7. Optional: create_expense_slides_report (Google Slides visual report, never used as import source)
  server.tool(
    "create_expense_slides_report",
    "Generate a Google Slides presentation summarizing the user's yearly and monthly expense breakdown.",
    {
      userJwt: z.string().min(10),
      year: z.number().int().default(new Date().getFullYear()),
    },
    async ({ userJwt, year }) => {
      const summaryResp = await fetch(`${API_BASE_URL}/api/dashboard/yearly?year=${year}`, {
        headers: { Authorization: `Bearer ${userJwt}` },
      });
      if (!summaryResp.ok) {
        throw new Error(`Failed to fetch yearly summary (${summaryResp.status})`);
      }
      const yearly = (await summaryResp.json()) as {
        year: number;
        totalAmount: number;
        highestSpendingMonth?: { monthName: string; total: number };
        categoryBreakdown: Array<{ categoryName: string; total: number }>;
      };

      const auth = await getAuthorizedGoogleClient(userJwt);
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
                  transform: {
                    scaleX: 1,
                    scaleY: 1,
                    translateX: 60,
                    translateY: 60,
                    unit: "PT",
                  },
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

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(
              {
                presentationId,
                url: `https://docs.google.com/presentation/d/${presentationId}/edit`,
                replies: slideResp.data.replies?.length || 0,
              },
              null,
              2
            ),
          },
        ],
      };
    }
  );

  return server;
}

export function createHttpMcpServer() {
  return createServer(async (req: IncomingMessage, res: ServerResponse) => {
    const url = req.url || "/";

    // Health check for Azure App Service / Container Apps
    if (url === "/health" || (url === "/" && req.method === "GET")) {
      res.writeHead(200, { "Content-Type": "application/json" });
      res.end(
        JSON.stringify({
          status: "ok",
          service: "expense-tracker-google-mcp",
          apiBaseUrl: API_BASE_URL,
        })
      );
      return;
    }

    if (url.startsWith("/mcp")) {
      try {
        let parsedBody: unknown = undefined;
        if (req.method === "POST") {
          const chunks: Buffer[] = [];
          for await (const chunk of req) {
            chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
          }
          const raw = Buffer.concat(chunks).toString("utf8");
          if (raw.trim().length > 0) {
            parsedBody = JSON.parse(raw);
          }
        }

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
      console.log(`ExpenseTracker MCP HTTP server listening on port ${port} (/mcp, /health)`);
    });
  } else {
    const server = createExpenseMcpServer();
    const transport = new StdioServerTransport();
    await server.connect(transport);
  }
}
