require('dotenv').config();
const crypto = require('crypto');
const { McpServer } = require('@modelcontextprotocol/sdk/server/mcp.js');
const { StreamableHTTPServerTransport } = require('@modelcontextprotocol/sdk/server/streamableHttp.js');
const { createMcpExpressApp } = require('@modelcontextprotocol/sdk/server/express.js');
const z = require('zod');
const { getSheetsClient, assertSpreadsheetAllowed, findNextDataRow } = require('./sheets.js');

function textResult(text) {
  return { content: [{ type: 'text', text }] };
}

function errorResult(err) {
  return { content: [{ type: 'text', text: `Error: ${err.message}` }], isError: true };
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function normalizeCell(v) {
  // Google Sheets read-back turns numbers into formatted currency/plain strings,
  // and empty cells come back as "" or missing entirely - normalize both sides
  // loosely so a correct write isn't flagged as a mismatch over formatting.
  if (v === undefined || v === null) return '';
  return v.toString().trim().replace(/[$,]/g, '').toLowerCase();
}

function gridMatches(expected, actual) {
  for (let r = 0; r < expected.length; r++) {
    const expectedRow = expected[r] || [];
    const actualRow = actual[r] || [];
    for (let c = 0; c < expectedRow.length; c++) {
      if (normalizeCell(expectedRow[c]) !== normalizeCell(actualRow[c])) return false;
    }
  }
  return true;
}

// Writes a 2D range and re-reads it back to confirm every cell actually
// persisted - Google Sheets has occasionally reported success on a write whose
// cells didn't all stick (seen repeatedly on this sheet with rapid consecutive
// writes). Retries once on mismatch before surfacing a hard error, so callers
// never get a false "success" for a partially-dropped write.
async function writeVerified(sheets, spreadsheetId, range, values) {
  for (let attempt = 1; attempt <= 2; attempt++) {
    await sheets.spreadsheets.values.update({
      spreadsheetId,
      range,
      valueInputOption: 'USER_ENTERED',
      requestBody: { values },
    });
    await sleep(1500);
    const readBack = await sheets.spreadsheets.values.get({ spreadsheetId, range });
    if (gridMatches(values, readBack.data.values || [])) return;
    if (attempt === 1) {
      await sleep(1000);
    }
  }
  throw new Error(
    `Write to ${range} did not verify after 2 attempts - some cells may not have persisted. ` +
      `Re-check this range manually before assuming the write succeeded.`
  );
}

function resolveSpreadsheetId(spreadsheetId) {
  const resolved = spreadsheetId || process.env.DEFAULT_SPREADSHEET_ID;
  if (!resolved) {
    throw new Error(
      'No spreadsheetId provided and no DEFAULT_SPREADSHEET_ID configured on the server.'
    );
  }
  return resolved;
}

const spreadsheetIdSchema = z
  .string()
  .optional()
  .describe('The Google Sheets spreadsheet ID. Omit to use the server\'s default spreadsheet.');

function buildServer() {
  const server = new McpServer({ name: 'jml-sheets-connector', version: '1.0.0' });

  server.registerTool(
    'append_row',
    {
      description:
        'Append a new expense/transaction row to a project tab. The sheet has these 8 columns in order: ' +
        'Date, Vendor, Description, Invoice/Ref #, Amount (AUD), Notes / Source, Include in Total? (must be "Y" or "N" - do not leave blank), Comments. ' +
        'Always provide all 8 values in this exact order, using "" for any that do not apply. ' +
        'The row is placed directly below the last existing data row (found by locating the "Date" header and scanning down column A) - it never uses spreadsheet auto-append, which has previously landed rows in the wrong place on this sheet.',
      inputSchema: {
        spreadsheetId: spreadsheetIdSchema,
        sheetName: z.string().describe('The tab/sheet name to append to, e.g. "69 Mons St"'),
        values: z.array(z.union([z.string(), z.number()])).length(8).describe(
          'Exactly 8 values in column order: [Date, Vendor, Description, "Invoice/Ref #", Amount, Notes, "Include in Total? (Y/N)", Comments]. ' +
          'Example: ["12/01/2026", "Vendor Name", "Cash payment for X", "", 3927.00, "Reported by Jimmy via chat", "Y", ""]'
        ),
      },
    },
    async ({ spreadsheetId: spreadsheetIdArg, sheetName, values }) => {
      try {
        const spreadsheetId = resolveSpreadsheetId(spreadsheetIdArg);
        assertSpreadsheetAllowed(spreadsheetId);
        const sheets = getSheetsClient();
        const nextRow = await findNextDataRow(sheets, spreadsheetId, sheetName);
        const lastCol = String.fromCharCode('A'.charCodeAt(0) + values.length - 1);
        const range = `${sheetName}!A${nextRow}:${lastCol}${nextRow}`;
        await writeVerified(sheets, spreadsheetId, range, [values]);
        return textResult(`Appended and verified row to "${sheetName}" at ${range}.`);
      } catch (err) {
        return errorResult(err);
      }
    }
  );

  server.registerTool(
    'update_cell',
    {
      description: 'Update a single cell (or range) in a sheet tab to a new value.',
      inputSchema: {
        spreadsheetId: spreadsheetIdSchema,
        sheetName: z.string().describe('The tab/sheet name, e.g. "69 Mons"'),
        cell: z.string().describe('The cell or range in A1 notation, e.g. "D5" or "D5:D7"'),
        values: z.array(z.array(z.union([z.string(), z.number()]))).describe(
          '2D array of values matching the target range shape, e.g. [["Paid"]] for a single cell'
        ),
      },
    },
    async ({ spreadsheetId: spreadsheetIdArg, sheetName, cell, values }) => {
      try {
        const spreadsheetId = resolveSpreadsheetId(spreadsheetIdArg);
        assertSpreadsheetAllowed(spreadsheetId);
        const sheets = getSheetsClient();
        const range = `${sheetName}!${cell}`;
        await writeVerified(sheets, spreadsheetId, range, values);
        return textResult(`Updated and verified ${range}.`);
      } catch (err) {
        return errorResult(err);
      }
    }
  );

  server.registerTool(
    'clear_range',
    {
      description: 'Clear the contents of a cell or range in a sheet tab (does not delete formatting).',
      inputSchema: {
        spreadsheetId: spreadsheetIdSchema,
        sheetName: z.string().describe('The tab/sheet name, e.g. "69 Mons"'),
        range: z.string().describe('The cell or range in A1 notation, e.g. "D5" or "D5:D7"'),
      },
    },
    async ({ spreadsheetId: spreadsheetIdArg, sheetName, range }) => {
      try {
        const spreadsheetId = resolveSpreadsheetId(spreadsheetIdArg);
        assertSpreadsheetAllowed(spreadsheetId);
        const sheets = getSheetsClient();
        await sheets.spreadsheets.values.clear({
          spreadsheetId,
          range: `${sheetName}!${range}`,
        });
        return textResult(`Cleared ${sheetName}!${range}.`);
      } catch (err) {
        return errorResult(err);
      }
    }
  );

  server.registerTool(
    'read_range',
    {
      description: 'Read values from a cell or range in a sheet tab.',
      inputSchema: {
        spreadsheetId: spreadsheetIdSchema,
        sheetName: z.string().describe('The tab/sheet name, e.g. "69 Mons"'),
        range: z.string().describe('The cell or range in A1 notation, e.g. "A1:D20"'),
        renderOption: z
          .enum(['FORMATTED_VALUE', 'UNFORMATTED_VALUE', 'FORMULA'])
          .optional()
          .describe('How to render cell contents. Use FORMULA to see raw formulas instead of computed values.'),
      },
    },
    async ({ spreadsheetId: spreadsheetIdArg, sheetName, range, renderOption }) => {
      try {
        const spreadsheetId = resolveSpreadsheetId(spreadsheetIdArg);
        assertSpreadsheetAllowed(spreadsheetId);
        const sheets = getSheetsClient();
        const res = await sheets.spreadsheets.values.get({
          spreadsheetId,
          range: `${sheetName}!${range}`,
          valueRenderOption: renderOption || 'FORMATTED_VALUE',
        });
        return textResult(JSON.stringify(res.data.values || []));
      } catch (err) {
        return errorResult(err);
      }
    }
  );

  server.registerTool(
    'list_sheet_tabs',
    {
      description: 'List the tab/sheet names that exist in a spreadsheet.',
      inputSchema: {
        spreadsheetId: spreadsheetIdSchema,
      },
    },
    async ({ spreadsheetId: spreadsheetIdArg }) => {
      try {
        const spreadsheetId = resolveSpreadsheetId(spreadsheetIdArg);
        assertSpreadsheetAllowed(spreadsheetId);
        const sheets = getSheetsClient();
        const res = await sheets.spreadsheets.get({ spreadsheetId });
        const names = (res.data.sheets || []).map((s) => s.properties.title);
        return textResult(JSON.stringify(names));
      } catch (err) {
        return errorResult(err);
      }
    }
  );

  return server;
}

function requireAuth(req, res, next) {
  const expected = process.env.MCP_AUTH_TOKEN;
  if (!expected) {
    res.status(500).json({ error: 'Server misconfigured: MCP_AUTH_TOKEN not set.' });
    return;
  }
  const provided = req.params.token || '';
  const expectedBuf = Buffer.from(expected);
  const providedBuf = Buffer.from(provided);
  const match =
    expectedBuf.length === providedBuf.length && crypto.timingSafeEqual(expectedBuf, providedBuf);
  if (!match) {
    res.status(401).json({ error: 'Unauthorized' });
    return;
  }
  next();
}

const allowedHosts = ['localhost', '127.0.0.1'];
if (process.env.RENDER_EXTERNAL_HOSTNAME) allowedHosts.push(process.env.RENDER_EXTERNAL_HOSTNAME);
if (process.env.EXTRA_ALLOWED_HOST) allowedHosts.push(process.env.EXTRA_ALLOWED_HOST);

const app = createMcpExpressApp({ host: '0.0.0.0', allowedHosts });

app.post('/mcp/:token/v1', requireAuth, async (req, res) => {
  const server = buildServer();
  try {
    const transport = new StreamableHTTPServerTransport({ sessionIdGenerator: undefined });
    await server.connect(transport);
    await transport.handleRequest(req, res, req.body);
    res.on('close', () => {
      transport.close();
      server.close();
    });
  } catch (err) {
    console.error('Error handling MCP request:', err);
    if (!res.headersSent) {
      res.status(500).json({
        jsonrpc: '2.0',
        error: { code: -32603, message: 'Internal server error' },
        id: null,
      });
    }
  }
});

app.get('/mcp/:token/v1', (req, res) => {
  res.status(405).json({
    jsonrpc: '2.0',
    error: { code: -32000, message: 'Method not allowed.' },
    id: null,
  });
});

app.get('/health', (req, res) => {
  res.status(200).json({ status: 'ok' });
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
  console.log(`jml-sheets-connector listening on port ${PORT}`);
});
