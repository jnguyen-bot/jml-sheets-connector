const { google } = require('googleapis');

function getAuthClient() {
  const clientId = process.env.GOOGLE_CLIENT_ID;
  const clientSecret = process.env.GOOGLE_CLIENT_SECRET;
  const refreshToken = process.env.GOOGLE_REFRESH_TOKEN;

  if (!clientId || !clientSecret || !refreshToken) {
    throw new Error(
      'Missing Google OAuth env vars. Required: GOOGLE_CLIENT_ID, GOOGLE_CLIENT_SECRET, GOOGLE_REFRESH_TOKEN.'
    );
  }

  const oauth2Client = new google.auth.OAuth2(clientId, clientSecret);
  oauth2Client.setCredentials({ refresh_token: refreshToken });
  return oauth2Client;
}

function getSheetsClient() {
  return google.sheets({ version: 'v4', auth: getAuthClient() });
}

function assertSpreadsheetAllowed(spreadsheetId) {
  const allowlist = (process.env.ALLOWED_SPREADSHEET_IDS || '')
    .split(',')
    .map((id) => id.trim())
    .filter(Boolean);

  if (allowlist.length === 0) {
    throw new Error(
      'Server misconfigured: ALLOWED_SPREADSHEET_IDS env var is not set, refusing to write to any spreadsheet.'
    );
  }
  if (!allowlist.includes(spreadsheetId)) {
    throw new Error(`Spreadsheet ${spreadsheetId} is not in ALLOWED_SPREADSHEET_IDS.`);
  }
}

async function getSheetMeta(sheets, spreadsheetId, sheetName) {
  const res = await sheets.spreadsheets.get({
    spreadsheetId,
    fields: 'sheets(properties(sheetId,title),merges)',
  });
  const sheet = res.data.sheets.find((s) => s.properties.title === sheetName);
  if (!sheet) {
    throw new Error(`Sheet tab "${sheetName}" not found.`);
  }
  return { sheetId: sheet.properties.sheetId, merges: sheet.merges || [] };
}

// A candidate row is unsafe to write multi-column data into if it falls inside
// a merge that spans more than one column - only the merge's anchor cell can
// hold a value, so any other column silently loses whatever is written to it.
function rowHasMultiColumnMerge(merges, rowIndex0) {
  return merges.some(
    (m) =>
      rowIndex0 >= m.startRowIndex &&
      rowIndex0 < m.endRowIndex &&
      m.endColumnIndex - m.startColumnIndex > 1
  );
}

function rowIsBlank(row) {
  return !row || row.every((cell) => (cell || '').toString().trim() === '');
}

async function findNextDataRow(sheets, spreadsheetId, sheetName) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: `${sheetName}!A1:H1000`,
  });
  const values = res.data.values || [];

  const headerIndex = values.findIndex((row) => (row[0] || '').toString().trim() === 'Date');
  if (headerIndex === -1) {
    throw new Error(
      `Could not find a "Date" header in column A of "${sheetName}" - refusing to guess where to append, to avoid landing in the wrong place.`
    );
  }

  // A row only counts as "the end of the data" if EVERY column is blank -
  // summary rows (e.g. a TOTAL row with a label in column D and a formula in
  // column E) have a blank column A but real content elsewhere, and must not
  // be treated as free space.
  let lastDataIndex = headerIndex;
  for (let i = headerIndex + 1; i < values.length; i++) {
    if (rowIsBlank(values[i])) break;
    lastDataIndex = i;
  }

  const candidateRow1Indexed = lastDataIndex + 2; // 0-indexed -> 1-indexed, then +1 for the next empty row
  const candidateRowIndex0 = candidateRow1Indexed - 1;

  const { sheetId, merges } = await getSheetMeta(sheets, spreadsheetId, sheetName);
  if (!rowHasMultiColumnMerge(merges, candidateRowIndex0)) {
    return candidateRow1Indexed;
  }

  // The next slot lands inside a merged block (e.g. formatting left over from a
  // notes section) - insert a genuine new, unmerged row there instead of writing
  // into cells that can't actually hold independent values.
  console.log(`[findNextDataRow] row ${candidateRow1Indexed} on "${sheetName}" is merged - inserting a clean row`);
  await sheets.spreadsheets.batchUpdate({
    spreadsheetId,
    requestBody: {
      requests: [
        {
          insertDimension: {
            range: {
              sheetId,
              dimension: 'ROWS',
              startIndex: candidateRowIndex0,
              endIndex: candidateRowIndex0 + 1,
            },
            inheritFromBefore: false,
          },
        },
      ],
    },
  });

  return candidateRow1Indexed;
}

module.exports = { getSheetsClient, assertSpreadsheetAllowed, findNextDataRow };
