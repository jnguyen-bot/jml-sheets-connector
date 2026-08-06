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

async function findNextDataRow(sheets, spreadsheetId, sheetName) {
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId,
    range: `${sheetName}!A1:A1000`,
  });
  const values = res.data.values || [];

  const headerIndex = values.findIndex((row) => (row[0] || '').toString().trim() === 'Date');
  if (headerIndex === -1) {
    throw new Error(
      `Could not find a "Date" header in column A of "${sheetName}" - refusing to guess where to append, to avoid landing in the wrong place.`
    );
  }

  let lastDataIndex = headerIndex;
  for (let i = headerIndex + 1; i < values.length; i++) {
    const cell = (values[i][0] || '').toString().trim();
    if (cell === '') break;
    lastDataIndex = i;
  }

  return lastDataIndex + 2; // 0-indexed -> 1-indexed, then +1 for the next empty row
}

module.exports = { getSheetsClient, assertSpreadsheetAllowed, findNextDataRow };
