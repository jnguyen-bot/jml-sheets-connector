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

module.exports = { getSheetsClient, assertSpreadsheetAllowed };
