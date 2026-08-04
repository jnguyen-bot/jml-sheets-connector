require('dotenv').config();
const http = require('http');
const { google } = require('googleapis');

const PORT = 53682;
const REDIRECT_URI = `http://localhost:${PORT}/oauth2callback`;

const clientId = process.env.GOOGLE_CLIENT_ID;
const clientSecret = process.env.GOOGLE_CLIENT_SECRET;

if (!clientId || !clientSecret) {
  console.error(
    'Missing GOOGLE_CLIENT_ID / GOOGLE_CLIENT_SECRET.\n' +
      'Create a .env file in this folder (see .env.example) with those two values, then re-run.'
  );
  process.exit(1);
}

const oauth2Client = new google.auth.OAuth2(clientId, clientSecret, REDIRECT_URI);

const authUrl = oauth2Client.generateAuthUrl({
  access_type: 'offline',
  prompt: 'consent',
  scope: ['https://www.googleapis.com/auth/spreadsheets'],
});

const server = http.createServer(async (req, res) => {
  if (!req.url.startsWith('/oauth2callback')) {
    res.writeHead(404).end();
    return;
  }
  const url = new URL(req.url, REDIRECT_URI);
  const code = url.searchParams.get('code');
  if (!code) {
    res.writeHead(400).end('No authorization code received.');
    return;
  }
  try {
    const { tokens } = await oauth2Client.getToken(code);
    res.writeHead(200, { 'Content-Type': 'text/plain' });
    res.end('Success! You can close this tab and go back to the terminal.');
    console.log('\nRefresh token obtained. Add this to your hosting environment variables:\n');
    console.log(`GOOGLE_REFRESH_TOKEN=${tokens.refresh_token}\n`);
    if (!tokens.refresh_token) {
      console.log(
        'No refresh_token was returned. This usually means you already granted access before.\n' +
          'Go to https://myaccount.google.com/permissions, remove access for this app, then re-run this script.'
      );
    }
  } catch (err) {
    res.writeHead(500).end('Token exchange failed, see terminal for details.');
    console.error('Token exchange failed:', err.message);
  } finally {
    server.close();
  }
});

server.listen(PORT, () => {
  console.log('Open this URL in your browser and sign in with the Google account that owns the JML Corp sheet:\n');
  console.log(authUrl + '\n');
  console.log(`Waiting for you to complete sign-in (listening on ${REDIRECT_URI})...`);
});
