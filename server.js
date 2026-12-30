const express = require('express');
const session = require('express-session');
const multer = require('multer');
const XLSX = require('xlsx');
const { ConfidentialClientApplication } = require('@azure/msal-node');
const crypto = require('crypto');

const app = express();
const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 12 * 1024 * 1024, files: 5 } });
const PORT = process.env.PORT || 3000;
const REDIRECT_URI = process.env.REDIRECT_URI;
const configReady = !!(process.env.MICROSOFT_CLIENT_ID && process.env.MICROSOFT_CLIENT_SECRET && process.env.MICROSOFT_TENANT_ID && REDIRECT_URI);
const msal = configReady ? new ConfidentialClientApplication({ auth: {
  clientId: process.env.MICROSOFT_CLIENT_ID,
  authority: `https://login.microsoftonline.com/${process.env.MICROSOFT_TENANT_ID}`,
  clientSecret: process.env.MICROSOFT_CLIENT_SECRET
}}) : null;
const scopes = ['openid', 'profile', 'offline_access', 'User.Read', 'Mail.Send'];

app.set('trust proxy', 1);
app.use(express.json({ limit: '2mb' }));
app.use(session({
  secret: process.env.SESSION_SECRET || 'change-this-session-secret-before-deploying',
  resave: false, saveUninitialized: false,
  cookie: { httpOnly: true, secure: process.env.NODE_ENV === 'production', sameSite: 'lax', maxAge: 7 * 24 * 60 * 60 * 1000 }
}));
app.use(express.static('public'));

function requireLogin(req, res, next) {
  if (!req.session.account || !req.session.tokenCache) return res.status(401).json({ error: 'Connect your Outlook account first.' });
  next();
}
async function getToken(req) {
  const cache = msal.getTokenCache();
  await cache.deserialize(req.session.tokenCache);
  const accounts = await cache.getAllAccounts();
  if (!accounts.length) throw new Error('Outlook session expired. Please reconnect.');
  const result = await msal.acquireTokenSilent({ account: accounts[0], scopes });
  req.session.tokenCache = await cache.serialize();
  return result.accessToken;
}
app.get('/api/status', (req, res) => res.json({ configured: configReady, connected: !!req.session.account, email: req.session.account?.username || null }));
app.get('/auth/login', async (req, res) => {
  if (!configReady) return res.status(503).send('Microsoft sign-in is not configured. Add the required Render environment variables first.');
  try {
    const state = crypto.randomBytes(24).toString('hex'); req.session.oauthState = state;
    const url = await msal.getAuthCodeUrl({ scopes, redirectUri: REDIRECT_URI, state, prompt: 'select_account' });
    res.redirect(url);
  } catch (e) { res.status(500).send('Could not start Microsoft sign-in: ' + e.message); }
});
app.get('/auth/callback', async (req, res) => {
  try {
    if (!req.query.code || !req.query.state || req.query.state !== req.session.oauthState) return res.status(400).send('Invalid sign-in response. Please try again.');
    const result = await msal.acquireTokenByCode({ code: req.query.code, scopes, redirectUri: REDIRECT_URI });
    req.session.tokenCache = await msal.getTokenCache().serialize();
    req.session.account = { username: result.account.username, name: result.account.name };
    delete req.session.oauthState; res.redirect('/');
  } catch (e) { res.status(500).send('Microsoft sign-in failed: ' + e.message); }
});
app.post('/auth/logout', (req, res) => req.session.destroy(() => res.json({ ok: true })));

app.post('/api/recipients/parse', upload.single('file'), (req, res) => {
  try {
    if (!req.file) return res.status(400).json({ error: 'Choose an Excel or CSV file.' });
    const wb = XLSX.read(req.file.buffer, { type: 'buffer', cellDates: true });
    const sheet = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
    if (!rows.length) return res.status(400).json({ error: 'The first sheet is empty.' });
    const headers = Object.keys(rows[0]).map(x => String(x).trim().toUpperCase().replace(/[_-]+/g, ' '));
    const required = ['NAME', 'TRACKING NUMBER', 'EMAIL', 'SHIPPER NAME'];
    const missing = required.filter(h => !headers.includes(h));
    if (missing.length) return res.status(400).json({ error: `Missing required columns: ${missing.join(', ')}. Required: NAME, TRACKING NUMBER, EMAIL, SHIPPER NAME.` });
    const mapped = rows.map((r, i) => {
      const obj = {}; for (const [k,v] of Object.entries(r)) obj[String(k).trim().toUpperCase().replace(/[_-]+/g, ' ')] = v;
      return { row: i + 2, name: String(obj.NAME || '').trim(), trackingNumber: String(obj['TRACKING NUMBER'] || '').trim(), email: String(obj.EMAIL || '').trim(), shipperName: String(obj['SHIPPER NAME'] || '').trim() };
    }).filter(r => r.name || r.email || r.trackingNumber || r.shipperName);
    const seen = new Set();
    const result = mapped.map(r => {
      const valid = /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(r.email);
      const duplicate = valid && seen.has(r.email.toLowerCase()); if (valid) seen.add(r.email.toLowerCase());
      return { ...r, valid: valid && !duplicate, duplicate, issue: !r.email ? 'Missing email' : !valid ? 'Invalid email' : duplicate ? 'Duplicate email' : '' };
    });
    req.session.recipients = result;
    res.json({ recipients: result, total: result.length, valid: result.filter(r => r.valid).length, invalid: result.filter(r => !r.valid).length });
  } catch (e) { res.status(400).json({ error: 'Could not read this file. Use .xlsx, .xls or .csv.' }); }
});

app.post('/api/send', requireLogin, upload.array('attachments', 5), async (req, res) => {
  try {
    const { subjectPrefix, subjectSuffix, body, cc, bcc, testEmail, testOnly, recipientIndexes } = req.body;
    // Multipart form values arrive as strings: the string 'false' is truthy in JavaScript.
    // Parse explicitly so campaign sends are never mistaken for test sends.
    const isTest = String(testOnly).toLowerCase() === 'true';
    if (!body || !subjectPrefix) return res.status(400).json({ error: 'Enter a subject opening and email body.' });
    const all = req.session.recipients || [];
    const indexes = Array.isArray(recipientIndexes) ? recipientIndexes : (recipientIndexes ? [recipientIndexes] : []);
    const selected = (indexes.length ? indexes.map(i => all[Number(i)]).filter(Boolean) : all).filter(r => r.valid);
    if (!selected.length && !isTest) return res.status(400).json({ error: 'No valid recipients are selected. Upload an Excel file first.' });
    const accessToken = await getToken(req);
    const attachments = (req.files || []).map(f => ({ '@odata.type': '#microsoft.graph.fileAttachment', name: f.originalname, contentType: f.mimetype || 'application/octet-stream', contentBytes: f.buffer.toString('base64') }));
    const substitute = (text, r) => String(text || '').replaceAll('{NAME}', r.name).replaceAll('{TRACKING_NUMBER}', r.trackingNumber).replaceAll('{SHIPPER_NAME}', r.shipperName);
    const addresses = value => String(value || '').split(/[;,\n]/).map(x => x.trim()).filter(Boolean).map(address => ({ emailAddress: { address } }));
    const targets = isTest ? [{ name: 'Test recipient', trackingNumber: 'TEST', shipperName: 'TEST', email: testEmail }] : selected;
    if (isTest && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(testEmail || '')) return res.status(400).json({ error: 'Enter a valid test email address.' });
    const results = [];
    for (const r of targets) {
      const subject = `${substitute(subjectPrefix, r)} – ${r.name} – AWB: ${r.trackingNumber} – Shipper: ${r.shipperName}`;
      const message = {
        subject,
        body: { contentType: 'HTML', content: substitute(body, r) },
        toRecipients: [{ emailAddress: { address: r.email } }],
        ccRecipients: addresses(cc), bccRecipients: addresses(bcc)
      };
      if (attachments.length) message.attachments = attachments;
      try {
        const response = await fetch('https://graph.microsoft.com/v1.0/me/sendMail', { method: 'POST', headers: { Authorization: `Bearer ${accessToken}`, 'Content-Type': 'application/json' }, body: JSON.stringify({ message, saveToSentItems: true }) });
        if (!response.ok) { const detail = await response.text(); throw new Error(`Outlook returned ${response.status}: ${detail.slice(0, 250)}`); }
        results.push({ email: r.email, ok: true });
      } catch (e) { results.push({ email: r.email, ok: false, error: e.message }); }
      await new Promise(resolve => setTimeout(resolve, 350));
    }
    res.json({ total: results.length, sent: results.filter(x => x.ok).length, failed: results.filter(x => !x.ok).length, results });
  } catch (e) { res.status(500).json({ error: e.message || 'Sending failed.' }); }
});

app.get('/health', (req, res) => res.json({ ok: true }));
app.listen(PORT, () => console.log(`Celero Mass Mailer listening on ${PORT}`));
