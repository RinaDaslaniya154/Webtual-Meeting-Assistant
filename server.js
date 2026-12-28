const express = require('express');
const cors = require('cors');
const path = require('path');
const crypto = require('crypto');
const multer = require('multer');
const { ConfidentialClientApplication } = require('@azure/msal-node');
require('dotenv').config();

const graphService = require('./graphService');
const meetingBrain = require('./meetingBrain');
const excelAnalyzer = require('./excelAnalyzer');
const tenantStore = require('./tenantStore');

const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 10 * 1024 * 1024 } });

const app = express();
const PORT = process.env.PORT || 4000;
app.set('trust proxy', 1);

const APP_VERSION = (() => {
  try { return String(require('./package.json').version || '1.0.0').trim(); } catch (_) { return '1.0.0'; }
})();
let _latestVersionCache = { version: APP_VERSION, checkedAt: 0 };

function compareSemver(a, b) {
  const pa = String(a || '0').replace(/^v/i, '').split('.').map((n) => parseInt(n, 10) || 0);
  const pb = String(b || '0').replace(/^v/i, '').split('.').map((n) => parseInt(n, 10) || 0);
  for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
    const da = pa[i] || 0;
    const db = pb[i] || 0;
    if (da > db) return 1;
    if (da < db) return -1;
  }
  return 0;
}

async function getLatestVersionInfo() {
  const now = Date.now();
  if (now - _latestVersionCache.checkedAt < 15 * 60 * 1000) {
    return {
      appVersion: APP_VERSION,
      latestVersion: _latestVersionCache.version,
      updateAvailable: compareSemver(_latestVersionCache.version, APP_VERSION) > 0,
    };
  }
  try {
    const resp = await fetch('https://raw.githubusercontent.com/RinaDaslaniya154/Webtual-Meeting-Assistant/main/package.json', {
      signal: AbortSignal.timeout(3000),
    });
    if (resp.ok) {
      const pkg = await resp.json();
      if (pkg && pkg.version) _latestVersionCache = { version: String(pkg.version).trim(), checkedAt: now };
    }
  } catch (_) {
    _latestVersionCache.checkedAt = now;
  }
  return {
    appVersion: APP_VERSION,
    latestVersion: _latestVersionCache.version,
    updateAvailable: compareSemver(_latestVersionCache.version, APP_VERSION) > 0,
  };
}

const SESSION_COOKIE = 'wma_session';
const SESSION_SECRET = process.env.CLIENT_SECRET || 'webtual-local-session-secret';

function getMsalAuthClient() {
  if (!graphService.isConfigured) return null;
  return new ConfidentialClientApplication({
    auth: {
      clientId: process.env.CLIENT_ID.trim(),
      authority: 'https://login.microsoftonline.com/common',
      clientSecret: process.env.CLIENT_SECRET.trim(),
    },
  });
}

function getBaseUrl(req) {
  const host = req.get('host') || `localhost:${PORT}`;
  if (host.startsWith('localhost') || host.startsWith('127.0.0.1')) {
    return `${req.protocol}://${host}`;
  }
  return (process.env.APP_BASE_URL || `${req.protocol}://${host}`).replace(/\/+$/, '');
}

function signSession(payload) {
  const data = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const sig = crypto.createHmac('sha256', SESSION_SECRET).update(data).digest('base64url');
  return `${data}.${sig}`;
}

function parseSession(req) {
  const rawCookie = req.headers.cookie || '';
  const match = rawCookie.split(';').map((c) => c.trim()).find((c) => c.startsWith(`${SESSION_COOKIE}=`));
  if (!match) return null;
  const token = decodeURIComponent(match.slice(SESSION_COOKIE.length + 1));
  const [data, sig] = token.split('.');
  if (!data || !sig) return null;
  const expected = crypto.createHmac('sha256', SESSION_SECRET).update(data).digest('base64url');
  if (sig !== expected) return null;
  try {
    const parsed = JSON.parse(Buffer.from(data, 'base64url').toString('utf8'));
    if (parsed.exp && Date.now() > parsed.exp) return null;
    return parsed;
  } catch {
    return null;
  }
}

app.use(cors());
app.use((req, res, next) => {
  res.removeHeader('X-Frame-Options');
  // Allow embedding inside Microsoft Teams web & desktop clients
  res.setHeader(
    'Content-Security-Policy',
    "frame-ancestors 'self' https://teams.microsoft.com https://*.teams.microsoft.com https://*.skype.com https://*.office.com *"
  );
  next();
});
app.use(express.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname, 'public')));
app.get('/privacy', (req, res) => res.sendFile(path.join(__dirname, 'public', 'privacy.html')));
app.get('/terms', (req, res) => res.sendFile(path.join(__dirname, 'public', 'terms.html')));
app.use((req, res, next) => {
  const session = parseSession(req);
  const tid = String(
    req.headers['x-tenant-id'] ||
    req.query?.tenantId ||
    req.body?.tenantId ||
    session?.tenantId ||
    ''
  ).trim();
  if (tid) return graphService.runWithTenant(tid, next);
  return next();
});

app.get('/auth/login', async (req, res) => {
  try {
    const msalClient = getMsalAuthClient();
    if (!msalClient) return res.redirect('/');
    const redirectUri = `${getBaseUrl(req)}/auth/callback`;
    const authUrl = await msalClient.getAuthCodeUrl({
      scopes: ['openid', 'profile', 'email', 'User.Read'],
      redirectUri,
      prompt: 'select_account',
    });
    res.redirect(authUrl);
  } catch (err) {
    res.status(500).send(`Login error: ${err.message}`);
  }
});

app.get('/auth/callback', async (req, res) => {
  try {
    if (req.query.error) {
      return res.status(400).send(`Microsoft Sign-In failed: ${req.query.error_description || req.query.error}`);
    }
    const msalClient = getMsalAuthClient();
    if (!msalClient || !req.query.code) return res.redirect('/');
    const redirectUri = `${getBaseUrl(req)}/auth/callback`;
    const result = await msalClient.acquireTokenByCode({
      code: String(req.query.code),
      scopes: ['openid', 'profile', 'email', 'User.Read'],
      redirectUri,
    });
    const claims = result.idTokenClaims || {};
    const email = (result.account?.username || claims.preferred_username || claims.email || claims.upn || '').trim();
    const name = (result.account?.name || claims.name || email).trim();
    const tenantId = (claims.tid || result.tenantId || '').trim();
    if (!email) return res.status(403).send('Unable to verify Microsoft work email.');

    const token = signSession({ email, name, tenantId, exp: Date.now() + 12 * 60 * 60 * 1000 });
    const isHttps = req.secure || req.get('x-forwarded-proto') === 'https';
    res.cookie(SESSION_COOKIE, token, {
      httpOnly: true,
      sameSite: 'lax',
      secure: isHttps,
      maxAge: 12 * 60 * 60 * 1000,
    });
    res.redirect('/');
  } catch (err) {
    console.error('Auth callback error:', err.message);
    res.status(500).send(`Sign-In error: ${err.message}`);
  }
});

app.get('/auth/logout', (req, res) => {
  res.clearCookie(SESSION_COOKIE);
  res.redirect('/');
});

app.get('/auth/admin-consent', (req, res) => {
  const clientId = (process.env.CLIENT_ID || '').trim();
  if (!clientId) return res.status(400).send('CLIENT_ID is not configured.');
  const redirectUri = `${getBaseUrl(req)}/auth/admin-consent/callback`;
  const url = `https://login.microsoftonline.com/common/adminconsent?client_id=${encodeURIComponent(clientId)}&redirect_uri=${encodeURIComponent(redirectUri)}`;
  res.redirect(url);
});

app.get('/auth/admin-consent/callback', (req, res) => {
  const tid = String(req.query.tenant || '').trim();
  const granted = String(req.query.admin_consent || '').toLowerCase() === 'true';
  if (tid && granted) {
    tenantStore.upsertTenant(tid, { consentGranted: true });
    return res.redirect('/?consent=success');
  }
  const errDesc = req.query.error_description || req.query.error || 'Admin consent was not granted.';
  return res.redirect(`/?consent=error&msg=${encodeURIComponent(String(errDesc))}`);
});

function buildTenantSetupPayload(req, tenantId) {
  const tid = String(tenantId || '').trim();
  const isHome = tenantStore.isHomeTenant(tid);
  const record = tenantStore.getTenant(tid);
  const clientId = (process.env.CLIENT_ID || '').trim();
  const tplUri = 'https://raw.githubusercontent.com/RinaDaslaniya154/Webtual-Meeting-Assistant/main/azuredeploy.json';
  const deployToAzureUrl = `https://portal.azure.com/#create/Microsoft.Template/uri/${encodeURIComponent(tplUri)}`;
  const powershellCommand = [
    'Connect-MicrosoftTeams',
    `New-CsApplicationAccessPolicy -Identity "MeetingAssistant-Transcript-Policy" -AppIds "${clientId || '<APP_CLIENT_ID>'}" -Description "Allow Meeting Assistant to read meeting transcripts"`,
    'Grant-CsApplicationAccessPolicy -PolicyName "MeetingAssistant-Transcript-Policy" -Global',
  ].join('\n');
  return {
    tenantId: tid,
    isHomeTenant: isHome,
    azureUrl: record?.azureUrl || '',
    consentGranted: isHome ? true : Boolean(record?.consentGranted),
    setupCompleted: isHome || Boolean(record?.azureUrl && record?.consentGranted),
    clientId,
    deployToAzureUrl,
    powershellCommand,
  };
}

app.get('/api/tenant-setup', (req, res) => {
  const session = parseSession(req);
  const tid = String(req.query.tenantId || req.headers['x-tenant-id'] || session?.tenantId || '').trim();
  res.json({ success: true, ...buildTenantSetupPayload(req, tid) });
});

app.post('/api/tenant-setup', (req, res) => {
  const session = parseSession(req);
  const tid = String(req.body?.tenantId || req.headers['x-tenant-id'] || session?.tenantId || '').trim();
  if (!tid) return res.status(400).json({ success: false, error: 'Missing tenantId' });
  const rawUrl = String(req.body?.azureUrl || '').trim().replace(/\/+$/, '');
  if (rawUrl && !/^https:\/\/[a-z0-9.-]+/i.test(rawUrl)) {
    return res.status(400).json({ success: false, error: 'Please enter a valid https:// Azure Web App URL.' });
  }
  tenantStore.upsertTenant(tid, { azureUrl: rawUrl });
  res.json({ success: true, ...buildTenantSetupPayload(req, tid) });
});

app.get('/api/status', async (req, res) => {
  const session = parseSession(req);
  const tid = String(req.query.tenantId || req.headers['x-tenant-id'] || session?.tenantId || '').trim();
  const verInfo = await getLatestVersionInfo();
  res.json({
    status: 'online',
    graphMode: graphService.isConfigured ? 'live' : 'demo',
    aiReady: meetingBrain.isAzureOpenAI || meetingBrain.isGemini,
    defaultOrganizer: graphService.defaultOrganizer,
    authUser: session ? { email: session.email, name: session.name, tenantId: session.tenantId || '' } : null,
    tenantSetup: buildTenantSetupPayload(req, tid),
    ...verInfo,
  });
});

app.get('/api/employees', async (req, res) => {
  try {
    const employees = await graphService.findEmployees(req.query.q || '');
    res.json({ success: true, employees });
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.get('/api/photo/:email', async (req, res) => {
  try {
    const photo = await graphService.getUserPhoto(req.params.email);
    if (!photo) return res.status(404).end();
    res.setHeader('Content-Type', photo.contentType);
    res.setHeader('Cache-Control', 'public, max-age=1800');
    res.send(photo.buffer);
  } catch (err) {
    res.status(404).end();
  }
});

app.post('/api/book-slot', async (req, res) => {
  try {
    const { organizerEmail, attendees, subject, startIso, endIso, includeOrganizer } = req.body;
    const result = await graphService.bookTeamsMeeting({
      organizerEmail,
      attendeeEmails: attendees || [],
      subject: subject || 'CEO Team Sync',
      startIso,
      endIso,
      includeOrganizer: includeOrganizer !== false,
    });
    res.json(result);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

app.post('/api/cancel-meeting', async (req, res) => {
  try {
    const { organizerEmail, eventId } = req.body;
    if (!eventId) return res.status(400).json({ success: false, error: 'Missing eventId' });
    const result = await graphService.cancelMeeting(organizerEmail, eventId);
    res.json(result);
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/transcribe', async (req, res) => {
  try {
    const { audioBase64, mimeType } = req.body;
    if (!audioBase64) return res.status(400).json({ success: false, error: 'No audio received' });
    const text = await meetingBrain.transcribeAudio(audioBase64, mimeType || 'audio/webm');
    res.json({ success: true, text });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/chat-stream', async (req, res) => {
  res.setHeader('Content-Type', 'text/event-stream');
  res.setHeader('Cache-Control', 'no-cache');
  res.setHeader('Connection', 'keep-alive');
  res.setHeader('X-Accel-Buffering', 'no');
  if (typeof res.flushHeaders === 'function') res.flushHeaders();

  const sendEvent = (type, payload) => {
    try {
      res.write(`data: ${JSON.stringify({ type, ...payload })}\n\n`);
    } catch (e) { }
  };

  try {
    const { message, sessionId = 'ceo-session', userEmail, userName, timeZone } = req.body;
    if (!message) {
      sendEvent('error', { error: 'Message is required' });
      return res.end();
    }

    const result = await meetingBrain.processMessageStream(
      sessionId,
      message,
      { userEmail, userName, timeZone },
      (chunk) => sendEvent('chunk', { text: chunk }),
      (status) => sendEvent('status', { text: status })
    );

    sendEvent('done', {
      reply: result?.reply || '',
      cards: result?.cards || null,
      slots: result?.slots || null,
      teamAvailability: result?.teamAvailability || null,
    });
    res.end();
  } catch (err) {
    console.error('Stream error:', err);
    sendEvent('error', { error: err.message });
    res.end();
  }
});

app.get('/api/email-summary', async (req, res) => {
  try {
    const userEmail = req.query.userEmail || graphService.defaultOrganizer;
    const userName = req.query.userName || '';
    const data = await meetingBrain.summarizeImportantEmails(userEmail, userName);
    res.json({ success: true, ...data });
  } catch (err) {
    const status = err.response?.status || 500;
    const msg =
      status === 403 || status === 401
        ? 'Mail.Read Admin Consent is pending in Azure Entra ID for Meeting Assistant. Please ask your Admin to grant Mail.Read permission.'
        : err.response?.data?.error?.message || err.message;
    res.status(status).json({ success: false, error: msg });
  }
});

app.post('/api/email-reply-draft', async (req, res) => {
  try {
    const { fromName, fromEmail, subject, snippet, summary, action, userName, tone } = req.body || {};
    const draft = await meetingBrain.generateEmailReply({
      fromName,
      fromEmail,
      subject,
      snippet,
      summary,
      action,
      userName,
      tone,
    });
    res.json({ success: true, ...draft });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/meeting-prep', async (req, res) => {
  try {
    const { userEmail, userName, subject, timeLabel, attendees, bodyPreview } = req.body || {};
    const targetEmail = userEmail || graphService.defaultOrganizer;
    const prep = await meetingBrain.generateMeetingPrep({
      userEmail: targetEmail,
      userName: userName || '',
      subject: subject || 'Upcoming Meeting',
      timeLabel: timeLabel || '',
      attendees: Array.isArray(attendees) ? attendees : [],
      bodyPreview: bodyPreview || '',
    });
    res.json({ success: true, ...prep });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/meeting-call-summary', async (req, res) => {
  try {
    const { userEmail, subject, timeLabel, joinUrl, organizerEmail } = req.body || {};
    const targetEmail = userEmail || graphService.defaultOrganizer;
    const summary = await meetingBrain.generateCallTranscriptSummary({
      userEmail: targetEmail,
      subject: subject || 'Meeting',
      timeLabel: timeLabel || '',
      joinUrl: joinUrl || '',
      organizerEmail: organizerEmail || '',
    });
    res.json({ success: true, ...summary });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/excel-analyze', upload.single('file'), async (req, res) => {
  try {
    if (!req.file || !req.file.buffer) {
      return res.status(400).json({ success: false, error: 'Please upload an Excel (.xlsx, .xls) or CSV file.' });
    }
    const requestedSheet = req.body?.sheetName || '';
    const analysis = await excelAnalyzer.analyzeBuffer(req.file.buffer, req.file.originalname, requestedSheet);
    res.json({ success: true, ...analysis });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/excel-ask', async (req, res) => {
  try {
    const { question, fileName, activeSheet, columns, rawStats, sampleRows } = req.body || {};
    const answer = await excelAnalyzer.answerQuestion({ question, fileName, activeSheet, columns, rawStats, sampleRows });
    res.json({ success: true, answer });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.post('/api/email-reply-send', async (req, res) => {
  try {
    const { userEmail, messageId, toEmail, subject, body } = req.body || {};
    const result = await graphService.sendEmailReply({
      userEmail: userEmail || graphService.defaultOrganizer,
      messageId,
      toEmail,
      subject,
      body,
    });
    res.json({ success: true, ...result });
  } catch (err) {
    const status = err.response?.status || 500;
    const msg =
      status === 403 || status === 401
        ? 'Mail.Send Admin Consent is pending in Azure Entra ID for Meeting Assistant. Please ask your Admin to grant Mail.Send permission.'
        : err.response?.data?.error?.message || err.message;
    res.status(status).json({ success: false, error: msg });
  }
});

app.get('/api/next-meeting', async (req, res) => {
  try {
    const userEmail = req.query.userEmail || graphService.defaultOrganizer;
    const sched = await graphService.getUserMeetings(userEmail, 'today');
    const nowMs = Date.now();
    const upcoming = (sched.events || [])
      .map((e) => ({
        ...e,
        startMs: graphService.parseIstDate(e.start).getTime(),
        endMs: graphService.parseIstDate(e.end).getTime(),
      }))
      .filter((e) => Number.isFinite(e.endMs) && e.endMs > nowMs)
      .sort((a, b) => a.startMs - b.startMs);

    res.json({ success: true, meeting: upcoming[0] || null, serverNowMs: nowMs });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.get('/api/today-glance', async (req, res) => {
  try {
    const userEmail = req.query.userEmail || graphService.defaultOrganizer;
    const tz = req.query.tz || undefined;
    const nowMs = Date.now();
    const withRetry = async (fn, retries = 1, delayMs = 350) => {
      try {
        return await fn();
      } catch (err) {
        if (retries <= 0) throw err;
        await new Promise((r) => setTimeout(r, delayMs));
        return withRetry(fn, retries - 1, delayMs * 2);
      }
    };
    const [schedRes, freeRes, mailRes, statsRes, userRes, prepRes] = await Promise.allSettled([
      withRetry(() => graphService.getUserMeetings(userEmail, 'today', tz)),
      withRetry(() => graphService.findCommonFreeSlots([userEmail], 'today', 15, userEmail, false, tz)),
      withRetry(() => graphService.getRecentEmails(userEmail, 15)),
      withRetry(() => graphService.getWeeklyMeetingStats(userEmail, tz)),
      withRetry(() => graphService.resolveEmployeeEmails([userEmail])),
      withRetry(() => graphService.canUseMeetingPrep(userEmail)),
    ]);

    const events = schedRes.status === 'fulfilled' ? (schedRes.value.events || []) : [];
    const freeSlots = freeRes.status === 'fulfilled' ? (freeRes.value.freeSlots || []) : [];
    const emails = mailRes.status === 'fulfilled' ? (mailRes.value.emails || []) : [];
    const weeklyStats = statsRes.status === 'fulfilled' ? statsRes.value : null;
    const userDisplayName = userRes.status === 'fulfilled' ? (userRes.value?.[0]?.displayName || '') : '';
    const canUsePrep = prepRes.status === 'fulfilled' ? Boolean(prepRes.value) : false;

    const mapped = events
      .map((e) => ({
        ...e,
        startMs: graphService.parseIstDate(e.start).getTime(),
        endMs: graphService.parseIstDate(e.end).getTime(),
      }))
      .sort((a, b) => a.startMs - b.startMs);

    const upcoming = mapped.filter((e) => Number.isFinite(e.endMs) && e.endMs > nowMs);
    const completed = mapped.filter((e) => !Number.isFinite(e.endMs) || e.endMs <= nowMs);
    const followUpsCount = emails.filter((m) => !m.isRead || m.importance === 'high').length;

    res.json({
      success: true,
      userDisplayName,
      canUsePrep,
      meetingsCount: mapped.length,
      freeSlotsCount: freeSlots.length,
      followUpsCount,
      upcomingMeetings: upcoming,
      completedMeetings: completed,
      weeklyStats,
    });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.get('/api/calendar-month', async (req, res) => {
  try {
    const userEmail = req.query.userEmail || graphService.defaultOrganizer;
    const tz = req.query.tz || undefined;
    const data = await graphService.getMonthMeetings(userEmail, req.query.year, req.query.month, tz);
    res.json({ success: true, ...data });
  } catch (err) {
    res.status(500).json({ success: false, error: err.message });
  }
});

app.listen(PORT, () => {
  console.log(`🚀 Webtual Meeting Assistant running at http://localhost:${PORT}`);
  if (graphService.isConfigured) {
    Promise.all([
      graphService.findEmployees(''),
      graphService.getSubordinates(graphService.defaultOrganizer),
    ]).catch(() => { });
  }
});
