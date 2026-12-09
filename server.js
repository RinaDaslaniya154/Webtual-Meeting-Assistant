const express = require('express');
const cors = require('cors');
const path = require('path');
require('dotenv').config();

const graphService = require('./graphService');
const meetingBrain = require('./meetingBrain');

const app = express();
const PORT = process.env.PORT || 4000;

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

app.get('/api/status', (req, res) => {
  res.json({
    status: 'online',
    graphMode: graphService.isConfigured ? 'live' : 'demo',
    aiReady: meetingBrain.isGemini,
    defaultOrganizer: graphService.defaultOrganizer,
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
    const access = await graphService.checkHierarchyAccess(organizerEmail, attendees || []);
    if (!access.allowed) {
      return res.status(403).json({
        success: false,
        error: `Access Denied: Not authorized for ${access.unauthorized.join(', ')}`,
      });
    }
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
    const { message, sessionId = 'ceo-session', userEmail, userName } = req.body;
    if (!message) {
      sendEvent('error', { error: 'Message is required' });
      return res.end();
    }

    const result = await meetingBrain.processMessageStream(
      sessionId,
      message,
      { userEmail, userName },
      (chunk) => sendEvent('chunk', { text: chunk }),
      (status) => sendEvent('status', { text: status })
    );

    sendEvent('done', {
      reply: result?.reply || '',
      cards: result?.cards || null,
      slots: result?.slots || null,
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
    const data = await meetingBrain.summarizeImportantEmails(userEmail);
    res.json({ success: true, ...data });
  } catch (err) {
    const status = err.response?.status || 500;
    const msg =
      status === 403 || status === 401
        ? 'Mail.Read Admin Consent is pending in Azure Entra ID for Webtual-Meeting-Assistant. Please ask your CEO/Admin to grant Mail.Read permission.'
        : err.response?.data?.error?.message || err.message;
    res.status(status).json({ success: false, error: msg });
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
