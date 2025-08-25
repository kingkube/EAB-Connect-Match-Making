import 'dotenv/config';
import express from 'express';
import helmet from 'helmet';
import path from 'path';
import { fileURLToPath } from 'url';
import { body, validationResult } from 'express-validator';
import Database from 'better-sqlite3';
import basicAuth from 'basic-auth';
import nodemailer from 'nodemailer';
import { customAlphabet } from 'nanoid';
import fetch from 'node-fetch';
import crypto from 'crypto';
import { OpenAI } from 'openai';
import { google } from 'googleapis';
import { ConfidentialClientApplication } from '@azure/msal-node';
import fs from 'fs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

// --- Config ---
const PORT = process.env.PORT || 3000;
const BASE_URL = process.env.BASE_URL || `http://localhost:${PORT}`;
const STAFF_USER = process.env.STAFF_USER || 'eab';
const STAFF_PASS = process.env.STAFF_PASS || 'changeme';
const CAL_PROVIDER = (process.env.CAL_PROVIDER || 'calcom').toLowerCase();
const TPL_CALCOM = process.env.CAL_EMBED_TEMPLATE_CALCOM || 'https://cal.com/eab/{{mentorEmail}}';
const TPL_CALENDLY = process.env.CAL_EMBED_TEMPLATE_CALENDLY || 'https://calendly.com/eab/{{mentorEmail}}';
const CAL_WEBHOOK_SECRET = process.env.CAL_WEBHOOK_SECRET || '';

const OPENAI_API_KEY = process.env.OPENAI_API_KEY || '';
const MATCH_EMBED_MODEL = process.env.MATCH_EMBED_MODEL || 'text-embedding-3-small';
const openai = OPENAI_API_KEY ? new OpenAI({ apiKey: OPENAI_API_KEY }) : null;

// Google
const GOOGLE_SA_JSON = process.env.GOOGLE_SA_JSON;
const GOOGLE_CALENDAR_ID = process.env.GOOGLE_CALENDAR_ID;
let googleJWT = null;
if (GOOGLE_SA_JSON) {
  try {
    const creds = JSON.parse(fs.readFileSync(GOOGLE_SA_JSON, 'utf8'));
    googleJWT = new google.auth.JWT(
      creds.client_email,
      undefined,
      creds.private_key,
      ['https://www.googleapis.com/auth/calendar.readonly']
    );
  } catch (e) {
    console.warn('[Google] Failed to init service account:', e.message);
  }
}

// Microsoft Graph
const MS_TENANT_ID = process.env.MS_TENANT_ID;
const MS_CLIENT_ID = process.env.MS_CLIENT_ID;
const MS_CLIENT_SECRET = process.env.MS_CLIENT_SECRET;
const MS_DEFAULT_SCHEDULES = (process.env.MS_DEFAULT_SCHEDULES || '').split(';').filter(Boolean);
const msalApp = (MS_TENANT_ID && MS_CLIENT_ID && MS_CLIENT_SECRET)
  ? new ConfidentialClientApplication({
      auth: { clientId: MS_CLIENT_ID, authority: `https://login.microsoftonline.com/${MS_TENANT_ID}`, clientSecret: MS_CLIENT_SECRET }
    })
  : null;

// --- DB ---
const db = new Database(path.join(__dirname, 'data.db'));

db.prepare(`PRAGMA foreign_keys = ON;`).run();

// Schema + migrations
db.prepare(`
  CREATE TABLE IF NOT EXISTS mentors (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    title TEXT,
    organization TEXT,
    bio TEXT,
    expertise TEXT,
    email TEXT NOT NULL,
    photo_url TEXT,
    embedding TEXT
  );
`).run();

db.prepare(`
  CREATE TABLE IF NOT EXISTS mentees (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    email TEXT NOT NULL,
    organization TEXT
  );
`).run();

db.prepare(`
  CREATE TABLE IF NOT EXISTS meeting_requests (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    mentor_id INTEGER NOT NULL,
    mentee_id INTEGER NOT NULL,
    purpose TEXT,
    status TEXT NOT NULL DEFAULT 'pending',
    created_at TEXT NOT NULL DEFAULT (datetime('now')),
    approved_at TEXT,
    staff_notes TEXT,
    mentor_link_token TEXT,
    mentee_link_token TEXT,
    FOREIGN KEY(mentor_id) REFERENCES mentors(id) ON DELETE CASCADE,
    FOREIGN KEY(mentee_id) REFERENCES mentees(id) ON DELETE CASCADE
  );
`).run();

// Seed mentors if empty
const mentorCount = db.prepare('SELECT COUNT(*) AS c FROM mentors').get().c;
if (mentorCount === 0) {
  const seedMentors = db.prepare(`INSERT INTO mentors (name, title, organization, bio, expertise, email, photo_url)
    VALUES (?, ?, ?, ?, ?, ?, ?)`);
  seedMentors.run('Ava Johnson', 'Partner', 'UpVentures', '20+ years in venture and founder ops.', 'SaaS, GTM, Fundraising', 'ava@example.com', 'https://i.pravatar.cc/200?img=1');
  seedMentors.run('Miguel Santos', 'CTO', 'CaribTech', 'Deep tech leader building scalable platforms.', 'Cloud, AI/ML, DevOps', 'miguel@example.com', 'https://i.pravatar.cc/200?img=2');
  seedMentors.run('Yara Green', 'Founder', 'GreenGoods', 'Consumer brand strategist with exits.', 'D2C, Branding, Retail', 'yara@example.com', 'https://i.pravatar.cc/200?img=3');
}

// --- Mailer ---
let transporter = null;
if (process.env.SMTP_HOST) {
  transporter = nodemailer.createTransport({
    host: process.env.SMTP_HOST,
    port: Number(process.env.SMTP_PORT || 587),
    secure: String(process.env.SMTP_SECURE || 'false') === 'true',
    auth: process.env.SMTP_USER ? { user: process.env.SMTP_USER, pass: process.env.SMTP_PASS } : undefined
  });
}

async function sendEmail(to, subject, html) {
  if (!transporter) {
    console.log(`\n[EMAIL:DRYRUN] To: ${to}\nSubject: ${subject}\n${html}\n`);
    return { accepted: [to], messageId: 'console-log' };
  }
  return transporter.sendMail({
    from: process.env.SMTP_FROM || 'EAB Matchmaking <no-reply@eab.local>',
    to, subject, html
  });
}

// --- CRM webhook ---
async function pushToCRM(payload) {
  if (!process.env.CRM_WEBHOOK_URL) return;
  try {
    const headers = { 'Content-Type': 'application/json' };
    if (process.env.CRM_WEBHOOK_AUTH_BEARER) {
      headers['Authorization'] = `Bearer ${process.env.CRM_WEBHOOK_AUTH_BEARER}`;
    }
    const resp = await fetch(process.env.CRM_WEBHOOK_URL, {
      method: 'POST', headers, body: JSON.stringify(payload)
    });
    console.log('[CRM] status', resp.status);
  } catch (err) {
    console.error('[CRM] webhook error', err);
  }
}

// --- Helpers: embeddings & similarity ---
function toVec(jsonText) { try { return JSON.parse(jsonText); } catch { return null; } }
function cosSim(a, b) {
  let dot = 0, na = 0, nb = 0;
  for (let i = 0; i < a.length; i++) { dot += a[i]*b[i]; na += a[i]*a[i]; nb += b[i]*b[i]; }
  return dot / (Math.sqrt(na) * Math.sqrt(nb));
}
async function ensureMentorEmbedding(mentor) {
  if (!openai) return null;
  if (mentor.embedding) return toVec(mentor.embedding);
  const text = [mentor.name, mentor.title, mentor.organization, mentor.bio, mentor.expertise].filter(Boolean).join('\n');
  const resp = await openai.embeddings.create({ model: MATCH_EMBED_MODEL, input: text });
  const vec = resp.data[0].embedding;
  db.prepare('UPDATE mentors SET embedding = ? WHERE id = ?').run(JSON.stringify(vec), mentor.id);
  return vec;
}

// --- App ---
const app = express();
app.set('view engine', 'ejs');
app.set('views', path.join(__dirname, 'views'));
app.use(express.urlencoded({ extended: true }));
app.use(express.json());
app.use(helmet());
app.use(express.static(path.join(__dirname, 'public')));

function requireStaff(req, res, next) {
  const creds = basicAuth(req);
  if (!creds || creds.name !== STAFF_USER || creds.pass !== STAFF_PASS) {
    res.set('WWW-Authenticate', 'Basic realm="EAB Staff"');
    return res.status(401).send('Authentication required');
  }
  next();
}

// Home -> mentors
app.get('/', (req, res) => res.redirect('/mentors'));

// Mentor directory
app.get('/mentors', (req, res) => {
  const { q } = req.query;
  let mentors;
  if (q) {
    mentors = db.prepare(`SELECT * FROM mentors WHERE name LIKE ? OR expertise LIKE ? OR organization LIKE ?`).all(`%${q}%`, `%${q}%`, `%${q}%`);
  } else {
    mentors = db.prepare('SELECT * FROM mentors ORDER BY name').all();
  }
  res.render('mentors', { mentors, q: q || '' });
});

// Mentor profile
app.get('/mentors/:id', (req, res) => {
  const mentor = db.prepare('SELECT * FROM mentors WHERE id = ?').get(Number(req.params.id));
  if (!mentor) return res.status(404).send('Mentor not found');
  res.render('mentor', { mentor, errors: [], values: {} });
});

// Mentee request submission
app.post(
  '/mentors/:id/request',
  body('name').trim().isLength({ min: 2 }).withMessage('Your name is required.'),
  body('email').isEmail().withMessage('A valid email is required.'),
  body('organization').optional({ checkFalsy: true }).trim().isLength({ max: 120 }).withMessage('Organization too long.'),
  body('purpose').trim().isLength({ min: 10 }).withMessage('Please share at least a few details (10+ chars).'),
  (req, res) => {
    const mentor = db.prepare('SELECT * FROM mentors WHERE id = ?').get(Number(req.params.id));
    if (!mentor) return res.status(404).send('Mentor not found');

    const errors = validationResult(req);
    if (!errors.isEmpty()) {
      return res.status(422).render('mentor', { mentor, errors: errors.array(), values: req.body });
    }

    // Upsert mentee
    const mentee = db.prepare('SELECT * FROM mentees WHERE email = ?').get(req.body.email);
    let menteeId;
    if (mentee) {
      db.prepare('UPDATE mentees SET name = ?, organization = ? WHERE id = ?').run(req.body.name, req.body.organization || null, mentee.id);
      menteeId = mentee.id;
    } else {
      const result = db.prepare('INSERT INTO mentees (name, email, organization) VALUES (?, ?, ?)')
        .run(req.body.name, req.body.email, req.body.organization || null);
      menteeId = result.lastInsertRowid;
    }

    // Create request
    db.prepare('INSERT INTO meeting_requests (mentor_id, mentee_id, purpose, status) VALUES (?, ?, ?, "pending")')
      .run(mentor.id, menteeId, req.body.purpose);

    res.render('request_submitted', { mentor });
  }
);

// Keyword auto‑matching
app.post('/suggest-mentors', body('interests').isLength({ min: 2 }), (req, res) => {
  const { interests } = req.body;
  const terms = String(interests).split(',').map(t => t.trim()).filter(Boolean).map(t => t.toLowerCase());
  const mentors = db.prepare('SELECT * FROM mentors').all();
  const scored = mentors.map(m => {
    const exp = (m.expertise || '').toLowerCase();
    const name = (m.name || '').toLowerCase();
    const org = (m.organization || '').toLowerCase();
    let score = 0;
    for (const term of terms) {
      if (exp.includes(term)) score += 3;
      if (name.includes(term)) score += 1;
      if (org.includes(term)) score += 1;
    }
    return { ...m, score };
  }).sort((a, b) => b.score - a.score);
  res.json(scored.slice(0, 5));
});

// Semantic matching
app.post('/suggest-mentors/semantic', body('interests').isLength({ min: 2 }), async (req, res) => {
  try {
    if (!openai) return res.status(503).json({ error: 'Semantic matching not configured (no OPENAI_API_KEY)' });
    const query = String(req.body.interests);
    const qEmb = (await openai.embeddings.create({ model: MATCH_EMBED_MODEL, input: query })).data[0].embedding;
    const mentors = db.prepare('SELECT * FROM mentors').all();
    const results = [];
    for (const m of mentors) {
      const emb = await ensureMentorEmbedding(m);
      if (!emb) continue;
      const score = cosSim(emb, qEmb);
      results.push({ ...m, score });
    }
    results.sort((a, b) => b.score - a.score);
    res.json(results.slice(0, 5));
  } catch (e) {
    console.error('semantic match error', e);
    res.status(500).json({ error: 'semantic match failed' });
  }
});

// Staff dashboard
app.get('/staff/requests', requireStaff, (req, res) => {
  const rows = db.prepare(`
    SELECT mr.*, m.name AS mentor_name, m.email AS mentor_email, ment.name AS mentee_name, ment.email AS mentee_email
    FROM meeting_requests mr
    JOIN mentors m ON m.id = mr.mentor_id
    JOIN mentees ment ON ment.id = mr.mentee_id
    ORDER BY mr.created_at DESC
  `).all();
  res.render('staff_dashboard', { requests: rows, baseUrl: BASE_URL });
});

// Approve
app.post('/staff/requests/:id/approve', requireStaff, (req, res) => {
  const id = Number(req.params.id);
  const reqRow = db.prepare('SELECT * FROM meeting_requests WHERE id = ?').get(id);
  if (!reqRow) return res.status(404).send('Request not found');
  if (reqRow.status !== 'pending') return res.status(400).send('Only pending requests can be approved');

  const nanoid = customAlphabet('123456789ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz', 24);
  const mentorToken = nanoid();
  const menteeToken = nanoid();

  db.prepare('UPDATE meeting_requests SET status = "approved", approved_at = datetime("now"), mentor_link_token = ?, mentee_link_token = ? WHERE id = ?')
    .run(mentorToken, menteeToken, id);

  const mentor = db.prepare('SELECT * FROM mentors WHERE id = ?').get(reqRow.mentor_id);
  const mentee = db.prepare('SELECT * FROM mentees WHERE id = ?').get(reqRow.mentee_id);

  const mentorLink = `${BASE_URL}/schedule/${mentorToken}`;
  const menteeLink = `${BASE_URL}/schedule/${menteeToken}`;

  sendEmail(mentor.email, 'New EAB mentee meeting request approved', `
    <p>Hi ${mentor.name},</p>
    <p>An EAB staff member approved a meeting request with ${mentee.name}.</p>
    <p><strong>Scheduling link (mentor):</strong> <a href="${mentorLink}">${mentorLink}</a></p>
    <p>— EAB Matchmaking</p>
  `);

  sendEmail(mentee.email, 'Your EAB mentor meeting request is approved', `
    <p>Hi ${mentee.name},</p>
    <p>Your meeting request has been approved! Use the link below to schedule.</p>
    <p><strong>Scheduling link (mentee):</strong> <a href="${menteeLink}">${menteeLink}</a></p>
    <p>— EAB Matchmaking</p>
  `);

  pushToCRM({
    type: 'meeting_approval',
    approved_at: new Date().toISOString(),
    status: 'approved',
    purpose: reqRow.purpose,
    mentor: { id: mentor.id, name: mentor.name, email: mentor.email },
    mentee: { id: mentee.id, name: mentee.name, email: mentee.email },
    links: { mentor: mentorLink, mentee: menteeLink }
  });

  res.redirect('/staff/requests');
});

// Reject
app.post('/staff/requests/:id/reject', requireStaff, (req, res) => {
  const id = Number(req.params.id);
  const reqRow = db.prepare('SELECT * FROM meeting_requests WHERE id = ?').get(id);
  if (!reqRow) return res.status(404).send('Request not found');
  if (reqRow.status !== 'pending') return res.status(400).send('Only pending requests can be rejected');

  db.prepare('UPDATE meeting_requests SET status = "rejected", approved_at = NULL WHERE id = ?').run(id);

  const mentor = db.prepare('SELECT * FROM mentors WHERE id = ?').get(reqRow.mentor_id);
  const mentee = db.prepare('SELECT * FROM mentees WHERE id = ?').get(reqRow.mentee_id);

  sendEmail(mentee.email, 'Your EAB mentor meeting request', `
    <p>Hi ${mentee.name},</p>
    <p>Thanks for your request. After review, this one wasn’t approved at this time. You can explore other mentors here: <a href="${BASE_URL}/mentors">${BASE_URL}/mentors</a>.</p>
    <p>— EAB Matchmaking</p>
  `);

  sendEmail(mentor.email, 'EAB mentee request not approved', `
    <p>Hi ${mentor.name},</p>
    <p>The mentee request from ${mentee.name} was not approved.</p>
    <p>— EAB Matchmaking</p>
  `);

  res.redirect('/staff/requests');
});

// Helper: build provider embed URL
function buildCalendarEmbedUrl(mentorEmail) {
  const tpl = CAL_PROVIDER === 'calendly' ? TPL_CALENDLY : TPL_CALCOM;
  return tpl.replace('{{mentorEmail}}', encodeURIComponent(mentorEmail));
}

// Scheduling page
app.get('/schedule/:token', (req, res) => {
  const row = db.prepare('SELECT * FROM meeting_requests WHERE mentor_link_token = ? OR mentee_link_token = ?')
    .get(req.params.token, req.params.token);
  if (!row) return res.status(404).send('Invalid or expired link');
  if (row.status !== 'approved' && row.status !== 'scheduled') return res.status(400).send('This request is not active for scheduling');

  const mentor = db.prepare('SELECT * FROM mentors WHERE id = ?').get(row.mentor_id);
  const mentee = db.prepare('SELECT * FROM mentees WHERE id = ?').get(row.mentee_id);

  const embedUrl = buildCalendarEmbedUrl(mentor.email);

  res.render('schedule', { mentor, mentee, token: req.params.token, embedUrl });
});

// Manual confirm fallback
app.post('/schedule/:token/confirm', (req, res) => {
  const row = db.prepare('SELECT * FROM meeting_requests WHERE mentor_link_token = ? OR mentee_link_token = ?')
    .get(req.params.token, req.params.token);
  if (!row) return res.status(404).send('Invalid or expired link');
  db.prepare('UPDATE meeting_requests SET status = "scheduled" WHERE id = ?').run(row.id);
  res.send('Meeting confirmed.');
});

// Calendar webhook (signed)
app.post('/webhook/calendar', express.json(), (req, res) => {
  try {
    const { token, event, provider, timestamp, signature } = req.body || {};
    if (!token || !timestamp || !signature) return res.status(400).send('bad request');

    if (CAL_WEBHOOK_SECRET) {
      const payload = JSON.stringify({ token, event, provider });
      const base = `${timestamp}.${payload}`;
      const expected = crypto.createHmac('sha256', CAL_WEBHOOK_SECRET).update(base).digest('hex');
      if (!crypto.timingSafeEqual(Buffer.from(signature), Buffer.from(expected))) {
        return res.status(401).send('invalid signature');
      }
    }

    const row = db.prepare('SELECT * FROM meeting_requests WHERE mentor_link_token = ? OR mentee_link_token = ?')
      .get(token, token);
    if (!row) return res.status(404).send('not found');

    db.prepare('UPDATE meeting_requests SET status = "scheduled" WHERE id = ?').run(row.id);

    pushToCRM({ type: 'booking_created', provider: provider || CAL_PROVIDER, booked_at: new Date().toISOString(), meeting_request_id: row.id });
    res.send('ok');
  } catch (e) {
    console.error('calendar webhook error', e);
    res.status(500).send('error');
  }
});

// Unified Free/Busy endpoint
app.get('/api/freebusy', async (req, res) => {
  try {
    const provider = (req.query.provider || '').toLowerCase();
    const timeMin = req.query.from;
    const timeMax = req.query.to;
    const email = req.query.email || GOOGLE_CALENDAR_ID || (MS_DEFAULT_SCHEDULES[0] || '');

    if (!timeMin || !timeMax) return res.status(400).json({ error: 'from/to required (ISO8601)' });

    if (provider === 'google' && googleJWT && email) {
      await googleJWT.authorize();
      const cal = google.calendar({ version: 'v3', auth: googleJWT });
      const resp = await cal.freebusy.query({
        requestBody: { timeMin, timeMax, items: [{ id: email }] }
      });
      return res.json(resp.data);
    }

    if (provider === 'microsoft' && msalApp && email) {
      const token = await msalApp.acquireTokenByClientCredential({ scopes: ['https://graph.microsoft.com/.default'] });
      const r = await fetch('https://graph.microsoft.com/v1.0/me/getSchedule', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json', 'Authorization': `Bearer ${token.accessToken}` },
        body: JSON.stringify({ schedules: [email], startTime: { dateTime: timeMin, timeZone: 'UTC' }, endTime: { dateTime: timeMax, timeZone: 'UTC' }, availabilityViewInterval: 30 })
      });
      const data = await r.json();
      return res.json(data);
    }

    // Fallback demo response
    const demo = {
      provider: provider || 'demo',
      timeMin, timeMax, email,
      slots: [
        { start: timeMin, end: new Date(new Date(timeMin).getTime() + 30*60000).toISOString() },
        { start: new Date(new Date(timeMin).getTime() + 2*60*60000).toISOString(), end: new Date(new Date(timeMin).getTime() + 2*60*60000 + 30*60000).toISOString() }
      ]
    };
    res.json(demo);
  } catch (e) {
    console.error('freebusy error', e);
    res.status(500).json({ error: 'freebusy failed' });
  }
});

// Admin: add mentors
app.get('/staff/mentors/new', requireStaff, (req, res) => res.render('mentor_new', { errors: [], values: {} }));
app.post('/staff/mentors/new', requireStaff, body('name').isLength({ min: 2 }), body('email').isEmail(), (req, res) => {
  const errors = validationResult(req);
  if (!errors.isEmpty()) return res.status(422).render('mentor_new', { errors: errors.array(), values: req.body });
  db.prepare('INSERT INTO mentors (name, title, organization, bio, expertise, email, photo_url) VALUES (?, ?, ?, ?, ?, ?, ?)')
    .run(req.body.name, req.body.title || null, req.body.organization || null, req.body.bio || null, req.body.expertise || null, req.body.email, req.body.photo_url || null);
  res.redirect('/mentors');
});

app.listen(PORT, () => console.log(`EAB Mentor/Mentee app running on ${BASE_URL}`));
