import 'dotenv/config';
import Database from 'better-sqlite3';
import { OpenAI } from 'openai';

const OPENAI_API_KEY = process.env.OPENAI_API_KEY;
if (!OPENAI_API_KEY) {
  console.error('OPENAI_API_KEY not set.');
  process.exit(1);
}
const model = process.env.MATCH_EMBED_MODEL || 'text-embedding-3-small';
const openai = new OpenAI({ apiKey: OPENAI_API_KEY });

const db = new Database('data.db');
try { db.prepare(`ALTER TABLE mentors ADD COLUMN embedding TEXT`).run(); } catch {}
const mentors = db.prepare('SELECT * FROM mentors').all();
for (const m of mentors) {
  if (m.embedding) continue;
  const text = [m.name, m.title, m.organization, m.bio, m.expertise].filter(Boolean).join('\n');
  const resp = await openai.embeddings.create({ model, input: text });
  const vec = resp.data[0].embedding;
  db.prepare('UPDATE mentors SET embedding = ? WHERE id = ?').run(JSON.stringify(vec), m.id);
  console.log('Embedded', m.id, m.name);
}
console.log('Done.');
