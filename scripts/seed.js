import Database from 'better-sqlite3';
import path from 'path';
import { fileURLToPath } from 'url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const db = new Database(path.join(__dirname, '..', 'data.db'));

db.prepare('PRAGMA foreign_keys = ON;').run();

db.prepare(`
  CREATE TABLE IF NOT EXISTS mentors (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    title TEXT,
    organization TEXT,
    bio TEXT,
    expertise TEXT,
    email TEXT NOT NULL,
    photo_url TEXT
  );
`).run();

const insert = db.prepare(`INSERT INTO mentors (name, title, organization, bio, expertise, email, photo_url) VALUES (?, ?, ?, ?, ?, ?, ?)`);
const mentors = [
  ['Priya Narayan', 'Head of Product', 'IslandApps', 'Product leader for mobile fintech in LATAM/Caribbean.', 'Fintech, PM, Mobile', 'priya@example.com', 'https://i.pravatar.cc/200?img=4'],
  ['Owen Blake', 'CEO', 'BlueHarbor', 'Scaling services + marketplace ops.', 'Marketplaces, Ops, Services', 'owen@example.com', 'https://i.pravatar.cc/200?img=5'],
  ['Lucia Perez', 'COO', 'AgriLoop', 'AgTech operator turning pilots into business.', 'Operations, B2B, AgTech', 'lucia@example.com', 'https://i.pravatar.cc/200?img=6']
];
for (const m of mentors) insert.run(...m);
console.log('Seeded additional mentors.');
