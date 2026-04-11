const express = require('express');
const session = require('express-session');
const multer = require('multer');
const sqlite3 = require('sqlite3').verbose();
const path = require('path');
const fs = require('fs');

const app = express();
const PORT = process.env.PORT || 3000;
const ROOT_DIR = path.join(__dirname);
const DATA_DIR = path.join(ROOT_DIR, 'data');
const UPLOAD_DIR = path.join(ROOT_DIR, 'uploads');
const BACKUP_DIR = path.join(ROOT_DIR, 'backup');
const DB_FILE = path.join(ROOT_DIR, 'zone-finder.db');

if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });
if (!fs.existsSync(UPLOAD_DIR)) fs.mkdirSync(UPLOAD_DIR, { recursive: true });
if (!fs.existsSync(BACKUP_DIR)) fs.mkdirSync(BACKUP_DIR, { recursive: true });

const db = new sqlite3.Database(DB_FILE);
const run = (sql, params = []) => new Promise((resolve, reject) => {
  db.run(sql, params, function (err) {
    if (err) reject(err);
    else resolve(this);
  });
});
const get = (sql, params = []) => new Promise((resolve, reject) => {
  db.get(sql, params, (err, row) => {
    if (err) reject(err);
    else resolve(row);
  });
});

const allowedCountries = ['au', 'nz', 'us', 'ca'];
const extNames = ['.xlsx', '.xls'];

function hashPassword(password) {
  return require('crypto').createHash('sha256').update(password).digest('hex');
}

function cleanCountryFiles(country) {
  extNames.forEach(ext => {
    const filePath = path.join(DATA_DIR, `${country}${ext}`);
    if (fs.existsSync(filePath)) {
      const timestamp = new Date().toISOString().replace(/[:.]/g, '-');
      const backupName = `${country}-${timestamp}${ext}`;
      const backupPath = path.join(BACKUP_DIR, backupName);
      fs.renameSync(filePath, backupPath);
    }
  });
}

function initDb() {
  db.serialize(() => {
    db.run('CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT)');
    db.run('CREATE TABLE IF NOT EXISTS uploads (id INTEGER PRIMARY KEY AUTOINCREMENT, country TEXT, filename TEXT, originalName TEXT, uploadedAt TEXT)');
  });
}

async function getSetting(key) {
  const row = await get('SELECT value FROM settings WHERE key = ?', [key]);
  return row ? row.value : null;
}

async function setSetting(key, value) {
  await run('INSERT INTO settings (key, value) VALUES (?, ?) ON CONFLICT(key) DO UPDATE SET value = excluded.value', [key, value]);
}

async function deleteSetting(key) {
  await run('DELETE FROM settings WHERE key = ?', [key]);
}

app.use(express.json());
app.use(express.urlencoded({ extended: false }));
app.use(session({
  secret: 'zone-finder-secret-key',
  resave: false,
  saveUninitialized: false,
  cookie: { sameSite: 'lax' }
}));
app.use(express.static(ROOT_DIR));
app.use('/data', express.static(DATA_DIR));

const upload = multer({ dest: UPLOAD_DIR });

function requireAdmin(req, res, next) {
  if (req.session && req.session.admin) return next();
  res.status(401).json({ error: 'Not authenticated' });
}

app.get('/api/auth', async (req, res) => {
  try {
    const stored = await getSetting('adminPassword');
    res.json({ authenticated: !!(req.session && req.session.admin), passwordSet: !!stored });
  } catch (error) {
    res.status(500).json({ error: 'Could not read auth status' });
  }
});

app.post('/api/login', async (req, res) => {
  const { password } = req.body || {};
  if (!password) return res.status(400).json({ error: 'Missing password' });
  try {
    const stored = await getSetting('adminPassword');
    if (!stored) {
      req.session.admin = true;
      return res.json({ ok: true });
    }
    if (hashPassword(password) !== stored) return res.status(401).json({ error: 'Invalid password' });
    req.session.admin = true;
    res.json({ ok: true });
  } catch (error) {
    res.status(500).json({ error: 'Could not verify password' });
  }
});

app.post('/api/set-password', async (req, res) => {
  const { oldPassword, newPassword } = req.body || {};
  if (!newPassword || newPassword.length < 4) return res.status(400).json({ error: 'Password must be at least 4 characters.' });
  try {
    const stored = await getSetting('adminPassword');
    if (stored && hashPassword(oldPassword || '') !== stored) return res.status(401).json({ error: 'Invalid current password.' });
    await setSetting('adminPassword', hashPassword(newPassword));
    req.session.admin = true;
    res.json({ ok: true });
  } catch (error) {
    res.status(500).json({ error: 'Could not save password.' });
  }
});

app.post('/api/remove-password', requireAdmin, async (req, res) => {
  try {
    await deleteSetting('adminPassword');
    res.json({ ok: true });
  } catch (error) {
    res.status(500).json({ error: 'Could not remove password.' });
  }
});

app.post('/api/upload', requireAdmin, upload.single('file'), async (req, res) => {
  const country = req.body.country;
  if (!country || !allowedCountries.includes(country)) {
    return res.status(400).json({ error: 'Invalid country code.' });
  }
  if (!req.file) {
    return res.status(400).json({ error: 'No file uploaded.' });
  }
  try {
    cleanCountryFiles(country);
    const extension = path.extname(req.file.originalname).toLowerCase();
    const targetName = `${country}${extension}`;
    const targetPath = path.join(DATA_DIR, targetName);
    fs.renameSync(req.file.path, targetPath);
    await run('INSERT INTO uploads (country, filename, originalName, uploadedAt) VALUES (?, ?, ?, ?)', [country, targetName, req.file.originalname, new Date().toISOString()]);
    res.json({ ok: true, filename: targetName });
  } catch (error) {
    res.status(500).json({ error: 'Could not save uploaded file.' });
  }
});

app.listen(PORT, () => {
  initDb();
  console.log(`Zone Finder server running on http://localhost:${PORT}`);
});
