/*
 * Web Maker – form submission server + Excel writer (no dependencies, Node.js 14+ only).
 *
 * In the ZIP it lives in the `Local server/` folder; the website is one level up and the Excel file is in `form-data/`.
 * This single file does two jobs:
 *   1. It is `require`d by the Web Maker app (routes/sites.js) to build the empty submissions.xlsx.
 *   2. It is copied as-is into every exported ZIP as `form-server.js`. When the person who
 *      extracted the ZIP runs it (start-server.bat / start-server.command), it serves the website
 *      on http://localhost:5050 and appends every form submission as a new row in form-data/submissions.xlsx.
 */
'use strict';
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');

const FIXED_HEADERS = ['Date', 'Page', 'Form'];
const XLSX_NAME = 'submissions.xlsx';
const TXT_NAME = 'submissions.txt';
const DATA_DIR = 'form-data'; // folder (next to index.html) that holds the Excel file
const SHEET_NAME = 'Submissions';

/* ============================== minimal ZIP read / write ============================== */
const CRC_TABLE = (() => {
  const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
  return t;
})();
function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function zipStore(entries) {
  const now = new Date();
  const dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
  const dosDate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
  const locals = [], centrals = [];
  let offset = 0;
  entries.forEach(e => {
    const name = Buffer.from(e.name, 'utf8');
    const raw = Buffer.from(e.data);
    const comp = zlib.deflateRawSync(raw);
    const crc = crc32(raw);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(0x0800, 6); lh.writeUInt16LE(8, 8);
    lh.writeUInt16LE(dosTime, 10); lh.writeUInt16LE(dosDate, 12); lh.writeUInt32LE(crc, 14);
    lh.writeUInt32LE(comp.length, 18); lh.writeUInt32LE(raw.length, 22); lh.writeUInt16LE(name.length, 26); lh.writeUInt16LE(0, 28);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 4); ch.writeUInt16LE(20, 6); ch.writeUInt16LE(0x0800, 8); ch.writeUInt16LE(8, 10);
    ch.writeUInt16LE(dosTime, 12); ch.writeUInt16LE(dosDate, 14); ch.writeUInt32LE(crc, 16);
    ch.writeUInt32LE(comp.length, 20); ch.writeUInt32LE(raw.length, 24); ch.writeUInt16LE(name.length, 28);
    ch.writeUInt32LE(offset, 42);
    locals.push(lh, name, comp);
    centrals.push(ch, name);
    offset += lh.length + name.length + comp.length;
  });
  const cd = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(entries.length, 8); end.writeUInt16LE(entries.length, 10);
  end.writeUInt32LE(cd.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, cd, end]);
}

function zipRead(buf) {
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) if (buf.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  if (eocd < 0) throw new Error('Not a valid .xlsx file');
  const count = buf.readUInt16LE(eocd + 10);
  let p = buf.readUInt32LE(eocd + 16);
  const files = {};
  for (let i = 0; i < count; i++) {
    if (buf.readUInt32LE(p) !== 0x02014b50) throw new Error('Corrupt .xlsx file');
    const method = buf.readUInt16LE(p + 10), csize = buf.readUInt32LE(p + 20);
    const nlen = buf.readUInt16LE(p + 28), elen = buf.readUInt16LE(p + 30), clen = buf.readUInt16LE(p + 32);
    const lho = buf.readUInt32LE(p + 42);
    const name = buf.slice(p + 46, p + 46 + nlen).toString('utf8');
    const ds = lho + 30 + buf.readUInt16LE(lho + 26) + buf.readUInt16LE(lho + 28);
    const data = buf.slice(ds, ds + csize);
    files[name] = method === 8 ? zlib.inflateRawSync(data) : data;
    p += 46 + nlen + elen + clen;
  }
  return files;
}

/* ============================== XLSX build / parse ============================== */
const xmlEsc = s => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const xmlUnesc = s => s.replace(/&#x([0-9a-f]+);/gi, (m, h) => String.fromCodePoint(parseInt(h, 16)))
  .replace(/&#(\d+);/g, (m, d) => String.fromCodePoint(+d))
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');

function colName(i) { let s = ''; for (i++; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + ((i - 1) % 26)) + s; return s; }
function colIndex(ref) { const m = /^[A-Z]+/.exec(ref)[0]; let n = 0; for (const ch of m) n = n * 26 + ch.charCodeAt(0) - 64; return n - 1; }

// headers: string[]; rows: array of objects keyed by header
function buildXlsx(headers, rows) {
  const cell = (r, c, v, style) => {
    const text = String(v == null ? '' : v).slice(0, 32000);
    if (text === '') return '';
    return `<c r="${colName(c)}${r}" t="inlineStr" s="${style}"><is><t xml:space="preserve">${xmlEsc(text)}</t></is></c>`;
  };
  let sheetRows = `<row r="1">${headers.map((h, c) => cell(1, c, h, 1) || `<c r="${colName(c)}1" s="1"/>`).join('')}</row>`;
  rows.forEach((row, i) => {
    sheetRows += `<row r="${i + 2}">${headers.map((h, c) => cell(i + 2, c, row[h], 2)).join('')}</row>`;
  });
  const widths = headers.map(h => {
    let w = String(h).length;
    rows.forEach(r => { const l = String(r[h] == null ? '' : r[h]).split('\n').reduce((a, b) => Math.max(a, b.length), 0); if (l > w) w = l; });
    return Math.max(12, Math.min(60, w + 3));
  });
  const cols = `<cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join('')}</cols>`;
  const sheet = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>${cols}<sheetData>${sheetRows}</sheetData></worksheet>`;
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF2563EB"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  return zipStore([
    { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>' },
    { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
    { name: 'xl/workbook.xml', data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="${SHEET_NAME}" sheetId="1" r:id="rId1"/></sheets></workbook>` },
    { name: 'xl/_rels/workbook.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
    { name: 'xl/styles.xml', data: styles },
    { name: 'xl/worksheets/sheet1.xml', data: sheet }
  ]);
}

// Reads the first sheet. Understands our own files and files re-saved by Excel / LibreOffice (shared strings).
function readXlsx(buf) {
  const files = zipRead(buf);
  const sheetName = Object.keys(files).filter(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).sort()[0];
  if (!sheetName) throw new Error('No worksheet found');
  const shared = [];
  if (files['xl/sharedStrings.xml']) {
    (files['xl/sharedStrings.xml'].toString('utf8').match(/<si\b[\s\S]*?<\/si>/g) || []).forEach(si => {
      shared.push(xmlUnesc((si.match(/<t\b[^>]*>[\s\S]*?<\/t>/g) || []).map(t => t.replace(/<[^>]+>/g, '')).join('')));
    });
  }
  const table = [];
  (files[sheetName].toString('utf8').match(/<row\b[^>]*>[\s\S]*?<\/row>/g) || []).forEach(rowXml => {
    const row = [];
    const re = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let m;
    while ((m = re.exec(rowXml))) {
      const ref = /\br="([A-Z]+\d+)"/.exec(m[1]); if (!ref) continue;
      const t = (/\bt="(\w+)"/.exec(m[1]) || [])[1];
      const body = m[2] || '';
      let val = '';
      if (t === 'inlineStr') val = xmlUnesc((body.match(/<t\b[^>]*>[\s\S]*?<\/t>/g) || []).map(x => x.replace(/<[^>]+>/g, '')).join(''));
      else { const v = /<v>([\s\S]*?)<\/v>/.exec(body); if (v) val = t === 's' ? (shared[+v[1]] || '') : xmlUnesc(v[1]); }
      row[colIndex(ref[1])] = val;
    }
    table.push(row);
  });
  const headers = (table[0] || []).map(h => (h == null ? '' : String(h))).filter(h => h !== '');
  const colHeaders = table[0] || [];
  const rows = table.slice(1).filter(r => r.some(v => v !== undefined && v !== '')).map(r => {
    const o = {}; colHeaders.forEach((h, i) => { if (h) o[h] = r[i] == null ? '' : r[i]; }); return o;
  });
  return { headers, rows };
}

function emptyWorkbook() { return buildXlsx(FIXED_HEADERS, []); }

/* ============================== site settings ==============================
 * Local server/settings.json is written by the ZIP export (reset code On/Off).
 */
const SETTINGS_FILE = path.join(__dirname, 'settings.json');
function readSettings() { try { return JSON.parse(fs.readFileSync(SETTINGS_FILE, 'utf8')); } catch (e) { return {}; } }

/* Site settings > Upload and size limits (settings.json: uploadMaxRequestMB, uploadRules).
 *   req    biggest JSON request the server reads (form submissions, login, profile ...) - bigger ones are answered with 413
 *   map    every allowed file type (extension) -> its biggest size in bytes, e.g. { pdf: 10485760, png: 5242880 }
 * Uploaded files (form "File Upload" field) are streamed to form-data/files/ and are NOT counted against the request size; each uses its own size above.
 * Old sites without these settings get the defaults: 1 MB request, pictures (jpg, png, gif, webp, bmp, avif, svg) up to 5 MB. */
const PHOTO_EXTS = ['jpg', 'jpeg', 'png', 'gif', 'webp', 'bmp', 'avif'];   // what the profile picture accepts (the browser turns it into a small 320 x 320 picture)
function upCfg() {
  const S = readSettings(), map = {};
  if (S.uploadRules && typeof S.uploadRules === 'object') Object.keys(S.uploadRules).forEach(e => { const k = String(e).toLowerCase().replace(/^[.*]+/, ''), n = parseFloat(S.uploadRules[e]); if (/^[a-z0-9]{1,10}$/.test(k) && n > 0 && n <= 5000) map[k] = Math.round(n * 1048576); });
  else ['jpg', 'jpeg', 'png', 'gif', 'webp', 'bmp', 'avif', 'svg'].forEach(k => { map[k] = 5 * 1048576; });
  const r = parseFloat(S.uploadMaxRequestMB);
  return { req: Math.round((r >= 0.1 && r <= 50 ? r : 1) * 1048576), map };
}
const limitOf = (U, ext) => U.map[ext] || (ext === 'jpg' ? U.map.jpeg : ext === 'jpeg' ? U.map.jpg : 0) || 0;
const fmtSize = n => n >= 1048576 ? (Math.round(n / 1048576 * 10) / 10) + ' MB' : Math.round(n / 1024) + ' KB';

/* Form spam protection (Site settings > Form spam protection), checked again here because the browser can be bypassed:
 *   honeypot        'on' (default): the page sends the hidden field as `hp`; it must be there and empty
 *   rateLimit       submissions per minute per visitor (IP address), 0 = no limit
 *   captchaProvider 'recaptcha' | 'turnstile' + captchaSecret: the token the page sends is verified with Google / Cloudflare
 * The visitor is told apart by IP address. Behind a reverse proxy start the server with TRUST_PROXY=1 to use X-Forwarded-For.
 */
function guardCfg(S) {
  S = S || {};
  const n = parseInt(S.rateLimit, 10);
  const prov = S.captchaProvider === 'off' ? '' : S.captchaProvider === 'turnstile' ? 'turnstile' : 'recaptcha';   // default = Google reCAPTCHA
  return { hp: S.honeypot !== 'off', rate: n >= 0 ? Math.min(600, n) : 5, provider: prov, secret: prov ? String(S.captchaSecret || '').trim() : '' };
}
const CAPTCHA_URL = { recaptcha: 'https://www.google.com/recaptcha/api/siteverify', turnstile: 'https://challenges.cloudflare.com/turnstile/v0/siteverify' };
function verifyCaptcha(provider, secret, token, ip) {
  return new Promise((resolve, reject) => {
    const body = new URLSearchParams({ secret, response: token });
    if (ip) body.set('remoteip', ip);
    const req = require('https').request(CAPTCHA_URL[provider], { method: 'POST', timeout: 8000, headers: { 'Content-Type': 'application/x-www-form-urlencoded' } }, res => {
      let out = ''; res.on('data', c => { out += c; if (out.length > 20000) req.destroy(); });
      res.on('end', () => { try { resolve(JSON.parse(out).success === true); } catch (e) { reject(e); } });
    });
    req.on('timeout', () => req.destroy(new Error('timeout')));
    req.on('error', reject);
    req.end(body.toString());
  });
}
const rateHits = new Map();   // visitor -> submission times (ms) of the last minute
function rateLimited(who, max) {
  if (!max) return false;
  const now = Date.now(), hits = (rateHits.get(who) || []).filter(t => now - t < 60000);
  if (hits.length >= max) { rateHits.set(who, hits); return true; }
  hits.push(now); rateHits.set(who, hits);
  return false;
}
setInterval(() => { const now = Date.now(); rateHits.forEach((h, k) => { if (!h.some(t => now - t < 60000)) rateHits.delete(k); }); }, 60000).unref();

/* Database type (Site settings): 'excel' (default) | 'text' | 'sql' | 'online'.
 *   text   -> forms + login in .txt files (one JSON record per line)
 *   sql    -> forms are inserted into MySQL (needs the mysql2 package, see Local server/package.json); PostgreSQL (pg), SQL Server (mssql) and SQLite (one file, no server) are saved into the database
 *   online -> forms go straight from the browser to the online database, this server only does login (if the site has it)
 */
function storageMode(S) {
  S = S || readSettings();
  if (S.dbType === 'text') return 'text';
  if (S.dbType === 'sql' && S.dialect === 'mysql') return 'mysql';
  if (S.dbType === 'sql' && S.dialect === 'postgres') return 'postgres';
  if (S.dbType === 'sql' && S.dialect === 'mssql') return 'mssql';
  if (S.dbType === 'sql' && S.dialect === 'sqlite') return 'sqlite';
  if (S.dbType === 'online' || S.dbType === 'none') return 'none';
  return 'excel';
}

/* ============================== submissions ============================== */
function pad(n) { return String(n).padStart(2, '0'); }
function stamp(ms) { const d = ms ? new Date(ms) : new Date(); return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`; }

function appendSubmission(file, sub) {
  let headers = FIXED_HEADERS.slice(), rows = [];
  if (fs.existsSync(file)) {
    const cur = readXlsx(fs.readFileSync(file)); // throws on a damaged file – we never overwrite what we can't read
    rows = cur.rows;
    headers = cur.headers.length ? cur.headers : headers;
    FIXED_HEADERS.forEach(h => { if (!headers.includes(h)) headers.push(h); });
  }
  const row = { Date: stamp(), Page: sub.page || '', Form: sub.form || '' };
  Object.keys(sub.data || {}).forEach(k => {
    let key = String(k).slice(0, 100) || 'Field';
    if (FIXED_HEADERS.includes(key)) key += ' (field)';
    if (!headers.includes(key)) headers.push(key);
    row[key] = String(sub.data[k] == null ? '' : sub.data[k]);
  });
  rows.push(row);
  const tmp = file + '.tmp';
  fs.writeFileSync(tmp, buildXlsx(headers, rows));
  try { fs.renameSync(tmp, file); }
  catch (e) { try { fs.unlinkSync(tmp); } catch (_) {} throw e; }
}

function appendTextSubmission(file, sub) {
  const row = { Date: stamp(), Page: sub.page || '', Form: sub.form || '' };
  Object.keys(sub.data || {}).forEach(k => {
    let key = String(k).slice(0, 100) || 'Field';
    if (FIXED_HEADERS.includes(key)) key += ' (field)';
    row[key] = String(sub.data[k] == null ? '' : sub.data[k]);
  });
  fs.appendFileSync(file, JSON.stringify(row) + '\n');
}

/* ============================== MySQL (Site settings > Database type > SQL database > MySQL) ============================== */
function readEnvFile(file) {
  const o = {};
  try { fs.readFileSync(file, 'utf8').split(/\r?\n/).forEach(l => { const m = /^\s*([A-Z_]+)\s*=\s*(.*?)\s*$/.exec(l); if (m && !l.trim().startsWith('#')) o[m[1]] = /^(["']).*\1$/.test(m[2]) ? m[2].slice(1, -1) : m[2]; }); } catch (e) { /* no file */ }
  return o;
}
function createMysql(formDir) {
  let pool = null, map = null;
  const q = n => '`' + String(n).replace(/`/g, '') + '`';
  function open() {
    if (pool) return pool;
    let mysql; try { mysql = require('mysql2/promise'); } catch (e) { throw new Error('The mysql2 package is missing. Open a terminal in the Local server folder and run:  npm install'); }
    const env = readEnvFile(path.join(formDir, 'db.env'));
    if (!env.DB_NAME) throw new Error('Local server/db.env is missing or has no DB_NAME.');
    pool = mysql.createPool({ host: env.DB_HOST || 'localhost', port: parseInt(env.DB_PORT, 10) || 3306, user: env.DB_USER || 'root', password: env.DB_PASSWORD || '', database: env.DB_NAME, waitForConnections: true, connectionLimit: 5 });
    return pool;
  }
  function tables() { if (!map) { try { map = JSON.parse(fs.readFileSync(path.join(formDir, 'db-map.json'), 'utf8')); } catch (e) { map = []; } } return map; }
  async function save(sub) {
    const db = open(), t = tables().find(x => x.form === sub.form), data = sub.data || {};
    if (!t) { await db.query('INSERT INTO `form_other` (form_name, page_name, data_json) VALUES (?,?,?)', [String(sub.form || '').slice(0, 255), String(sub.page || '').slice(0, 255), JSON.stringify(data)]); return; }
    const cols = ['page_name'], vals = [String(sub.page || '').slice(0, 255)], extra = {};
    Object.keys(data).forEach(k => { const c = t.columns[k]; if (c) { cols.push(c); vals.push(String(data[k] == null ? '' : data[k])); } else extra[k] = data[k]; });
    if (Object.keys(extra).length) { cols.push('extra_json'); vals.push(JSON.stringify(extra)); }
    await db.query('INSERT INTO ' + q(t.table) + ' (' + cols.map(q).join(',') + ') VALUES (' + cols.map(() => '?').join(',') + ')', vals);
  }
  return { save, open };
}

/* ============================== PostgreSQL (Site settings > Database type > SQL database > PostgreSQL) ==============================
 * Same interface as createMysql (open() -> { query, getConnection }) so forms and login use identical code.
 * The few MySQL-style statements the server uses are translated to PostgreSQL here (` -> ", ? -> $1, ON DUPLICATE KEY ...).
 * Needs the "pg" package (Local server/package.json). Connection settings: Local server/db.env
 */
function createPg(formDir) {
  let pool = null, map = null;
  const q = n => '"' + String(n).replace(/"/g, '') + '"';
  const tr = sql => { let i = 0; return sql.replace(/`/g, '"').replace(/NOT IN \(\?\)/g, '<> ALL(?)')
    .replace(/ON DUPLICATE KEY UPDATE/, 'ON CONFLICT (email) DO UPDATE SET').replace(/VALUES\((\w+)\)/g, 'EXCLUDED.$1').replace(/\?/g, () => '$' + (++i)); };
  // Readable error text. Node can give an EMPTY message for a refused connection (AggregateError), so we build one from the error code.
  const nice = e => {
    const sub = e && e.errors && e.errors[0], code = (e && e.code) || (sub && sub.code) || '';
    const env = readEnvFile(path.join(formDir, 'db.env')), where = (env.DB_HOST || 'localhost') + ':' + (env.DB_PORT || 5432);
    let m = (e && e.message) || (sub && sub.message) || '';
    if (code === 'ECONNREFUSED' || (!m && !code)) m = 'Cannot connect to PostgreSQL at ' + where + ' – is PostgreSQL running, and are DB_HOST / DB_PORT in Local server/db.env correct?';
    else if (code === 'ENOTFOUND') m = 'PostgreSQL host not found (' + where + '). Check DB_HOST in Local server/db.env.';
    else if (code === '28P01' || code === '28000') m = 'Wrong user / password for PostgreSQL. Check DB_USER and DB_PASSWORD in Local server/db.env.';
    else if (code === '3D000') m = 'The database "' + (env.DB_NAME || '') + '" does not exist. Create it first:  createdb ' + (env.DB_NAME || '<name>') + '  then run database/schema.sql';
    else if (code === '42P01') m = 'A table is missing (' + m + '). Run database/schema.sql in your PostgreSQL database first.';
    else if (!m) m = 'PostgreSQL error ' + code;
    return m;
  };
  const fail = e => { const m = nice(e); e.message = m; e.sqlMessage = m; return e; };
  const wrap = c => ({
    async query(sql, params) {
      try { const r = await c.query(tr(sql), params || []); return [r.command === 'SELECT' ? r.rows : { affectedRows: r.rowCount }]; }
      catch (e) { throw fail(e); }
    },
    beginTransaction: () => c.query('BEGIN'), commit: () => c.query('COMMIT'), rollback: () => c.query('ROLLBACK'), release: () => c.release()
  });
  function open() {
    if (pool) return pool;
    let pg; try { pg = require('pg'); } catch (e) { throw new Error('The pg package is missing. Open a terminal in the Local server folder and run:  npm install'); }
    const env = readEnvFile(path.join(formDir, 'db.env'));
    if (!env.DB_NAME) throw new Error('Local server/db.env is missing or has no DB_NAME.');
    const raw = new pg.Pool({ host: env.DB_HOST || 'localhost', port: parseInt(env.DB_PORT, 10) || 5432, user: env.DB_USER || 'postgres', password: env.DB_PASSWORD || '', database: env.DB_NAME, max: 5 });
    raw.on('error', e => console.error('  PostgreSQL: ' + nice(e)));
    pool = Object.assign(wrap(raw), { getConnection: async () => { try { return wrap(await raw.connect()); } catch (e) { throw fail(e); } } });
    return pool;
  }
  function tables() { if (!map) { try { map = JSON.parse(fs.readFileSync(path.join(formDir, 'db-map.json'), 'utf8')); } catch (e) { map = []; } } return map; }
  async function save(sub) {
    const db = open(), t = tables().find(x => x.form === sub.form), data = sub.data || {};
    if (!t) { await db.query('INSERT INTO "form_other" (form_name, page_name, data_json) VALUES (?,?,?)', [String(sub.form || '').slice(0, 255), String(sub.page || '').slice(0, 255), JSON.stringify(data)]); return; }
    const cols = ['page_name'], vals = [String(sub.page || '').slice(0, 255)], extra = {};
    Object.keys(data).forEach(k => { const c = t.columns[k]; if (c) { cols.push(c); vals.push(String(data[k] == null ? '' : data[k])); } else extra[k] = data[k]; });
    if (Object.keys(extra).length) { cols.push('extra_json'); vals.push(JSON.stringify(extra)); }
    await db.query('INSERT INTO ' + q(t.table) + ' (' + cols.map(q).join(',') + ') VALUES (' + cols.map(() => '?').join(',') + ')', vals);
  }
  return { save, open };
}

/* ============================== SQL Server (Site settings > Database type > SQL database > Microsoft SQL Server) ==============================
 * Same interface as createMysql / createPg (open() -> { query, getConnection }). Needs the "mssql" package (Local server/package.json).
 * Connection settings: Local server/db.env  (DB_HOST may be  localhost\SQLEXPRESS  for a named instance; TCP/IP must be enabled in SQL Server).
 */
function createMssql(formDir) {
  let ready = null, map = null, sql = null;
  const q = n => '[' + String(n).replace(/[\[\]]/g, '') + ']';
  const envOf = () => readEnvFile(path.join(formDir, 'db.env'));
  // MySQL-style statement -> T-SQL:  ` -> [ ],  ? -> @p1.. (arrays in NOT IN (?) are expanded),  ON DUPLICATE KEY UPDATE -> MERGE,  LIMIT n -> TOP n
  function tr(text, params) {
    params = params || []; const out = []; let i = 0;
    text = text.replace(/`([^`]*)`/g, '[$1]');
    text = text.replace(/NOT IN \(\?\)|\?/g, m => {
      const v = params[i++];
      if (m !== '?' && Array.isArray(v)) return 'NOT IN (' + v.map(x => { out.push(x); return '@p' + out.length; }).join(',') + ')';
      out.push(v); return '@p' + out.length;
    });
    const mg = /^\s*INSERT INTO (\[?\w+\]?) \(([^)]*)\) VALUES \(([^)]*)\) ON DUPLICATE KEY UPDATE ([\s\S]*)$/.exec(text);
    if (mg) {
      const cols = mg[2].split(',').map(x => x.trim()), vals = mg[3].split(',').map(x => x.trim());
      const upd = mg[4].split(',').map(x => x.trim().split('=')[0].trim());
      text = 'MERGE ' + mg[1] + ' AS t USING (SELECT ' + cols.map((c, k) => vals[k] + ' AS ' + c).join(', ') + ') AS s ON t.[email] = s.[email] ' +
        'WHEN MATCHED THEN UPDATE SET ' + upd.map(c => 't.' + c + ' = s.' + c).join(', ') + ' ' +
        'WHEN NOT MATCHED THEN INSERT (' + cols.join(', ') + ') VALUES (' + cols.map(c => 's.' + c).join(', ') + ');';
    }
    const lim = / LIMIT (\d+)\s*$/.exec(text);
    if (lim) text = text.slice(0, lim.index).replace(/^(\s*SELECT)/i, '$1 TOP ' + lim[1]);
    return { text, params: out };
  }
  const nice = e => {
    const env = envOf(), where = (env.DB_HOST || 'localhost') + (env.DB_PORT ? ':' + env.DB_PORT : '');
    const code = (e && e.code) || '', no = e && (e.number || (e.originalError && e.originalError.number));
    let m = (e && e.message) || '';
    if (/^(ESOCKET|ECONNREFUSED|ETIMEOUT|ECONNCLOSED|ENOTFOUND|EINSTLOOKUP)$/.test(code) && !/^(ELOGIN)$/.test(code)) m = 'Cannot connect to SQL Server at ' + where + ' – is SQL Server running, is TCP/IP enabled (SQL Server Configuration Manager), and are DB_HOST / DB_PORT in Local server/db.env correct?  (' + m + ')';
    else if (code === 'ELOGIN' || no === 18456) m = 'SQL Server login failed. Check DB_USER and DB_PASSWORD in Local server/db.env, and that "SQL Server and Windows Authentication mode" is enabled. (' + m + ')';
    else if (no === 4060) m = 'The database "' + (env.DB_NAME || '') + '" does not exist (or this user cannot open it). Run database/schema.sql first.';
    else if (no === 208) m = 'A table is missing (' + m + '). Run database/schema.sql in your SQL Server database first.';
    else if (!m) m = 'SQL Server error ' + (code || no || '');
    return m;
  };
  const fail = e => { const m = nice(e); e.message = m; e.sqlMessage = m; return e; };
  function connect() {
    if (ready) return ready;
    try { sql = require('mssql'); } catch (e) { return (ready = Promise.reject(new Error('The mssql package is missing. Open a terminal in the Local server folder and run:  npm install'))); }
    const env = envOf();
    if (!env.DB_NAME) return (ready = Promise.reject(new Error('Local server/db.env is missing or has no DB_NAME.')));
    const host = String(env.DB_HOST || 'localhost'), inst = host.split('\\');
    const cfg = { server: inst[0], user: env.DB_USER || 'sa', password: env.DB_PASSWORD || '', database: env.DB_NAME, connectionTimeout: 8000,
      options: { encrypt: false, trustServerCertificate: true }, pool: { max: 5 } };
    if (inst[1]) cfg.options.instanceName = inst[1]; else cfg.port = parseInt(env.DB_PORT, 10) || 1433;
    const pool = new sql.ConnectionPool(cfg);
    pool.on('error', e => console.error('  SQL Server: ' + nice(e)));
    ready = pool.connect().catch(e => { ready = null; throw fail(e); });
    return ready;
  }
  async function run(makeReq, text, params) {
    const t = tr(text, params);
    try {
      const req = await makeReq(); t.params.forEach((v, k) => req.input('p' + (k + 1), v == null ? null : v));
      const r = await req.query(t.text);
      return [/^\s*SELECT/i.test(t.text) ? (r.recordset || []) : { affectedRows: (r.rowsAffected || [0]).reduce((a, b) => a + b, 0) }];
    } catch (e) { throw e.sqlMessage ? e : fail(e); }
  }
  const pool = {
    query: (text, params) => run(async () => (await connect()).request(), text, params),
    async getConnection() {
      const p = await connect(); let tx = null;
      return {
        beginTransaction: async () => { tx = new sql.Transaction(p); await tx.begin(); },
        commit: async () => { await tx.commit(); tx = null; },
        rollback: async () => { if (tx) { await tx.rollback(); tx = null; } },
        release() {},
        query: (text, params) => run(async () => (tx ? new sql.Request(tx) : p.request()), text, params)
      };
    }
  };
  function open() { return pool; }
  function tables() { if (!map) { try { map = JSON.parse(fs.readFileSync(path.join(formDir, 'db-map.json'), 'utf8')); } catch (e) { map = []; } } return map; }
  async function save(sub) {
    const t = tables().find(x => x.form === sub.form), data = sub.data || {};
    if (!t) { await pool.query('INSERT INTO `form_other` (form_name, page_name, data_json) VALUES (?,?,?)', [String(sub.form || '').slice(0, 255), String(sub.page || '').slice(0, 255), JSON.stringify(data)]); return; }
    const cols = ['page_name'], vals = [String(sub.page || '').slice(0, 255)], extra = {};
    Object.keys(data).forEach(k => { const c = t.columns[k]; if (c) { cols.push(c); vals.push(String(data[k] == null ? '' : data[k])); } else extra[k] = data[k]; });
    if (Object.keys(extra).length) { cols.push('extra_json'); vals.push(JSON.stringify(extra)); }
    await pool.query('INSERT INTO ' + q(t.table) + ' (' + cols.map(q).join(',') + ') VALUES (' + cols.map(() => '?').join(',') + ')', vals);
  }
  return { save, open, tr };
}

/* ============================== SQLite (Site settings > Database type > SQL database > SQLite) ==============================
 * No database server, port or password: everything is kept in ONE file, database/website.db, created automatically from
 * database/schema.sql on the first start. Uses Node's built-in "node:sqlite" (Node 22.5+) or, on older Node, the better-sqlite3 package.
 * Same interface as createMysql / createPg / createMssql.
 */
function createSqlite(formDir) {
  let db = null, map = null;
  const q = n => '"' + String(n).replace(/"/g, '') + '"';
  const dbFile = path.join(formDir, '..', 'database', 'website.db');
  const schemaFile = path.join(formDir, '..', 'database', 'schema.sql');
  // MySQL-style statement -> SQLite:  ` -> ",  arrays in NOT IN (?) are expanded,  ON DUPLICATE KEY UPDATE -> ON CONFLICT(email) DO UPDATE
  function tr(text, params) {
    params = params || []; const out = []; let i = 0;
    text = text.replace(/`/g, '"').replace(/ON DUPLICATE KEY UPDATE/, 'ON CONFLICT(email) DO UPDATE SET').replace(/VALUES\((\w+)\)/g, 'excluded.$1');
    text = text.replace(/NOT IN \(\?\)|\?/g, m => {
      const v = params[i++];
      if (m !== '?' && Array.isArray(v)) { v.forEach(x => out.push(x)); return 'NOT IN (' + v.map(() => '?').join(',') + ')'; }
      out.push(v); return '?';
    });
    return { text, params: out.map(v => (v === undefined ? null : v)) };
  }
  function open() {
    if (db) return pool;
    let raw;
    fs.mkdirSync(path.dirname(dbFile), { recursive: true });
    try { const { DatabaseSync } = require('node:sqlite'); raw = new DatabaseSync(dbFile); }
    catch (e1) {
      try { const Better = require('better-sqlite3'); raw = new Better(dbFile); }
      catch (e2) { throw new Error('SQLite is not available. Install Node.js 22.5 or newer (https://nodejs.org), or open a terminal in the Local server folder and run:  npm install'); }
    }
    db = raw;
    try { if (fs.existsSync(schemaFile)) db.exec(fs.readFileSync(schemaFile, 'utf8')); } catch (e) { throw new Error('Could not create the tables from database/schema.sql: ' + e.message); }
    return pool;
  }
  const run = (text, params) => {
    const t = tr(text, params);
    try {
      const st = db.prepare(t.text);
      if (/^\s*SELECT/i.test(t.text)) return [st.all(...t.params)];
      const r = st.run(...t.params); return [{ affectedRows: Number(r.changes || 0) }];
    } catch (e) { e.sqlMessage = e.message; throw e; }
  };
  const pool = {
    async query(text, params) { open(); return run(text, params); },
    async getConnection() {
      open();
      return { async beginTransaction() { db.exec('BEGIN'); }, async commit() { db.exec('COMMIT'); }, async rollback() { try { db.exec('ROLLBACK'); } catch (e) { /* none open */ } }, release() {}, async query(text, params) { return run(text, params); } };
    }
  };
  function tables() { if (!map) { try { map = JSON.parse(fs.readFileSync(path.join(formDir, 'db-map.json'), 'utf8')); } catch (e) { map = []; } } return map; }
  async function save(sub) {
    open();
    const t = tables().find(x => x.form === sub.form), data = sub.data || {};
    if (!t) { run('INSERT INTO `form_other` (form_name, page_name, data_json) VALUES (?,?,?)', [String(sub.form || '').slice(0, 255), String(sub.page || '').slice(0, 255), JSON.stringify(data)]); return; }
    const cols = ['page_name'], vals = [String(sub.page || '').slice(0, 255)], extra = {};
    Object.keys(data).forEach(k => { const c = t.columns[k]; if (c) { cols.push(c); vals.push(String(data[k] == null ? '' : data[k])); } else extra[k] = data[k]; });
    if (Object.keys(extra).length) { cols.push('extra_json'); vals.push(JSON.stringify(extra)); }
    run('INSERT INTO ' + q(t.table) + ' (' + cols.map(q).join(',') + ') VALUES (' + cols.map(() => '?').join(',') + ')', vals);
  }
  return { save, open, tr };
}

/* ============================== e-mail (reset codes) – no dependencies, plain SMTP ==============================
 * Settings come from Local server/mail.env (or the same names as environment variables):
 *   SMTP_HOST, SMTP_PORT (587 = STARTTLS, 465 = SSL), SMTP_USER, SMTP_PASSWORD, MAIL_FROM  (SMTP_SECURE=true forces SSL)
 * With Gmail use smtp.gmail.com, port 587 and an "App password" (Google account > Security > 2-Step Verification > App passwords).
 */
// Quoted-printable body (a plain-text mail sent as base64 is a known spam signal) + dot-stuffing for SMTP DATA
const qpEncode = t => String(t).replace(/\r?\n/g, '\r\n').split('\r\n').map(line => {
  const toks = []; for (const x of Buffer.from(line, 'utf8')) toks.push(((x >= 33 && x <= 126 && x !== 61) || x === 32 || x === 9) ? String.fromCharCode(x) : '=' + x.toString(16).toUpperCase().padStart(2, '0'));
  if (toks.length && (toks[toks.length - 1] === ' ' || toks[toks.length - 1] === '\t')) { const l = toks.pop(); toks.push('=' + l.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0')); }   // no trailing blank
  let out = '', cur = ''; toks.forEach(k => { if (cur.length + k.length > 75) { out += cur + '=\r\n'; cur = ''; } cur += k; });
  return out + cur;
}).join('\r\n').replace(/^\./gm, '..');
// Spam filters dislike emoji, "!!!", links and SHOUTING in the sender name / subject, so site titles are cleaned before they are used there.
const calm = s => { s = String(s == null ? '' : s).replace(/[\u{1F000}-\u{1FFFF}\u{2600}-\u{27BF}\u{FE0F}]/gu, '').replace(/https?:\/\/\S+|www\.\S+/gi, '').replace(/[!$\u20AC\u00A3]+/g, '').replace(/\s+/g, ' ').trim(); if (s.length > 3 && s === s.toUpperCase() && /[A-Z]/.test(s)) s = s.toLowerCase().replace(/(^|\s)\S/g, m => m.toUpperCase()); return s; };
// Names typed by visitors go into the e-mail greeting: a name like "WIN FREE $$$ http://..." would make a good mail look like spam, so it is cleaned (no links, emoji, shouting, line breaks).
const hi = n => { n = calm(String(n == null ? '' : n).replace(/[\r\n<>]+/g, ' ').replace(/[^\S ]+/g, ' ')).slice(0, 40).trim(); return n ? ' ' + n : ''; };
// "Site name" <address>  (a bare address as sender looks more like spam; the name is encoded when it has special letters)
const withName = (from, name) => {
  from = String(from || '').replace(/[\r\n]+/g, ' ').trim(); name = calm(String(name || '').replace(/[\r\n"<>]+/g, ' ')).slice(0, 60);
  if (/</.test(from) || !name) return from;
  return (/^[\x20-\x7E]+$/.test(name) ? '"' + name + '"' : '=?UTF-8?B?' + Buffer.from(name, 'utf8').toString('base64') + '?=') + ' <' + from + '>';
};

// ---- Anti-spam message layout: text + HTML (multipart/alternative), a plain readable Subject, no links, no attachments ----
// A bare one-part "code only" mail is what spam filters distrust most. The HTML part is made from the same text: the code gets a big box.
const escHtml = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const SERIF = "Georgia,'Times New Roman',serif", SANS = 'Arial,Helvetica,sans-serif', INK = '#2b2a27', ACCENT = '#4f46e5';
// Branded layout (same look as Web Maker's own mails): header with the site name, soft panel, serif heading, big code box, info card. Tables + inline CSS only, no images, no links.
function htmlFromText(text, brand, opts) {
  opts = opts || {};
  const name = escHtml(brand || 'Web Maker'), initial = escHtml((String(brand || 'W').replace(/[^A-Za-z0-9]/, '').charAt(0) || 'W').toUpperCase());
  const norm = s => String(s || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const lines = String(text).replace(/\r/g, '').split('\n'), out = [], rows = [];
  let seenBody = false;
  const para = (s, extra) => '<p style="margin:0 0 14px;font:16px/1.6 ' + SERIF + ';color:' + INK + (extra || '') + '">' + s + '</p>';
  lines.forEach(l => {
    if (!l.trim()) return;
    if (/^\s{4,}\S{4,24}\s*$/.test(l)) { seenBody = true; out.push('<p style="margin:22px 0;text-align:center"><span style="display:inline-block;padding:14px 28px;font:700 30px/1.2 Consolas,Menlo,monospace;letter-spacing:7px;background:#faf9f6;border:1px solid #ddd8cc;border-radius:12px;color:#0f172a">' + escHtml(l.trim()) + '</span></p>'); return; }
    const kv = /^\s{4,}([A-Za-z][A-Za-z \-]{0,24}):\s+(.+?)\s*$/.exec(l);   // "    Name:   Sam"  ->  a row of the info card
    if (kv) { seenBody = true; rows.push([kv[1], kv[2]]); return; }
    if (opts.heading && seenBody && norm(l) === norm(opts.heading)) return;   // the heading already says it
    if (/^\s*Hello\b[^.]{0,80},\s*$/.test(l) || /^\s*-\s+\S/.test(l)) { seenBody = true; out.push(para(escHtml(l.replace(/^\s*-\s+/, '')), /^\s*-/.test(l) ? ';color:#6b6a64;font-size:14px' : '')); return; }
    seenBody = true;
    out.push(para(escHtml(l).replace(/((?:code|Code|CODE)[^:]{0,20}:\s*)(\S{4,24})\s*$/, '$1<b style="font-size:18px;letter-spacing:2px">$2</b>')));
  });
  const heading = opts.heading ? '<h1 style="margin:0 0 18px;font:400 30px/1.25 ' + SERIF + ';color:' + INK + '">' + escHtml(opts.heading) + '</h1>' : '';
  const cardRows = (opts.card && opts.card.length ? opts.card : []).concat(rows);
  const card = cardRows.length ? '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:20px 0;background:#faf9f6;border:1px solid #e7e3d9;border-radius:16px"><tr><td style="padding:16px 22px">' +
    cardRows.map((r, i) => '<table role="presentation" width="100%" cellpadding="0" cellspacing="0"' + (i ? ' style="border-top:1px solid #e7e3d9"' : '') + '><tr><td style="padding:10px 0;font:13px/1.4 ' + SANS + ';color:#6b6a64">' + escHtml(r[0]) + '</td><td align="right" style="padding:10px 0;font:600 15px/1.4 ' + SERIF + ';color:' + INK + '">' + escHtml(r[1]) + '</td></tr></table>').join('') + '</td></tr></table>' : '';
  const cta = (opts.cta && opts.cta.url) ? '<table role="presentation" cellpadding="0" cellspacing="0" style="margin:24px 0 8px"><tr><td style="background:' + ACCENT + ';border-radius:10px"><a href="' + escHtml(opts.cta.url) + '" style="display:inline-block;padding:13px 26px;font:600 15px/1 ' + SANS + ';color:#ffffff;text-decoration:none">' + escHtml(opts.cta.label || 'Open') + '</a></td></tr></table>' : '';
  const note = opts.note || ('This is an automatic message about your account at ' + (brand || 'Web Maker') + '. Please do not share codes from it with anyone.');
  return '<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>' + name + '</title></head>' +
    '<body style="margin:0;padding:0;background:#ffffff"><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#ffffff"><tr><td align="center" style="padding:0 12px">' +
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="max-width:600px;background:#f0ede6"><tr><td style="padding:34px 32px 28px">' +
    '<table role="presentation" cellpadding="0" cellspacing="0" style="margin:0 0 34px"><tr><td style="width:34px;height:34px;background:' + ACCENT + ';border-radius:9px;text-align:center;font:700 19px/34px ' + SANS + ';color:#ffffff">' + initial + '</td><td style="padding-left:11px;font:600 27px/1 ' + SERIF + ';color:' + INK + '">' + name + '</td></tr></table>' +
    heading + out.join('') + card + cta +
    '<p style="margin:26px 0 0;padding-top:16px;border-top:1px solid #e0dcd0;font:12px/1.5 ' + SANS + ';color:#77756d">' + escHtml(note) + '</p>' +
    '</td></tr></table></td></tr></table></body></html>';
}
// heading from the subject: "Welcome to My Site" stays, "Profile changed successfully - My Site" loses the site name after " - "
const headingFrom = s => String(s || '').replace(/[\r\n]+/g, ' ').split(/\s+-\s+/)[0].replace(/[\u{1F000}-\u{1FFFF}\u{2600}-\u{27BF}\u{FE0F}]/gu, '').trim().slice(0, 120);
const subjectHeader = s => { s = String(s == null ? '' : s).replace(/[\r\n]+/g, ' ').replace(/[\u{1F000}-\u{1FFFF}\u{2600}-\u{27BF}\u{FE0F}]/gu, '').replace(/https?:\/\/\S+|www\.\S+/gi, '').replace(/!+/g, '').replace(/\s+/g, ' ').trim().slice(0, 150); return /^[\x20-\x7E]+$/.test(s) ? 'Subject: ' + s : 'Subject: =?UTF-8?B?' + Buffer.from(s, 'utf8').toString('base64') + '?='; };
function mimeParts(text, brand, to, opts) {
  const bd = '=_wm_' + require('crypto').randomBytes(10).toString('hex');
  // a mail that is only "Hello + a number" is what Gmail distrusts most: the plain part ends with who sent it and why (the HTML part has its own footer)
  const plain = String(text).replace(/\s+$/, '') + (to ? '\r\n\r\n-- \r\nSent automatically by ' + (calm(brand) || 'the website') + ' to ' + String(to).replace(/^.*</, '').replace(/>.*$/, '').trim() + ' because this address was used on the site. Please do not reply to this message.\r\n' : '\r\n');

  return ['Content-Type: multipart/alternative; boundary="' + bd + '"', '',
    '--' + bd, 'Content-Type: text/plain; charset=utf-8', 'Content-Transfer-Encoding: quoted-printable', '', qpEncode(plain),
    '--' + bd, 'Content-Type: text/html; charset=utf-8', 'Content-Transfer-Encoding: quoted-printable', '', qpEncode(htmlFromText(text, brand, opts)),
    '--' + bd + '--'];
}

// EHLO: say who we really are. A home PC that says "EHLO gmail.com" looks forged to spam filters; the address literal [1.2.3.4] is the correct form (RFC 5321) when there is no host name.
// Own-domain sender (info@mysite.com) with no SPF / DMARC record = Spam. Gmail / Outlook / Yahoo accounts are already authenticated by the provider.
// Runs once per sender domain, never blocks or breaks sending; it only prints advice in the server window.
const _dnsDone = new Set();
async function dnsAdvice(c) {
  try {
    const dom = (/<([^>]+)>/.exec(c.from) ? /<([^>]+)>/.exec(c.from)[1] : String(c.from)).split('@')[1];
    if (!dom || _dnsDone.has(dom.toLowerCase())) return; _dnsDone.add(dom.toLowerCase());
    if (/(^|\.)(smtp\.gmail|gmail|googlemail|outlook|office365|hotmail|live|yahoo)\.com$/i.test(c.host) && /(gmail|googlemail|outlook|hotmail|live|yahoo)\.com$/i.test(dom)) return;
    const dns = require('dns').promises, lim = p => Promise.race([p, new Promise((_, r) => setTimeout(() => r(new Error('dns timeout')), 4000))]);
    const txt = async n => { try { return (await lim(dns.resolveTxt(n))).map(a => a.join('')); } catch (e) { return []; } };
    const spf = (await txt(dom)).filter(t => /^v=spf1/i.test(t)), dmarc = (await txt('_dmarc.' + dom)).filter(t => /^v=DMARC1/i.test(t));
    const bad = [];
    if (!spf.length) bad.push('no SPF record for ' + dom + '  (add a TXT record:  v=spf1 include:<your mail host> ~all)');
    if (!dmarc.length) bad.push('no DMARC record for _dmarc.' + dom + '  (add a TXT record:  v=DMARC1; p=none; rua=mailto:' + c.from.replace(/^.*</, '').replace(/>.*$/, '') + ')');
    if (bad.length) console.warn('  !! SPAM WARNING - e-mails sent as @' + dom + ' will land in Spam: ' + bad.join(' | ') + '.  Also turn on DKIM for the domain at your mail host.');
  } catch (e) { /* advice only */ }
}
const ehloOf = (s, over) => { over = String(over || '').trim(); if (/^[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+$/.test(over)) return over; const a = String((s && s.localAddress) || '').replace(/^::ffff:/, ''); return /^\d+\.\d+\.\d+\.\d+$/.test(a) ? '[' + a + ']' : /:/.test(a) ? '[IPv6:' + a + ']' : 'localhost'; };
function createMailer(formDir) {
  const HOSTS = { 'gmail.com': 'smtp.gmail.com', 'googlemail.com': 'smtp.gmail.com', 'outlook.com': 'smtp-mail.outlook.com', 'hotmail.com': 'smtp-mail.outlook.com', 'live.com': 'smtp-mail.outlook.com', 'yahoo.com': 'smtp.mail.yahoo.com' };
  const envFiles = [path.join(formDir, 'mail.env'), path.join(formDir, '..', 'mail.env')];   // Local server/mail.env (also accepted: next to the website)
  const addrOf0 = v => { const m = /<([^>]+)>/.exec(v); return String(m ? m[1] : v).replace(/[\r\n]+/g, ' ').trim(); };
  const cfg = () => {
    const f = Object.assign({}, readEnvFile(envFiles[1]), readEnvFile(envFiles[0]));
    const g = k => String(process.env[k] || f[k] || '').trim();
    const port = parseInt(g('SMTP_PORT'), 10) || 587;
    const user = g('SMTP_USER'), dom = (user.split('@')[1] || '').toLowerCase();
    const host = g('SMTP_HOST') || HOSTS[dom] || '';   // empty host: guessed from the e-mail address (gmail, outlook, yahoo)
    const pass = /^smtp\.gmail\.com$/i.test(host) ? g('SMTP_PASSWORD').replace(/\s+/g, '') : g('SMTP_PASSWORD');   // Gmail App password: spaces are only display grouping, removed at login (the file keeps what you typed)
    let from = g('MAIL_FROM'); if (!/@/.test(from)) from = user;   // a MAIL_FROM without @ is ignored
    // Gmail / Outlook / Yahoo only deliver (and trust) mail whose sender is the logged-in account: another sender address goes to Spam, so the account address is used
    if (user && /(gmail\.com|outlook\.com|office365\.com|hotmail\.com|live\.com|yahoo\.com)$/i.test(host) && addrOf0(from).toLowerCase() !== user.toLowerCase()) { const nm = /^(.*?)\s*<[^>]+>\s*$/.exec(from); from = (nm && nm[1] ? nm[1] + ' ' : '') + '<' + user + '>'; }
    return { host, port, user, pass, from, ehlo: g('SMTP_EHLO'), secure: /^(1|true|yes|ssl)$/i.test(g('SMTP_SECURE')) || port === 465 };
  };
  const configured = () => { const c = cfg(); return !!(c.host && /@/.test(c.from)); };
  const missing = () => { const c = cfg(), m = []; if (!c.host) m.push('SMTP_HOST'); if (!/@/.test(c.from)) m.push('SMTP_USER (an e-mail address) or MAIL_FROM'); return m; };
  const oneLine = v => String(v == null ? '' : v).replace(/[\r\n]+/g, ' ').trim();
  const addrOf = v => { const m = /<([^>]+)>/.exec(v); return oneLine(m ? m[1] : v); };
  const b64 = v => Buffer.from(v, 'utf8').toString('base64');

  async function sendOnce(m) {
    const { to, subject, text } = m;
    const c = cfg();
    if (!c.host || !/@/.test(c.from)) throw new Error('Mail is not set up (Local server/mail.env)');
    dnsAdvice(c).catch(() => {});
    const net = require('net'), tls = require('tls');
    let sock, buf = '', pending = null, sockErr = null;
    const queue = [];
    const onData = d => {
      buf += d.toString('utf8'); let m;
      while ((m = /^(?:\d{3}-[^\n]*\n)*\d{3}(?: [^\n]*)?\n/.exec(buf))) {      // one complete (maybe multi-line) reply
        buf = buf.slice(m[0].length);
        const r = { code: parseInt(m[0].slice(0, 3), 10), text: m[0] };
        if (pending) { const p = pending; pending = null; p(r); } else queue.push(r);
      }
    };
    const onErr = e => { sockErr = e; if (pending) { const p = pending; pending = null; p({ code: 0, text: e.message }); } };
    const attach = s => { s.on('data', onData); s.on('error', onErr); s.on('close', () => onErr(new Error('Connection closed'))); };
    const read = () => queue.length ? Promise.resolve(queue.shift()) : sockErr ? Promise.resolve({ code: 0, text: sockErr.message }) : new Promise(r => { pending = r; });
    const expect = async (ok, label) => { const r = await read(); if (!ok.includes(r.code)) throw new Error((label || 'SMTP') + ': ' + oneLine(r.text).slice(0, 200)); return r; };
    const cmd = (line, ok, label) => { sock.write(line + '\r\n'); return expect(ok, label); };
    const timer = setTimeout(() => { try { sock.destroy(new Error('SMTP timeout')); } catch (e) {} }, 40000);
    try {
      sock = await new Promise((resolve, reject) => {
        const s = c.secure ? tls.connect({ host: c.host, port: c.port, servername: c.host }, () => resolve(s)) : net.connect({ host: c.host, port: c.port }, () => resolve(s));
        s.once('error', reject);
      });
      sock.removeAllListeners('error'); attach(sock);
      await expect([220], 'SMTP connect');
      const ehloName = ehloOf(sock, c.ehlo);   // the real address of this computer (see ehloOf)
      let ehlo = await cmd('EHLO ' + ehloName, [250], 'EHLO');
      if (!c.secure && /STARTTLS/i.test(ehlo.text)) {
        await cmd('STARTTLS', [220], 'STARTTLS');
        const raw = sock; raw.removeAllListeners('data'); raw.removeAllListeners('error'); raw.removeAllListeners('close');
        sock = tls.connect({ socket: raw, servername: c.host }); buf = ''; attach(sock);
        await new Promise((res, rej) => { sock.once('secureConnect', res); sock.once('error', rej); });
        ehlo = await cmd('EHLO ' + ehloName, [250], 'EHLO');
      }
      if (c.user) {
        if (/AUTH[^\n]*PLAIN/i.test(ehlo.text)) await cmd('AUTH PLAIN ' + b64('\0' + c.user + '\0' + c.pass), [235], 'Login to the mail server failed');
        else { await cmd('AUTH LOGIN', [334], 'AUTH'); await cmd(b64(c.user), [334], 'AUTH'); await cmd(b64(c.pass), [235], 'Login to the mail server failed'); }
      }
      await cmd('MAIL FROM:<' + addrOf(c.from) + '>', [250], 'MAIL FROM');
      await cmd('RCPT TO:<' + addrOf(to) + '>', [250, 251], 'RCPT TO');
      await cmd('DATA', [354], 'DATA');
        const fromHdr = withName(c.from, readSettings().title || 'Website');
      const msg = ['From: ' + oneLine(fromHdr), 'Reply-To: ' + addrOf(c.from), 'To: ' + oneLine(to), subjectHeader(subject), 'Date: ' + new Date().toUTCString(),
        'Message-ID: <' + require('crypto').randomBytes(12).toString('hex') + '@' + (addrOf(c.from).split('@')[1] || 'localhost') + '>',
        'MIME-Version: 1.0', ...mimeParts(text, readSettings().title || 'Website', to, { heading: m.heading === undefined ? headingFrom(subject) : m.heading, card: m.card, note: m.note }), '.'].join('\r\n');
      const done = await cmd(msg, [250], 'Message rejected');
      try { sock.write('QUIT\r\n'); } catch (e) {}
      return oneLine(done.text).slice(0, 160);
    } finally { clearTimeout(timer); try { if (sock) { sock.end(); const t = setTimeout(() => { try { sock.destroy(); } catch (e) {} }, 1000); t.unref(); } } catch (e) {} }
  }
  // Temporary problems (timeout, dropped connection, DNS hiccup, 4xx "try again later") are retried up to 3 times; wrong login / rejected address is not.
  const TEMP = /(timeout|ECONN|ETIMEDOUT|EAI_AGAIN|ENOTFOUND|EPIPE|ENETUNREACH|EHOSTUNREACH|closed|reset|socket|: 4\d\d[ -])/i;
  async function send(m) {
    let last;
    for (let i = 1; i <= 3; i++) {
      try {
        const t0 = Date.now(), r = await sendOnce(m);
        console.log('  mail to ' + m.to + ' accepted by the mail server after ' + (Date.now() - t0) + ' ms (try ' + i + '): ' + r + '   <- if it never arrives: check Spam, and that MAIL_FROM matches SMTP_USER');
        return r;
      } catch (e) {
        last = e;
        if (!TEMP.test(String(e && e.message)) || i === 3) break;
        console.error('  mail to ' + m.to + ' failed (try ' + i + '/3): ' + e.message + ' - trying again');
        await new Promise(r => setTimeout(r, 1500 * i));
      }
    }
    throw last;
  }
  return { send, configured, missing, host: () => cfg().host, file: () => path.resolve(envFiles[0]), describe: () => { const c = cfg(); return { host: c.host, port: c.port, secure: c.secure, user: c.user, from: c.from, passSet: !!c.pass }; } };
}

/* ============================== login / register (saved in Excel files – no database) ==============================
 * auth-data/users.xlsx           one user per row. Passwords are stored salted + hashed, never as plain text.
 * auth-data/admin-code.xlsx      secret code needed on the "Admin register" page (edit it in Excel any time).
 * auth-data/reset-requests.xlsx  pending "forgotten password" codes (the admin sees them in the Admin panel).
 * (Sites made with an older version used users.txt / admin-code.txt / reset-requests.txt: they are imported automatically.)
 * Close the Excel file before using the site: Excel locks an open file and the server cannot save into it.
 * Sessions live in memory: restarting the server logs everybody out.
 */
const AUTH_DIR = 'auth-data';

function createAuth(root, my) {   // my = createMysql(...) when Database type = SQL (MySQL): users live in the database, no Excel / text files
  const crypto = require('crypto');
  const dir = path.join(root, AUTH_DIR);
  const MY = my || null;
  const TXT = storageMode() === 'text';             // Site settings > Database type = Text files
  const ext = TXT ? '.txt' : '.xlsx';
  const usersFile = path.join(dir, 'users' + ext);
  const codeFile = path.join(dir, 'admin-code' + ext);
  const resetFile = path.join(dir, 'reset-requests' + ext);
  const resetCodeOff = () => readSettings().resetCode === 'off'; // Local server/settings.json is written by the ZIP export
  const mailer = createMailer(__dirname);
  // ---- Account e-mails: welcome (first register), "Successfully reset password", "Profile changed successfully" ----
  // Site settings > Account e-mails On/Off (settings.json notifyMail) + the mail account in Local server/mail.env. Never blocks or breaks the request: a failed e-mail is only logged.
  const notifyOn = () => readSettings().notifyMail !== 'off' && mailer.configured();
  const siteTitle = () => String(readSettings().title || 'the website');
  const sendNote = (u, subject, lines, what) => {
    if (!u || !u.email || !notifyOn()) return;
    const text = 'Hello' + hi(u.name) + ',\r\n\r\n' + lines.join('\r\n\r\n') + '\r\n\r\n- ' + siteTitle() + '\r\n';
    mailer.send({ to: u.email, subject: subject, text: text })
      .then(() => console.log(stamp() + '  ' + what + ' e-mail sent to ' + u.email))
      .catch(e => console.error(stamp() + '  !! Could not e-mail "' + what + '" to ' + u.email + ': ' + e.message + '  (check Local server/mail.env)'));
  };
  const mailWelcome = u => {
    autoNote('welcome', u); if (u.role !== 'admin') autoNote('newUser', u);
    const info = String(readSettings().siteInfo || '').replace(/https?:\/\/\S+|www\.\S+/gi, '').replace(/\s+/g, ' ').trim().slice(0, 300);   // no links in the first mail a new address receives
    sendNote(u, 'Welcome to ' + siteTitle(), ['Welcome to ' + siteTitle() + '! Your ' + (u.role === 'admin' ? 'administrator ' : '') + 'account has been created successfully.'].concat(info ? ['About ' + siteTitle() + ': ' + info] : []).concat(['You can log in any time with this e-mail address (' + u.email + ') and the password you chose.']), 'welcome');
  };
  const mailPasswordDone = u => { autoNote('password', u); return sendNote(u, 'Successfully reset password - ' + siteTitle(), ['Successfully reset password.', 'The password of your ' + siteTitle() + ' account was changed on ' + stamp() + '.', 'If you did not do this, please contact the site administrator at once.'], 'password changed'); };
  const mailProfileDone = u => { autoNote('profile', u); return sendNote(u, 'Profile changed successfully - ' + siteTitle(), ['Profile changed successfully.', 'Your profile details on ' + siteTitle() + ' were updated on ' + stamp() + '.', 'If you did not do this, please contact the site administrator at once.'], 'profile changed'); };
  // ---- Admin protection (Site settings > 🛡 Admin protection) ----
  // adminCode 'on': EVERY admin login needs a fresh 6-digit code e-mailed to that admin. Needs Local server/mail.env; without it the admin login is
  //   refused (it never lets the admin in without the code).
  const adminCodeWanted = () => readSettings().adminCode === 'on';
  // adminAlert 'on': when a NEW admin account appears (Admin register page, Admin panel, role changed to admin, admins-seed.json) the other admins get an e-mail.
  const adminAlertOn = () => readSettings().adminAlert === 'on' && mailer.configured();
  const alertNewAdmin = async (nu, how, toList) => {
    if (!nu || !adminAlertOn()) return;
    try {
      const to = (toList || (await readLines(usersFile)).filter(x => x.role === 'admin').map(x => x.email)).filter(a => a && a !== nu.email);
      const text = 'Hello,\r\n\r\nA new ADMINISTRATOR was added to ' + siteTitle() + '.\r\n\r\n    Name:   ' + hi(nu.name).trim() + '\r\n    E-mail: ' + nu.email + '\r\n    How:    ' + how + '\r\n    When:   ' + stamp() + '\r\n\r\nIf you do not know this person, log in to the Admin panel now, remove the account and change your password.\r\n\r\n- ' + siteTitle() + '\r\n';
      to.forEach(addr => mailer.send({ to: addr, subject: 'New admin added - ' + siteTitle(), text })
        .then(() => console.log(stamp() + '  new-admin alert e-mailed to ' + addr))
        .catch(e => console.error(stamp() + '  !! Could not e-mail the new-admin alert to ' + addr + ': ' + e.message + '  (check Local server/mail.env)')));
    } catch (e) { console.error(stamp() + '  !! New-admin alert failed: ' + e.message); }
  };
  const resetEmailOn = () => readSettings().resetEmail !== 'off' && mailer.configured();   // Site settings: send the reset code by e-mail (needs Local server/mail.env)
  const regCodeWanted = () => { const v = readSettings().regCode; return v === 'on' || (v !== 'off' && mailer.configured()); };   // 'on' = always (refuse if no mail), 'off' = never, anything else/'auto' = on as soon as mail.env is filled in
  // (the old default quietly wrote 'off' when SMTP was not typed in Site settings, so sites using Local server/mail.env never e-mailed a register code)
  //   // Register page selector = "e-mail a secret code". If it is On the account is NEVER created without the code
  const regCodeOn = () => regCodeWanted() && mailer.configured();   // (needs Local server/mail.env)
  // Login page selector: after LOGIN_DAYS days away a 6-digit code is e-mailed and must be typed on the login page (settings.json loginCode / loginCodeDays).
  const loginCodeWanted = () => readSettings().loginCode === 'on';
  const loginDays = () => { const n = parseInt(readSettings().loginCodeDays, 10); return n >= 1 && n <= 365 ? n : 3; };
  const lastLoginFile = path.join(dir, 'last-login.json');   // { "email": time of the last login in ms } - same for Excel, text and MySQL storage
  const readLast = () => { try { return JSON.parse(fs.readFileSync(lastLoginFile, 'utf8')) || {}; } catch (e) { return {}; } };
  const setLast = email => { const m = readLast(); m[email] = Date.now(); try { fs.mkdirSync(dir, { recursive: true }); fs.writeFileSync(lastLoginFile, JSON.stringify(m)); } catch (e) { console.error('Could not save last-login.json: ' + e.message); } };
  const setLastAt = (email, ms) => { const m = readLast(); if (ms) m[email] = ms; else delete m[email]; try { fs.mkdirSync(dir, { recursive: true }); fs.writeFileSync(lastLoginFile, JSON.stringify(m)); } catch (e) { console.error('Could not save last-login.json: ' + e.message); } };
  // Login page > 🔒 account lock (settings.json: lockOn, lockTries, lockMins): after lockTries wrong passwords for the same e-mail the
  // account is locked for lockMins minutes - even the right password is refused until the time is over. Saved in login-locks.json so
  // a server restart does not unlock anybody. Tracked per e-mail address (also for unknown ones) so nobody can learn which accounts exist.
  const lockOn = () => readSettings().lockOn === 'on';
  const lockTries = () => { const n = parseInt(readSettings().lockTries, 10); return n >= 2 && n <= 50 ? n : 5; };
  const lockMins = () => { const n = parseInt(readSettings().lockMins, 10); return n >= 1 && n <= 10080 ? n : 60; };
  // Register / Forgot password pages: how long an e-mailed code works (minutes, Site settings) and the live countdown under the code box (On / Off)
  const codeMins = (v, d) => { const n = parseInt(v, 10); return n >= 1 && n <= 1440 ? n : d; };
  const regMins = () => codeMins(readSettings().regCodeMins, 15);
  const resetMins = () => codeMins(readSettings().resetCodeMins, 30);
  const regTimerOn = () => readSettings().regTimer !== 'off';
  const resetTimerOn = () => readSettings().resetTimer !== 'off';
  const minText = n => n < 60 ? n + (n === 1 ? ' minute' : ' minutes') : n % 60 === 0 ? (n / 60) + (n === 60 ? ' hour' : ' hours') : n + ' minutes';
  const lockTimerOn = () => readSettings().lockTimer !== 'off';   // live countdown under the login form (settings.json lockTimer On / Off)
  const locksFile = path.join(dir, 'login-locks.json');   // { "email": { "n": wrong tries so far, "until": unlock time in ms } }
  const readLocks = () => { try { return JSON.parse(fs.readFileSync(locksFile, 'utf8')) || {}; } catch (e) { return {}; } };
  const writeLocks = m => { try { fs.mkdirSync(dir, { recursive: true }); fs.writeFileSync(locksFile, JSON.stringify(m)); } catch (e) { console.error('Could not save login-locks.json: ' + e.message); } };
  const lockLeft = email => { const l = readLocks()[email]; return l && l.until > Date.now() ? l.until - Date.now() : 0; };   // ms still locked (0 = not locked)
  const lockClear = email => { const m = readLocks(); if (m[email]) { delete m[email]; writeLocks(m); } };
  // one more wrong password: returns the lock time in ms when this try locked the account, otherwise 0
  const lockWrong = email => {
    const m = readLocks(), now = Date.now(); let l = m[email];
    if (!l || (l.until && l.until <= now)) l = { n: 0, until: 0 };   // first try, or the old lock is over
    l.n++;
    let ms = 0;
    if (l.n >= lockTries()) { ms = lockMins() * 60000; l = { n: 0, until: now + ms }; console.log(stamp() + '  account LOCKED for ' + lockMins() + ' minute(s) after too many wrong passwords: ' + email); }
    m[email] = l;
    // forget old entries so the file stays small
    Object.keys(m).forEach(k => { if (m[k].until && m[k].until <= now && k !== email) delete m[k]; });
    writeLocks(m); return ms;
  };
  const lockText = ms => { const m = Math.max(1, Math.ceil(ms / 60000)), h = Math.floor(m / 60), r = m % 60; return h ? h + ' hour' + (h > 1 ? 's' : '') + (r ? ' ' + r + ' minute' + (r > 1 ? 's' : '') : '') : m + ' minute' + (m > 1 ? 's' : ''); };
  // a date typed by the admin: 2026-03-05 | 2026-03-05 14:30 | 2026-03-05T14:30[:59]  ->  local time in ms (NaN when it is not a real date)
  const parseWhen = v => {
    const m = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/.exec(String(v || '').trim());
    if (!m) return NaN;
    const d = new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0), +(m[6] || 0));
    return d.getFullYear() === +m[1] && d.getMonth() === +m[2] - 1 && d.getDate() === +m[3] && +(m[4] || 0) < 24 && +(m[5] || 0) < 60 && +(m[6] || 0) < 60 ? d.getTime() : NaN;
  };
  // ---- Profile photos: auth-data/avatars/<sha1 of the e-mail>.jpg|png|webp  (plain files: the same for Excel, text and MySQL storage) ----
  const avatarDir = path.join(dir, 'avatars');
  const avatarBase = email => crypto.createHash('sha1').update(String(email)).digest('hex');
  const AV_EXT = { jpg: 'image/jpeg', png: 'image/png', webp: 'image/webp' };
  const findAvatar = email => { for (const ext of Object.keys(AV_EXT)) { const f = path.join(avatarDir, avatarBase(email) + '.' + ext); try { const st = fs.statSync(f); return { file: f, type: AV_EXT[ext], v: Math.round(st.mtimeMs) }; } catch (e) { /* none */ } } return null; };
  const dropAvatar = email => { Object.keys(AV_EXT).forEach(ext => { try { fs.unlinkSync(path.join(avatarDir, avatarBase(email) + '.' + ext)); } catch (e) { /* none */ } }); };
  const meOut = u => { const a = findAvatar(u.email), l = readLast()[u.email]; return Object.assign({ ok: true }, pub(u), { lastLogin: l ? stamp(l) : '', avatar: a ? '/auth/avatar?v=' + a.v : '' }); };
  const pendingLogin = new Map();   // email -> { code, expires, tries, sent } : login codes waiting to be entered (kept in memory)
  // Profile page selector: changing the password in the profile needs a 6-digit secret code e-mailed to the user (settings.json profileCode). Needs Local server/mail.env.
  const profileCodeWanted = () => readSettings().profileCode === 'on';
  const pendingPw = new Map();   // email -> { code, expires, tries, sent } : profile password codes waiting to be entered (kept in memory)
  const pendingReg = new Map();   // email -> { code, expires, tries, sent } : registration codes waiting to be entered (kept in memory)
  const lastMail = new Map();   // email -> time of the last reset e-mail (one every 60 seconds per address)
  const sessions = new Map();   // token -> { email, exp }
  const fails = new Map();      // key -> { n, until }
  const SESSION_MS = 24 * 3600 * 1000;

  // Excel columns of each file: [property, column title]
  const COLS = {
    users: [['name', 'Name'], ['email', 'Email'], ['role', 'Role'], ['created', 'Created'], ['hash', 'Password hash'], ['salt', 'Salt']],
    resets: [['email', 'Email'], ['code', 'Reset code'], ['created', 'Requested'], ['expires', 'Expires'], ['tries', 'Wrong tries']]
  };
  const kindOf = f => (f === usersFile ? 'users' : 'resets');
  const toRow = (kind, o) => {
    const r = {};
    COLS[kind].forEach(([k, h]) => { r[h] = k === 'expires' ? stamp(o[k]) : o[k] == null ? '' : String(o[k]); });
    return r;
  };
  const fromRow = (kind, r) => {
    const o = {};
    COLS[kind].forEach(([k, h]) => {
      const v = r[h] == null ? '' : String(r[h]).trim();
      o[k] = k === 'tries' ? parseInt(v, 10) || 0 : k === 'expires' ? new Date(v.replace(' ', 'T')).getTime() || 0 : v;
    });
    return o;
  };
  // A missing file = no rows. A file we cannot read (damaged) throws, so we never overwrite data we could not read.
  const readLines = async f => {
    if (MY) return myRead(kindOf(f));
    if (TXT) { // one JSON record per line
      let txt; try { txt = fs.readFileSync(f, 'utf8'); } catch (e) { if (e.code === 'ENOENT') return []; throw e; }
      return txt.split(/\r?\n/).filter(l => l.trim()).map(l => { try { return JSON.parse(l); } catch (e) { throw new Error('Damaged line in ' + path.basename(f)); } }).filter(o => o && o.email);
    }
    let buf; try { buf = fs.readFileSync(f); } catch (e) { if (e.code === 'ENOENT') return []; throw e; }
    const kind = kindOf(f);
    return readXlsx(buf).rows.map(r => fromRow(kind, r)).filter(o => o.email);
  };
  const writeLines = async (f, arr) => {
    if (MY) return myWrite(kindOf(f), arr);
    const kind = kindOf(f), tmp = f + '.tmp';
    if (TXT) fs.writeFileSync(tmp, arr.map(o => JSON.stringify(o)).join('\n') + (arr.length ? '\n' : ''));
    else fs.writeFileSync(tmp, buildXlsx(COLS[kind].map(c => c[1]), arr.map(o => toRow(kind, o))));
    try { fs.renameSync(tmp, f); } catch (e) { try { fs.unlinkSync(tmp); } catch (_) {} throw e; }
  };
  const readCode = async () => { try { if (MY) { const [r] = await MY.open().query('SELECT code FROM admin_codes ORDER BY id LIMIT 1'); return r[0] ? String(r[0].code).trim() : ''; } if (TXT) return fs.readFileSync(codeFile, 'utf8').trim(); const r = readXlsx(fs.readFileSync(codeFile)).rows[0]; return r ? String(r['Admin code'] || '').trim() : ''; } catch (e) { return ''; } };
  // ---- MySQL storage (same data as the files: users, reset requests) ----
  const fromDate = d => (d ? new Date(d).getTime() : 0);
  async function myRead(kind) {
    const db = MY.open();
    if (kind === 'users') {
      const [r] = await db.query('SELECT name, email, role, password_hash, salt, created_at FROM users ORDER BY id');
      return r.map(x => ({ name: x.name || '', email: x.email, role: x.role, hash: x.password_hash, salt: x.salt, created: stamp(fromDate(x.created_at)) }));
    }
    const [r] = await db.query('SELECT email, code, created_at, expires_at, wrong_tries FROM reset_requests ORDER BY id');
    return r.map(x => ({ email: x.email, code: x.code, created: stamp(fromDate(x.created_at)), expires: fromDate(x.expires_at), tries: x.wrong_tries || 0 }));
  }
  async function myWrite(kind, arr) {
    const conn = await MY.open().getConnection();
    try {
      await conn.beginTransaction();
      if (kind === 'users') {
        const keep = arr.map(o => o.email);
        if (keep.length) await conn.query('DELETE FROM users WHERE email NOT IN (?)', [keep]); else await conn.query('DELETE FROM users');
        for (const o of arr) await conn.query('INSERT INTO users (name, email, role, password_hash, salt, created_at) VALUES (?,?,?,?,?,?) ON DUPLICATE KEY UPDATE name=VALUES(name), role=VALUES(role), password_hash=VALUES(password_hash), salt=VALUES(salt), created_at=VALUES(created_at)', [o.name, o.email, o.role, o.hash, o.salt, o.created || stamp()]);
      } else {
        await conn.query('DELETE FROM reset_requests');
        for (const o of arr) await conn.query('INSERT INTO reset_requests (email, code, created_at, expires_at, wrong_tries) VALUES (?,?,?,?,?)', [o.email, o.code, o.created || stamp(), stamp(o.expires), o.tries || 0]);
      }
      await conn.commit();
    } catch (e) { try { await conn.rollback(); } catch (_) {} throw e; } finally { conn.release(); }
  }
  const lockMsg = e => (e && /^(EBUSY|EPERM|EACCES)$/.test(e.code) ? 'A data file in auth-data is open in another program. Close it and try again.' : (e && e.sqlMessage ? 'Database error: ' + e.sqlMessage : 'Server error: ' + (e && e.message)));
  // files saved by older versions (text, one JSON per line)
  const readOld = name => { try { return fs.readFileSync(path.join(dir, name), 'utf8').split(/\r?\n/).filter(Boolean).map(l => { try { return JSON.parse(l); } catch (e) { return null; } }).filter(Boolean); } catch (e) { return []; } };
  const hashPw = (pw, salt) => crypto.scryptSync(String(pw), salt, 32).toString('hex');
  const same = (a, b) => { a = Buffer.from(String(a)); b = Buffer.from(String(b)); return a.length === b.length && crypto.timingSafeEqual(a, b); };
  const pub = u => ({ name: u.name, email: u.email, role: u.role, created: u.created });
  const adminCount = users => users.filter(u => u.role === 'admin').length;

  // ---- Notifications sent by admins (stored in auth-data/notifications.json, works with Excel, text and MySQL storage) ----
  const notifFile = path.join(dir, 'notifications.json');
  const readNotifs = () => { try { const a = JSON.parse(fs.readFileSync(notifFile, 'utf8')); return Array.isArray(a) ? a : []; } catch (e) { if (e.code === 'ENOENT') return []; throw e; } };
  const writeNotifs = list => { fs.mkdirSync(dir, { recursive: true }); const tmp = notifFile + '.tmp'; fs.writeFileSync(tmp, JSON.stringify(list.slice(-500))); try { fs.renameSync(tmp, notifFile); } catch (e) { try { fs.unlinkSync(tmp); } catch (_) {} throw e; } };
  // Who gets a notification (n.to): 'all' | 'admins' | 'users' | one e-mail | an array of e-mails (selected users)
  const forUser = (n, me) => { const t = n.to; if (t === 'all') return true; if (t === 'admins') return me.role === 'admin'; if (t === 'users') return me.role !== 'admin'; return Array.isArray(t) ? t.indexOf(me.email) >= 0 : t === me.email; };
  // "Task" = what the notification is for (the selector in the Admin notifications form). Automatic ones use their event name as task.
  const NOTIF_TASKS = [['general', '\u{1F4E2}', 'General announcement'], ['update', '\u2728', 'New feature / update'], ['maintenance', '\u{1F6E0}\uFE0F', 'Maintenance'], ['offer', '\u{1F381}', 'Offer / promotion'], ['event', '\u{1F4C5}', 'Event'], ['reminder', '\u23F0', 'Reminder'], ['security', '\u{1F6E1}\uFE0F', 'Security alert'], ['other', '\u{1F514}', 'Other (type your own)']];
  const taskOk = t => NOTIF_TASKS.some(x => x[0] === t);
  const notifOut = (n, me) => ({ id: n.id, title: n.title, message: n.message, created: n.created, from: n.by || 'Admin', task: n.task || 'general', taskLabel: n.taskLabel || '', auto: !!n.auto, read: (n.readBy || []).indexOf(me.email) >= 0 });

  // ---- Predefined (automatic) notifications: the same for every kind of website. The admin can switch each one On/Off and edit its text
  // in the Admin notifications page (saved in auth-data/notification-settings.json); Site settings > Automatic notifications is the master switch. ----
  const AUTO_EVENTS = {
    welcome:  { label: 'Welcome (first registration)',          to: 'the new user',    title: 'Welcome to {site}!',            message: 'Hi {name}, your account has been created successfully. Thank you for joining {site} - we are glad to have you here.' },
    password: { label: 'Password changed',                      to: 'that user',       title: 'Password changed',              message: 'The password of your account was changed. If this was not you, please contact the site administrator at once.' },
    profile:  { label: 'Profile updated',                       to: 'that user',       title: 'Profile updated',               message: 'Your profile details were updated successfully.' },
    role:     { label: 'Role changed (made admin / normal user)', to: 'that user',     title: 'Your role changed',             message: 'Your account role on {site} is now: {role}.' },
    newUser:  { label: 'New user registered',                   to: 'all admins',      title: 'New user registered',           message: '{name} ({email}) has just created an account on {site}.' }
  };
  const autoFile = path.join(dir, 'notification-settings.json');
  const readAuto = () => { try { const o = JSON.parse(fs.readFileSync(autoFile, 'utf8')); return o && typeof o === 'object' ? o : {}; } catch (e) { return {}; } };
  const autoCfg = ev => { const d = AUTO_EVENTS[ev], c = readAuto()[ev] || {}; return { on: c.on !== false, title: c.title || d.title, message: c.message || d.message }; };
  // 🔔 Notifications On / Off for the whole website (Site settings > Notification bell, switchable by an admin on the Admin notifications page).
  // Off: no bell on any page, nothing is sent and no automatic notification is created.
  const bellOn = () => { const c = readAuto(); return c.enabled === undefined ? readSettings().notifBell !== 'off' : c.enabled !== false; };
  const autoMaster = () => readSettings().autoNotif !== 'off';   // Site settings > Automatic notifications (On by default)
  const fillVars = (t, v) => String(t).replace(/\{(name|email|site|role)\}/g, (m, k) => v[k] == null ? '' : v[k]);
  // Never blocks or breaks the real action: a problem is only logged.
  const autoNote = (ev, u, extra) => {
    try {
      if (!AUTO_EVENTS[ev] || !u || !u.email || !autoMaster() || !bellOn()) return;
      const c = autoCfg(ev); if (!c.on) return;
      const v = Object.assign({ name: u.name || u.email, email: u.email, site: siteTitle(), role: u.role === 'admin' ? 'administrator' : 'user' }, extra || {});
      const list = readNotifs();
      list.push({ id: crypto.randomBytes(6).toString('hex'), title: fillVars(c.title, v).slice(0, 100), message: fillVars(c.message, v).slice(0, 1000), to: ev === 'newUser' ? 'admins' : u.email, task: ev, auto: true, by: 'System', created: stamp(), recipients: ev === 'newUser' ? 0 : 1, readBy: [] });
      writeNotifs(list);
    } catch (e) { console.error(stamp() + '  !! Automatic notification "' + ev + '" failed: ' + e.message); }
  };

  async function initFiles() {
    if (MY) {
      const db = MY.open();
      if (!(await readCode())) await db.query('INSERT INTO admin_codes (code) VALUES (?)', [crypto.randomBytes(4).toString('hex').toUpperCase()]);
      return (await readCode());
    }
    fs.mkdirSync(dir, { recursive: true });
    if (TXT) {
      if (!fs.existsSync(usersFile)) await writeLines(usersFile, []);
      if (!fs.existsSync(resetFile)) await writeLines(resetFile, []);
      if (!fs.existsSync(codeFile)) fs.writeFileSync(codeFile, crypto.randomBytes(4).toString('hex').toUpperCase() + '\n');
      return (await readCode());
    }
    if (!fs.existsSync(usersFile)) await writeLines(usersFile, readOld('users.txt'));
    if (!fs.existsSync(resetFile)) await writeLines(resetFile, readOld('reset-requests.txt'));
    if (!fs.existsSync(codeFile)) {
      let c = ''; try { c = fs.readFileSync(path.join(dir, 'admin-code.txt'), 'utf8').trim(); } catch (e) {}
      if (!c) c = crypto.randomBytes(4).toString('hex').toUpperCase();
      fs.writeFileSync(codeFile, buildXlsx(['Admin code'], [{ 'Admin code': c }]));
    }
    return (await readCode());
  }

  const json = (res, code, obj, cookie) => {
    const h = { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' };
    if (cookie) h['Set-Cookie'] = cookie;
    res.writeHead(code, h); res.end(JSON.stringify(obj));
  };
  const fail = (res, code, msg) => json(res, code, { error: msg });

  function tokenOf(req) { const m = /(?:^|;\s*)wm_session=([a-f0-9]+)/.exec(req.headers.cookie || ''); return m ? m[1] : null; }
  async function sessionUser(req) {
    const t = tokenOf(req); if (!t) return null;
    const s = sessions.get(t);
    if (!s || s.exp < Date.now()) { sessions.delete(t); return null; }
    return (await readLines(usersFile)).find(u => u.email === s.email) || null;
  }
  function openSession(u) {
    const t = crypto.randomBytes(24).toString('hex');
    sessions.set(t, { email: u.email, exp: Date.now() + SESSION_MS });
    return 'wm_session=' + t + '; HttpOnly; Path=/; SameSite=Lax; Max-Age=' + (SESSION_MS / 1000);
  }
  function dropSessionsOf(email) { sessions.forEach((s, t) => { if (s.email === email) sessions.delete(t); }); }

  // too many wrong tries -> wait one minute
  function blocked(key) { const f = fails.get(key); return f && f.until > Date.now(); }
  function bad(key) { const f = fails.get(key) || { n: 0, until: 0 }; f.n++; if (f.n >= 5) { f.n = 0; f.until = Date.now() + 60000; } fails.set(key, f); }
  function good(key) { fails.delete(key); }

  const cleanEmail = e => String(e || '').trim().toLowerCase();
  const validEmail = e => e.length <= 120 && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e);
  // Register page > Password rules (settings.json: pwMinLen '0' = no limit (default), pwNumber, pwCapital, pwSymbol = 'on' | 'off')
  // floor = true (admin register, forgot password, profile, admin panel): when no minimum length is set the 8-character minimum stays
  function pwRulesProblem(pw, floor) {
    const s = readSettings(), n = parseInt(s.pwMinLen, 10), min = n >= 1 && n <= 64 ? n : (floor ? 8 : 0);
    if (!pw) return 'Please type a password.';
    if (min && pw.length < min) return 'Password must be at least ' + min + ' characters.';
    if (s.pwNumber === 'on' && !/\p{N}/u.test(pw)) return 'Password must contain at least one number.';
    if (s.pwCapital === 'on' && !/\p{Lu}/u.test(pw)) return 'Password must contain at least one capital letter.';
    if (s.pwSymbol === 'on' && !/[^\p{L}\p{N}\s]/u.test(pw)) return 'Password must contain at least one symbol (for example ! @ # $ %).';
    return '';
  }
  // rules = true: the public Register page (uses the Site settings password rules); false: admin accounts keep the 8-character minimum
  function checkNew(b, rules) {
    const name = String(b.name || '').trim(), email = cleanEmail(b.email), pw = String(b.password || '');
    if (!name || name.length > 80) return 'Please enter your name.';
    if (!validEmail(email)) return 'Please enter a valid email address.';
    const pe = pwRulesProblem(pw, !rules); if (pe) return pe;   // the Site settings password rules apply to every account the server creates (register, admin register, admin panel)
    if (pw.length > 200) return 'Password is too long.';
    return '';
  }
  async function createUser(b, role) {
    const users = (await readLines(usersFile));
    const email = cleanEmail(b.email);
    if (users.some(u => u.email === email)) return { error: 'This email is already registered.' };
    const salt = crypto.randomBytes(16).toString('hex');
    const u = { name: String(b.name).trim(), email, role, salt, hash: hashPw(b.password, salt), created: stamp() };
    users.push(u); await writeLines(usersFile, users); setLast(email);
    return { user: u };
  }

  // ---- Admins added in Web Maker (Site settings > Add admin): Local server/admins-seed.json is read at every start.
  // An admin that is not in the user list yet is created (role "admin") with the password hash made in the editor; existing e-mails are left alone. ----
  async function seedAdmins() {
    let list;
    try { list = JSON.parse(fs.readFileSync(path.join(__dirname, 'admins-seed.json'), 'utf8')).admins; } catch (e) { return 0; }
    if (!Array.isArray(list) || !list.length) return 0;
    const users = await readLines(usersFile);
    const before = users.filter(x => x.role === 'admin').map(x => x.email);   // admins that existed before this start get the new-admin alert
    const added = [];
    let n = 0;
    list.forEach(a => {
      const email = cleanEmail(a && a.email);
      if (!validEmail(email) || !/^[a-f0-9]{32}$/.test(String(a.salt)) || !/^[a-f0-9]{64}$/.test(String(a.hash))) return;
      if (users.some(u => u.email === email)) return;
      const nu = { name: String(a.name || '').trim().slice(0, 80) || email, email, role: 'admin', salt: String(a.salt), hash: String(a.hash), created: stamp() };
      users.push(nu); added.push(nu);
      n++;
    });
    if (n) await writeLines(usersFile, users);
    if (n && before.length) added.forEach(nu => alertNewAdmin(nu, 'Web Maker (admins-seed.json) at server start', before));
    return n;
  }
  async function init() {
    const code = await initFiles();
    try { const n = await seedAdmins(); if (n) console.log('  Admin accounts created from Web Maker (Site settings > Add admin): ' + n); }
    catch (e) { console.error('  !! Could not create the admin accounts from admins-seed.json: ' + lockMsg(e)); }
    return code;
  }

  // Reads the JSON body. Bigger than Site settings > Upload and size limits > maximum request size: answered with 413 (it used to just cut the connection).
  function readJson(req, cb, max, res) {
    const limit = max || upCfg().req; let size = 0, chunks = [], big = false;
    const tooBig = () => { if (big) return; big = true; chunks = []; if (res && !res.headersSent) { res.once('finish', () => { try { req.destroy(); } catch (e) {} }); fail(res, 413, 'The request is too large (the maximum is ' + fmtSize(limit) + '). Send less data or a smaller file.'); } else { try { req.destroy(); } catch (e) {} } };
    if (parseInt(req.headers['content-length'], 10) > limit) return tooBig();
    req.on('data', c => { if (big) return; size += c.length; if (size > limit) return tooBig(); chunks.push(c); });
    req.on('end', () => { if (big) return; try { const o = JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}'); cb(o && typeof o === 'object' ? o : {}); } catch (e) { cb(null); } });
  }

  async function pendingResets() {
    const now = Date.now(), all = (await readLines(resetFile)), live = all.filter(r => r.expires > now);
    if (live.length !== all.length) await writeLines(resetFile, live);
    return live;
  }

  // ---- 🔑 Google login (Site settings > Google login, Ultra plan) ----
  // The Client ID, Client secret and Redirect address typed in Web Maker are saved in Local server/google.env (like db.env holds the database password).
  // settings.json: googleLogin 'on' / 'off' and googlePage (the login page the visitor comes back to).
  // Only a plain "user" account can sign in this way: administrators keep their password login (and the admin protection e-mail code).
  const googleOn = () => readSettings().googleLogin === 'on';
  const googleCfg = () => {
    const e = Object.assign({}, readEnvFile(path.join(__dirname, '..', '.env')), readEnvFile(path.join(__dirname, 'google.env')));
    const port = parseInt(process.env.PORT, 10) || 5050;
    return { id: String(e.GOOGLE_CLIENT_ID || process.env.GOOGLE_CLIENT_ID || '').trim(), secret: String(e.GOOGLE_CLIENT_SECRET || process.env.GOOGLE_CLIENT_SECRET || '').trim(),
      redirect: String(e.GOOGLE_REDIRECT_URI || process.env.GOOGLE_REDIRECT_URI || '').trim() || ('http://localhost:' + port + '/auth/google/callback') };
  };
  const googleInfo = () => {
    const c = googleCfg();
    if (!c.id || !c.secret) return '  Google login is ON but NOT set up: fill GOOGLE_CLIENT_ID and GOOGLE_CLIENT_SECRET in Local server/google.env, then restart.';
    return '  Google login is ON. Redirect address (add it in Google Cloud Console > Credentials > your OAuth client): ' + c.redirect + (/\/auth\/google\/callback\/?$/.test(c.redirect) ? '' : '\n  !! GOOGLE_REDIRECT_URI must end with /auth/google/callback');
  };
  // back to the login page; the result is handed to the page in a short-lived cookie (wm_google = ok / setup / failed / denied / email / admin / off) that the page script reads
  const googleBack = (res, code, cookies) => {
    res.writeHead(302, { Location: '/' + String(readSettings().googlePage || '').replace(/^\/+/, ''), 'Cache-Control': 'no-store',
      'Set-Cookie': ['wm_google=' + code + '; Path=/; SameSite=Lax; Max-Age=60', 'wm_gstate=; HttpOnly; Path=/; SameSite=Lax; Max-Age=0'].concat(cookies || []) });
    res.end();
  };
  const googlePost = (host, pth, form) => new Promise((resolve, reject) => {
    const body = new URLSearchParams(form).toString();
    const rq = require('https').request({ host, path: pth, method: 'POST', timeout: 10000, headers: { 'Content-Type': 'application/x-www-form-urlencoded', 'Content-Length': Buffer.byteLength(body) } }, r => {
      let d = ''; r.on('data', c => { d += c; if (d.length > 100000) rq.destroy(); });
      r.on('end', () => { try { resolve({ ok: r.statusCode < 300, data: JSON.parse(d) }); } catch (e) { reject(e); } });
    });
    rq.on('timeout', () => rq.destroy(new Error('Google did not answer'))); rq.on('error', reject); rq.end(body);
  });
  async function googleStart(req, res) {
    if (!googleOn()) return googleBack(res, 'off');
    const c = googleCfg(); if (!c.id || !c.secret) { console.error(stamp() + googleInfo()); return googleBack(res, 'setup'); }
    const state = crypto.randomBytes(16).toString('hex');
    res.writeHead(302, { 'Cache-Control': 'no-store', 'Set-Cookie': 'wm_gstate=' + state + '; HttpOnly; Path=/; SameSite=Lax; Max-Age=600',
      Location: 'https://accounts.google.com/o/oauth2/v2/auth?' + new URLSearchParams({ client_id: c.id, redirect_uri: c.redirect, response_type: 'code', scope: 'openid email profile', state, prompt: 'select_account' }) });
    res.end();
  }
  async function googleCallback(req, res) {
    if (!googleOn()) return googleBack(res, 'off');
    const q = new URL(req.url, 'http://localhost').searchParams, m = /(?:^|;\s*)wm_gstate=([a-f0-9]+)/.exec(req.headers.cookie || '');
    if (q.get('error')) return googleBack(res, 'denied');
    if (!q.get('code') || !m || m[1] !== q.get('state')) return googleBack(res, 'failed');
    const c = googleCfg(); if (!c.id || !c.secret) return googleBack(res, 'setup');
    let g;
    try {
      // the ID token comes straight from Google over HTTPS, in exchange for the client secret
      const r = await googlePost('oauth2.googleapis.com', '/token', { code: q.get('code'), client_id: c.id, client_secret: c.secret, redirect_uri: c.redirect, grant_type: 'authorization_code' });
      if (!r.ok || !r.data.id_token) { console.error(stamp() + '  !! Google login: ' + (r.data.error || '') + ' ' + (r.data.error_description || '') + '  (check Local server/google.env: Client ID, Client secret and Redirect address)'); return googleBack(res, 'failed'); }
      g = JSON.parse(Buffer.from(r.data.id_token.split('.')[1], 'base64url').toString('utf8'));
    } catch (e) { console.error(stamp() + '  !! Google login: ' + e.message); return googleBack(res, 'failed'); }
    if (g.aud !== c.id || !/^(https:\/\/)?accounts\.google\.com$/.test(g.iss) || g.exp * 1000 < Date.now()) return googleBack(res, 'failed');
    const email = cleanEmail(g.email);
    if (g.email_verified !== true || !validEmail(email)) return googleBack(res, 'email');
    try {
      let u = (await readLines(usersFile)).find(x => x.email === email);
      if (u && u.role === 'admin') return googleBack(res, 'admin');
      if (!u) {   // first time: a normal account with a random password (the user can set one with "Forgot password")
        const r = await createUser({ name: String(g.name || email.split('@')[0]).slice(0, 80), email, password: crypto.randomBytes(24).toString('hex') }, 'user');
        if (r.error) return googleBack(res, 'failed');
        u = r.user; console.log(stamp() + '  new user registered with Google: ' + u.email); mailWelcome(u);
      } else console.log(stamp() + '  Google login: ' + u.email);
      setLast(email);
      return googleBack(res, 'ok', [openSession(u)]);
    } catch (e) { console.error('Google login error: ' + e.message); return googleBack(res, 'failed'); }
  }

  async function route(req, res, url) {
    if (req.method === 'POST' && req.headers['x-wm'] !== '1') return fail(res, 403, 'Bad request');
    const me = (await sessionUser(req));

    if (req.method === 'GET' && url === '/auth/google') return googleStart(req, res);
    if (req.method === 'GET' && url === '/auth/google/callback') return googleCallback(req, res);
    if (req.method === 'GET' && url === '/auth/me') return me ? json(res, 200, meOut(me)) : fail(res, 401, 'Not logged in');
    if (req.method === 'GET' && url === '/auth/avatar') {   // the logged-in user's own profile photo
      const a = me && findAvatar(me.email);
      if (!a) { res.writeHead(404); return res.end(); }
      res.writeHead(200, { 'Content-Type': a.type, 'Cache-Control': 'private, no-cache', 'X-Content-Type-Options': 'nosniff' });
      return res.end(fs.readFileSync(a.file));
    }
    if (req.method !== 'POST' && !(req.method === 'GET' && ['/auth/admin/users', '/auth/admin/notifications', '/auth/notifications'].indexOf(url) >= 0)) { res.writeHead(405); return res.end(); }

    if (req.method === 'GET' && url === '/auth/notifications') { // the logged-in user's own notifications
      if (!me) return fail(res, 401, 'Please log in first.');
      try {
        if (!bellOn()) return json(res, 200, { items: [], unread: 0, enabled: false });
        const items = readNotifs().filter(n => forUser(n, me)).reverse().slice(0, 50).map(n => notifOut(n, me));
        return json(res, 200, { items, unread: items.filter(n => !n.read).length, enabled: true });
      } catch (e) { console.error('Auth error: ' + e.message); return fail(res, 500, lockMsg(e)); }
    }
    if (req.method === 'GET' && url === '/auth/admin/notifications') { // everything the admins have sent
      if (!me || me.role !== 'admin') return fail(res, 403, 'Admins only');
      try {
        const items = readNotifs().reverse().slice(0, 100).map(n => ({ id: n.id, title: n.title, message: n.message, created: n.created, from: n.by || 'Admin', to: n.to, task: n.task || 'general', taskLabel: n.taskLabel || '', auto: !!n.auto, recipients: n.recipients || 0, readCount: (n.readBy || []).length }));
        const auto = Object.keys(AUTO_EVENTS).map(ev => Object.assign({ event: ev, label: AUTO_EVENTS[ev].label, to: AUTO_EVENTS[ev].to, defTitle: AUTO_EVENTS[ev].title, defMessage: AUTO_EVENTS[ev].message }, autoCfg(ev)));
        return json(res, 200, { items, auto, bell: bellOn(), master: autoMaster(), tasks: NOTIF_TASKS.map(t => ({ id: t[0], icon: t[1], label: t[2] })) });
      } catch (e) { console.error('Auth error: ' + e.message); return fail(res, 500, lockMsg(e)); }
    }

    if (req.method === 'GET') { // /auth/admin/users
      if (!me || me.role !== 'admin') return fail(res, 403, 'Admins only');
      try { const last = readLast(); return json(res, 200, { users: (await readLines(usersFile)).map(u => Object.assign(pub(u), { lastLogin: last[u.email] ? stamp(last[u.email]) : '' })), resets: (await pendingResets()) }); }
      catch (e) { console.error('Auth error: ' + e.message); return fail(res, 500, lockMsg(e)); }
    }

    if (url === '/auth/logout') { const t = tokenOf(req); if (t) sessions.delete(t); return json(res, 200, { ok: true }, 'wm_session=; HttpOnly; Path=/; SameSite=Lax; Max-Age=0'); }

    readJson(req, async b => {
      if (!b) return fail(res, 400, 'Invalid data');
      try {
        /* ---- public ---- */
        if (url === '/auth/register') {
          const err = checkNew(b, true); if (err) return fail(res, 400, err);
          // Registration with an e-mailed secret code (Register page > selector "send a secret code" = Yes, and the SMTP connection of Site settings = Local server/mail.env).
          // 1) details sent without a code -> a 6-digit code is e-mailed   2) details + code -> the account is created.
          // Only with the selector set to No (settings.json regCode = off) is the account created straight away.
          // Selector Yes but no mail account: registration is refused (it must never skip the e-mailed code).
          if (regCodeWanted() && !mailer.configured())
            { console.error(stamp() + '  !! Registration code cannot be sent: missing ' + mailer.missing().join(', ') + ' in ' + mailer.file() + '  (save the file and restart the server)');
              return fail(res, 503, 'E-mail is not set up on this server yet, so the registration code cannot be sent. Missing in Local server/mail.env: ' + mailer.missing().join(', ') + '. Save the file and restart the server.'); }
          if (regCodeOn()) {
            const email = cleanEmail(b.email), code = String(b.register_code || '').replace(/\s+/g, '');
            if ((await readLines(usersFile)).some(x => x.email === email)) return fail(res, 409, 'This email is already registered.');
            const pr = pendingReg.get(email);
            if (!code) {
              if (pr && Date.now() - pr.sent < 60000) return json(res, 200, { ok: true, needCode: true, expiresIn: Math.max(1000, pr.expires - Date.now()), timer: regTimerOn(), message: 'A code was sent a moment ago. Check your e-mail (also the Spam folder), enter the code below and press Register. If nothing arrives, wait one minute and press Register again to get it sent again.' });
              const c = (pr && pr.expires > Date.now() && pr.tries < 5) ? pr.code : String(crypto.randomInt(100000, 1000000));   // a resend sends the SAME code, so an earlier (late) e-mail still works
              try {
                await mailer.send({ to: email, subject: 'Your verification code for ' + calm(readSettings().title || 'the website'),
                  text: 'Hello' + hi(b.name) + ',\r\n\r\nUse this verification code to confirm your e-mail address on ' + (calm(readSettings().title || '') || 'the website') + ':\r\n\r\n    ' + c + '\r\n\r\nThe code expires in ' + minText(regMins()) + '. Enter it on the same page where you asked for it.\r\n\r\nIf you did not request this code, you can safely ignore this e-mail.\r\n' });
              } catch (e) {
                console.error(stamp() + '  !! Could not e-mail the registration code to ' + email + ': ' + e.message + '  (check Local server/mail.env)');
                return fail(res, 503, 'Could not send the registration code e-mail. Please check the address and try again later.');
              }
              pendingReg.set(email, { code: c, expires: Date.now() + regMins() * 60000, tries: pr ? pr.tries : 0, sent: Date.now() });
              console.log(stamp() + '  registration code e-mailed to ' + email);
              return json(res, 200, { ok: true, needCode: true, expiresIn: regMins() * 60000, timer: regTimerOn(), message: 'A 6-digit code has been sent to ' + email + '. Enter it below and press Register. It works for ' + minText(regMins()) + '.' });
            }
            if (!pr || pr.expires < Date.now() || pr.tries >= 5) { pendingReg.delete(email); return fail(res, 400, 'Wrong or expired code. Clear the code box and press Register to get a new one.'); }
            if (!same(code, pr.code)) { pr.tries++; return fail(res, 400, 'Wrong or expired code. Please check the e-mail.'); }
            pendingReg.delete(email);
          }
          const r = (await createUser(b, 'user')); if (r.error) return fail(res, 409, r.error);
          console.log(stamp() + '  new user registered: ' + r.user.email);
          mailWelcome(r.user);
          return json(res, 200, Object.assign({ ok: true }, pub(r.user)), openSession(r.user));
        }
        if (url === '/auth/admin-register') {
          if (blocked('code')) return fail(res, 429, 'Too many wrong codes. Wait a minute and try again.');
          const code = (await readCode());
          if (!code || !same(String(b.admin_code || '').trim(), code)) { bad('code'); return fail(res, 403, 'Wrong admin secret code.'); }
          good('code');
          const err = checkNew(b); if (err) return fail(res, 400, err);
          const r = (await createUser(b, 'admin')); if (r.error) return fail(res, 409, r.error);
          console.log(stamp() + '  new ADMIN registered: ' + r.user.email);
          mailWelcome(r.user);
          alertNewAdmin(r.user, 'Admin register page (secret code)');
          return json(res, 200, Object.assign({ ok: true }, pub(r.user)), openSession(r.user));
        }
        if (url === '/auth/login') {
          const email = cleanEmail(b.email), key = 'login:' + email, LOCK = lockOn();
          if (LOCK) {   // 🔒 Site settings > Login page > lock the account after N wrong passwords for M minutes
            const left = lockLeft(email);
            if (left) return json(res, 423, { error: 'This account is locked because of too many wrong passwords. Try again in ' + lockText(left) + '.', locked: true, retryAfter: left, timer: lockTimerOn() });
          } else if (blocked(key)) return fail(res, 429, 'Too many wrong tries. Wait a minute and try again.');
          const u = (await readLines(usersFile)).find(x => x.email === email);
          if (!u || !same(hashPw(b.password || '', u.salt), u.hash)) {
            if (LOCK) { const ms = lockWrong(email); if (ms) return json(res, 423, { error: 'Too many wrong tries. This account is now locked for ' + lockText(ms) + '.', locked: true, retryAfter: ms, timer: lockTimerOn() }); }
            else bad(key);
            return fail(res, 401, 'Wrong email or password.');
          }
          good(key); if (LOCK) lockClear(email);
          // Login code: the password was right, but (a) the user is an ADMIN and Admin protection > e-mail code is On (every login), or
          // (b) the last login is more than N days ago -> a 6-digit code is e-mailed first.
          const adminNeeds = u.role === 'admin' && adminCodeWanted();
          if (adminNeeds || loginCodeWanted()) {
            const last = readLast()[email], away = adminNeeds || (last && Date.now() - last > loginDays() * 864e5);
            const whyCode = adminNeeds ? 'this is an administrator account' : 'you have not logged in for more than ' + loginDays() + ' days';
            if (away) {
              if (!mailer.configured()) {
                console.error(stamp() + '  !! Login code cannot be sent: missing ' + mailer.missing().join(', ') + ' in ' + mailer.file() + '  (save the file and restart the server)');
                return fail(res, 503, 'A login code is needed (' + whyCode + '), but e-mail is not set up on this server yet. Missing in Local server/mail.env: ' + mailer.missing().join(', ') + '.');
              }
              const code = String(b.login_code || '').replace(/\s+/g, ''), pr = pendingLogin.get(email);
              if (!code) {
                if (pr && Date.now() - pr.sent < 60000) return json(res, 200, { ok: true, needCode: true, message: 'A code was sent a moment ago. Check your e-mail, enter the code below and press Login.' });
                const c = String(crypto.randomInt(100000, 1000000));
                try {
                  await mailer.send({ to: email, subject: 'Your login code for ' + String(readSettings().title || 'the website'),
                    text: 'Hello' + hi(u.name) + ',\r\n\r\n' + (adminNeeds ? 'Someone is logging in to the administrator account of ' + siteTitle() : 'You have not logged in for more than ' + loginDays() + ' days') + ', so we need to check it is really you.\r\n\r\nYour login code is:\r\n\r\n    ' + c + '\r\n\r\nIt works for 10 minutes. Enter it on the Login page and press Login.\r\n\r\nIf you did not try to log in, nobody can get in without this code - but it is a good idea to change your password (Forgot password).\r\n' });
                } catch (e) {
                  console.error(stamp() + '  !! Could not e-mail the login code to ' + email + ': ' + e.message + '  (check Local server/mail.env)');
                  return fail(res, 503, 'Could not send the login code e-mail. Please try again later or contact the administrator.');
                }
                pendingLogin.set(email, { code: c, expires: Date.now() + 10 * 60000, tries: 0, sent: Date.now() });
                console.log(stamp() + '  login code e-mailed to ' + email);
                return json(res, 200, { ok: true, needCode: true, message: 'A 6-digit login code has been sent to your e-mail (' + whyCode + '). It works for 10 minutes. Enter it below and press Login.' });
              }
              if (!pr || pr.expires < Date.now() || pr.tries >= 5) { pendingLogin.delete(email); return fail(res, 400, 'Wrong or expired code. Clear the code box and press Login to get a new one.'); }
              if (!same(code, pr.code)) { pr.tries++; return fail(res, 400, 'Wrong or expired code. Please check the e-mail.'); }
              pendingLogin.delete(email);
            }
          }
          setLast(email);
          return json(res, 200, Object.assign({ ok: true }, pub(u)), openSession(u));
        }
        if (url === '/auth/forgot') {
          const email = cleanEmail(b.email), code = String(b.reset_code || '').replace(/\s+/g, '');   // the reset code is 6 digits: numbers only
          if (!validEmail(email)) return fail(res, 400, 'Please enter a valid email address.');
          if (code && !/^\d{6}$/.test(code)) return fail(res, 400, 'The reset code is 6 digits (numbers only).');
          const users = (await readLines(usersFile)), u = users.find(x => x.email === email);
          if (!code && resetCodeOff()) { // Site settings: reset code Off -> the user sets the new password directly (normal users only)
            const pw0 = String(b.new_password || '');
            { const pe0 = pwRulesProblem(pw0, true); if (pe0) return fail(res, 400, pe0); }
            if (!u) return fail(res, 400, 'Could not reset the password for that email.');
            if (u.role === 'admin') return fail(res, 403, 'Administrator passwords cannot be reset without a code. Ask another administrator to change it in the Admin panel.');
            u.salt = crypto.randomBytes(16).toString('hex'); u.hash = hashPw(pw0, u.salt);
            await writeLines(usersFile, users); dropSessionsOf(email);
            console.log(stamp() + '  password changed without a code (reset code is Off) for ' + email);
            mailPasswordDone(u);
            return json(res, 200, { ok: true, done: true, message: 'Password changed. You can log in now.' });
          }
          if (!code) { // step 1: create a code
            const byMail = resetEmailOn(), siteName = String(readSettings().title || 'the website');
            if (byMail) { // same answer whether or not the address is registered, so nobody can test which emails have an account
              const MSG = 'If that email address is registered, a reset code has been sent to it. It works for ' + minText(resetMins()) + '. Enter it below and press Next.';
              const last = lastMail.get(email) || 0;
              if (u && Date.now() - last > 60000) {
                lastMail.set(email, Date.now());
                const c = String(crypto.randomInt(100000, 1000000));   // 6-digit reset code
                const list = (await pendingResets()).filter(r => r.email !== email);
                list.push({ email, code: c, created: stamp(), expires: Date.now() + resetMins() * 60000, tries: 0 });
                await writeLines(resetFile, list);
                mailer.send({ to: email, subject: 'Your password reset code for ' + siteName,
                  text: 'Hello' + hi(u.name) + ',\r\n\r\nYour password reset code for ' + siteName + ' is:\r\n\r\n    ' + c + '\r\n\r\nIt works for ' + minText(resetMins()) + '. Enter it on the Forgot password page.\r\n\r\nIf you did not ask for this, you can ignore this email – your password has not been changed.\r\n' })
                  .then(() => console.log(stamp() + '  reset code e-mailed to ' + email))
                  .catch(e => console.error(stamp() + '  !! Could not e-mail the reset code to ' + email + ': ' + e.message + '  (check Local server/mail.env – the code is also in the Admin panel)'));
              }
              return json(res, 200, { ok: true, expiresIn: resetMins() * 60000, timer: resetTimerOn(), message: MSG });
            }
            if (u) {
              const c = String(crypto.randomInt(100000, 1000000));   // 6-digit reset code
              const list = (await pendingResets()).filter(r => r.email !== email);
              list.push({ email, code: c, created: stamp(), expires: Date.now() + resetMins() * 60000, tries: 0 });
              await writeLines(resetFile, list);
              console.log(stamp() + '  password reset requested for ' + email + '  ->  code: ' + c);
              // An ADMIN who forgot the password cannot open the Admin panel to read the code, so an admin's code is always
              // e-mailed when Local server/mail.env is filled in (the other users still get theirs from the Admin panel).
              if (u.role === 'admin' && mailer.configured() && Date.now() - (lastMail.get(email) || 0) > 60000) {
                lastMail.set(email, Date.now());
                mailer.send({ to: email, subject: 'Your password reset code for ' + siteName,
                  text: 'Hello' + hi(u.name) + ',\r\n\r\nYour administrator password reset code for ' + siteName + ' is:\r\n\r\n    ' + c + '\r\n\r\nIt works for ' + minText(resetMins()) + '. Enter it on the Forgot password page.\r\n\r\nIf you did not ask for this, you can ignore this email – your password has not been changed.\r\n' })
                  .then(() => console.log(stamp() + '  admin reset code e-mailed to ' + email))
                  .catch(e => console.error(stamp() + '  !! Could not e-mail the reset code to ' + email + ': ' + e.message + '  (check Local server/mail.env – the code is also in the Admin panel and in this window)'));
              }
            }
            // same answer for every address (so nobody can tell who is an admin)
            return json(res, 200, { ok: true, expiresIn: resetMins() * 60000, timer: resetTimerOn(), message: 'Reset requested. Normal users: get the reset code from the site administrator (Admin panel). Administrators: the code has been e-mailed to you (when the site has a mail account). Then enter the code below and press Next. The code works for ' + minText(resetMins()) + '.' });
          }
          const pw = String(b.new_password || '');
          if (!b.verify) { const pe1 = pwRulesProblem(pw, true); if (pe1) return fail(res, 400, pe1); }
          const list = (await pendingResets()), r = list.find(x => x.email === email);
          if (!r || !u || !same(code, r.code)) {
            if (r && ++r.tries >= 5) await writeLines(resetFile, list.filter(x => x !== r)); else if (r) await writeLines(resetFile, list);
            return fail(res, 400, 'Wrong or expired reset code.');
          }
          if (b.verify) return json(res, 200, { ok: true, verified: true });   // wizard step 2: the code is right (it is NOT used up yet – step 3 sends it again with the new password)
          u.salt = crypto.randomBytes(16).toString('hex'); u.hash = hashPw(pw, u.salt);
          await writeLines(usersFile, users); await writeLines(resetFile, list.filter(x => x !== r)); dropSessionsOf(email);
          mailPasswordDone(u);
          return json(res, 200, { ok: true, done: true, message: 'Password changed. You can log in now.' });
        }

        /* ---- logged-in users ---- */
        if (!me) return fail(res, 401, 'Please log in first.');
        if (url === '/auth/profile') {
          const users = (await readLines(usersFile)), u = users.find(x => x.email === me.email);
          const name = String(b.name || '').trim(), pw = String(b.new_password || '');
          if (pw) { const pe2 = pwRulesProblem(pw, true); if (pe2) return fail(res, 400, pe2); }
          // Secret code by e-mail before the password is changed (Profile page > selector). 1) new password sent without a code -> a code is e-mailed, nothing is saved yet   2) same data + code -> everything is saved.
          if (pw && profileCodeWanted()) {
            if (!mailer.configured()) {
              console.error(stamp() + '  !! Profile code cannot be sent: missing ' + mailer.missing().join(', ') + ' in ' + mailer.file() + '  (save the file and restart the server)');
              return fail(res, 503, 'E-mail is not set up on this server yet, so the secret code cannot be sent and the password cannot be changed. Missing in Local server/mail.env: ' + mailer.missing().join(', ') + '.');
            }
            const code = String(b.profile_code || '').replace(/\s+/g, ''), pr = pendingPw.get(me.email);
            if (!code) {
              if (pr && Date.now() - pr.sent < 60000) return json(res, 200, { ok: true, needCode: true, message: 'A code was sent a moment ago. Check your e-mail, enter the code and press Save again.' });
              const c = String(crypto.randomInt(100000, 1000000));
              try {
                await mailer.send({ to: me.email, subject: 'Your verification code to change your password - ' + siteTitle(),
                  text: 'Hello' + hi(me.name) + ',\r\n\r\nYour verification code to change your password on ' + siteTitle() + ' is:\r\n\r\n    ' + c + '\r\n\r\nIt works for 10 minutes. Enter it in your profile and press Save.\r\n\r\nIf you did not ask for this, ignore this e-mail - your password has not been changed. (Someone may be using your open session, so consider logging out.)\r\n' });
              } catch (e) {
                console.error(stamp() + '  !! Could not e-mail the profile code to ' + me.email + ': ' + e.message + '  (check Local server/mail.env)');
                return fail(res, 503, 'Could not send the secret code e-mail. Please try again later.');
              }
              pendingPw.set(me.email, { code: c, expires: Date.now() + 10 * 60000, tries: 0, sent: Date.now() });
              console.log(stamp() + '  profile password code e-mailed to ' + me.email);
              return json(res, 200, { ok: true, needCode: true, message: 'A 6-digit secret code has been sent to your e-mail. Enter it and press Save. It works for 10 minutes.' });
            }
            if (!pr || pr.expires < Date.now() || pr.tries >= 5) { pendingPw.delete(me.email); return fail(res, 400, 'Wrong or expired code. Clear the code box and press Save to get a new one.'); }
            if (!same(code, pr.code)) { pr.tries++; return fail(res, 400, 'Wrong or expired code. Please check the e-mail.'); }
            pendingPw.delete(me.email);
          }
          const nameChanged = !!name && name !== u.name;
          if (name) { if (name.length > 80) return fail(res, 400, 'Name is too long.'); u.name = name; }
          if (pw) { if (pw.length > 200) return fail(res, 400, 'Password is too long.'); const pe3 = pwRulesProblem(pw, true); if (pe3) return fail(res, 400, pe3); u.salt = crypto.randomBytes(16).toString('hex'); u.hash = hashPw(pw, u.salt); }
          await writeLines(usersFile, users);
          if (nameChanged) mailProfileDone(u);   // profile details changed
          if (pw) mailPasswordDone(u);           // password changed in the profile section
          return json(res, 200, Object.assign({ ok: true, message: 'Profile saved.' }, pub(u)));
        }

        if (url === '/auth/profile-photo') {   // { image: "data:image/jpeg;base64,..." }  or  { remove: true }
          if (b.remove === true) { dropAvatar(me.email); mailProfileDone(me); return json(res, 200, { ok: true, message: 'Photo removed.', avatar: '' }); }
          const m = /^data:image\/(jpeg|png|webp);base64,([A-Za-z0-9+\/=]+)$/.exec(String(b.image || ''));
          if (!m) return fail(res, 400, 'Please choose a JPG, PNG or WebP picture.');
          const buf = Buffer.from(m[2], 'base64');
          const UP = upCfg(), pext = String(b.ext || (m[1] === 'jpeg' ? 'jpg' : m[1])).toLowerCase().replace(/^\./, '');   // type of the file the user chose (the browser sends it as a 320 x 320 picture)
          const plim = limitOf(UP, pext);
          if (!/^[a-z0-9]{1,10}$/.test(pext) || !PHOTO_EXTS.includes(pext) || !plim) return fail(res, 400, 'This file type is not allowed. Allowed: ' + PHOTO_EXTS.filter(e => limitOf(UP, e)).join(', ').toUpperCase() + '.');
          if (buf.length > plim) return fail(res, 400, 'The picture is too big (max ' + fmtSize(plim) + '). Choose a smaller one.');
          if (buf.length < 12) return fail(res, 400, 'That file is not a real picture.');
          const okMagic = m[1] === 'jpeg' ? buf[0] === 0xFF && buf[1] === 0xD8 && buf[2] === 0xFF
            : m[1] === 'png' ? buf.slice(0, 4).equals(Buffer.from([0x89, 0x50, 0x4E, 0x47]))
            : buf.slice(0, 4).toString('latin1') === 'RIFF' && buf.slice(8, 12).toString('latin1') === 'WEBP';
          if (!okMagic) return fail(res, 400, 'That file is not a real picture.');
          fs.mkdirSync(avatarDir, { recursive: true }); dropAvatar(me.email);
          fs.writeFileSync(path.join(avatarDir, avatarBase(me.email) + '.' + (m[1] === 'jpeg' ? 'jpg' : m[1])), buf);
          console.log(stamp() + '  profile photo saved for ' + me.email);
          mailProfileDone(me);
          return json(res, 200, { ok: true, message: 'Photo saved.', avatar: '/auth/avatar?v=' + (findAvatar(me.email) || {}).v });
        }

        if (url === '/auth/notifications/read') {
          const list = readNotifs(); let changed = false;
          list.forEach(n => { if (forUser(n, me) && (b.all === true || n.id === b.id) && (n.readBy = n.readBy || []).indexOf(me.email) < 0) { n.readBy.push(me.email); changed = true; } });
          if (changed) writeNotifs(list);
          return json(res, 200, { ok: true });
        }

        /* ---- admins only ---- */
        if (url.indexOf('/auth/admin/') !== 0) return fail(res, 404, 'Not found');
        if (me.role !== 'admin') return fail(res, 403, 'Admins only');
        if (url === '/auth/admin/notif-switch') {   // 🔔 notifications On / Off for the whole website
          const cur = readAuto(); cur.enabled = b.on !== false;
          fs.mkdirSync(dir, { recursive: true }); fs.writeFileSync(autoFile, JSON.stringify(cur, null, 1));
          console.log(stamp() + '  notifications switched ' + (cur.enabled ? 'ON' : 'OFF') + ' by ' + me.email);
          return json(res, 200, { ok: true });
        }
        if (url === '/auth/admin/notify') {
          if (!bellOn()) return fail(res, 400, 'Notifications are switched off. Switch them on first.');
          const title = String(b.title || '').trim(), message = String(b.message || '').trim();
          if (!title || title.length > 100) return fail(res, 400, 'Please enter a title (up to 100 characters).');
          if (!message || message.length > 1000) return fail(res, 400, 'Please enter a message (up to 1000 characters).');
          const task = taskOk(b.task) ? b.task : 'general', taskLabel = task === 'other' ? String(b.taskLabel || '').trim().slice(0, 40) : '';
          const all = (await readLines(usersFile));
          let to, recipients;
          if (Array.isArray(b.to)) {   // selected users (one or many)
            to = Array.from(new Set(b.to.slice(0, 1000).map(cleanEmail)));
            if (!to.length) return fail(res, 400, 'Please choose at least one user.');
            const missing = to.filter(e => !all.some(u => u.email === e));
            if (missing.length) return fail(res, 404, 'These users were not found: ' + missing.slice(0, 3).join(', ') + (missing.length > 3 ? ' ...' : ''));
            recipients = to.length;
          } else {
            to = String(b.to || 'all').trim().toLowerCase();
            if (to === 'all') recipients = all.length;
            else if (to === 'admins') recipients = all.filter(u => u.role === 'admin').length;
            else if (to === 'users') recipients = all.filter(u => u.role !== 'admin').length;
            else if (all.some(u => u.email === to)) recipients = 1;
            else return fail(res, 404, 'That user was not found.');
          }
          const list = readNotifs();
          list.push({ id: crypto.randomBytes(6).toString('hex'), title, message, to, task, taskLabel, by: me.name || me.email, created: stamp(), recipients, readBy: [] });
          writeNotifs(list);
          console.log(stamp() + '  notification [' + task + '] sent by ' + me.email + ' to ' + (Array.isArray(to) ? to.length + ' selected user(s)' : to === 'all' ? 'all users' : to) + ': ' + title);
          return json(res, 200, { ok: true });
        }
        if (url === '/auth/admin/notif-auto') {   // switch a predefined notification On/Off and edit its text ({name} {email} {site} {role} are filled in)
          if (!AUTO_EVENTS[b.event]) return fail(res, 404, 'Unknown notification.');
          const cur = readAuto();
          if (b.reset === true) delete cur[b.event];
          else {
            const title = String(b.title || '').trim(), message = String(b.message || '').trim();
            if (!title || title.length > 100) return fail(res, 400, 'Please enter a title (up to 100 characters).');
            if (!message || message.length > 1000) return fail(res, 400, 'Please enter a message (up to 1000 characters).');
            cur[b.event] = { on: b.on !== false, title, message };
          }
          fs.mkdirSync(dir, { recursive: true }); fs.writeFileSync(autoFile, JSON.stringify(cur, null, 1));
          return json(res, 200, { ok: true });
        }
        if (url === '/auth/admin/notify-delete') { writeNotifs(readNotifs().filter(n => n.id !== b.id)); return json(res, 200, { ok: true }); }
        const users = (await readLines(usersFile)), email = cleanEmail(b.email), target = users.find(x => x.email === email);
        if (url === '/auth/admin/user-add') {
          const err = checkNew(b); if (err) return fail(res, 400, err);
          const r = (await createUser(b, b.role === 'admin' ? 'admin' : 'user')); if (r.error) return fail(res, 409, r.error);
          if (r.user.role === 'admin') alertNewAdmin(r.user, 'added in the Admin panel by ' + me.email);
          return json(res, 200, { ok: true });
        }
        if (url === '/auth/admin/user-role') {
          if (!target) return fail(res, 404, 'User not found.');
          const role = b.role === 'admin' ? 'admin' : 'user';
          if (target.role === 'admin' && role === 'user' && adminCount(users) <= 1) return fail(res, 400, 'You cannot remove the last admin.');
          const madeAdmin = role === 'admin' && target.role !== 'admin', roleChanged = role !== target.role;
          target.role = role; await writeLines(usersFile, users);
          if (roleChanged) autoNote('role', target);
          if (madeAdmin) alertNewAdmin(target, 'made an admin in the Admin panel by ' + me.email);
          return json(res, 200, { ok: true });
        }
        if (url === '/auth/admin/user-edit') {
          // Admin edits a user's details: name, role and (optional) a new password. The email is the user's ID and stays as it is.
          if (!target) return fail(res, 404, 'User not found.');
          const name = String(b.name == null ? target.name : b.name).trim(), pw = String(b.password || '');
          if (!name || name.length > 80) return fail(res, 400, 'Please enter a name (up to 80 characters).');
          if (pw) { const pe4 = pw.length > 200 ? 'Password is too long.' : pwRulesProblem(pw, true); if (pe4) return fail(res, 400, pe4); }
          const role = b.role == null ? target.role : (b.role === 'admin' ? 'admin' : 'user');
          if (target.role === 'admin' && role === 'user' && adminCount(users) <= 1) return fail(res, 400, 'You cannot remove the last admin.');
          // Account created date and last login date (both optional; sent only when the admin changed them).
          // created = "YYYY-MM-DD HH:MM[:SS]" (cannot be empty);  last_login = same, or empty = no login recorded (the next login is recorded, no code is asked).
          const last0 = readLast()[target.email];
          let newCreated = null, newLast;   // newLast: undefined = unchanged, 0 = clear
          if (b.created != null && String(b.created).trim() !== '') {
            const t = parseWhen(b.created);
            if (isNaN(t)) return fail(res, 400, 'The account created date is not valid. Use the format 2026-03-05 14:30.');
            if (t > Date.now() + 60000) return fail(res, 400, 'The account created date cannot be in the future.');
            newCreated = stamp(t);
          }
          if (b.last_login != null) {
            if (String(b.last_login).trim() === '') newLast = 0;
            else {
              const t = parseWhen(b.last_login);
              if (isNaN(t)) return fail(res, 400, 'The last login date is not valid. Use the format 2026-03-05 14:30.');
              if (t > Date.now() + 60000) return fail(res, 400, 'The last login date cannot be in the future.');
              newLast = t;
            }
          }
          const effCreated = parseWhen(newCreated || target.created), effLast = newLast === undefined ? last0 : newLast;
          if (effLast && effCreated && effLast < effCreated) return fail(res, 400, 'The last login cannot be earlier than the date the account was created.');
          const madeAdmin = role === 'admin' && target.role !== 'admin', roleChanged = role !== target.role;
          target.name = name; target.role = role;
          if (roleChanged) autoNote('role', target);
          if (newCreated) target.created = newCreated;
          if (pw) { target.salt = crypto.randomBytes(16).toString('hex'); target.hash = hashPw(pw, target.salt); }
          await writeLines(usersFile, users);
          if (madeAdmin) alertNewAdmin(target, 'made an admin in the Admin panel by ' + me.email);
          if (newLast !== undefined) setLastAt(target.email, newLast);
          if (pw && target.email !== me.email) dropSessionsOf(email);   // the edited user must log in again with the new password
          console.log(stamp() + '  user ' + email + ' edited by ' + me.email + (pw ? ' (password changed)' : '') + (newCreated ? ' (created date set to ' + newCreated + ')' : '') + (newLast !== undefined ? ' (last login ' + (newLast ? 'set to ' + stamp(newLast) : 'cleared') + ')' : ''));
          return json(res, 200, { ok: true });
        }
        if (url === '/auth/admin/user-delete') {
          if (!target) return fail(res, 404, 'User not found.');
          if (target.email === me.email) return fail(res, 400, 'You cannot delete your own account.');
          await writeLines(usersFile, users.filter(x => x !== target)); dropSessionsOf(email); dropAvatar(email);
          return json(res, 200, { ok: true });
        }
        if (url === '/auth/admin/reset-delete') { await writeLines(resetFile, (await pendingResets()).filter(r => r.email !== email)); return json(res, 200, { ok: true }); }
        return fail(res, 404, 'Not found');
      } catch (e) {
        console.error('Auth error: ' + e.message);
        return fail(res, 500, lockMsg(e));
      }
    }, null, res);   // body limit = Site settings > Upload and size limits > maximum request size
  }

  const mailInfo = () => resetEmailOn() ? '  Reset codes are e-mailed through ' + mailer.host() + ' (Local server/mail.env)' : '  Reset codes are NOT e-mailed: ' + (readSettings().resetEmail === 'off' ? 'turned off in Site settings.' : 'fill in Local server/mail.env to send them by email.') + ' Users get them from the Admin panel.';
  return { init, route, dir, mailInfo, googleInfo };
}

/* ============================== local web server ============================== */
const MIME = {
  '.html': 'text/html; charset=utf-8', '.css': 'text/css; charset=utf-8', '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg',
  '.gif': 'image/gif', '.svg': 'image/svg+xml', '.webp': 'image/webp', '.ico': 'image/x-icon', '.mp3': 'audio/mpeg', '.mp4': 'video/mp4',
  '.webm': 'video/webm', '.pdf': 'application/pdf', '.woff': 'font/woff', '.woff2': 'font/woff2', '.ogg': 'audio/ogg', '.wav': 'audio/wav'
};

function startServer() {
  const http = require('http');
  const dataRoot = path.resolve(__dirname, '..');   // project folder: form-data/ and auth-data/ live here
  const siteDir = readSettings().siteDir;           // set by the ZIP export for Node / Spring Boot / Servlet projects
  const root = siteDir ? path.resolve(dataRoot, siteDir) : dataRoot; // website folder (index.html)
  const S = readSettings(), mode = storageMode(S);   // excel | text | mysql | none
  const xlsx = path.join(dataRoot, DATA_DIR, mode === 'text' ? TXT_NAME : XLSX_NAME);
  const mysql = mode === 'mysql' ? createMysql(__dirname) : mode === 'postgres' ? createPg(__dirname) : mode === 'mssql' ? createMssql(__dirname) : mode === 'sqlite' ? createSqlite(__dirname) : null;   // the SQL database
  const DBN = mode === 'postgres' ? 'PostgreSQL' : mode === 'mssql' ? 'SQL Server' : mode === 'sqlite' ? 'SQLite' : 'MySQL';
  const auth = (S.hasAuth || fs.existsSync(path.join(dataRoot, AUTH_DIR))) ? createAuth(dataRoot, mysql) : null;
  const PORT = parseInt(process.env.PORT, 10) || 5050;
  let queue = Promise.resolve();

  const cors = { 'Access-Control-Allow-Origin': '*', 'Access-Control-Allow-Methods': 'POST, OPTIONS', 'Access-Control-Allow-Headers': 'Content-Type' };
  const send = (res, code, obj) => { res.writeHead(code, Object.assign({ 'Content-Type': 'application/json' }, cors)); res.end(JSON.stringify(obj)); };

  const server = http.createServer((req, res) => {
    const url = (req.url || '/').split('?')[0];
    if (req.method === 'OPTIONS') { if (url === '/submit' || url === '/upload') { res.writeHead(204, cors); return res.end(); } res.writeHead(405); return res.end(); }

    // login / register / admin panel (only when the site has those pages: the ZIP then contains an auth-data folder)
    if (url.indexOf('/auth/') === 0) { if (!auth) { res.writeHead(404); return res.end(); } return auth.route(req, res, url).catch(e => { console.error('Auth error: ' + e.message); if (!res.headersSent) res.writeHead(500, { 'Content-Type': 'application/json' }); res.end(JSON.stringify({ error: 'Server error: ' + (e.sqlMessage || e.message) })); }); }
    if (url === '/' + AUTH_DIR || url.indexOf('/' + AUTH_DIR + '/') === 0) { res.writeHead(404); return res.end('Not found'); }

    // File upload (form "File Upload" field): the browser sends ONE file as the raw body, e.g. POST /upload?name=report.pdf
    // Allowed types and the biggest size of each type come from Site settings > Upload and size limits. The file is streamed to disk and cut off as soon as it is too big.
    if (req.method === 'POST' && url === '/upload') {
      const G = guardCfg(readSettings()), U = upCfg();
      const who = (process.env.TRUST_PROXY && String(req.headers['x-forwarded-for'] || '').split(',')[0].trim()) || req.socket.remoteAddress || 'unknown';
      const stop = (code, msg) => { res.once('finish', () => { try { req.destroy(); } catch (e) {} }); return send(res, code, { error: msg }); };
      if (rateLimited(who + ':upload', G.rate ? G.rate * 5 : 0)) return stop(429, 'Too many uploads. Please wait a minute and try again.');
      let rawName = '';
      try { rawName = new URL(req.url, 'http://x').searchParams.get('name') || ''; } catch (e) { /* none */ }
      const base = path.basename(String(rawName).replace(/\\/g, '/')).replace(/[^\p{L}\p{N}._ -]+/gu, '_').replace(/^\.+/, '').slice(-80) || 'file';
      const ext = path.extname(base).slice(1).toLowerCase(), lim = ext ? (U.map[ext] || 0) : 0;
      if (!lim) return stop(415, 'Files of this type' + (ext ? ' (.' + ext + ')' : '') + ' are not allowed. Allowed: ' + (Object.keys(U.map).join(', ').toUpperCase() || 'none') + '.');
      if (parseInt(req.headers['content-length'], 10) > lim) return stop(413, 'The file is too big (the maximum for .' + ext + ' files is ' + fmtSize(lim) + ').');
      const dir = path.join(dataRoot, DATA_DIR, 'files'), stored = Date.now() + '-' + require('crypto').randomBytes(3).toString('hex') + '-' + base, tmp = path.join(dir, stored + '.part'), final = path.join(dir, stored);
      try { fs.mkdirSync(dir, { recursive: true }); } catch (e) { console.error('Could not create ' + dir + ': ' + e.message); return stop(500, 'The server could not save the file.'); }
      const ws = fs.createWriteStream(tmp); let size = 0, dead = false;
      const drop = () => { dead = true; try { ws.destroy(); } catch (e) {} fs.unlink(tmp, () => {}); };
      ws.on('error', e => { if (dead) return; console.error('Could not save an uploaded file: ' + e.message); drop(); stop(500, 'The server could not save the file.'); });
      req.on('aborted', drop);
      req.on('data', c => {
        if (dead) return;
        size += c.length;
        if (size > lim) { console.log(stamp() + '  refused a .' + ext + ' file bigger than ' + fmtSize(lim)); drop(); return stop(413, 'The file is too big (the maximum for .' + ext + ' files is ' + fmtSize(lim) + ').'); }
        ws.write(c);
      });
      req.on('end', () => {
        if (dead) return;
        if (!size) { drop(); return stop(400, 'The file is empty.'); }
        ws.end(() => fs.rename(tmp, final, e => {
          if (e) { console.error('Could not save an uploaded file: ' + e.message); fs.unlink(tmp, () => {}); return send(res, 500, { error: 'The server could not save the file.' }); }
          console.log(stamp() + '  saved an uploaded file: ' + stored + ' (' + fmtSize(size) + ')');
          send(res, 200, { ok: true, name: base, path: DATA_DIR + '/files/' + stored, size });
        }));
      });
      return;
    }

    if (req.method === 'POST' && url === '/submit') {
      const G = guardCfg(readSettings());
      const who = (process.env.TRUST_PROXY && String(req.headers['x-forwarded-for'] || '').split(',')[0].trim()) || req.socket.remoteAddress || 'unknown';
      if (rateLimited(who, G.rate)) { console.log(stamp() + '  blocked a submission (more than ' + G.rate + ' per minute from ' + who + ')'); return send(res, 429, { error: 'Too many submissions. Please wait a minute and try again.' }); }
      let chunks = [], size = 0, big = false;
      const LIM = upCfg().req;   // Site settings > Upload and size limits > maximum request size
      const tooBig = () => { if (big) return; big = true; chunks = []; console.log(stamp() + '  refused a form submission bigger than ' + fmtSize(LIM)); res.once('finish', () => { try { req.destroy(); } catch (e) {} }); send(res, 413, { error: 'The form data is too large (the maximum is ' + fmtSize(LIM) + ').' }); };
      if (parseInt(req.headers['content-length'], 10) > LIM) return tooBig();
      req.on('data', c => { if (big) return; size += c.length; if (size > LIM) return tooBig(); chunks.push(c); });
      req.on('end', async () => {
        if (big) return;
        let sub; const body = Buffer.concat(chunks).toString('utf8');
        try { sub = JSON.parse(body); if (!sub || typeof sub.data !== 'object') throw 0; } catch (e) { return send(res, 400, { error: 'Invalid form data' }); }
        if (G.hp) {
          if (typeof sub.hp !== 'string') return send(res, 400, { error: 'Invalid form data' });   // the page always sends the hidden field, a bot posting straight to the server does not
          if (sub.hp !== '') { console.log(stamp() + '  dropped a spam submission (honeypot field was filled in)'); return send(res, 200, { ok: true }); }   // looks like success so the bot does not adapt
        }
        if (G.provider && G.secret) {
          const token = String(sub.captcha || '');
          if (!token || token.length > 5000) return send(res, 400, { error: 'Please complete the CAPTCHA first.' });
          try {
            if (!(await verifyCaptcha(G.provider, G.secret, token, who))) { console.log(stamp() + '  blocked a submission (CAPTCHA failed)'); return send(res, 400, { error: 'The CAPTCHA check failed. Please try again.' }); }
          } catch (e) { console.error('Could not verify the CAPTCHA: ' + e.message); return send(res, 503, { error: 'Could not verify the CAPTCHA. Check the internet connection and try again.' }); }
        }
        delete sub.hp; delete sub.captcha;
        queue = queue.then(async () => {
          try {
            if (mode === 'none') return send(res, 404, { error: 'This website sends its forms to an online database, not to this server.' });
            if (mysql) await mysql.save(sub);
            else {
              fs.mkdirSync(path.dirname(xlsx), { recursive: true });
              if (mode === 'text') appendTextSubmission(xlsx, sub);
              else { if (!fs.existsSync(xlsx)) fs.writeFileSync(xlsx, emptyWorkbook()); appendSubmission(xlsx, sub); }
            }
            console.log(stamp() + '  saved a submission from "' + (sub.form || 'form') + '"'); send(res, 200, { ok: true });
          } catch (e) {
            console.error('Could not save: ' + e.message);
            const locked = /EBUSY|EPERM|EACCES/.test(e.code || '');
            send(res, 500, { error: locked ? path.basename(xlsx) + ' is open in another program. Close it and submit again.' : mysql ? 'Database error: ' + ((e.code === 'ER_ACCESS_DENIED_ERROR' || e.code === '28P01' || e.code === 'ELOGIN') ? 'wrong user / password in Local server/db.env' : e.sqlMessage || e.message) : 'Could not save: ' + e.message });
          }
        });
      });
      return;
    }

    if (req.method === 'GET' || req.method === 'HEAD') {
      let rel;
      try { rel = decodeURIComponent(url); } catch (e) { res.writeHead(400); return res.end(); }
      // 🔒 Site settings > Secret links (settings.json secretLinks 'on'): /Xk3v... -> the page; /about.html -> redirect to its secret address
      const SL = readSettings();
      if (SL.secretLinks === 'on' && SL.secretSalt) {
        const slugOf = f => require('crypto').createHmac('sha256', String(SL.secretSalt)).update(f).digest('base64url').slice(0, 16);
        const pagesNow = () => { try { return fs.readdirSync(root).filter(f => /\.html$/i.test(f)); } catch (e) { return []; } };
        if (rel === '/__wm_links') { res.writeHead(200, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' }); return res.end('{"on":true}'); }
        const ms = /^\/([A-Za-z0-9_-]{16})$/.exec(rel);
        if (ms) {
          const f = pagesNow().find(x => slugOf(x) === ms[1]);
          if (f) return fs.readFile(path.join(root, f), (err, data) => {
            if (err) { res.writeHead(404); return res.end('Not found'); }
            res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store', 'Referrer-Policy': 'no-referrer' }); res.end(req.method === 'HEAD' ? undefined : data);
          });
        }
        const mo = /^\/([^/]+\.html)$/i.exec(rel);
        if (mo && pagesNow().includes(mo[1])) { const q = (req.url || '').split('?')[1]; res.writeHead(302, { Location: '/' + slugOf(mo[1]) + (q ? '?' + q : ''), 'Cache-Control': 'no-store' }); return res.end(); }
      }
      if (rel === '/') rel = '/index.html';
      const file = path.join(root, path.normalize(rel));
      const type = MIME[path.extname(file).toLowerCase()];
      const dd = path.join(dataRoot, DATA_DIR).toLowerCase();   // form-data/ (submissions + uploaded files) is never served to visitors
      if (file.toLowerCase() === dd || file.toLowerCase().startsWith(dd + path.sep)) { res.writeHead(404); return res.end('Not found'); }
      if (!type || (file !== root && !file.startsWith(root + path.sep))) { res.writeHead(404); return res.end('Not found'); }
      return fs.readFile(file, (err, data) => {
        if (err) { res.writeHead(404); return res.end('Not found'); }
        res.writeHead(200, { 'Content-Type': type }); res.end(req.method === 'HEAD' ? undefined : data);
      });
    }
    res.writeHead(405); res.end();
  });

  server.on('error', e => {
    console.error(e.code === 'EADDRINUSE'
      ? `Port ${PORT} is already in use. The form server may already be running – close the other window, or run with PORT=5051.`
      : e.message);
    process.exit(1);
  });

  const hasExcel = (mode === 'excel' || mode === 'text') && fs.existsSync(path.dirname(xlsx));
  if (hasExcel && !fs.existsSync(xlsx)) fs.writeFileSync(xlsx, mode === 'text' ? '' : emptyWorkbook());
  Promise.resolve().then(() => (auth ? auth.init() : '')).catch(e => {
    console.error('\n  !! Could not prepare the login data: ' + (e.sqlMessage || e.message) + (mysql ? '\n     Check Local server/db.env and run database/schema.sql first.' : ''));
    return '';
  }).then(adminCode => server.listen(PORT, '127.0.0.1', () => {
    const home = `http://localhost:${PORT}/`;
    console.log('\n  Your website is running at ' + home);
    if (hasExcel) console.log('  Form submissions are saved to: ' + xlsx);
    if (mysql) { console.log(mode === 'sqlite' ? '  Form submissions are saved into the SQLite file database/website.db' : '  Form submissions are saved into the ' + DBN + ' database set in Local server/db.env'); Promise.resolve().then(() => mysql.open().query('SELECT 1')).then(() => console.log('  ' + DBN + ' connection OK'), e => console.log('  !! Cannot use ' + DBN + ': ' + (e.message || e.code) + '\n     Check Local server/db.env (not needed for SQLite), run database/schema.sql, and run "npm install" in the Local server folder.')); }
    if (auth) {
      if (mysql) console.log('  Users are saved in the ' + DBN + ' tables users / admin_codes / reset_requests');
      else console.log('  Users are saved in ' + (mode === 'text' ? 'text' : 'Excel') + ' files in: ' + auth.dir + (mode === 'text' ? '' : '  (close them in Excel before using the site)'));
      console.log('  ADMIN SECRET CODE (needed on the Admin register page): ' + adminCode);
      if (readSettings().resetCode !== 'off') console.log(auth.mailInfo());
      if (readSettings().googleLogin === 'on') console.log(auth.googleInfo());
      console.log(mysql ? '  (the code is stored in the ' + DBN + ' table admin_codes – you can change it there)' : '  (the code is stored in auth-data/admin-code' + (mode === 'text' ? '.txt' : '.xlsx') + ' – you can change it there)');
    }
    console.log('  Keep this window open while you use the site. Press Ctrl+C to stop.\n');
    if (!process.argv.includes('--no-open')) {
      const cp = require('child_process');
      const cmd = process.platform === 'win32' ? ['cmd', ['/c', 'start', '', home]] : process.platform === 'darwin' ? ['open', [home]] : ['xdg-open', [home]];
      try { cp.spawn(cmd[0], cmd[1], { stdio: 'ignore', detached: true }).on('error', () => {}).unref(); } catch (e) {}
    }
  }));
}

// ---- E-mail check:  node form-server.js --mail-test you@example.com   (prints how mail is set up + checks the DNS of the sender domain + sends one test mail) ----
async function mailTest(to) {
  const m = createMailer(__dirname), d = m.describe(), say = s => console.log('  ' + s);
  console.log('\n  === Web Maker e-mail test ===');
  if (!m.configured()) { say('Mail is NOT set up. Missing: ' + m.missing().join(', ') + '   (file: ' + m.file() + ')'); return; }
  say('Mail server  : ' + d.host + ':' + d.port + (d.secure ? ' (SSL)' : ' (STARTTLS)'));
  say('Login        : ' + (d.user || '(none)') + (d.passSet ? '  (password set)' : '  (NO PASSWORD SET)'));
  say('Sent as      : ' + d.from);
  const dom = (/<([^>]+)>/.exec(d.from) ? /<([^>]+)>/.exec(d.from)[1] : d.from).split('@')[1] || '';
  if (/(gmail|googlemail|outlook|office365|hotmail|live|yahoo)\.com$/i.test(d.host)) {
    say('Type         : a free ' + d.host + ' account. The provider signs the mail (SPF/DKIM) but Gmail still judges AUTOMATIC mail from a free account sent to many strangers as spam.');
    say('BEST FIX     : send through a mail service with YOUR OWN domain (Brevo, SendGrid, Mailgun, Amazon SES, Resend ...), then fill SMTP_HOST / SMTP_USER / SMTP_PASSWORD / MAIL_FROM in mail.env.');
  } else {
    const dns = require('dns').promises, lim = p => Promise.race([p, new Promise((_, r) => setTimeout(() => r(new Error('timeout')), 4000))]);
    const txt = async n => { try { return (await lim(dns.resolveTxt(n))).map(a => a.join('')); } catch (e) { return []; } };
    const cname = async n => { try { return await lim(dns.resolveCname(n)); } catch (e) { return []; } };
    const spf = (await txt(dom)).filter(t => /^v=spf1/i.test(t)), dmarc = (await txt('_dmarc.' + dom)).filter(t => /^v=DMARC1/i.test(t));
    const dk = []; for (const sel of ['default', 'google', 'selector1', 'selector2', 's1', 's2', 'k1', 'k2', 'mail', 'mandrill', 'brevo1', 'brevo2', 'mxvault', 'dkim', 'smtp', 'resend', 'sendgrid', 'em']) { if ((await txt(sel + '._domainkey.' + dom)).length || (await cname(sel + '._domainkey.' + dom)).length) dk.push(sel); }
    say('SPF   (' + dom + ')           : ' + (spf.length ? 'found  ' + spf[0].slice(0, 90) : 'MISSING  -> mail from this domain goes to Spam'));
    say('DKIM  (_domainkey.' + dom + ') : ' + (dk.length ? 'found (' + dk.join(', ') + ')' : 'not found for common selector names  -> turn on DKIM at your mail host and add the DNS record it gives you'));
    say('DMARC (_dmarc.' + dom + ')    : ' + (dmarc.length ? 'found  ' + dmarc[0].slice(0, 90) : 'MISSING  -> add TXT  v=DMARC1; p=none'));
  }
  if (!to || !/@/.test(to)) { say('To send a test mail:  node form-server.js --mail-test you@gmail.com'); return; }
  try { await m.send({ to, subject: 'Test code from ' + String(readSettings().title || 'your website'), text: 'Hello,\r\n\r\nThis is a test message.\r\n\r\nYour test code is:\r\n\r\n    123456\r\n' }); say('Test mail accepted by the mail server -> now check the inbox AND Spam of ' + to + '.'); say('If it is in Spam: open it, click the three dots > "Show original" and look at SPF / DKIM / DMARC (PASS or FAIL).'); }
  catch (e) { say('FAILED: ' + e.message); }
}

module.exports = { AUTH_DIR, buildXlsx, readXlsx, emptyWorkbook, appendSubmission, FIXED_HEADERS, XLSX_NAME, TXT_NAME, DATA_DIR };

if (require.main === module) { const i = process.argv.indexOf('--mail-test'); if (i >= 0) mailTest(process.argv[i + 1]).then(() => setTimeout(() => process.exit(0), 300)); else startServer(); }