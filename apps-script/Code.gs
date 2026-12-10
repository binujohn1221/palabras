/**
 * Palabras backend — Google Apps Script + Google Sheet (multi-user)
 *
 * SETUP
 * 1. Create a new Google Sheet (e.g. "Palabras Progress").
 * 2. Extensions → Apps Script. Replace the contents of Code.gs with this file. Save.
 * 3. In the editor, pick the function "setup" in the toolbar and click Run once.
 *    Authorize when asked. This creates the tabs.
 * 4. In the sheet's "Users" tab, add one row per person: username | password | name
 *    Passwords are replaced with a scrambled (hashed) version as soon as you type them.
 * 5. Deploy → New deployment → type "Web app"
 *      Execute as: Me
 *      Who has access: Anyone
 *    Copy the Web app URL (ends in /exec).
 *
 * TABS
 *   Users       – username | password | name. Add/remove people here. To reset a
 *                 password, just type a new one over the scrambled text.
 *   Profile     – per user: XP, streak and settings
 *   Progress    – per user: one row per word practiced (box 0–5, right/wrong, last seen)
 *   MyWords     – per user: their own words (user | spanish | english). Editable.
 *   SharedWords – spanish | english. Everyone sees these as the "Shared Words" deck.
 */

const TOKEN_DAYS = 180;
const H = {
  Users: ['username', 'password', 'name'],
  Profile: ['user', 'key', 'value'],
  Progress: ['user', 'id', 'deck', 'spanish', 'english', 'box (0-5)', 'right', 'wrong', 'last_seen'],
  MyWords: ['user', 'spanish', 'english'],
  SharedWords: ['spanish', 'english']
};

function setup() {
  Object.keys(H).forEach(n => sheet(n));
  SpreadsheetApp.getActive().toast('Palabras tabs are ready. Add people in the Users tab.');
}

function doGet() {
  return json({ ok: true, app: 'palabras' });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return json({ ok: false, error: 'bad request' });
  }
  try {
    if (req.action === 'login') return json(login(req.user, req.pass));
    const user = userForToken(req.token);
    if (!user) return json({ ok: false, error: 'auth' });
    if (req.action === 'load') return json({ ok: true, data: loadData(user) });
    if (req.action === 'save') return json(saveData(user, req.data || {}));
    if (req.action === 'logout') { dropToken(req.token); return json({ ok: true }); }
    if (req.action === 'readkey') return json({ ok: true, key: PropertiesService.getScriptProperties().getProperty('READING_KEY') });
    if (req.action === 'setkey') return json(setReadingKey(req.key));
    return json({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json({ ok: false, error: String((err && err.message) || err) });
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- Users & auth ---------------- */

function pwHash(user, pass) {
  return 'sha256:' + Utilities.base64Encode(Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256, String(user).trim().toLowerCase() + ':' + String(pass), Utilities.Charset.UTF_8));
}

// Scramble a password the moment it's typed into the Users tab
function onEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== 'Users' || e.range.getRow() < 2) return;
    hashUsersTab();
  } catch (err) {}
}

function hashUsersTab() {
  const sh = sheet('Users');
  const data = rows(sh);
  data.forEach((r, i) => {
    const u = String(r[0] || '').trim(), p = String(r[1] || '');
    if (u && p && p.indexOf('sha256:') !== 0) sh.getRange(i + 2, 2).setValue(pwHash(u, p));
  });
}

function login(user, pass) {
  hashUsersTab(); // in case a password was pasted in without triggering onEdit
  const u = String(user || '').trim().toLowerCase();
  const row = rows(sheet('Users')).find(r => String(r[0] || '').trim().toLowerCase() === u);
  if (!u || !row || String(row[1]) !== pwHash(u, pass || '')) {
    Utilities.sleep(1500); // slow down guessing
    return { ok: false, error: 'Wrong username or password' };
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  withLock(() => {
    const props = PropertiesService.getScriptProperties();
    const now = Date.now();
    const tokens = JSON.parse(props.getProperty('TOKENS') || '{}');
    Object.keys(tokens).forEach(k => { if (!tokens[k] || tokens[k].exp < now) delete tokens[k]; });
    tokens[tokHash(token)] = { u: u, exp: now + TOKEN_DAYS * 864e5 };
    const keep = {};
    Object.keys(tokens).sort((a, b) => tokens[b].exp - tokens[a].exp).slice(0, 100).forEach(k => { keep[k] = tokens[k]; });
    props.setProperty('TOKENS', JSON.stringify(keep));
  });
  return { ok: true, token: token, user: u, name: String(row[2] || row[0]) };
}

function userForToken(token) {
  if (!token) return null;
  const tokens = JSON.parse(PropertiesService.getScriptProperties().getProperty('TOKENS') || '{}');
  const t = tokens[tokHash(token)];
  if (!t || t.exp < Date.now()) return null;
  // removed from the Users tab → no longer allowed in
  const exists = rows(sheet('Users')).some(r => String(r[0] || '').trim().toLowerCase() === t.u);
  return exists ? t.u : null;
}

function dropToken(token) {
  withLock(() => {
    const props = PropertiesService.getScriptProperties();
    const tokens = JSON.parse(props.getProperty('TOKENS') || '{}');
    delete tokens[tokHash(token)];
    props.setProperty('TOKENS', JSON.stringify(tokens));
  });
}

function tokHash(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8));
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------------- Reading encryption key ----------------
 * Readings on GitHub are encrypted. The private key that unlocks them is created
 * in your browser (Reading → Set up encryption) and kept here, in Script properties
 * as READING_KEY. Only logged-in users can get it. It can be set once; to replace it,
 * delete READING_KEY in Project Settings → Script properties first.
 */
function setReadingKey(key) {
  return withLock(() => {
    const props = PropertiesService.getScriptProperties();
    if (props.getProperty('READING_KEY')) return { ok: false, error: 'A reading key is already set' };
    if (!key || typeof key !== 'string' || key.length > 10000) return { ok: false, error: 'bad key' };
    props.setProperty('READING_KEY', key);
    return { ok: true };
  });
}

/* ---------------- Sheet helpers ---------------- */

function sheet(name) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, H[name].length).setValues([H[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, Math.max(sh.getLastColumn(), 1)).getValues();
}

// Replace one user's rows in a per-user tab, leaving everyone else's alone
function replaceUserRows(name, user, newRows) {
  const sh = sheet(name), width = H[name].length;
  const others = rows(sh).filter(r => String(r[0]).trim().toLowerCase() !== user && String(r[0]).trim() !== '')
    .map(r => r.slice(0, width));
  const all = others.concat(newRows.map(r => [user].concat(r)));
  all.sort((a, b) => String(a[0]).localeCompare(String(b[0])));
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, width).clearContent();
  if (all.length) sh.getRange(2, 1, all.length, width).setValues(all);
}

/* ---------------- Data ---------------- */

function readUser(user) {
  const mine = r => String(r[0]).trim().toLowerCase() === user;
  const profile = {};
  rows(sheet('Profile')).filter(mine).forEach(r => {
    if (!r[1]) return;
    try { profile[r[1]] = JSON.parse(r[2]); } catch (e) { profile[r[1]] = r[2]; }
  });
  const srs = {}, meta = {};
  rows(sheet('Progress')).filter(mine).forEach(r => {
    if (!r[1]) return;
    const t = r[8] instanceof Date ? r[8].getTime() : (Number(r[8]) || 0);
    srs[r[1]] = { b: Number(r[5]) || 0, r: Number(r[6]) || 0, w: Number(r[7]) || 0, t: t };
    meta[r[1]] = [r[2], r[3], r[4]];
  });
  const words = rows(sheet('MyWords')).filter(mine)
    .filter(r => String(r[1]).trim() && String(r[2]).trim())
    .map(r => String(r[1]).trim() + ' = ' + String(r[2]).trim()).join('\n');
  return { profile: profile, srs: srs, meta: meta, mine: words };
}

function sharedWords() {
  return rows(sheet('SharedWords'))
    .filter(r => String(r[0]).trim() && String(r[1]).trim())
    .map(r => String(r[0]).trim() + ' = ' + String(r[1]).trim()).join('\n');
}

function loadData(user) {
  const d = readUser(user);
  return { profile: d.profile, srs: d.srs, mine: d.mine, shared: sharedWords(), user: user };
}

function saveData(user, d) {
  return withLock(() => {
    const cur = readUser(user);
    const replace = !!d.replace; // "Reset progress" from the app

    // Progress: keep whichever copy of each word is newer
    const srs = replace ? {} : cur.srs;
    const meta = cur.meta;
    Object.keys(d.srs || {}).forEach(id => {
      const n = d.srs[id];
      if (replace || !srs[id] || (n.t || 0) >= (srs[id].t || 0)) srs[id] = n;
    });
    Object.keys(d.meta || {}).forEach(id => { meta[id] = d.meta[id]; });

    // Profile: settings from the device, XP never goes down, newest streak wins
    const p = Object.assign({}, cur.profile, d.profile || {});
    if (!replace) {
      p.xp = Math.max(Number(cur.profile.xp) || 0, Number((d.profile || {}).xp) || 0);
      const cl = cur.profile.last || '', dl = (d.profile || {}).last || '';
      if (cl > dl) { p.last = cl; p.days = cur.profile.days; }
    }

    replaceUserRows('Profile', user, Object.keys(p).map(k => [k, JSON.stringify(p[k])]));
    replaceUserRows('Progress', user, Object.keys(srs).map(id => {
      const s = srs[id], m = meta[id] || ['', '', ''];
      return [id, m[0], m[1], m[2], s.b || 0, s.r || 0, s.w || 0, s.t ? new Date(s.t) : ''];
    }));
    if (typeof d.mine === 'string') {
      replaceUserRows('MyWords', user, d.mine.split('\n').map(l => l.trim()).filter(Boolean).map(l => {
        const parts = l.split(/\s*[=|\t]\s*/);
        return parts.length >= 2 ? [parts[0], parts.slice(1).join(' ')] : null;
      }).filter(Boolean));
    }
    return { ok: true, savedAt: Date.now() };
  });
}
