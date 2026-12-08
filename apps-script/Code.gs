/**
 * Palabras backend — Google Apps Script + Google Sheet
 *
 * SETUP
 * 1. Create a new Google Sheet (e.g. "Palabras Progress").
 * 2. Extensions → Apps Script. Replace the contents of Code.gs with this file. Save.
 * 3. Project Settings (gear icon) → Script properties → Add:
 *      USERNAME = the username you want
 *      PASSWORD = the password you want
 * 4. Deploy → New deployment → type "Web app"
 *      Execute as: Me
 *      Who has access: Anyone
 *    Authorize when asked, then copy the Web app URL (ends in /exec).
 *
 * The sheet gets three tabs automatically:
 *   Profile  – XP, streak and settings
 *   Progress – one row per word you've practiced (box 0–5, right/wrong counts, last seen)
 *   MyWords  – your own words (Spanish | English). You can edit this tab directly.
 */

const TOKEN_DAYS = 180;
const PROG_HEADERS = ['id', 'deck', 'spanish', 'english', 'box (0-5)', 'right', 'wrong', 'last_seen'];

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
    if (!checkToken(req.token)) return json({ ok: false, error: 'auth' });
    if (req.action === 'load') return json({ ok: true, data: loadData() });
    if (req.action === 'save') return json(saveData(req.data || {}));
    if (req.action === 'logout') { dropToken(req.token); return json({ ok: true }); }
    return json({ ok: false, error: 'unknown action' });
  } catch (err) {
    return json({ ok: false, error: String((err && err.message) || err) });
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------------- Auth ---------------- */

function login(user, pass) {
  const props = PropertiesService.getScriptProperties();
  const U = props.getProperty('USERNAME');
  const PW = props.getProperty('PASSWORD');
  if (!U || !PW) return { ok: false, error: 'Server not set up: add USERNAME and PASSWORD in Script properties' };
  const userOk = String(user || '').trim().toLowerCase() === U.trim().toLowerCase();
  const passOk = hash(String(pass || '')) === hash(PW);
  if (!userOk || !passOk) {
    Utilities.sleep(1500); // slow down guessing
    return { ok: false, error: 'Wrong username or password' };
  }
  const token = Utilities.getUuid() + Utilities.getUuid();
  withLock(() => {
    const now = Date.now();
    const tokens = JSON.parse(props.getProperty('TOKENS') || '{}');
    Object.keys(tokens).forEach(k => { if (tokens[k] < now) delete tokens[k]; });
    tokens[hash(token)] = now + TOKEN_DAYS * 864e5;
    const keep = {};
    Object.keys(tokens).sort((a, b) => tokens[b] - tokens[a]).slice(0, 20).forEach(k => { keep[k] = tokens[k]; });
    props.setProperty('TOKENS', JSON.stringify(keep));
  });
  return { ok: true, token: token };
}

function checkToken(token) {
  if (!token) return false;
  const tokens = JSON.parse(PropertiesService.getScriptProperties().getProperty('TOKENS') || '{}');
  const exp = tokens[hash(token)];
  return !!exp && exp > Date.now();
}

function dropToken(token) {
  withLock(() => {
    const props = PropertiesService.getScriptProperties();
    const tokens = JSON.parse(props.getProperty('TOKENS') || '{}');
    delete tokens[hash(token)];
    props.setProperty('TOKENS', JSON.stringify(tokens));
  });
}

function hash(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8));
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ---------------- Data ---------------- */

function sheet(name, headers) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}

function readAll() {
  const profile = {};
  rows(sheet('Profile', ['key', 'value'])).forEach(r => {
    if (!r[0]) return;
    try { profile[r[0]] = JSON.parse(r[1]); } catch (e) { profile[r[0]] = r[1]; }
  });
  const srs = {}, meta = {};
  rows(sheet('Progress', PROG_HEADERS)).forEach(r => {
    if (!r[0]) return;
    const t = r[7] instanceof Date ? r[7].getTime() : (Number(r[7]) || 0);
    srs[r[0]] = { b: Number(r[4]) || 0, r: Number(r[5]) || 0, w: Number(r[6]) || 0, t: t };
    meta[r[0]] = [r[1], r[2], r[3]];
  });
  const mine = rows(sheet('MyWords', ['spanish', 'english']))
    .filter(r => String(r[0]).trim() && String(r[1]).trim())
    .map(r => String(r[0]).trim() + ' = ' + String(r[1]).trim())
    .join('\n');
  return { profile: profile, srs: srs, meta: meta, mine: mine };
}

function loadData() {
  const d = readAll();
  return { profile: d.profile, srs: d.srs, mine: d.mine };
}

function saveData(d) {
  return withLock(() => {
    const cur = readAll();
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

    // Write Profile
    const ps = sheet('Profile', ['key', 'value']);
    if (ps.getLastRow() > 1) ps.getRange(2, 1, ps.getLastRow() - 1, 2).clearContent();
    const prow = Object.keys(p).map(k => [k, JSON.stringify(p[k])]);
    if (prow.length) ps.getRange(2, 1, prow.length, 2).setValues(prow);

    // Write Progress
    const gs = sheet('Progress', PROG_HEADERS);
    if (gs.getLastRow() > 1) gs.getRange(2, 1, gs.getLastRow() - 1, PROG_HEADERS.length).clearContent();
    const grow = Object.keys(srs).map(id => {
      const s = srs[id], m = meta[id] || ['', '', ''];
      return [id, m[0], m[1], m[2], s.b || 0, s.r || 0, s.w || 0, s.t ? new Date(s.t) : ''];
    });
    if (grow.length) gs.getRange(2, 1, grow.length, PROG_HEADERS.length).setValues(grow);

    // Write MyWords
    if (typeof d.mine === 'string') {
      const ms = sheet('MyWords', ['spanish', 'english']);
      if (ms.getLastRow() > 1) ms.getRange(2, 1, ms.getLastRow() - 1, 2).clearContent();
      const mrow = d.mine.split('\n').map(l => l.trim()).filter(Boolean).map(l => {
        const parts = l.split(/\s*[=|\t]\s*/);
        return parts.length >= 2 ? [parts[0], parts.slice(1).join(' ')] : null;
      }).filter(Boolean);
      if (mrow.length) ms.getRange(2, 1, mrow.length, 2).setValues(mrow);
    }

    return { ok: true, savedAt: Date.now() };
  });
}
