/**
 * Sales Ledger backend (Google Apps Script, bound to a Google Sheet).
 * No data and no passwords in this file. Data lives in the sheet; run setup() once (see Seed.gs).
 * Deploy as Web app: Execute as = Me, Who has access = Anyone. Every call still needs a login token.
 */
const SECS_ = ['sales', 'expense', 'cash', 'card', 'transfer', 'disc'];
const P_ = () => PropertiesService.getScriptProperties();
const SHEET_ = n => {
  const ss = SpreadsheetApp.openById(P_().getProperty('SSID'));
  let sh = ss.getSheetByName(n);
  if (!sh && HEAD_[n]) { sh = ss.insertSheet(n); sh.getRange(1, 1, 1, HEAD_[n].length).setValues([HEAD_[n]]).setFontWeight('bold'); sh.setFrozenRows(1); if (n === 'wages' || n === 'deductions' || n === 'costs' || n === 'shifts') sh.getRange('A:A').setNumberFormat('@'); if (n === 'deductions') sh.getRange('E:E').setNumberFormat('@'); if (n === 'intake_req') sh.getRange('A:E').setNumberFormat('@'); }
  return sh;
};
const HEAD_ = {
  entries: ['id', 'br', 'date', 'sec', 'cat', 'amt', 'ref', 'note', 'updated_at', 'updated_by', 'file'],
  cats: ['br', 'sec', 'label', 'counted', 'grp'],
  meta: ['br', 'json'],
  users: ['username', 'name', 'role', 'br', 'must_change', 'salt', 'hash'],
  items: ['entry', 'br', 'date', 'supplier', 'item', 'qty', 'amt', 'cat'],
  wages: ['week', 'br', 'name', 'nick', 'mode', 'award', 'restricted', 'ordH', 'ordR', 'satH', 'satR', 'sunH', 'sunR', 'otH', 'otR', 'dayN', 'dayR', 'stp', 'stpReal', 'paid', 'note', 'realH', 'cashH', 'cashR', 'rent', 'adjH', 'ot2H', 'ot2R'],
  deductions: ['week', 'br', 'name', 'amount', 'apply_week', 'status', 'note'],
  shifts: ['week', 'br', 'name', 'json'],   // admin-only: timesheet detail per staff and week; json = {Mon:[{w:[in,out], r1:[in,out], r2:[in,out], m:[in,out]}], ...}
  costs: ['week', 'br', 'rent', 'leave', 'super', 'note'],   // admin-only estimated overheads per branch and week (premises rent, annual leave accrual, super)
  checks: ['entry', 'br', 'amt', 'checked_by', 'checked_at', 'phys', 'digital', 'acc', 'pstat', 'dstat', 'log'],   // pstat/dstat: '' | 'ok' (read and confirmed) | 'issue' | 'na' (digital only); log: one issue per line
  payees: ['br', 'supplier', 'account_name', 'bsb', 'acct', 'ref_mode', 'fixed_ref', 'bpay_biller', 'bpay_crn', 'note'],
  payers: ['entity', 'branches', 'bsb', 'acct'],
  staff: ['key', 'first', 'middle', 'last', 'gender', 'dob', 'email', 'phone', 'position', 'visa', 'address', 'tfn', 'bsb', 'acct', 'passport', 'super_abn', 'super_usi', 'super_acct', 'submitted', 'n_resp'],   // admin only: staff details taken from the Tax form responses
  intake_req: ['at', 'by', 'week', 'br', 'kind', 'status', 'result'],   // "Read from Drive" requests from the Intake panel, waiting for Claude (status: queued | done | issue)
  pending: ['id', 'br', 'file', 'name', 'mime', 'at', 'by', 'sec', 'note', 'status', 'result'],   // manager uploads (invoices / receipts) waiting for Claude to read and register them
  digital: ['msg', 'att', 'date', 'supplier', 'inv_no', 'total', 'items', 'to', 'subject', 'from', 'file', 'mail_date', 'got', 'err'],
  datacenter: ['week', 'month', 'br', 'total', 'card', 'cash', 'expense', 'wage', 'net', 'cats']   // admin-only: weekly branch totals per month file (FY 2026-27 from the Drive 26-27FY Integrated Sales Reports); month = the month file the week sits in
};

function doGet() { return out_({ ok: true, service: 'sales-ledger' }); }

function doPost(e) {
  let r;
  try {
    const b = JSON.parse(e.postData.contents);
    r = route_(b);
  } catch (err) {
    r = { error: String(err && err.message || err) };
  }
  return out_(r);
}
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function route_(b) {
  if (b.a === 'login') return login_(b);
  const me = auth_(b.t);
  if (b.a === 'load') return load_(me);
  if (b.a === 'sync') return withLock_(() => sync_(me, b));
  if (b.a === 'chk') return withLock_(() => chk_(me, b));
  if (b.a === 'inv') return withLock_(() => inv_(me, b));
  if (b.a === 'mail') return withLock_(() => mail_(me, b));
  if (b.a === 'shift_save') return withLock_(() => shiftSave_(me, b));
  if (b.a === 'wage_save') return withLock_(() => wageSave_(me, b));
  if (b.a === 'chpw') return withLock_(() => chpw_(me, b));
  if (b.a === 'mgr_gate') return mgrGate_(me, b);
  if (b.a === 'mgr_set') return withLock_(() => mgrSet_(me, b));
  if (b.a === 'inv_read') return invRead_(me, b);
  if (b.a === 'up_submit') return withLock_(() => upSubmit_(me, b));
  if (b.a === 'inv_img') return invImg_(me, b);
  if (b.a === 'intake') return intake_(me, b);
  if (b.a === 'intake_read') return withLock_(() => intakeRead_(me, b));
  throw new Error('Unknown action');
}
function withLock_(fn) {
  const l = LockService.getScriptLock(); l.waitLock(25000);
  try { return fn(); } finally { l.releaseLock(); }
}

/* ---------- sheet helpers ---------- */
function read_(name) {
  const sh = SHEET_(name), n = sh.getLastRow(), h = HEAD_[name];
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, h.length).getValues().map(v => { const o = {}; h.forEach((k, i) => o[k] = v[i]); return o; });
}
const canSee_ = (me, br) => me.role === 'admin' || me.br === br;

/* ---------- auth ---------- */
const hex_ = bytes => bytes.map(x => ('0' + (x & 255).toString(16)).slice(-2)).join('');
function hashPw_(pw, salt) {
  let h = salt + pw;
  for (let i = 0; i < 200; i++) h = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt));
  return h;
}
function sign_(s) { return hex_(Utilities.computeHmacSha256Signature(s, P_().getProperty('SECRET'))); }
function userRow_(username) {
  const sh = SHEET_('users'), n = sh.getLastRow();
  if (n < 2) return null;
  const vals = sh.getRange(2, 1, n - 1, 7).getValues();
  for (let i = 0; i < vals.length; i++) if (String(vals[i][0]).toLowerCase() === username) {
    const v = vals[i];
    return { row: i + 2, username: v[0], name: v[1], role: v[2], br: v[3] || null, must_change: v[4] === true || v[4] === 'TRUE', salt: v[5], hash: v[6] };
  }
  return null;
}
function token_(u) {
  const payload = u.username + '|' + (Date.now() + 30 * 864e5) + '|' + String(u.hash).slice(0, 10);
  return Utilities.base64EncodeWebSafe(payload) + '.' + sign_(payload);
}
function auth_(t) {
  if (!t || typeof t !== 'string' || t.indexOf('.') < 0) throw new Error('AUTH');
  const [p64, sig] = t.split('.');
  let payload;
  try { payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(p64)).getDataAsString(); } catch (e) { throw new Error('AUTH'); }
  if (sign_(payload) !== sig) throw new Error('AUTH');
  const [name, exp, hp] = payload.split('|');
  if (+exp < Date.now()) throw new Error('AUTH');
  const u = userRow_(name);
  if (!u || String(u.hash).slice(0, 10) !== hp) throw new Error('AUTH');
  return u;
}
function pub_(u) { return { id: u.username, username: u.username, name: u.name, role: u.role, br: u.br, must_change: u.must_change }; }
function login_(b) {
  const name = String(b.u || '').trim().toLowerCase(), cache = CacheService.getScriptCache(), k = 'fail:' + name;
  if (+(cache.get(k) || 0) >= 8) throw new Error('Too many attempts. Try again in 15 minutes.');
  const u = name ? userRow_(name) : null;
  if (!u || hashPw_(String(b.p || ''), u.salt) !== u.hash) {
    cache.put(k, String(+(cache.get(k) || 0) + 1), 900);
    Utilities.sleep(800);
    throw new Error('Wrong user ID or password.');
  }
  cache.remove(k);
  return { token: token_(u), me: pub_(u) };
}
function chpw_(me, b) {
  const np = String(b.np || '');
  if (np.length < 8) throw new Error('Use at least 8 characters.');
  if (np === '1234') throw new Error('Choose a different password.');
  const salt = Utilities.getUuid(), hash = hashPw_(np, salt);
  SHEET_('users').getRange(me.row, 5, 1, 3).setValues([[false, salt, hash]]);
  return { token: token_({ username: me.username, hash }), me: pub_({ ...me, must_change: false }) };
}

/* ---------- manager password management (admin only, behind a page code) ---------- */
function mgrGate_(me, b) {
  if (me.role !== 'admin') throw new Error('Admin only.');
  const cache = CacheService.getScriptCache(), k = 'mgrfail:' + me.username;
  if (+(cache.get(k) || 0) >= 8) throw new Error('Too many attempts. Try again in 15 minutes.');
  const code = P_().getProperty('PWGATE') || '1234';
  if (String(b.gate || '') !== code) { cache.put(k, String(+(cache.get(k) || 0) + 1), 900); Utilities.sleep(800); throw new Error('Wrong code.'); }
  cache.remove(k);
  return { ok: true };
}
function mgrSet_(me, b) {
  mgrGate_(me, b);
  const un = String(b.user || '').trim().toLowerCase(), np = String(b.np || '');
  const u = userRow_(un);
  if (!u || u.role === 'admin') throw new Error('Manager account not found.');
  if (np.length < 4) throw new Error('Use at least 4 characters.');
  const salt = Utilities.getUuid(), hash = hashPw_(np, salt);
  SHEET_('users').getRange(u.row, 5, 1, 3).setValues([[b.must_change !== false, salt, hash]]);
  return { ok: true, user: u.username, must_change: b.must_change !== false };
}

/* Manager uploads: the file is filed in the branch folder and queued; Claude reads it and registers it later. */
function upSubmit_(me, b) {
  const br = String(b.br || '');
  if (!canSee_(me, br) || !/^[A-Z]{2}$/.test(br)) throw new Error('Not allowed for branch ' + br);
  const mime = String(b.mime || ''), data = String(b.data || '');
  if (!EXT_[mime]) throw new Error('Use a JPG, PNG or PDF file.');
  if (data.length > 9e6) throw new Error('The file is too large. Take the photo again or use a smaller file.');
  const kind = b.kind === 'sales' ? 'sales' : 'inv';
  const sec = kind === 'sales' ? 'sales' : (['expense', 'cash', 'card'].indexOf(b.sec) >= 0 ? b.sec : 'expense');
  const stamp = Utilities.formatDate(new Date(), 'Australia/Sydney', 'yyyyMMdd-HHmmss');
  const file = sub_(br, kind).createFile(Utilities.newBlob(Utilities.base64Decode(data), mime, (kind === 'sales' ? 'SALES_' : 'INV_') + br + '_' + stamp + '.' + EXT_[mime]));
  file.setDescription(br);
  const id = Date.now(), at = Utilities.formatDate(new Date(), 'Australia/Sydney', "yyyy-MM-dd'T'HH:mm"), note = String(b.note || '').slice(0, 200);
  const sh = SHEET_('pending'), n = sh.getLastRow() + 1;
  sh.getRange(n, 1, 1, HEAD_.pending.length).setValues([[id, br, file.getId(), file.getName(), mime, at, me.username, sec, note, 'pending', '']]);
  return { item: pendOut_({ id, br, name: file.getName(), at, sec, note, status: 'pending', result: '' }) };
}
const pendOut_ = r => ({ id: Number(r.id), br: String(r.br), name: String(r.name), at: String(r.at), sec: String(r.sec), note: String(r.note || ''), status: String(r.status), result: String(r.result || '') });
function pendingOf_(me) {
  return read_('pending').filter(r => canSee_(me, r.br)).slice(-60).map(pendOut_);
}

/* ---------- data ---------- */
function load_(me) {
  const users = read_('users').map(v => ({ username: v.username, name: v.name, role: v.role, br: v.br || null, must_change: v.must_change === true || v.must_change === 'TRUE' }));
  const profiles = (me.role === 'admin' ? users : users.filter(x => x.username === me.username)).map(x => ({ id: x.username, ...x }));
  return {
    me: pub_(me), profiles,
    meta: metaFor_(me),
    cats: read_('cats').filter(r => canSee_(me, r.br)).map(r => ({ br: r.br, sec: r.sec, label: r.label, counted: r.counted === true || r.counted === 'TRUE', grp: String(r.grp || '') })),
    entries: read_('entries').filter(r => canSee_(me, r.br)).map(r => ({ id: r.id, br: r.br, date: String(r.date), sec: r.sec, cat: String(r.cat), amt: Number(r.amt), ref: String(r.ref), note: String(r.note), file: String(r.file || '') })),
    items: itemsOf_(me),
    pay: me.role === 'admin' ? payInfo_() : null,
    checks: me.role === 'admin' ? read_('checks').map(r => ({ id: Number(r.entry), amt: r.amt === '' ? null : Number(r.amt), phys: r.phys === true || r.phys === 'TRUE', digital: r.digital === '' || r.digital === null ? null : Number(r.digital), acc: r.acc === true || r.acc === 'TRUE', pstat: String(r.pstat || ''), dstat: String(r.dstat || ''), log: String(r.log || '') })) : [],
    digital: me.role === 'admin' ? digitalOf_() : [],
    staff: me.role === 'admin' ? staffOf_() : [],
    pending: pendingOf_(me),
    wages: me.role === 'admin' ? wagesOf_(me) : [], hiddenWage: me.role === 'admin' ? hiddenWage_(me) : [], costs: me.role === 'admin' ? read_('costs').map(c => ({ week: String(c.week), br: String(c.br), rent: Number(c.rent) || 0, leave: Number(c.leave) || 0, super: Number(c.super) || 0, note: String(c.note || '') })) : [],
    shifts: me.role === 'admin' ? read_('shifts').map(x => ({ week: String(x.week), br: String(x.br), name: String(x.name), json: String(x.json || '') })) : [],
    datacenter: me.role === 'admin' ? read_('datacenter').map(r => ({ week: String(r.week), month: String(r.month), br: String(r.br), total: Number(r.total), card: Number(r.card), cash: Number(r.cash), expense: Number(r.expense), wage: Number(r.wage), net: Number(r.net), cats: String(r.cats || '') })) : [],
    bankrecon: me.role === 'admin' ? bankRecon_() : null,
    deductions: me.role === 'admin' ? read_('deductions').map(d => ({ week: String(d.week), br: String(d.br), name: String(d.name), amount: Number(d.amount), apply_week: String(d.apply_week), status: String(d.status), note: String(d.note) })) : []
  };
}
/* Bank reconciliation (admin only): raw rows of the sheet tabs recon_ct (sectioned summary) and bank_ct (bank lines). Read-only, kept apart from the sales data. */
function bankRecon_() {
  const ss = SpreadsheetApp.openById(P_().getProperty('SSID')), tz = Session.getScriptTimeZone();
  const grab = n => { const sh = ss.getSheetByName(n); if (!sh || sh.getLastRow() < 1) return []; return sh.getDataRange().getValues().map(r => r.map(v => v instanceof Date ? Utilities.formatDate(v, tz, 'dd/MM/yyyy') : v)); };
  return { recon: grab('recon_ct'), lines: grab('bank_ct'), report: grab('report_ct'), gn: { recon: grab('recon_gn'), lines: grab('bank_gn'), report: grab('report_gn') }, le: { recon: grab('recon_le'), lines: grab('bank_le'), report: grab('report_le') }, ak: { recon: grab('recon_ak'), lines: grab('bank_ak'), report: grab('report_ak') } };
}
/* Staff personal, tax, bank, visa and super details (admin only). Lives only in the sheet. */
function staffOf_() {
  const s = v => String(v === null || v === undefined ? '' : v).replace(/\s+/g, ' ').trim();
  return read_('staff').filter(r => s(r.key)).map(r => ({ key: s(r.key), first: s(r.first), middle: s(r.middle), last: s(r.last), gender: s(r.gender), dob: s(r.dob), email: s(r.email), phone: s(r.phone), position: s(r.position), visa: s(r.visa), address: s(r.address), tfn: s(r.tfn), bsb: s(r.bsb), acct: s(r.acct), passport: s(r.passport), superAbn: s(r.super_abn), superUsi: s(r.super_usi), superAcct: s(r.super_acct), submitted: s(r.submitted), n: Number(r.n_resp) || 1 }));
}
/* Supplier bank details and the owner's paying accounts (admin only). The sheet is the only place they live; they are never in this file or the public repo. */
function payInfo_() {
  const s = v => String(v === null || v === undefined ? '' : v).replace(/\s+/g, ' ').trim();
  return {
    payees: read_('payees').filter(r => s(r.supplier)).map(r => ({ br: s(r.br), supplier: s(r.supplier), name: s(r.account_name), bsb: s(r.bsb), acct: s(r.acct), mode: s(r.ref_mode), ref: s(r.fixed_ref), biller: s(r.bpay_biller), crn: s(r.bpay_crn), note: s(r.note) })),
    payers: read_('payers').filter(r => s(r.entity)).map(r => ({ entity: s(r.entity), branches: s(r.branches).split(',').map(x => x.trim()).filter(Boolean), bsb: s(r.bsb), acct: s(r.acct) }))
  };
}
function sync_(me, b) {
  const up = b.up || [], upC = b.upC || [], del = b.del || [];
  if (up.length > 2000 || upC.length > 1000 || del.length > 2000) throw new Error('Too many changes at once');
  const who = me.username, now = new Date().toISOString();
  for (const e of up) {
    if (!canSee_(me, e.br)) throw new Error('Not allowed for branch ' + e.br);
    if (!SECS_.includes(e.sec) || !isFinite(e.amt) || !/^\d{4}-\d{2}-\d{2}$/.test(e.date) || !isFinite(e.id) || !String(e.cat || '').trim()) throw new Error('Invalid entry');
  }
  for (const e of up) if (e.file && !/^[\w-]{10,}$/.test(String(e.file))) throw new Error('Invalid file');
  const itemsUp = b.items || [];
  for (const it of itemsUp) if (!canSee_(me, it.br) || !isFinite(it.entry) || !Array.isArray(it.lines) || it.lines.length > 200) throw new Error('Invalid items');
  for (const c of upC) if (!canSee_(me, c.br) || !SECS_.includes(c.sec) || !String(c.label || '').trim()) throw new Error('Invalid category');

  // categories
  if (upC.length) {
    const sh = SHEET_('cats'), cur = read_('cats'), idx = {};
    cur.forEach((r, i) => idx[r.br + '|' + r.sec + '|' + r.label] = i + 2);
    const add = [];
    for (const c of upC) {
      const row = idx[c.br + '|' + c.sec + '|' + c.label];
      if (row) sh.getRange(row, 4, 1, 2).setValues([[!!c.counted, String(c.grp || '')]]); else add.push([c.br, c.sec, c.label, !!c.counted, String(c.grp || '')]);
    }
    if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 5).setValues(add);
    sh.getRange(1, 5).setValue('grp');
  }
  // entries
  const sh = SHEET_('entries'), n = sh.getLastRow();
  const col = n > 1 ? sh.getRange(2, 1, n - 1, 2).getValues() : [];   // id, br
  const rowOf = {}, brOf = {};
  col.forEach((v, i) => { rowOf[v[0]] = i + 2; brOf[v[0]] = v[1]; });
  const add = [];
  for (const e of up) {
    const vals = [e.id, e.br, e.date, e.sec, e.cat, Math.round(e.amt * 100) / 100, e.ref || '', e.note || '', now, who, e.file || ''];
    if (rowOf[e.id]) {
      if (!canSee_(me, brOf[e.id])) throw new Error('Not allowed');
      sh.getRange(rowOf[e.id], 1, 1, 11).setValues([vals]);
    } else add.push(vals);
  }
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 11).setValues(add);
  if (up.some(e => e.file)) sh.getRange(1, 11).setValue('file');
  const rows = del.filter(id => rowOf[id] && canSee_(me, brOf[id])).map(id => rowOf[id]).sort((a, b) => b - a);
  rows.forEach(r => sh.deleteRow(r));
  if (itemsUp.length || del.length) saveItems_(me, itemsUp, del);
  return { ok: true, up: up.length, del: rows.length };
}

/* ---------- one-time setup (run from the editor; needs Seed.gs) ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  P_().setProperty('SSID', ss.getId());
  if (!P_().getProperty('SECRET')) P_().setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  for (const name of Object.keys(HEAD_)) {
    let sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, HEAD_[name].length).setValues([HEAD_[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const first = ss.getSheetByName('Sheet1') || ss.getSheetByName('시트1');
  if (first && ss.getSheets().length > 1) ss.deleteSheet(first);
  const E = SHEET_('entries'), C = SHEET_('cats'), M = SHEET_('meta');
  E.getRange('C:C').setNumberFormat('@'); E.getRange('E:E').setNumberFormat('@'); E.getRange('G:H').setNumberFormat('@'); E.getRange('A:A').setNumberFormat('0');
  C.getRange('A:C').setNumberFormat('@');
  if (E.getLastRow() < 2) {
    const m = Object.keys(SEED.meta).map(br => [br, JSON.stringify(SEED.meta[br])]);
    M.getRange(2, 1, m.length, 2).setValues(m);
    const cats = []; Object.keys(SEED.cats).forEach(br => SEED.cats[br].forEach(c => cats.push([br, c.sec, c.label, c.counted])));
    C.getRange(2, 1, cats.length, 4).setValues(cats);
    const now = new Date().toISOString();
    const ents = SEED.entries.map(e => [e.id, e.br, e.date, e.sec, e.cat, e.amt, e.ref || '', e.note || '', now, 'import']);
    E.getRange(2, 1, ents.length, 10).setValues(ents);
  }
  SHEET_('users').getRange('A:G').setNumberFormat('@');
  if (SHEET_('users').getLastRow() < 2) resetUsers();
  Logger.log('Setup done. Entries: ' + (E.getLastRow() - 1));
}
/** Re-creates all accounts from SEED_USERS (data is kept). Also the way to recover a forgotten password. */
function resetUsers() {
  const sh = SHEET_('users');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 7).clearContent();
  const rows = SEED_USERS.map(u => { const salt = Utilities.getUuid(); return [u.username, u.name, u.role, u.br || '', u.must_change, salt, hashPw_(u.pw, salt)]; });
  sh.getRange(2, 1, rows.length, 7).setValues(rows);
  sh.getRange(2, 5, rows.length, 1).setNumberFormat('General');
  sh.getRange(2, 5, rows.length, 1).setValues(rows.map(r => [r[4]]));
}

/** Adds (or resets) the admin account "danny". A random temporary password is written to the execution log;
 *  danny must change it at first login. Existing accounts and data are untouched. */
function addAdminDanny() {
  const sh = SHEET_('users');
  const pw = Utilities.getUuid().replace(/-/g, '').slice(0, 10);
  const salt = Utilities.getUuid();
  const row = ['danny', 'Danny', 'admin', '', true, salt, hashPw_(pw, salt)];
  const n = sh.getLastRow();
  let at = 0;
  if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach((v, i) => { if (v[0] === 'danny') at = i + 2; });
  if (!at) at = n + 1;
  sh.getRange(at, 1, 1, 7).setNumberFormat('@').setValues([row]);
  sh.getRange(at, 5).setNumberFormat('General').setValue(true);
  Logger.log('danny created. Temporary password: ' + pw);
}

/* ---------- invoice photos + AI reading (Drive + Gemini) ---------- */
const ITEM_CATS_ = ['Grocery', 'Drink', 'Liquor', 'Equipment', 'Other'];

function itemsOf_(me) {
  const by = {}, order = [];
  read_('items').forEach(r => {
    if (!canSee_(me, r.br)) return;
    const k = String(r.entry);
    if (!by[k]) { by[k] = { entry: Number(r.entry), br: r.br, date: String(r.date), supplier: String(r.supplier), lines: [] }; order.push(k); }
    by[k].lines.push({ item: String(r.item), qty: r.qty === '' ? null : Number(r.qty), amt: Number(r.amt), cat: String(r.cat) });
  });
  return order.map(k => by[k]);
}
function saveItems_(me, itemsUp, delIds) {
  const sh = SHEET_('items'), n = sh.getLastRow();
  const drop = {};
  (delIds || []).forEach(id => drop[id] = 1);
  itemsUp.forEach(it => drop[it.entry] = 1);
  if (n > 1) {
    const col = sh.getRange(2, 1, n - 1, 2).getValues();   // entry, br
    const rows = [];
    col.forEach((v, i) => { if (drop[v[0]] && canSee_(me, v[1])) rows.push(i + 2); });
    rows.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  }
  const add = [];
  itemsUp.forEach(it => it.lines.forEach(l => add.push([it.entry, it.br, it.date, String(it.supplier || ''), String(l.item || '').slice(0, 200), l.qty === null || l.qty === undefined || l.qty === '' ? '' : Number(l.qty), Math.round(Number(l.amt || 0) * 100) / 100, ITEM_CATS_.includes(l.cat) ? l.cat : 'Other'])));
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, 8).setValues(add);
}
function folder_(br) {
  const p = P_(), id = p.getProperty('INV_' + br);
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  let root = null;
  const rid = p.getProperty('INV_ROOT');
  if (rid) { try { root = DriveApp.getFolderById(rid); } catch (e) {} }
  if (!root) { root = DriveApp.createFolder('Sales Ledger Invoices'); p.setProperty('INV_ROOT', root.getId()); }
  const f = root.createFolder(br);
  p.setProperty('INV_' + br, f.getId());
  return f;
}
/* <branch folder>/Week yyyy-MM-dd (Monday)/Sales | Invoices, created on first use */
function sub_(br, kind) {
  const now = new Date(), dow = (Number(Utilities.formatDate(now, 'Australia/Sydney', 'u')) + 6) % 7;
  const mon = Utilities.formatDate(new Date(now.getTime() - dow * 864e5), 'Australia/Sydney', 'yyyy-MM-dd');
  const get = (parent, name) => { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); };
  return get(get(folder_(br), 'Week ' + mon), kind === 'sales' ? 'Sales' : 'Invoices');
}
const EXT_ = { 'image/jpeg': 'jpg', 'image/png': 'png', 'image/webp': 'webp', 'application/pdf': 'pdf' };
function invRead_(me, b) {
  const br = String(b.br || '');
  if (!canSee_(me, br) || !/^[A-Z]{2}$/.test(br)) throw new Error('Not allowed for branch ' + br);
  const mime = String(b.mime || ''), data = String(b.data || '');
  if (!EXT_[mime]) throw new Error('Use a JPG, PNG or PDF file.');
  if (data.length > 9e6) throw new Error('The file is too large. Take the photo again or use a smaller file.');
  const stamp = Utilities.formatDate(new Date(), 'Australia/Sydney', 'yyyyMMdd-HHmmss');
  const file = folder_(br).createFile(Utilities.newBlob(Utilities.base64Decode(data), mime, br + '_' + stamp + '.' + EXT_[mime]));
  file.setDescription(br);
  const out = { file: { id: file.getId(), name: file.getName() }, parsed: null, perr: '' };
  out.perr = 'Invoices are read by Claude after upload (Upload invoice & receipts). Fill the form by hand.';
  if (out.parsed) {
    const p = out.parsed, clean = x => String(x || '').replace(/[^\w.-]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 30);
    const nm = [br, p.date || stamp, clean(p.supplier), clean(p.invoice_no)].filter(Boolean).join('_') + '.' + EXT_[mime];
    try { file.setName(nm); out.file.name = nm; } catch (e) {}
  }
  return out;
}
function invImg_(me, b) {
  const id = String(b.id || '');
  if (!/^[\w-]{10,}$/.test(id)) throw new Error('Invalid file');
  const f = DriveApp.getFileById(id), br = String(f.getDescription() || '');
  if (!/^[A-Z]{2}$/.test(br) || !canSee_(me, br)) throw new Error('Not allowed');
  return { mime: f.getMimeType(), name: f.getName(), data: Utilities.base64Encode(f.getBlob().getBytes()) };
}
function models_(key) {
  const cache = CacheService.getScriptCache(), pref = P_().getProperty('GEMINI_MODEL');
  let list = cache.get('gem_models');
  list = list ? JSON.parse(list) : null;
  if (!list) {
    list = [];
    try {
      const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200', { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
      if (r.getResponseCode() === 200) {
        list = (JSON.parse(r.getContentText()).models || [])
          .filter(m => (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0)
          .map(m => String(m.name).replace(/^models\//, ''))
          .filter(n => /flash/.test(n) && !/image|tts|audio|live|embed|robotics|computer|native|dialog/.test(n))
          .sort((a, b) => (/preview|exp/.test(a) ? 1 : 0) - (/preview|exp/.test(b) ? 1 : 0) || (/lite/.test(a) ? 1 : 0) - (/lite/.test(b) ? 1 : 0) || (a < b ? 1 : -1))
          .slice(0, 5);
      }
    } catch (e) {}
    if (!list.length) list = ['gemini-2.5-flash', 'gemini-2.5-flash-lite'];
    cache.put('gem_models', JSON.stringify(list), 21600);
  }
  return pref ? [pref].concat(list.filter(x => x !== pref)) : list;
}
function gemini_(mime, b64) {
  const key = P_().getProperty('GEMINI_KEY');
  if (!key) throw new Error('Invoice reading is not set up yet.');
  const T = { type: 'STRING' }, N = { type: 'NUMBER', nullable: true };
  const body = {
    contents: [{ parts: [{ text:
      'You read supplier invoices and shop receipts for a sushi restaurant business in Australia. Copy the data exactly as printed; never guess. ' +
      'Dates are Australian DD/MM/YYYY; output the date as YYYY-MM-DD (empty string if not visible). Amounts are AUD. "total" is the final amount payable including GST. ' +
      '"items" has one entry per printed product line (name cleaned up but recognisable, quantity if shown, amount = line total as printed). ' +
      'Give every item a category: Grocery (food ingredients, fish, rice, vegetables, sauces, supermarket goods), Drink (non-alcoholic drinks), Liquor (alcohol), Equipment (utensils, packaging, cleaning supplies, appliances, repairs), or Other. ' +
      'Skip subtotal, GST, discount and payment lines (do not list them as items).' }, { inline_data: { mime_type: mime, data: b64 } }] }],
    generationConfig: {
      temperature: 0, responseMimeType: 'application/json',
      responseSchema: { type: 'OBJECT', properties: {
        supplier: T, date: T, invoice_no: T, total: N,
        items: { type: 'ARRAY', items: { type: 'OBJECT', properties: { name: T, qty: N, amount: N, category: { type: 'STRING', enum: ITEM_CATS_ } }, required: ['name', 'amount', 'category'] } }
      }, required: ['supplier', 'date', 'invoice_no', 'total', 'items'] }
    }
  };
  let last = '', limited = false;
  for (const m of models_(key)) {
    const r = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + m + ':generateContent', { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: JSON.stringify(body), muteHttpExceptions: true });
    const code = r.getResponseCode(), txt = r.getContentText();
    if (code === 200) {
      let o;
      try { o = JSON.parse(JSON.parse(txt).candidates[0].content.parts[0].text); } catch (e) { last = 'unreadable answer'; continue; }
      P_().setProperty('GEMINI_MODEL', m);
      return norm_(o);
    }
    if (code === 429) limited = true;
    try { last = code + ' ' + JSON.parse(txt).error.message; } catch (e) { last = String(code); }
  }
  if (limited) throw new Error('The free reading limit is used up for now. Enter this invoice by hand, or try again later.');
  throw new Error('Could not read this invoice (' + String(last).slice(0, 140) + ').');
}
function norm_(o) {
  const num = x => (x === null || x === undefined || x === '' || !isFinite(x)) ? null : Math.round(Number(x) * 100) / 100;
  let date = String(o.date || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) date = '';
  return {
    supplier: String(o.supplier || '').trim().slice(0, 80), date: date, invoice_no: String(o.invoice_no || '').trim().slice(0, 40), total: num(o.total),
    items: (Array.isArray(o.items) ? o.items : []).slice(0, 150).map(i => ({ name: String(i.name || '').trim().slice(0, 120), qty: num(i.qty), amt: num(i.amount) || 0, cat: ITEM_CATS_.indexOf(i.category) >= 0 ? i.category : 'Other' })).filter(i => i.name)
  };
}

/** Run once from the editor to grant Drive, Gmail and external-request permissions. */
function authorize() { DriveApp.getRootFolder(); GmailApp.getInboxUnreadCount(); UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=1', { headers: { 'x-goog-api-key': P_().getProperty('GEMINI_KEY') || '' }, muteHttpExceptions: true }); Logger.log('authorized'); }

/* ---------- wages: restricted staff are only ever sent to admins ---------- */
const isRestricted_ = r => r.restricted === true || r.restricted === 'TRUE';
function wagesOf_(me) {
  return read_('wages').filter(r => canSee_(me, r.br) && (me.role === 'admin' || !isRestricted_(r))).map(r => {
    const o = { week: String(r.week), br: String(r.br), name: String(r.name), nick: String(r.nick), mode: String(r.mode), award: String(r.award), restricted: isRestricted_(r), note: String(r.note) };
    ['ordH', 'ordR', 'satH', 'satR', 'sunH', 'sunR', 'otH', 'otR', 'dayN', 'dayR', 'stp', 'stpReal', 'paid', 'realH', 'cashH', 'cashR', 'rent', 'adjH', 'ot2H', 'ot2R'].forEach(k => o[k] = (r[k] === '' || r[k] === undefined || r[k] === null) ? null : Number(r[k]));
    return o;
  });
}
/** Managers only get the combined cost of their restricted staff (needed for wage % of sales), never names or amounts per person. */
function hiddenWage_(me) {
  if (me.role === 'admin') return [];
  const by = {};
  read_('wages').filter(r => r.br === me.br && isRestricted_(r)).forEach(r => { const k = r.br + '|' + r.week; by[k] = (by[k] || 0) + Number(r.stp || 0) + (Number(r.cashH || 0) && Number(r.cashR || 0) ? Number(r.cashH) * Number(r.cashR) : 0) + Number(r.rent || 0); });
  return Object.keys(by).map(k => ({ br: k.split('|')[0], week: k.split('|')[1], cost: Math.round(by[k] * 100) / 100 }));
}

/** Legacy Excel wage rows: managers must not see restricted staff (names or amounts). */
function metaFor_(me) {
  const rows = read_('meta').filter(r => canSee_(me, r.br)).map(r => ({ br: r.br, data: JSON.parse(r.json) }));
  if (me.role === 'admin') return rows;
  rows.forEach(r => { if (r.data) { delete r.data.wages; delete r.data.wageSummary; } });   // managers do not see wages for now
  return rows;
  const bad = {};
  read_('wages').filter(isRestricted_).forEach(r => { bad[String(r.name).trim().toLowerCase()] = 1; });
  rows.forEach(r => { if (r.data && r.data.wages) r.data.wages = r.data.wages.filter(w => !bad[String(w.name).trim().toLowerCase()]); });
  return rows;
}

/** Admin-only invoice check record (one row per invoice in the checks sheet):
 *  amt = the sheet amount that was verified (tick), phys = physical invoice present, digital = amount on the supplier's digital invoice,
 *  acc = a difference between sheet and digital amount was accepted. Fields not sent are left as they are. */
function inv_(me, b) {
  if (me.role !== 'admin') throw new Error('Only admins can check invoices');
  const id = Number(b.id);
  if (!isFinite(id)) throw new Error('Invalid entry');
  const E = SHEET_('entries'), n = E.getLastRow(), ev = n > 1 ? E.getRange(2, 1, n - 1, 6).getValues() : [];
  const ent = ev.find(v => Number(v[0]) === id);
  if (!ent) throw new Error('Entry not found');
  const sh = SHEET_('checks'), m = sh.getLastRow(), rows = [];
  sh.getRange(1, 6, 1, 6).setValues([['phys', 'digital', 'acc', 'pstat', 'dstat', 'log']]);
  let cur = ['', '', '', '', '', '', '', '', '', '', ''];
  if (m > 1) sh.getRange(2, 1, m - 1, 11).getValues().forEach((v, i) => { if (Number(v[0]) === id) { rows.push(i + 2); if (rows.length === 1) cur = v; } });
  const entAmt = Number(ent[5]);
  let amt = cur[2], by = cur[3], at = cur[4], phys = cur[5] === true || cur[5] === 'TRUE', digital = cur[6], acc = cur[7] === true || cur[7] === 'TRUE';
  let pstat = String(cur[8] || ''), dstat = String(cur[9] || ''), log = String(cur[10] || '');
  if ('pstat' in b) pstat = String(b.pstat || '');
  if ('dstat' in b) dstat = String(b.dstat || '');
  if ('log' in b) log = String(b.log || '');
  if ('phys' in b) phys = !!b.phys;
  if ('acc' in b) acc = !!b.acc;
  if ('digital' in b) {
    if (b.digital === null || b.digital === '') { digital = ''; acc = false; }
    else {
      const d = Math.round(Number(b.digital) * 100) / 100;
      if (!isFinite(d) || d < 0) throw new Error('Invalid amount');
      digital = d; if (Math.abs(d - entAmt) < 0.005) { b.tick = true; acc = false; } else { b.tick = false; }
    }
  }
  if ('tick' in b) { if (b.tick) { amt = entAmt; by = me.username; at = new Date().toISOString(); } else { amt = ''; } }
  rows.sort((x, y) => y - x).forEach(r => sh.deleteRow(r));
  if (amt !== '' || phys || digital !== '' || acc || pstat || dstat || log) sh.getRange(sh.getLastRow() + 1, 1, 1, 11).setValues([[id, ent[1], amt, by || me.username, at || new Date().toISOString(), phys, digital, acc, pstat, dstat, log]]);
  return { ok: true };
}
/** Older clients: invoice tick only. */
function chk_(me, b) { return inv_(me, { id: b.id, tick: !!b.on }); }


/* ---------- supplier invoices from the mailbox (admin only) ----------
 * Reads PDF attachments of invoice emails in the Gmail account this script runs as (all branches' invoices arrive there),
 * lets the same reader used for invoice photos extract supplier / number / date / total / lines, and stores one row per PDF
 * in the digital sheet. The app compares these with the ledger. Nothing is sent or deleted in Gmail. */
const MAIL_SKIP_ = 'statement OR reminder OR contract OR "sales order" OR "direct debit" OR employment OR "late letter" OR "safe check" OR rental';
function mail_(me, b) {
  if (me.role !== 'admin') throw new Error('Only admins can read the invoice mailbox');
  const since = /^\d{4}\/\d{2}\/\d{2}$/.test(String(b.since || '')) ? b.since : '2026/10/05';
  const sh = SHEET_('digital'), H = HEAD_.digital;
  sh.getRange('A:E').setNumberFormat('@'); sh.getRange('L:L').setNumberFormat('@');
  if (b.retry) {
    const n0 = sh.getLastRow();
    if (n0 > 1) { const e = sh.getRange(2, 14, n0 - 1, 1).getValues(); for (let i = e.length - 1; i >= 0; i--) if (String(e[i][0] || '')) sh.deleteRow(i + 2); }
  }
  const have = {}, n = sh.getLastRow();
  if (n > 1) sh.getRange(2, 1, n - 1, 2).getValues().forEach(v => { have[v[0] + '|' + v[1]] = 1; });
  const cap = Math.min(Math.max(+b.cap || 6, 1), 12), t0 = Date.now(), sinceMs = new Date(since.replace(/\//g, '-') + 'T00:00:00+10:00').getTime();
  let added = 0, left = 0, errTxt = '', stop = false;
  const threads = GmailApp.search('after:' + since + ' filename:pdf -in:sent -in:trash -in:spam -subject:(' + MAIL_SKIP_ + ')', 0, 100);
  for (const th of threads) {
    if (stop) { left++; continue; }
    for (const msg of th.getMessages()) {
      if (msg.getDate().getTime() < sinceMs) continue;
      const atts = msg.getAttachments({ includeInlineImages: false, includeAttachments: true }).filter(a => /pdf/i.test(a.getContentType()) || /\.pdf$/i.test(a.getName()));
      for (let i = 0; i < atts.length; i++) {
        const key = msg.getId() + '|' + i;
        if (have[key]) continue;
        if (stop || added >= cap || Date.now() - t0 > 200000) { left++; stop = true; continue; }
        let p = null, err = '';
        try { p = gemini_('application/pdf', Utilities.base64Encode(atts[i].getBytes())); } catch (e) { err = String(e && e.message || e); }
        if (!p && /limit is used up/i.test(err)) { errTxt = err; left++; stop = true; continue; }
        const row = [msg.getId(), i, p ? p.date : '', p ? p.supplier : '', p ? p.invoice_no : '', p && p.total !== null ? p.total : '', p ? JSON.stringify(p.items) : '', String(msg.getTo()).slice(0, 300), String(msg.getSubject()).slice(0, 200), String(msg.getFrom()).slice(0, 120), atts[i].getName().slice(0, 120), Utilities.formatDate(msg.getDate(), 'Australia/Sydney', 'yyyy-MM-dd'), new Date().toISOString(), err.slice(0, 200)];
        sh.getRange(sh.getLastRow() + 1, 1, 1, H.length).setValues([row]);
        have[key] = 1; added++;
      }
    }
  }
  return { added, left, err: errTxt, total: Math.max(sh.getLastRow() - 1, 0) };
}
function digitalOf_() {
  return read_('digital').filter(r => r.msg).slice(-500).map(r => {
    let items = [];
    try { items = JSON.parse(r.items || '[]'); } catch (e) {}
    return { id: r.msg + '|' + r.att, date: String(r.date || ''), mail_date: String(r.mail_date || ''), supplier: String(r.supplier || ''), no: String(r.inv_no || ''), total: r.total === '' || r.total === null ? null : Number(r.total), items, to: String(r.to || ''), subject: String(r.subject || ''), file: String(r.file || ''), err: String(r.err || '') };
  });
}


/* ---------- admin edits: timesheet detail and pay rows ---------- */
function rowAt_(sh, h, week, br, name) {
  const n = sh.getLastRow(); if (n < 2) return 0;
  const v = sh.getRange(2, 1, n - 1, 3).getValues(); let at = 0;
  v.forEach((r, i) => { if (String(r[0]) === week && String(r[1]) === br && String(r[2]).trim().toLowerCase() === String(name).trim().toLowerCase()) at = i + 2; });
  return at;
}
function shiftSave_(me, b) {
  if (me.role !== 'admin') throw new Error('Admin only');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(b.week)) || !b.br || !b.name) throw new Error('Invalid timesheet row');
  const json = JSON.stringify(b.days || {}); if (json.length > 40000) throw new Error('Timesheet too large');
  const sh = SHEET_('shifts'); let at = rowAt_(sh, HEAD_.shifts, String(b.week), String(b.br), String(b.name));
  if (!at) { at = Math.max(sh.getLastRow(), 1) + 1; sh.getRange(at, 1, 1, 3).setValues([[String(b.week), String(b.br), String(b.name)]]); }
  sh.getRange(at, 4).setValue(json);
  return { ok: true };
}
function wageSave_(me, b) {
  if (me.role !== 'admin') throw new Error('Admin only');
  const sh = SHEET_('wages'), h = HEAD_.wages, at = rowAt_(sh, h, String(b.week), String(b.br), String(b.name));
  if (!at) throw new Error('Wage row not found');
  const OK = ['ordH', 'ordR', 'satH', 'satR', 'sunH', 'sunR', 'otH', 'otR', 'ot2H', 'ot2R', 'adjH', 'stp', 'note'], f = b.f || {};
  OK.forEach(k => {
    if (!(k in f)) return;
    let v = f[k];
    if (k === 'note') v = String(v || '').slice(0, 1000);
    else { if (v === null || v === '') v = ''; else { v = Number(v); if (!isFinite(v)) throw new Error('Invalid number for ' + k); } }
    sh.getRange(at, h.indexOf(k) + 1).setValue(v);
  });
  return { ok: true };
}


/* ---------- intake status: what is in the Drive week folders (admin only) ---------- */
/* Drive layout: <INTAKE_ROOT>/<BRANCH NAME>/<yyyy.MM.dd-yyyy.MM.dd>/{Timesheet, Sales Summary, Invoices}.
   INTAKE_ROOT = Script Property (folder or shared-drive id); defaults to the AKLE shared drive. The script owner must be able to open it. */
const INTAKE_BR_ = { WT: 'WATERLOO', LE: 'LEICHHARDT', BO: 'BOWRAL', GN: 'GLENORIE', TM: 'TURRAMURRA', CT: 'CAMPBELLTOWN' };
const INTAKE_KIND_ = { ts: /time/i, sales: /sales/i, inv: /invoice/i };
function weekLabel_(week) {
  const d = new Date(week + 'T00:00:00+11:00'), e = new Date(d.getTime() + 6 * 864e5), f = x => Utilities.formatDate(x, 'Australia/Sydney', 'yyyy.MM.dd');
  return f(d) + '-' + f(e);
}
function filesOf_(folder) {
  const out = [], it = folder.getFiles();
  while (it.hasNext() && out.length < 80) {
    const f = it.next();
    out.push({ id: f.getId(), name: f.getName(), mime: f.getMimeType(), size: f.getSize(), at: Utilities.formatDate(f.getDateCreated(), 'Australia/Sydney', "yyyy-MM-dd'T'HH:mm"), url: f.getUrl() });
  }
  return out;
}
function intake_(me, b) {
  if (me.role !== 'admin') throw new Error('Admin only');
  const week = String(b.week || ''); if (!/^\d{4}-\d{2}-\d{2}$/.test(week)) throw new Error('Invalid week');
  const label = weekLabel_(week), out = { week, label, br: {}, req: [], err: '' };
  let root;
  try { root = DriveApp.getFolderById(P_().getProperty('INTAKE_ROOT') || '0AB6pRx0TYfSLUk9PVA'); }
  catch (e) { out.err = 'The script owner cannot open the Drive root folder. Set Script Property INTAKE_ROOT.'; }
  if (root) {
    const bf = {}, it = root.getFolders();
    while (it.hasNext()) { const f = it.next(); bf[f.getName().trim().toUpperCase()] = f; }
    Object.keys(INTAKE_BR_).forEach(br => {
      const o = { folder: false, week: false, ts: [], sales: [], inv: [] }, f = bf[INTAKE_BR_[br]];
      if (f) {
        o.folder = true;
        const wi = f.getFoldersByName(label);
        if (wi.hasNext()) {
          o.week = true;
          const si = wi.next().getFolders();
          while (si.hasNext()) { const sf = si.next(), n = sf.getName(); Object.keys(INTAKE_KIND_).forEach(k => { if (INTAKE_KIND_[k].test(n)) o[k] = o[k].concat(filesOf_(sf)); }); }
        }
      }
      out.br[br] = o;
    });
  }
  out.req = read_('intake_req').filter(r => String(r.week) === week).map(r => ({ at: String(r.at), week: String(r.week), br: String(r.br), kind: String(r.kind), status: String(r.status), result: String(r.result || '') }));
  return out;
}
function intakeRead_(me, b) {
  if (me.role !== 'admin') throw new Error('Admin only');
  const week = String(b.week || ''), br = String(b.br || ''), kind = String(b.kind || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(week) || !INTAKE_BR_[br] || !INTAKE_KIND_[kind]) throw new Error('Invalid request');
  const sh = SHEET_('intake_req'), h = HEAD_.intake_req, n = sh.getLastRow();
  if (n > 1) {
    const v = sh.getRange(2, 1, n - 1, h.length).getValues();
    for (let i = 0; i < v.length; i++) if (String(v[i][2]) === week && v[i][3] === br && v[i][4] === kind && v[i][5] === 'queued') return { ok: true, already: true };
  }
  sh.getRange(n + 1, 1, 1, h.length).setValues([[Utilities.formatDate(new Date(), 'Australia/Sydney', "yyyy-MM-dd'T'HH:mm"), me.username, week, br, kind, 'queued', '']]);
  return { ok: true };
}
