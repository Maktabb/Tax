/**
 * منصة متابعة الضرائب — مكتب محمود سالم للمحاسبة والمراجعة
 * سيرفر Google Apps Script (قاعدة البيانات على Google Sheet + الملفات على Google Drive)
 *
 * خطوات التشغيل باختصار (التفاصيل في ملف دليل التركيب):
 *   1) الصق هذا الملف في مشروع Apps Script جديد.
 *   2) شغّل الدالة setupDatabase مرة واحدة واقبل الصلاحيات، وخذ «كود الإعداد» من السجل (Execution log).
 *   3) انشر المشروع: Deploy > New deployment > Web app
 *        Execute as: Me   |   Who has access: Anyone
 *   4) ضع رابط الـ Web app في ملف index.html (CONFIG.API_URL).
 *
 * الأمان:
 *   - كلمات سر الممولين تُشفَّر داخل المتصفح (AES-256-GCM) بمفتاح الخزنة، والسيرفر والشيت لا يريان إلا نصًا مشفرًا.
 *   - كلمات سر المستخدمين مخزنة كـ Hash مملّح + Pepper سري في خصائص السكربت (ليس في الشيت).
 *   - كل طلب يحتاج Token جلسة، مع قفل مؤقت بعد 5 محاولات دخول خاطئة.
 *   - الشيت والفولدرات تبقى خاصة في Drive حسابك، والممول يحمّل ملفاته عبر السيرفر فقط بعد التحقق.
 */

const VERSION = '1.4.2';

const TABLES = {
  USERS: ['id', 'name', 'username', 'salt', 'hash', 'role', 'perms', 'active', 'createdAt', 'lastLogin'],
  COMPANIES: ['id', 'name', 'ownerName', 'legalForm', 'taxNo', 'fileNo', 'taxOffice', 'activity', 'assignedTo',
    'contactPerson', 'phone', 'phone2', 'email', 'waGroup', 'waLink',
    'regime', 'hasIncome', 'hasVat', 'vatRegDate', 'hasPayroll', 'hasWht', 'hasEinvoice', 'hasEreceipt',
    'dataUpdate', 'dataUpdateDate',
    'crNo', 'crExpiry', 'taxCardNo', 'taxCardExpiry', 'esealExpiry', 'etaSubExpiry',
    'taxBalance', 'balanceDate', 'notes', 'invoiceNotes', 'revenueNotes',
    'portalEnabled', 'portalCodeHash', 'driveFolderId', 'createdAt', 'updatedAt', 'updatedBy',
    'returnFee', 'feeAgreement', 'hasAudit', 'auditNotes', 'vatExpiry',
    'serial', 'activityStatus', 'clientClass', 'services', 'accountantCode', 'trust', 'prevFees', 'prevTaxes', 'taxSystem'],
  CREDS: ['id', 'companyId', 'portal', 'url', 'username', 'secret', 'extra', 'notes', 'updatedAt', 'updatedBy', 'system'],
  FILINGS: ['id', 'companyId', 'type', 'period', 'dueDate', 'status', 'submittedDate', 'revenue', 'salesInvoices',
    'purchases', 'taxDue', 'taxPaid', 'refNo', 'fileId', 'fileName', 'notes', 'sentAt', 'updatedAt', 'updatedBy', 'handling'],
  CLAIMS: ['id', 'companyId', 'title', 'taxType', 'period', 'amount', 'paid', 'dueDate', 'status', 'notes',
    'sentAt', 'createdAt', 'createdBy'],
  EVENTS: ['id', 'companyId', 'title', 'date', 'kind', 'done', 'notes', 'createdBy'],
  HISTORY: ['id', 'companyId', 'topic', 'date', 'text', 'createdAt', 'createdBy'],
  DOCS: ['id', 'companyId', 'title', 'fileId', 'fileName', 'mime', 'size', 'clientVisible', 'uploadedAt', 'uploadedBy'],
  SETTINGS: ['key', 'value'],
  LOG: ['at', 'user', 'action', 'entity', 'entityId', 'details']
};

const SHEET_NAMES = {
  USERS: 'المستخدمون', COMPANIES: 'الشركات', CREDS: 'بيانات_الدخول', FILINGS: 'الإقرارات',
  CLAIMS: 'المطالبات', EVENTS: 'المواعيد', DOCS: 'المستندات', SETTINGS: 'الإعدادات', LOG: 'السجل', HISTORY: 'السجل_التاريخي'
};

// حقول يديرها السيرفر فقط ولا تُكتب من الواجهة
const SERVER_ONLY = {
  COMPANIES: ['portalCodeHash', 'driveFolderId', 'createdAt'],
  USERS: ['salt', 'hash', 'createdAt', 'lastLogin'],
  DOCS: ['fileId', 'fileName', 'mime', 'size', 'uploadedAt', 'uploadedBy']
};

const PERMS = ['viewSecrets', 'autoLogin', 'edit', 'delete', 'claims', 'fees', 'export', 'admin'];
const FEE_KEYS = ['returnFee', 'feeAgreement', 'prevFees'];
const MIN_PW = 4;
const DONE_STATUSES = ['تم التقديم', 'لا يلزم'];
const SESSION_TTL = 21600; // 6 ساعات (أقصى مدة للكاش)

/* ============================ الإعداد لأول مرة ============================ */

function setupDatabase() {
  const p = props();
  if (p.getProperty('SS_ID')) {
    Logger.log('قاعدة البيانات موجودة بالفعل: ' + SpreadsheetApp.openById(p.getProperty('SS_ID')).getUrl());
    Logger.log('كود الإعداد: ' + p.getProperty('SETUP_CODE'));
    return;
  }
  const root = DriveApp.createFolder('منصة متابعة الضرائب');
  const files = root.createFolder('ملفات الشركات');
  const backups = root.createFolder('نسخ احتياطية');
  const s = SpreadsheetApp.create('منصة الضرائب - قاعدة البيانات');
  DriveApp.getFileById(s.getId()).moveTo(root);
  s.setSpreadsheetTimeZone('Africa/Cairo');
  Object.keys(TABLES).forEach(function (t, i) {
    const sheet = i === 0 ? s.getSheets()[0] : s.insertSheet();
    sheet.setName(SHEET_NAMES[t]);
    const cols = TABLES[t];
    sheet.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold')
      .setBackground('#0b1f3a').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, sheet.getMaxRows(), cols.length).setNumberFormat('@');
    sheet.setRightToLeft(true);
  });
  const setupCode = String(Math.floor(100000 + Math.random() * 900000));
  p.setProperties({
    SS_ID: s.getId(), ROOT_ID: root.getId(), FILES_ID: files.getId(), BACKUP_ID: backups.getId(),
    PEPPER: Utilities.getUuid() + Utilities.getUuid(), SETUP_CODE: setupCode
  });
  installTriggers();
  Logger.log('تم إنشاء قاعدة البيانات: ' + s.getUrl());
  Logger.log('كود الإعداد (هتحتاجه أول مرة تفتح المنصة): ' + setupCode);
}

function installTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (tr) {
    if (tr.getHandlerFunction() === 'dailyJob') ScriptApp.deleteTrigger(tr);
  });
  ScriptApp.newTrigger('dailyJob').timeBased().everyDays(1).atHour(8).inTimezone('Africa/Cairo').create();
}

/* ============================ نقطة الدخول ============================ */

function doGet() {
  return out({ ok: true, app: 'tax-platform', version: VERSION });
}

function doPost(e) {
  let req;
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
  catch (err) { return out({ ok: false, error: 'BAD_REQUEST' }); }
  try {
    const res = route(req) || {};
    res.ok = true;
    return out(res);
  } catch (err) {
    return out({ ok: false, error: String((err && err.message) || err) });
  }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

const PUBLIC_ACTIONS = {
  ping: actPing, setup: actSetup, login: actLogin,
  clientLogin: actClientLogin, clientData: actClientData, clientFile: actClientFile, clientChangeCode: actClientChangeCode
};

const PRIVATE_ACTIONS = {
  logout: actLogout, bootstrap: actBootstrap, save: actSave, remove: actRemove, bulkSave: actBulkSave,
  saveUser: actSaveUser, changePassword: actChangePassword, upload: actUpload, getFile: actGetFile,
  setClientCode: actSetClientCode, logReveal: actLogReveal, syncCalendar: actSyncCalendar,
  saveSettings: actSaveSettings, getLog: actGetLog, reencrypt: actReencrypt, resetVault: actResetVault
};

/** ترقية أعمدة الشيتات الموجودة عند تحديث الإصدار (إضافة أعمدة جديدة في النهاية فقط) */
function ensureSchema() {
  const p = props();
  if (!p.getProperty('SS_ID') || p.getProperty('SCHEMA_V') === VERSION) return;
  withLock(function () {
    Object.keys(TABLES).forEach(function (t) {
      let sheet = sh(t);
      if (!sheet) { sheet = SpreadsheetApp.openById(p.getProperty('SS_ID')).insertSheet(SHEET_NAMES[t] || t); sheet.setFrozenRows(1); }
      const cols = TABLES[t];
      if (sheet.getMaxColumns() < cols.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), cols.length - sheet.getMaxColumns());
      sheet.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#0b1f3a').setFontColor('#ffffff');
      sheet.getRange(2, 1, Math.max(sheet.getMaxRows() - 1, 1), cols.length).setNumberFormat('@');
    });
    // ترحيل: حذف الشرطات من أرقام التسجيل القديمة
    try { const fix = readTable('COMPANIES').filter(function (c) { const d = normTax(c.taxNo); return d.length === 9 && d !== c.taxNo; }).map(function (c) { return { id: c.id, taxNo: normTax(c.taxNo) }; }); if (fix.length) upsertMany('COMPANIES', fix); } catch (e) { }
    try { const cs = readTable('COMPANIES').slice().sort(function (a, b) { return String(a.createdAt || '').localeCompare(String(b.createdAt || '')); }); let m = 0; cs.forEach(function (c) { m = Math.max(m, Number(c.serial) || 0); });
      const fx = cs.filter(function (c) { return !c.serial; }).map(function (c) { return { id: c.id, serial: String(++m) }; }); if (fx.length) upsertMany('COMPANIES', fx); } catch (e) { }
    p.setProperty('SCHEMA_V', VERSION);
  });
}

function route(req) {
  ensureSchema();
  const a = String(req.action || '');
  if (PUBLIC_ACTIONS[a]) return PUBLIC_ACTIONS[a](req);
  if (!PRIVATE_ACTIONS[a]) throw new Error('UNKNOWN_ACTION');
  const user = auth(req.token);
  return PRIVATE_ACTIONS[a](req, user);
}

/* ============================ أدوات الشيت ============================ */

function props() { return PropertiesService.getScriptProperties(); }
function ss() {
  const id = props().getProperty('SS_ID');
  if (!id) throw new Error('NOT_SETUP');
  return SpreadsheetApp.openById(id);
}
function sh(t) { return ss().getSheetByName(SHEET_NAMES[t]); }
function nowIso() { return Utilities.formatDate(new Date(), 'Africa/Cairo', "yyyy-MM-dd'T'HH:mm:ss"); }
function todayIso() { return Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd'); }
function newId() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }

function cellStr(v) {
  if (v === null || v === undefined) return '';
  if (v instanceof Date) return Utilities.formatDate(v, 'Africa/Cairo', 'yyyy-MM-dd');
  return String(v);
}
function safeCell(v) {
  const s = cellStr(v);
  return /^[=+@]/.test(s) ? "'" + s : s; // منع تنفيذ معادلات داخل الشيت
}

function readTable(t) {
  const sheet = sh(t), cols = TABLES[t];
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const vals = sheet.getRange(2, 1, last - 1, cols.length).getValues();
  const rows = [];
  vals.forEach(function (r) {
    if (r[0] === '' || r[0] === null) return;
    const o = {};
    cols.forEach(function (c, i) { o[c] = cellStr(r[i]); });
    rows.push(o);
  });
  return rows;
}

/** إضافة/تحديث مجموعة صفوف دفعة واحدة. يرجع الصفوف بعد الحفظ وقائمة الحقول المتغيرة لكل صف */
function upsertMany(t, rows) {
  const sheet = sh(t), cols = TABLES[t], key = cols[0];
  const last = sheet.getLastRow();
  const data = last >= 2 ? sheet.getRange(2, 1, last - 1, cols.length).getValues() : [];
  const index = {};
  data.forEach(function (r, i) { index[cellStr(r[0])] = i; });
  const appended = [];
  const appendedPos = {};
  const results = [];
  rows.forEach(function (row) {
    if (!row[key]) row[key] = newId();
    const id = String(row[key]);
    let i = index[id];
    let existing = null;
    if (i === -1) { // نفس المعرّف مكرر داخل نفس الدفعة الجديدة
      const pos = appendedPos[id];
      const prev = {};
      cols.forEach(function (c, ci) { prev[c] = appended[pos][ci]; if (row[c] !== undefined && row[c] !== null) prev[c] = safeCell(row[c]); });
      appended[pos] = cols.map(function (c) { return prev[c]; });
      return;
    }
    if (i !== undefined) {
      existing = {};
      cols.forEach(function (c, ci) { existing[c] = cellStr(data[i][ci]); });
    }
    const merged = {};
    const changed = [];
    cols.forEach(function (c) {
      const nv = row[c] !== undefined && row[c] !== null ? String(row[c]) : (existing ? existing[c] : '');
      merged[c] = nv;
      if (existing && existing[c] !== nv) changed.push(c);
    });
    const arr = cols.map(function (c) { return safeCell(merged[c]); });
    if (i !== undefined) {
      sheet.getRange(i + 2, 1, 1, cols.length).setNumberFormat('@').setValues([arr]);
      data[i] = arr;
    } else {
      appendedPos[id] = appended.length;
      appended.push(arr);
      index[id] = -1;
    }
    results.push({ row: merged, isNew: i === undefined, changed: changed });
  });
  if (appended.length) {
    const start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, appended.length, cols.length).setNumberFormat('@').setValues(appended);
  }
  return results;
}

function deleteWhere(t, pred) {
  const sheet = sh(t), cols = TABLES[t];
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const vals = sheet.getRange(2, 1, last - 1, cols.length).getValues();
  const removed = [];
  for (let i = vals.length - 1; i >= 0; i--) {
    const o = {};
    cols.forEach(function (c, ci) { o[c] = cellStr(vals[i][ci]); });
    if (pred(o)) { sheet.deleteRow(i + 2); removed.push(o); }
  }
  return removed;
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function getSettings() {
  const o = {};
  readTable('SETTINGS').forEach(function (r) { o[r.key] = r.value; });
  return o;
}
function setSettings(obj) {
  const rows = Object.keys(obj).map(function (k) { return { key: k, value: obj[k] }; });
  if (rows.length) upsertMany('SETTINGS', rows);
}

function logAct(user, action, entity, entityId, details) {
  try {
    const sheet = sh('LOG');
    sheet.appendRow([nowIso(), user ? user.name : 'النظام', action, entity || '', entityId || '', safeCell(details || '')]);
    if (sheet.getLastRow() > 6000) sheet.deleteRows(2, 1000);
  } catch (e) { /* السجل لا يوقف العمل */ }
}

/* ============================ الدخول والجلسات ============================ */

function hashPw(pw, salt) {
  const pepper = props().getProperty('PEPPER') || '';
  let h = salt + '|' + pw + '|' + pepper;
  for (let i = 0; i < 1500; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + salt, Utilities.Charset.UTF_8));
  }
  return h;
}

function cache() { return CacheService.getScriptCache(); }

function throttle(key) {
  const n = Number(cache().get('F_' + key) || 0);
  if (n >= 5) throw new Error('LOCKED');
}
function failAttempt(key) {
  const n = Number(cache().get('F_' + key) || 0) + 1;
  cache().put('F_' + key, String(n), 900); // قفل 15 دقيقة بعد 5 محاولات
}

function makeSession(prefix, payload) {
  const token = prefix + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  cache().put('S_' + token, JSON.stringify(payload), SESSION_TTL);
  return token;
}

function parsePerms(u) {
  let p = {};
  try { p = JSON.parse(u.perms || '{}'); } catch (e) { p = {}; }
  if (u.role === 'admin') PERMS.forEach(function (k) { p[k] = true; });
  return p;
}

function publicUser(u) {
  return { id: u.id, name: u.name, username: u.username, role: u.role, perms: parsePerms(u), active: u.active, lastLogin: u.lastLogin };
}

function auth(token) {
  if (!token || String(token).indexOf('U') !== 0) throw new Error('AUTH');
  const raw = cache().get('S_' + token);
  if (!raw) throw new Error('AUTH');
  const s = JSON.parse(raw);
  const u = readTable('USERS').filter(function (x) { return x.id === s.uid; })[0];
  if (!u || u.active !== 'نعم') { cache().remove('S_' + token); throw new Error('AUTH'); }
  cache().put('S_' + token, raw, SESSION_TTL); // تمديد الجلسة مع كل استخدام
  const pu = publicUser(u);
  pu.token = token;
  return pu;
}

function need(user, perm) {
  if (!user.perms[perm]) throw new Error('FORBIDDEN');
}

function actPing() {
  let setup = false;
  try { setup = readTable('USERS').length > 0; } catch (e) { return { setup: false, notInstalled: true }; }
  return { setup: setup, version: VERSION };
}

function actSetup(req) {
  return withLock(function () {
    if (readTable('USERS').length) throw new Error('ALREADY_SETUP');
    if (String(req.setupCode || '') !== props().getProperty('SETUP_CODE')) throw new Error('BAD_SETUP_CODE');
    if (!req.username || !req.password || String(req.password).length < MIN_PW) throw new Error('WEAK_PASSWORD');
    if (!req.vaultSalt || !req.vaultCheck) throw new Error('BAD_REQUEST');
    const salt = newId();
    const u = {
      id: newId(), name: req.name || 'المدير', username: String(req.username).trim().toLowerCase(),
      salt: salt, hash: hashPw(req.password, salt), role: 'admin', perms: '{}', active: 'نعم', createdAt: nowIso(), lastLogin: nowIso()
    };
    upsertMany('USERS', [u]);
    setSettings({
      officeName: req.officeName || 'مكتب محمود سالم للمحاسبة والمراجعة وتأسيس الشركات',
      vaultSalt: req.vaultSalt, vaultCheck: req.vaultCheck, calendarName: 'مواعيد الضرائب - المكتب',
      reminderDays: '3', notifyEmails: Session.getEffectiveUser().getEmail()
    });
    logAct(u, 'إعداد المنصة', 'USERS', u.id, 'إنشاء حساب المدير');
    const token = makeSession('U', { uid: u.id });
    return { token: token, user: publicUser(u) };
  });
}

function actLogin(req) {
  const username = String(req.username || '').trim().toLowerCase();
  throttle('u:' + username);
  const u = readTable('USERS').filter(function (x) { return x.username === username; })[0];
  if (!u || u.active !== 'نعم' || hashPw(String(req.password || ''), u.salt) !== u.hash) {
    failAttempt('u:' + username);
    throw new Error('BAD_LOGIN');
  }
  cache().remove('F_u:' + username);
  upsertMany('USERS', [{ id: u.id, lastLogin: nowIso() }]);
  logAct(u, 'تسجيل دخول', 'USERS', u.id, '');
  return { token: makeSession('U', { uid: u.id }), user: publicUser(u) };
}

function actLogout(req) {
  cache().remove('S_' + req.token);
  return {};
}

function actChangePassword(req, user) {
  return withLock(function () {
    const u = readTable('USERS').filter(function (x) { return x.id === user.id; })[0];
    if (hashPw(String(req.oldPassword || ''), u.salt) !== u.hash) throw new Error('BAD_LOGIN');
    if (String(req.newPassword || '').length < MIN_PW) throw new Error('WEAK_PASSWORD');
    const salt = newId();
    upsertMany('USERS', [{ id: u.id, salt: salt, hash: hashPw(req.newPassword, salt) }]);
    logAct(user, 'تغيير كلمة السر', 'USERS', u.id, '');
    return {};
  });
}

function actSaveUser(req, user) {
  need(user, 'admin');
  return withLock(function () {
    const users = readTable('USERS');
    const inU = req.user || {};
    const username = String(inU.username || '').trim().toLowerCase();
    if (!username || !inU.name) throw new Error('BAD_REQUEST');
    if (users.some(function (x) { return x.username === username && x.id !== inU.id; })) throw new Error('USERNAME_TAKEN');
    const row = {
      id: inU.id || '', name: inU.name, username: username, role: inU.role === 'admin' ? 'admin' : 'staff',
      perms: JSON.stringify(inU.perms || {}), active: inU.active === 'لا' ? 'لا' : 'نعم'
    };
    if (row.id === user.id && (row.active === 'لا' || row.role !== 'admin')) throw new Error('CANT_DEMOTE_SELF');
    if (!row.id) {
      if (String(req.password || '').length < MIN_PW) throw new Error('WEAK_PASSWORD');
      row.createdAt = nowIso();
    }
    if (req.password) {
      if (String(req.password).length < MIN_PW) throw new Error('WEAK_PASSWORD');
      row.salt = newId();
      row.hash = hashPw(req.password, row.salt);
    }
    const r = upsertMany('USERS', [row])[0];
    logAct(user, r.isNew ? 'إضافة مستخدم' : 'تعديل مستخدم', 'USERS', r.row.id, r.row.name + (req.password ? ' (مع كلمة سر)' : ''));
    return { user: publicUser(r.row) };
  });
}

/* ============================ البيانات ============================ */

function stripCompany(c) {
  const o = Object.assign({}, c);
  o.hasPortalCode = c.portalCodeHash ? 'نعم' : 'لا';
  delete o.portalCodeHash;
  return o;
}

function actBootstrap(req, user) {
  const settings = getSettings();
  const creds = readTable('CREDS').map(function (c) {
    if (!user.perms.viewSecrets && !user.perms.autoLogin) { c.secret = c.secret ? '•' : ''; c.extra = c.extra ? '•' : ''; }
    return c;
  });
  return {
    me: user,
    companies: readTable('COMPANIES').map(function (c) { c = stripCompany(c); if (!user.perms.fees) FEE_KEYS.forEach(function (k) { delete c[k]; }); return c; }),
    filings: readTable('FILINGS'),
    claims: readTable('CLAIMS').filter(function (x) { return user.perms.fees || x.taxType !== 'أتعاب'; }),
    history: readTable('HISTORY'),
    events: readTable('EVENTS'),
    docs: readTable('DOCS'),
    creds: creds,
    users: readTable('USERS').map(publicUser),
    settings: settings,
    serverTime: nowIso()
  };
}

const LABELS = { COMPANIES: 'شركة', CREDS: 'بيانات دخول', FILINGS: 'إقرار', CLAIMS: 'مطالبة', EVENTS: 'موعد', DOCS: 'مستند', HISTORY: 'ملاحظة تاريخية' };

function checkWrite(table, user) {
  if (!LABELS[table]) throw new Error('FORBIDDEN');
  if (table === 'CLAIMS') { if (!user.perms.claims && !user.perms.edit) throw new Error('FORBIDDEN'); return; }
  need(user, 'edit');
  if (table === 'CREDS') need(user, 'viewSecrets');
}

function cleanRow(table, row) {
  const cols = TABLES[table];
  const o = {};
  cols.forEach(function (c) { if (row[c] !== undefined) o[c] = row[c]; });
  (SERVER_ONLY[table] || []).forEach(function (c) { delete o[c]; });
  if (table === 'CREDS') {
    ['secret', 'extra'].forEach(function (k) {
      if (o[k] !== undefined && o[k] !== '' && String(o[k]).indexOf('v1:') !== 0) throw new Error('NOT_ENCRYPTED');
    });
  }
  return o;
}

function stamp(table, row, user, isNew) {
  const cols = TABLES[table];
  if (cols.indexOf('updatedAt') >= 0) row.updatedAt = nowIso();
  if (cols.indexOf('updatedBy') >= 0) row.updatedBy = user.name;
  if (isNew && cols.indexOf('createdAt') >= 0) row.createdAt = nowIso();
  if (isNew && cols.indexOf('createdBy') >= 0) row.createdBy = user.name;
}

function describe(table, row) {
  if (table === 'COMPANIES') return row.name;
  if (table === 'FILINGS') return row.type + ' ' + row.period;
  if (table === 'CLAIMS') return row.title + ' ' + row.amount;
  if (table === 'CREDS') return row.portal + ' / ' + row.username;
  if (table === 'EVENTS') return row.title + ' ' + row.date;
  return row.title || '';
}

function feeGuard(table, row, user) {
  if (user.perms.fees) return row;
  if (table === 'COMPANIES') FEE_KEYS.forEach(function (k) { delete row[k]; });
  if (table === 'CLAIMS' && row.taxType === 'أتعاب') throw new Error('FORBIDDEN');
  if (table === 'CLAIMS' && row.id && readTable('CLAIMS').some(function (x) { return x.id === row.id && x.taxType === 'أتعاب'; })) throw new Error('FORBIDDEN');
  return row;
}
function nextSerial() { let m = 0; readTable('COMPANIES').forEach(function (c) { const n = Number(c.serial) || 0; if (n > m) m = n; }); return m; }

function actSave(req, user) {
  const table = String(req.table || '');
  checkWrite(table, user);
  return withLock(function () {
    const row = feeGuard(table, cleanRow(table, req.row || {}), user);
    if (table === 'COMPANIES' && !row.id) row.serial = String(nextSerial() + 1);
    const isNew = !row.id;
    if (table === 'COMPANIES') {
      if (!row.name && isNew) throw new Error('BAD_REQUEST');
      if (isNew || row.taxNo !== undefined) {
        const tn = normTax(row.taxNo);
        if (tn.length !== 9) throw new Error('BAD_TAXNO:');
        const dup = readTable('COMPANIES').filter(function (c) { return normTax(c.taxNo) === tn && c.id !== row.id; })[0];
        if (dup) throw new Error('DUP_TAXNO:' + dup.name);
        row.taxNo = fmtTax(tn);
      }
    }
    stamp(table, row, user, isNew);
    const r = upsertMany(table, [row])[0];
    const changed = r.changed.filter(function (c) { return ['updatedAt', 'updatedBy', 'secret', 'extra'].indexOf(c) < 0; });
    if (table === 'CREDS' && r.changed.indexOf('secret') >= 0) changed.push('كلمة السر');
    logAct(user, r.isNew ? 'إضافة ' + LABELS[table] : 'تعديل ' + LABELS[table], table, r.row.id,
      describe(table, r.row) + (changed.length ? ' — الحقول: ' + changed.join('، ') : ''));
    let outRow = r.row;
    if (table === 'COMPANIES') outRow = stripCompany(outRow);
    return { row: outRow };
  });
}

function normTax(s) { return String(s || '').replace(/[^0-9]/g, ''); }
/** رقم التسجيل الضريبي: 9 أرقام متصلة بدون شرطات */
function fmtTax(s) { const d = normTax(s); return d.length === 9 ? d : String(s || '').trim(); }

function actBulkSave(req, user) {
  const table = String(req.table || '');
  checkWrite(table, user);
  if ((table === 'COMPANIES' || table === 'CREDS') && !user.perms.admin) throw new Error('FORBIDDEN');
  const rows = (req.rows || []).map(function (r) { return feeGuard(table, cleanRow(table, r), user); });
  if (rows.length > 3000) throw new Error('TOO_MANY');
  return withLock(function () {
    if (table === 'COMPANIES') {
      const byTax = {};
      readTable('COMPANIES').forEach(function (c) { if (normTax(c.taxNo)) byTax[normTax(c.taxNo)] = c; });
      const seen = {};
      rows.forEach(function (r, i) {
        if (r.id && r.taxNo === undefined) return; // تحديث جزئي بدون تغيير الرقم
        const tn = normTax(r.taxNo);
        if (tn.length !== 9) throw new Error('BAD_TAXNO:' + (r.name || r.taxNo || ('صف ' + (i + 2))));
        if (seen[tn]) throw new Error('DUP_IN_FILE:' + fmtTax(tn));
        seen[tn] = true;
        r.taxNo = fmtTax(tn);
        const ex = byTax[tn];
        if (r.id && ex && ex.id !== r.id) throw new Error('DUP_TAXNO:' + ex.name);
        if (!r.id) { if (ex) r.id = ex.id; else { r.id = newId(); r._new = true; } }
      });
      let sn = nextSerial(); rows.forEach(function (r) { if (r._new) r.serial = String(++sn); else delete r.serial; });
    }
    if (table === 'FILINGS') {
      const k = {};
      readTable('FILINGS').forEach(function (f) { k[f.companyId + '|' + f.type + '|' + f.period] = f.id; });
      rows.forEach(function (r) { const kk = r.companyId + '|' + r.type + '|' + r.period; if (!r.id && k[kk]) r.id = k[kk]; else if (!r.id) { r.id = newId(); r._new = true; k[kk] = r.id; } });
    }
    if (table === 'CREDS') {
      const k = {};
      readTable('CREDS').forEach(function (c) { k[c.companyId + '|' + c.portal + '|' + c.username] = c.id; });
      rows.forEach(function (r) { const kk = r.companyId + '|' + r.portal + '|' + r.username; if (!r.id && k[kk]) r.id = k[kk]; else if (!r.id) { r.id = newId(); r._new = true; k[kk] = r.id; } });
    }
    rows.forEach(function (r) { stamp(table, r, user, !r.id || r._new); delete r._new; });
    const res = upsertMany(table, rows);
    const added = res.filter(function (x) { return x.isNew; }).length;
    logAct(user, 'استيراد/حفظ جماعي', table, '', LABELS[table] + ': ' + added + ' جديد، ' + (res.length - added) + ' تحديث');
    return {
      rows: res.map(function (x) { return table === 'COMPANIES' ? stripCompany(x.row) : x.row; }),
      added: added, updated: res.length - added
    };
  });
}

function actRemove(req, user) {
  need(user, 'delete');
  const table = String(req.table || '');
  if (!LABELS[table]) throw new Error('FORBIDDEN');
  const id = String(req.id || '');
  return withLock(function () {
    const removed = deleteWhere(table, function (r) { return r.id === id; });
    if (!removed.length) throw new Error('NOT_FOUND');
    const r = removed[0];
    if (table === 'COMPANIES') {
      ['CREDS', 'FILINGS', 'CLAIMS', 'EVENTS', 'DOCS', 'HISTORY'].forEach(function (t) {
        deleteWhere(t, function (x) { return x.companyId === id; });
      });
      if (r.driveFolderId) { try { DriveApp.getFolderById(r.driveFolderId).setTrashed(true); } catch (e) { } }
    }
    if (table === 'DOCS' && r.fileId) { try { DriveApp.getFileById(r.fileId).setTrashed(true); } catch (e) { } }
    logAct(user, 'حذف ' + LABELS[table], table, id, describe(table, r));
    return {};
  });
}

/* ============================ الملفات ============================ */

function companyFolder(companyId) {
  const c = readTable('COMPANIES').filter(function (x) { return x.id === companyId; })[0];
  if (!c) throw new Error('NOT_FOUND');
  if (c.driveFolderId) {
    try { return DriveApp.getFolderById(c.driveFolderId); } catch (e) { }
  }
  const parent = DriveApp.getFolderById(props().getProperty('FILES_ID'));
  const f = parent.createFolder((c.name || 'شركة') + ' - ' + (c.taxNo || c.id));
  upsertMany('COMPANIES', [{ id: c.id, driveFolderId: f.getId() }]);
  return f;
}

function actUpload(req, user) {
  need(user, 'edit');
  if (!req.companyId || !req.data) throw new Error('BAD_REQUEST');
  return withLock(function () {
    const folder = companyFolder(req.companyId);
    const bytes = Utilities.base64Decode(req.data);
    const name = String(req.name || 'ملف.pdf').replace(/[\\\/:*?"<>|]/g, '_');
    const blob = Utilities.newBlob(bytes, req.mime || 'application/pdf', name);
    const file = folder.createFile(blob);
    const res = { fileId: file.getId(), fileName: name };
    if (req.filingId) {
      const old = readTable('FILINGS').filter(function (f) { return f.id === req.filingId; })[0];
      if (old && old.fileId) { try { DriveApp.getFileById(old.fileId).setTrashed(true); } catch (e) { } }
      res.row = upsertMany('FILINGS', [{ id: req.filingId, fileId: file.getId(), fileName: name, updatedAt: nowIso(), updatedBy: user.name }])[0].row;
      logAct(user, 'رفع ملف إقرار', 'FILINGS', req.filingId, name);
    } else {
      const doc = {
        id: newId(), companyId: req.companyId, title: req.title || name, fileId: file.getId(), fileName: name,
        mime: req.mime || '', size: String(bytes.length), clientVisible: req.clientVisible === 'نعم' ? 'نعم' : 'لا',
        uploadedAt: nowIso(), uploadedBy: user.name
      };
      res.doc = upsertMany('DOCS', [doc])[0].row;
      logAct(user, 'رفع مستند', 'DOCS', doc.id, doc.title);
    }
    return res;
  });
}

function fileOut(fileId) {
  const f = DriveApp.getFileById(fileId);
  const b = f.getBlob();
  return { name: f.getName(), mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) };
}

function actGetFile(req, user) {
  const id = String(req.fileId || '');
  const known = readTable('FILINGS').some(function (f) { return f.fileId === id; }) ||
    readTable('DOCS').some(function (d) { return d.fileId === id; });
  if (!known) throw new Error('NOT_FOUND');
  return fileOut(id);
}

/* ============================ بوابة الممول ============================ */

function actSetClientCode(req, user) {
  need(user, 'edit');
  return withLock(function () {
    const code = String(req.code || '');
    if (req.enabled !== 'لا' && code.length < 6) throw new Error('WEAK_PASSWORD');
    const row = { id: req.companyId, portalEnabled: req.enabled === 'لا' ? 'لا' : 'نعم' };
    if (code) row.portalCodeHash = hashPw(code.toUpperCase(), 'client:' + req.companyId);
    const r = upsertMany('COMPANIES', [row])[0];
    logAct(user, code ? 'إنشاء رقم سري للممول' : 'تعديل حالة بوابة الممول', 'COMPANIES', req.companyId, r.row.name);
    return { row: stripCompany(r.row) };
  });
}

function clientSession(token) {
  if (!token || String(token).indexOf('C') !== 0) throw new Error('AUTH');
  const raw = cache().get('S_' + token);
  if (!raw) throw new Error('AUTH');
  cache().put('S_' + token, raw, 10800);
  const s = JSON.parse(raw);
  const c = readTable('COMPANIES').filter(function (x) { return x.id === s.cid; })[0];
  if (!c || c.portalEnabled !== 'نعم') throw new Error('AUTH');
  return c;
}

function actClientLogin(req) {
  const tn = normTax(req.taxNo);
  if (!tn) throw new Error('BAD_LOGIN');
  throttle('c:' + tn);
  const c = readTable('COMPANIES').filter(function (x) { return normTax(x.taxNo) === tn && x.portalEnabled === 'نعم'; })[0];
  if (!c || !c.portalCodeHash || hashPw(String(req.code || '').trim().toUpperCase(), 'client:' + c.id) !== c.portalCodeHash) {
    failAttempt('c:' + tn);
    throw new Error('BAD_LOGIN');
  }
  cache().remove('F_c:' + tn);
  logAct({ name: 'الممول: ' + c.name }, 'دخول بوابة الممول', 'COMPANIES', c.id, '');
  const token = 'C' + Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  cache().put('S_' + token, JSON.stringify({ cid: c.id }), 10800);
  return { token: token };
}

function actClientData(req) {
  const c = clientSession(req.token);
  const s = getSettings();
  const filings = readTable('FILINGS').filter(function (f) { return f.companyId === c.id; }).map(function (f) {
    return { id: f.id, type: f.type, period: f.period, dueDate: f.dueDate, status: f.status, submittedDate: f.submittedDate,
      revenue: f.revenue, taxDue: f.taxDue, taxPaid: f.taxPaid, refNo: f.refNo, fileId: f.fileId, fileName: f.fileName };
  });
  const claims = readTable('CLAIMS').filter(function (x) { return x.companyId === c.id; }).map(function (x) {
    return { id: x.id, title: x.title, taxType: x.taxType, period: x.period, amount: x.amount, paid: x.paid, dueDate: x.dueDate, status: x.status, notes: x.notes };
  });
  const docs = readTable('DOCS').filter(function (d) { return d.companyId === c.id && d.clientVisible === 'نعم'; }).map(function (d) {
    return { id: d.id, title: d.title, fileId: d.fileId, fileName: d.fileName, uploadedAt: d.uploadedAt };
  });
  const events = readTable('EVENTS').filter(function (e) { return e.companyId === c.id && e.kind !== 'داخلي' && e.done !== 'نعم'; }).map(function (e) {
    return { title: e.title, date: e.date };
  });
  return {
    company: {
      name: c.name, taxNo: c.taxNo, fileNo: c.fileNo, taxOffice: c.taxOffice, regime: c.regime, legalForm: c.legalForm,
      crNo: c.crNo, crExpiry: c.crExpiry, taxCardNo: c.taxCardNo, taxCardExpiry: c.taxCardExpiry,
      esealExpiry: c.esealExpiry, vatExpiry: c.vatExpiry, etaSubExpiry: c.etaSubExpiry, taxBalance: c.taxBalance, balanceDate: c.balanceDate,
      hasIncome: c.hasIncome, hasVat: c.hasVat, hasPayroll: c.hasPayroll, hasWht: c.hasWht, hasEinvoice: c.hasEinvoice
    },
    filings: filings, claims: claims, docs: docs, events: events,
    office: { name: s.officeName || '', phone: s.officePhone || '', whatsapp: s.officeWhatsapp || '', address: s.officeAddress || '' }
  };
}

function actClientFile(req) {
  const c = clientSession(req.token);
  const id = String(req.fileId || '');
  const ok = readTable('FILINGS').some(function (f) { return f.companyId === c.id && f.fileId === id; }) ||
    readTable('DOCS').some(function (d) { return d.companyId === c.id && d.fileId === id && d.clientVisible === 'نعم'; });
  if (!ok) throw new Error('NOT_FOUND');
  logAct({ name: 'الممول: ' + c.name }, 'تحميل ملف', 'COMPANIES', c.id, id);
  return fileOut(id);
}

function actClientChangeCode(req) {
  const c = clientSession(req.token);
  return withLock(function () {
    if (hashPw(String(req.oldCode || '').trim().toUpperCase(), 'client:' + c.id) !== c.portalCodeHash) throw new Error('BAD_LOGIN');
    const nc = String(req.newCode || '').trim().toUpperCase();
    if (nc.length < 6) throw new Error('WEAK_PASSWORD');
    upsertMany('COMPANIES', [{ id: c.id, portalCodeHash: hashPw(nc, 'client:' + c.id) }]);
    logAct({ name: 'الممول: ' + c.name }, 'تغيير الرقم السري من البوابة', 'COMPANIES', c.id, '');
    return {};
  });
}

/* ============================ إعدادات وسجل ============================ */

const SETTINGS_EDITABLE = ['filingClasses', 'clientClasses', 'officeLogo', 'officeName', 'officePhone', 'officeWhatsapp', 'officeAddress', 'notifyEmails', 'calendarName',
  'reminderDays', 'rules', 'portalUrl', 'docAlertDays', 'urlOld', 'urlNew', 'urlEinv'];

function actSaveSettings(req, user) {
  need(user, 'admin');
  return withLock(function () {
    const o = {};
    Object.keys(req.settings || {}).forEach(function (k) { if (SETTINGS_EDITABLE.indexOf(k) >= 0) o[k] = String(req.settings[k]); });
    setSettings(o);
    logAct(user, 'تعديل الإعدادات', 'SETTINGS', '', Object.keys(o).join('، '));
    return { settings: getSettings() };
  });
}

function actGetLog(req, user) {
  need(user, 'admin');
  const sheet = sh('LOG');
  const last = sheet.getLastRow();
  if (last < 2) return { log: [] };
  const n = Math.min(500, last - 1);
  const vals = sheet.getRange(last - n + 1, 1, n, TABLES.LOG.length).getValues();
  return { log: vals.reverse().map(function (r) { const o = {}; TABLES.LOG.forEach(function (c, i) { o[c] = cellStr(r[i]); }); return o; }) };
}

function actLogReveal(req, user) {
  if (!(req.login && user.perms.autoLogin)) need(user, 'viewSecrets');
  if (req.bulk && req.credIds) { logAct(user, 'طباعة بيانات دخول', 'CREDS', '', String(req.credIds.length) + ' حساب'); return {}; }
  const c = readTable('CREDS').filter(function (x) { return x.id === req.credId; })[0];
  if (c) {
    const comp = readTable('COMPANIES').filter(function (x) { return x.id === c.companyId; })[0];
    logAct(user, req.login ? 'دخول تلقائي للمنظومة' : (req.copy ? 'نسخ كلمة سر' : 'عرض كلمة سر'), 'CREDS', c.id, (comp ? comp.name : '') + ' — ' + c.portal);
  }
  return {};
}

/** تغيير مفتاح الخزنة: الواجهة تفك التشفير بالمفتاح القديم وتعيد التشفير بالجديد، والسيرفر يحفظ فقط */
function actReencrypt(req, user) {
  need(user, 'admin');
  return withLock(function () {
    const rows = (req.creds || []).map(function (r) {
      ['secret', 'extra'].forEach(function (k) { if (r[k] && String(r[k]).indexOf('v1:') !== 0) throw new Error('NOT_ENCRYPTED'); });
      return { id: r.id, secret: r.secret || '', extra: r.extra || '' };
    });
    if (rows.length) upsertMany('CREDS', rows);
    setSettings({ vaultSalt: req.vaultSalt, vaultCheck: req.vaultCheck });
    logAct(user, 'تغيير مفتاح الخزنة', 'SETTINGS', '', 'إعادة تشفير ' + rows.length + ' سجل');
    return {};
  });
}

/** نسيان مفتاح الخزنة: مسح كلمات السر المشفرة وإنشاء مفتاح جديد (يلزم كلمة سر حساب المدير) */
function actResetVault(req, user) {
  need(user, 'admin');
  throttle('rv:' + user.id);
  return withLock(function () {
    const u = readTable('USERS').filter(function (x) { return x.id === user.id; })[0];
    if (!u || hashPw(String(req.password || ''), u.salt) !== u.hash) throw new Error('BAD_LOGIN');
    if (!req.vaultSalt || !req.vaultCheck) throw new Error('BAD_REQUEST');
    const rows = readTable('CREDS').filter(function (c) { return c.secret || c.extra; }).map(function (c) { return { id: c.id, secret: '', extra: '' }; });
    if (rows.length) upsertMany('CREDS', rows);
    setSettings({ vaultSalt: req.vaultSalt, vaultCheck: req.vaultCheck });
    logAct(user, 'إعادة ضبط مفتاح الخزنة', 'SETTINGS', '', 'مسح كلمات سر ' + rows.length + ' سجل وإنشاء مفتاح جديد');
    return { cleared: rows.length };
  });
}

/* ============================ التقويم والتنبيهات ============================ */

const MONTHS_AR = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];
const QUARTERS_AR = ['الربع الأول', 'الربع الثاني', 'الربع الثالث', 'الربع الرابع'];

function periodLabel(p) {
  p = String(p || '');
  let m = p.match(/^(\d{4})-(\d{2})$/);
  if (m) return MONTHS_AR[Number(m[2]) - 1] + ' ' + m[1];
  m = p.match(/^(\d{4})-Q([1-4])$/);
  if (m) return QUARTERS_AR[Number(m[2]) - 1] + ' ' + m[1];
  if (/^\d{4}$/.test(p)) return 'سنة ' + p;
  return p;
}

function parseIso(s) {
  const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return null;
  return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
}

/** يجمع كل المواعيد المهمة في نافذة زمنية */
function collectItems(fromDate, toDate) {
  const comps = {};
  readTable('COMPANIES').forEach(function (c) { comps[c.id] = c; });
  const items = [];
  function add(key, dateStr, title, kind, companyId) {
    const d = parseIso(dateStr);
    if (!d || d < fromDate || d > toDate) return;
    items.push({ key: key, date: d, dateStr: dateStr, title: title, kind: kind, company: comps[companyId] ? comps[companyId].name : '' });
  }
  readTable('FILINGS').forEach(function (f) {
    if (DONE_STATUSES.indexOf(f.status) >= 0) return;
    const c = comps[f.companyId]; if (!c) return;
    add('filing:' + f.id, f.dueDate, '🧾 ' + f.type + ' — ' + c.name + ' (' + periodLabel(f.period) + ')', 'إقرار', f.companyId);
  });
  const docFields = [['crExpiry', '📄 تجديد السجل التجاري'], ['taxCardExpiry', '🪪 تجديد البطاقة الضريبية'],
    ['vatExpiry', '🧾 تجديد القيمة المضافة'], ['esealExpiry', '🔐 انتهاء الختم الإلكتروني'], ['etaSubExpiry', '🌐 تجديد اشتراك منظومة الضرائب']];
  Object.keys(comps).forEach(function (id) {
    const c = comps[id];
    docFields.forEach(function (df) { add('doc:' + df[0] + ':' + id, c[df[0]], df[1] + ' — ' + c.name, 'تجديد', id); });
  });
  readTable('CLAIMS').forEach(function (x) {
    if (x.status === 'مسددة' || x.status === 'ملغاة') return;
    const c = comps[x.companyId]; if (!c) return;
    add('claim:' + x.id, x.dueDate, '💰 مطالبة: ' + x.title + ' — ' + c.name, 'مطالبة', x.companyId);
  });
  readTable('EVENTS').forEach(function (e) {
    if (e.done === 'نعم') return;
    const c = comps[e.companyId];
    add('event:' + e.id, e.date, '📌 ' + e.title + (c ? ' — ' + c.name : ''), 'موعد', e.companyId);
  });
  items.sort(function (a, b) { return a.date - b.date; });
  return items;
}

function syncCalendarCore(maxMs) {
  const started = Date.now();
  const s = getSettings();
  const name = s.calendarName || 'مواعيد الضرائب - المكتب';
  let cal = CalendarApp.getCalendarsByName(name)[0];
  if (!cal) cal = CalendarApp.createCalendar(name, { color: CalendarApp.Color.BLUE, timeZone: 'Africa/Cairo' });
  const from = new Date(); from.setHours(0, 0, 0, 0);
  const to = new Date(from.getTime() + 150 * 86400000);
  const wanted = collectItems(from, to);
  const reminderDays = Math.max(0, Number(s.reminderDays || 3));
  const reminderMin = Math.min(40320, Math.max(0, reminderDays * 1440 - 540)); // 9 صباحًا قبل الموعد بعدد الأيام
  const existing = {};
  cal.getEvents(from, to).forEach(function (ev) {
    const m = (ev.getDescription() || '').match(/#KEY:([^\s]+)/);
    if (m) existing[m[1]] = ev;
  });
  let created = 0, updated = 0, removed = 0, partial = false;
  const wantedKeys = {};
  for (let i = 0; i < wanted.length; i++) {
    if (Date.now() - started > maxMs) { partial = true; break; }
    const it = wanted[i];
    wantedKeys[it.key] = true;
    const ev = existing[it.key];
    if (ev) {
      const sameDay = Utilities.formatDate(ev.getAllDayStartDate(), 'Africa/Cairo', 'yyyy-MM-dd') === it.dateStr;
      if (!sameDay) { ev.setAllDayDate(it.date); updated++; }
      if (ev.getTitle() !== it.title) { ev.setTitle(it.title); updated++; }
    } else {
      const nev = cal.createAllDayEvent(it.title, it.date, { description: it.kind + '\n#KEY:' + it.key });
      nev.removeAllReminders();
      if (reminderDays > 0) nev.addPopupReminder(reminderMin);
      nev.addPopupReminder(0);
      created++;
    }
  }
  if (!partial) {
    Object.keys(existing).forEach(function (k) {
      if (!wantedKeys[k]) { try { existing[k].deleteEvent(); removed++; } catch (e) { } }
    });
  }
  return { calendar: name, created: created, updated: updated, removed: removed, partial: partial, total: wanted.length };
}

function actSyncCalendar(req, user) {
  need(user, 'edit');
  const r = syncCalendarCore(240000);
  logAct(user, 'مزامنة Google Calendar', 'SETTINGS', '', 'جديد ' + r.created + '، تعديل ' + r.updated + '، حذف ' + r.removed);
  return r;
}

/** تعمل تلقائيًا كل يوم 8 صباحًا: نسخة احتياطية + مزامنة التقويم + بريد بالمواعيد */
function dailyJob() {
  try { backupNow(); } catch (e) { Logger.log('backup: ' + e); }
  try { syncCalendarCore(200000); } catch (e) { Logger.log('calendar: ' + e); }
  try { sendDigest(); } catch (e) { Logger.log('digest: ' + e); }
}

function backupNow() {
  const folder = DriveApp.getFolderById(props().getProperty('BACKUP_ID'));
  const name = 'نسخة احتياطية ' + Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd');
  if (folder.getFilesByName(name).hasNext()) return;
  DriveApp.getFileById(props().getProperty('SS_ID')).makeCopy(name, folder);
  const files = [];
  const it = folder.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  files.slice(30).forEach(function (f) { f.setTrashed(true); }); // الاحتفاظ بآخر 30 نسخة
}

function sendDigest() {
  const s = getSettings();
  const emails = String(s.notifyEmails || '').split(/[,،\s]+/).filter(function (x) { return x.indexOf('@') > 0; });
  if (!emails.length) return;
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const overdueFrom = new Date(today.getTime() - 365 * 86400000);
  const yesterday = new Date(today.getTime() - 86400000);
  const overdue = collectItems(overdueFrom, yesterday).filter(function (i) { return i.kind === 'إقرار' || i.kind === 'مطالبة'; });
  const week = collectItems(today, new Date(today.getTime() + 7 * 86400000));
  const docs = collectItems(today, new Date(today.getTime() + Number(s.docAlertDays || 30) * 86400000))
    .filter(function (i) { return i.kind === 'تجديد'; });
  if (!overdue.length && !week.length && !docs.length) return;
  function table(title, arr, color) {
    if (!arr.length) return '';
    return '<h3 style="color:' + color + '">' + title + ' (' + arr.length + ')</h3><table style="border-collapse:collapse;width:100%">' +
      arr.map(function (i) {
        return '<tr><td style="border:1px solid #ddd;padding:6px;white-space:nowrap">' + Utilities.formatDate(i.date, 'Africa/Cairo', 'dd-MMM-yyyy') +
          '</td><td style="border:1px solid #ddd;padding:6px">' + i.title + '</td></tr>';
      }).join('') + '</table>';
  }
  const html = '<div dir="rtl" style="font-family:Tahoma,Arial">' +
    '<h2 style="color:#0b1f3a">ملخص مواعيد الضرائب — ' + Utilities.formatDate(today, 'Africa/Cairo', 'dd-MMM-yyyy') + '</h2>' +
    table('متأخرات', overdue, '#b42318') + table('خلال 7 أيام', week, '#b54708') + table('تجديدات قريبة', docs, '#0b1f3a') + '</div>';
  MailApp.sendEmail({ to: emails.join(','), subject: 'ملخص مواعيد الضرائب اليومي', htmlBody: html, name: s.officeName || 'منصة الضرائب' });
}
