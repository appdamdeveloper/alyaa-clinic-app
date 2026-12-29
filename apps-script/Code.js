/**
 * Dr. Alyaa Beauty Clinic — Backend (Google Apps Script)
 * Step 1: DB setup + API router + ping
 * Step 2: Auth (register / login / roles / password hash)
 * Bound to the main database spreadsheet (Extensions > Apps Script).
 */

const SCHEMA = {
  Users: ['phone', 'name', 'age', 'address', 'role', 'passwordHash', 'salt', 'avatarUrl', 'pulses', 'points', 'doctorId', 'createdAt', 'username', 'pulsesValue'],   // username: optional sign-in name (doctors); a doctor without a mobile gets an internal 11-digit id starting with 9 as phone
  Doctors: ['doctorId', 'phone', 'name', 'specialty', 'fee', 'days', 'hours', 'photoUrl', 'createdAt', 'feeConsult', 'feeFollow', 'pctFee', 'pctSession', 'pctLaser', 'room'],   // fee = سعر الكشف ; pctLaser = doctor's % of the value of laser pulses used from a client's package
  Reservations: ['id', 'doctorId', 'patientPhone', 'createdAt', 'status', 'visitType', 'sessions', 'day', 'laser'],   // visitType: exam|consult|follow|'' ; sessions: JSON [{id,name}] ; day: yyyy-MM-dd booked for ('' = old rows: the day it was made)
  Visits: ['id', 'patientPhone', 'doctorId', 'date', 'weight', 'bpSys', 'bpDia', 'sugar', 'diagnosis', 'prescriptionUrl', 'img1', 'img2', 'img3', 'doctorName', 'laserPulses', 'laserCovered'],   // laserCovered = pulses taken from the client's balance (the rest is paid at the desk)
  Inquiries: ['id', 'patientPhone', 'question', 'answer', 'status', 'createdAt', 'answeredAt', 'approved'],   // approved: 'false' = a client's answered question waits for the admin's approval before it shows on Home ; '' / 'true' = shown (old rows + admin-added ones)
  Requests: ['id', 'type', 'patientPhone', 'amount', 'fromPhone', 'status', 'createdAt'],
  Notifications: ['id', 'toPhone', 'type', 'refId', 'read', 'createdAt'],
  PinLog: ['id', 'patientPhone', 'pkg', 'code', 'pulses', 'createdAt'],
  Packages: ['id', 'name', 'pulses', 'price', 'createdAt'],   // laser pulses packages, managed by the admin in the app (first filled from the old packages sheet)
  LaserBookings: ['id', 'patientPhone', 'day', 'time', 'createdAt', 'status', 'bookedBy', 'remindedAt'],   // laser appointments (no doctor): day yyyy-MM-dd + time HH:mm ; status waiting|done|cancelled ; bookedBy = phone of who booked (patient or staff)
  Devices: ['token', 'phone', 'createdAt'],
  Consumables: ['id', 'name', 'price', 'unit', 'imageUrl', 'createdAt', 'kind'],   // kind: 'session' (default, also old rows) | 'laser' — its cost comes out of that value before the doctor's %
  Sessions: ['id', 'name', 'price', 'createdAt'],
  Announcements: ['id', 'text', 'createdAt'],
  PharmaVisits: ['id', 'name', 'company', 'job', 'message', 'createdAt', 'visitDay'],   // visit requests from pharma reps (public form)
  /* One row per completed visit. EVERYTHING is a snapshot (prices, percentages, names) so later price changes never alter old accounts. */
  /* Pre-computed per-day aggregates (one row per clinic day, kept up to date after every completed visit + a nightly rebuild) so reports open instantly. */
  DailyStats: ['day', 'visits', 'revenue', 'net', 'doctorShare', 'consumables', 'payload'],
  Billing: ['id', 'reservationId', 'visitId', 'doctorId', 'doctorName', 'patientPhone', 'date', 'visitType', 'fee', 'sessions', 'consumables', 'sessionsTotal', 'consumablesTotal', 'pctFee', 'pctSession', 'doctorShare', 'revenue', 'net', 'laserPulses', 'laserCovered', 'laserValue', 'pctLaser', 'laserShare']   // visitType 'pkg' = a laser package bought (revenue only)
};

/** Run manually from the editor to create all tabs + headers. Safe to re-run.
 *  All cells are plain text so phone numbers keep their leading 0. */
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SCHEMA).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const headers = SCHEMA[name];
    sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
}

/* ---------- Router ---------- */

const HANDLERS = {
  ping: function () { return { pong: true, time: new Date().toISOString() }; },
  register: register_,
  login: login_
  // Step 3+: doctors, reservations, ...
};

function doGet(e) {
  return respond_({ ok: true, message: 'Clinic API is running. Use POST.' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const fn = HANDLERS[req.action];
    if (!fn) return respond_({ ok: false, error: 'Unknown action: ' + req.action });
    return respond_({ ok: true, data: fn(req) });
  } catch (err) {
    return respond_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function respond_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Auth ---------- */

function normPhone_(p) {
  const map = { '٠': '0', '١': '1', '٢': '2', '٣': '3', '٤': '4', '٥': '5', '٦': '6', '٧': '7', '٨': '8', '٩': '9' };
  return String(p || '').replace(/[٠-٩]/g, function (d) { return map[d]; }).replace(/\D/g, '');
}

function hash_(password, salt) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + password, Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}

function publicUser_(u) {
  return {
    phone: String(u.phone), name: u.name, age: u.age, address: u.address, role: u.role,
    avatarUrl: u.avatarUrl, pulses: Number(u.pulses) || 0, points: Number(u.points) || 0,
    doctorId: u.doctorId, createdAt: u.createdAt, username: String(u.username || '')
  };
}

function findUser_(phone) {
  return findUserIn_(readAll_('Users'), phone);
}

/** Same as findUser_ but on an already-read Users list (saves a second sheet read). */
function findUserIn_(list, phone) {
  const strip = function (x) { return String(x).replace(/^0+/, ''); };   // tolerant to a lost leading 0
  for (let i = 0; i < list.length; i++) if (strip(list[i].phone) === strip(phone)) return list[i];
  return null;
}

/** Verifies phone+password sent with a request, optionally restricts roles. Use in every protected handler. */
function auth_(req, roles, users) {
  const u = users ? findUserIn_(users, normPhone_(req.phone)) : findUser_(normPhone_(req.phone));
  if (!u || hash_(String(req.password || ''), String(u.salt)) !== String(u.passwordHash)) throw new Error('رقم الموبايل أو كلمة المرور غير صحيحة');
  if (roles && roles.indexOf(u.role) === -1) throw new Error('غير مصرح لك بهذه العملية');
  return u;
}

function register_(req) {
  const phone = normPhone_(req.phone);
  const name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const age = normPhone_(req.age);
  const address = String(req.address || '').trim();
  const password = String(req.password || '');
  if (name.split(' ').length < 3) throw new Error('لازم الإسم ثلاثي');
  if (!age || Number(age) < 1 || Number(age) > 120) throw new Error('السن غير صحيح');
  if (!address) throw new Error('العنوان مطلوب');
  if (phone.length !== 11) throw new Error('رقم الموبايل لازم يكون 11 رقم');
  if (password.length < 8) throw new Error('كلمة السر لازم تكون 8 حروف أو أرقام على الأقل');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (findUser_(phone)) throw new Error('رقم الموبايل ده مسجل بالفعل');
    const salt = Utilities.getUuid();
    appendRow_('Users', {
      phone: phone, name: name, age: age, address: address, role: 'patient',
      passwordHash: hash_(password, salt), salt: salt, avatarUrl: '', pulses: 0, points: 0,
      doctorId: '', createdAt: new Date().toISOString()
    });
  } finally { lock.releaseLock(); }
  return publicUser_(findUser_(phone));
}

/** Sign-in name, compared loosely: trimmed, single spaces, lower case, Arabic digits as Latin. */
function normUser_(s) { return String(s || '').replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); }).trim().replace(/\s+/g, ' ').toLowerCase(); }
function findByUsername_(list, name) {
  const n = normUser_(name); if (!n) return null;
  for (let i = 0; i < list.length; i++) if (normUser_(list[i].username) === n) return list[i];
  return null;
}
/** Login with a mobile number OR a username ({phone: what was typed, password}). The app then keeps the returned phone (the account id). */
function login_(req) {
  const users = readAll_('Users'), typed = String(req.phone || '');
  const digits = normPhone_(typed), looksPhone = /^[\s+\-()0-9٠-٩]+$/.test(typed.trim());
  const u = (looksPhone && digits.length >= 10 ? findUserIn_(users, digits) : null) || findByUsername_(users, typed);
  if (!u) throw new Error('رقم الموبايل أو كلمة المرور غير صحيحة');
  return publicUser_(auth_({ phone: u.phone, password: req.password }, null, users));
}
/** Validates a username for a new/edited account; throws if taken by someone else (exceptPhone). Returns the cleaned name ('' = none). */
function cleanUsername_(raw, users, exceptPhone) {
  const u = String(raw || '').trim().replace(/\s+/g, ' ');
  if (!u) return '';
  if (u.length < 3 || u.length > 40) throw new Error('اسم المستخدم لازم يكون من 3 لـ 40 حرف');
  if (/^[\s+\-()0-9٠-٩]+$/.test(u)) throw new Error('اسم المستخدم لازم يكون فيه حروف مش أرقام بس');
  const other = findByUsername_(users, u);
  if (other && stripZ_(other.phone) !== stripZ_(exceptPhone || '')) throw new Error('اسم المستخدم مستخدم بالفعل');
  return u;
}
/** Internal account id for a doctor without a mobile: 11 digits starting with 9 (never an Egyptian 01 mobile). */
function newInternalPhone_(users) {
  for (;;) { let p = '9'; for (let i = 0; i < 10; i++) p += Math.floor(Math.random() * 10); if (!findUserIn_(users, p)) return p; }
}

/** Creates a staff account (admin / doctor / assistant). Used by seedAdmin() now, by admin handlers later. */
function createStaff_(phone, name, role, password, username) {
  phone = normPhone_(phone);
  if (findUser_(phone)) throw new Error('الرقم مسجل بالفعل: ' + phone);
  const salt = Utilities.getUuid();
  appendRow_('Users', {
    phone: phone, name: name, age: '', address: '', role: role,
    passwordHash: hash_(password, salt), salt: salt, avatarUrl: '', pulses: 0, points: 0,
    doctorId: '', createdAt: new Date().toISOString(), username: username || ''
  });
}

/** Run ONCE from the editor. Change the phone + password below BEFORE running (don't share them with anyone). */
function seedAdmin() {
  createStaff_('01000000000', 'Admin', 'admin', 'CHANGE_ME_12345');
}

/* ---------- Sheet helpers ---------- */

const migrated_ = {};
function sheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh && SCHEMA[name]) {            // new tabs (Consumables, Sessions, ...) are created on first use: no need to re-run setupDatabase
    sh = ss.insertSheet(name);
    const h = SCHEMA[name];
    sh.getRange(1, 1, sh.getMaxRows(), h.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    sh.setFrozenRows(1);
    migrated_[name] = true;
  }
  if (sh && SCHEMA[name] && !migrated_[name]) {   // existing tab missing newly added columns (appended at the end of SCHEMA): add their headers once per run
    migrated_[name] = true;
    const want = SCHEMA[name], have = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].filter(function (x) { return String(x) !== ''; });
    if (have.length < want.length && have.every(function (x, i) { return x === want[i]; })) {
      const extra = want.slice(have.length);
      sh.getRange(1, have.length + 1, sh.getMaxRows(), extra.length).setNumberFormat('@');
      sh.getRange(1, have.length + 1, 1, extra.length).setValues([extra]).setFontWeight('bold');
    }
  }
  return sh;
}

function readAll_(name) {
  const sh = sheet_(name);
  const values = sh.getDataRange().getValues();
  const headers = values.shift();
  return values.map(function (row) {
    const o = {};
    headers.forEach(function (h, i) { o[h] = row[i]; });
    return o;
  });
}

function appendRow_(name, obj) {
  const headers = SCHEMA[name];
  const sh = sheet_(name);
  const range = sh.getRange(sh.getLastRow() + 1, 1, 1, headers.length);
  range.setNumberFormat('@');   // force plain text so phone numbers keep their leading 0
  range.setValues([headers.map(function (h) { return obj[h] === undefined ? '' : String(obj[h]); })]);
}

/** Appends several rows with ONE write (much faster than appendRow_ in a loop). */
function appendRows_(name, list) {
  if (!list.length) return;
  const headers = SCHEMA[name], sh = sheet_(name);
  const range = sh.getRange(sh.getLastRow() + 1, 1, list.length, headers.length);
  range.setNumberFormat('@');
  range.setValues(list.map(function (obj) { return headers.map(function (h) { return obj[h] === undefined ? '' : String(obj[h]); }); }));
}

function newId_() { return Utilities.getUuid(); }

/* ---------- Step 4: Home data (public, no auth) ---------- */

/** Converts any Drive share link to https://lh3.googleusercontent.com/d/<ID>. */
function toImageUrl_(link) {
  link = String(link || '').trim();
  if (!link) return '';
  if (link.indexOf('lh3.googleusercontent.com') !== -1) return link;
  const m = link.match(/\/d\/([\w-]{15,})/) || link.match(/[?&]id=([\w-]{15,})/);
  return m ? 'https://lh3.googleusercontent.com/d/' + m[1] : link;
}

/** Slider tab: image links in column A (no header), any count. */
function getSlides_() {
  const sh = sheet_('Slider');
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getRange(1, 1, sh.getLastRow(), 1).getValues()
    .map(function (r) { return toImageUrl_(r[0]); })
    .filter(function (u) { return u; });
}

/** Answered inquiries only. Never exposes phone numbers. */
function getAnsweredQA_() {
  return readAll_('Inquiries')
    .filter(function (q) { return String(q.status) === 'answered' && String(q.answer).trim() && String(q.approved) !== 'false'; })
    .sort(function (a, b) { return String(b.answeredAt).localeCompare(String(a.answeredAt)); })
    .map(function (q) { return { id: q.id, question: q.question, answer: q.answer }; });
}

HANDLERS.getHome = function () { return { slides: getSlides_(), qa: getAnsweredQA_(), announcements: getAnnouncements_(), pharmaOpen: pharmaOpen_(), inquiryOpen: inquiryOpen_() }; };

/* Admin manages the home Q&A: edit / delete any shown question, or add his own (an Inquiries row with no client, already answered).
   Delete = status 'hidden' (the client who asked still sees his own question and its answer in his notifications). */
function cleanQA_(req) {
  const q = String(req.question || '').trim().replace(/[ \t]+/g, ' '), a = String(req.answer || '').trim().replace(/[ \t]+/g, ' ');
  if (q.length < 3 || q.length > 300) throw new Error('السؤال لازم يكون من 3 لـ 300 حرف');
  if (!a || a.length > 1000) throw new Error('الإجابة مطلوبة (الحد الأقصى 1000 حرف)');
  return { question: q, answer: a };
}
/** Admin: {id?, question, answer} — with id edits it, without adds a new one at the top. -> {qa} */
HANDLERS.saveQA = function (req) {
  auth_(req, ['admin']);
  const v = cleanQA_(req), id = String(req.id || ''), now = new Date().toISOString();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (id) {
      const q = readAll_('Inquiries').filter(function (x) { return String(x.id) === id; })[0];
      if (!q || String(q.status) !== 'answered') throw new Error('السؤال غير موجود');
      setCellById_('Inquiries', id, 'question', v.question); setCellById_('Inquiries', id, 'answer', v.answer);
    } else {
      appendRow_('Inquiries', { id: newId_(), patientPhone: '', question: v.question, answer: v.answer, status: 'answered', createdAt: now, answeredAt: now });
    }
  } finally { lock.releaseLock(); }
  return { qa: getAnsweredQA_() };
};
/** Admin: {id} — removes the question from the home Q&A. -> {qa} */
HANDLERS.deleteQA = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const q = readAll_('Inquiries').filter(function (x) { return String(x.id) === id; })[0];
    if (!q || String(q.status) !== 'answered') throw new Error('السؤال غير موجود');
    setCellById_('Inquiries', id, 'status', 'hidden');
  } finally { lock.releaseLock(); }
  return { qa: getAnsweredQA_() };
};

/* ---------- Step 5: Drawer backend (avatar upload + clinic WhatsApp number) ---------- */

const CLINIC_PHONE_SHEET_ID = '1ZrkVmGtlYXw8ljZrLRslbq2hYi0KGy_sZLmo4dOzz3c';
const PACKAGES_SHEET_ID = '1VwXfBTHpzlb2vlFG_oHVULUCK6XE9CWZQZvJaHJGXLs';   // A = bronze, B = silver, C = gold, D = diamond (value = pulses)
const PIN_SHEET_ID = '1Dasmghh4WHBr6Hv0V5Pf1HAKEmldbvIU0-potKmKrXA';        // A / B / C / D = 6-digit codes of bronze / silver / gold / diamond
const PRIVACY_URL_ = 'https://sites.google.com/view/dr-alyaa-beauty-clinic-privacy/home';
const IMAGES_FOLDER_NAME = 'ClinicApp Images';

/** Run ONCE from the editor to grant Drive + external Sheets access, then deploy a New version. */
function authorizeAll() {
  DriveApp.getRootFolder();
  SpreadsheetApp.openById(CLINIC_PHONE_SHEET_ID);
  SpreadsheetApp.openById(PACKAGES_SHEET_ID);
  SpreadsheetApp.openById(PIN_SHEET_ID);     // Step 12: also needs EDIT access (codes are removed after use)
  UrlFetchApp.fetch(PRIVACY_URL_, { muteHttpExceptions: true });   // Step 8e: asks for the external-request permission
}

function imagesFolder_() {
  const it = DriveApp.getFoldersByName(IMAGES_FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(IMAGES_FOLDER_NAME);
}

/** Saves a base64 image to Drive (anyone-with-link) and returns https://lh3.googleusercontent.com/d/<ID>. Reused by Diagnose uploads later. */
function saveImage_(b64, mime, name) {
  if (['image/jpeg', 'image/png', 'image/webp'].indexOf(mime) === -1) throw new Error('Invalid image type');
  if (!b64 || b64.length > 2800000) throw new Error('Image too large');
  const file = imagesFolder_().createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime, name));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://lh3.googleusercontent.com/d/' + file.getId();
}

function setUserField_(phone, field, value) {
  const sh = sheet_('Users');
  const values = sh.getDataRange().getValues();
  const col = SCHEMA.Users.indexOf(field) + 1;
  const strip = function (x) { return String(x).replace(/^0+/, ''); };
  for (let i = 1; i < values.length; i++) {
    if (strip(values[i][0]) === strip(phone)) {
      const cell = sh.getRange(i + 1, col);
      cell.setNumberFormat('@');
      cell.setValue(String(value));
      return;
    }
  }
  throw new Error('User not found');
}

HANDLERS.setAvatar = function (req) {
  const u = auth_(req);
  const url = saveImage_(String(req.data || ''), String(req.mime || ''), 'avatar_' + u.phone + '.jpg');
  setUserField_(u.phone, 'avatarUrl', url);
  return publicUser_(findUser_(normPhone_(u.phone)));
};

/** Clinic WhatsApp number = first valid number in column A of the clinic-phone sheet, as an international number (Egypt +20). */
HANDLERS.getClinicPhone = function () {
  const cache = CacheService.getScriptCache();
  let p = cache.get('clinicPhone');
  if (!p) {
    const sh = SpreadsheetApp.openById(CLINIC_PHONE_SHEET_ID).getSheets()[0];
    const vals = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
    for (let i = 0; i < vals.length && !p; i++) {
      let d = normPhone_(vals[i][0]);
      if (d.length >= 10) {
        if (d.indexOf('00') === 0) d = d.slice(2);
        else if (d.charAt(0) === '0') d = '20' + d.slice(1);
        else if (d.length === 10) d = '20' + d;
        p = d;
      }
    }
    if (!p) throw new Error('Clinic phone not found');
    cache.put('clinicPhone', p, 600);
  }
  return { phone: p };
};

/* ---------- Admin: home slider images + clinic WhatsApp number, managed from the app ---------- */

/** Slider tab, column A (no header): the raw links as stored, blanks skipped. */
function slideLinks_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Slider');
  if (!sh || sh.getLastRow() < 1) return [];
  return sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) { return String(r[0]).trim(); }).filter(function (x) { return x; });
}
/** Rewrites column A of the Slider tab with the given links (other columns are left alone). */
function writeSlides_(links) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName('Slider') || ss.insertSheet('Slider');
  const n = Math.max(sh.getLastRow(), links.length, 1);
  sh.getRange(1, 1, n, 1).clearContent();
  if (links.length) sh.getRange(1, 1, links.length, 1).setValues(links.map(function (x) { return [x]; }));
}
function slideItems_(links) { return { items: links.map(function (x) { return { link: x, url: toImageUrl_(x) }; }) }; }

/** Admin: slider images in order -> {items:[{link,url}]} */
HANDLERS.listSlides = function (req) { auth_(req, ['admin']); return slideItems_(slideLinks_()); };

/** Admin: {data (base64 jpeg), mime} -> saved to Drive (anyone with link) and added at the END of the slider. */
HANDLERS.addSlide = function (req) {
  auth_(req, ['admin']);
  if (slideLinks_().length >= 15) throw new Error('الحد الأقصى 15 صورة');
  const url = saveImage_(String(req.data || ''), String(req.mime || 'image/jpeg'), 'slide_' + newId_() + '.jpg');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { const links = slideLinks_(); links.push(url); writeSlides_(links); return slideItems_(links); }
  finally { lock.releaseLock(); }
};

/** Admin: {link} -> removed from the slider (the Drive file itself is kept). */
HANDLERS.deleteSlide = function (req) {
  auth_(req, ['admin']);
  const link = String(req.link || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const links = slideLinks_(), i = links.indexOf(link);
    if (i === -1) throw new Error('الصورة غير موجودة');
    links.splice(i, 1); writeSlides_(links); return slideItems_(links);
  } finally { lock.releaseLock(); }
};

/** Admin: {link, dir: -1 (earlier) | 1 (later)} -> reorders the slider. */
HANDLERS.moveSlide = function (req) {
  auth_(req, ['admin']);
  const link = String(req.link || ''), dir = Number(req.dir) === -1 ? -1 : 1;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const links = slideLinks_(), i = links.indexOf(link), j = i + dir;
    if (i === -1) throw new Error('الصورة غير موجودة');
    if (j >= 0 && j < links.length) { const x = links[i]; links[i] = links[j]; links[j] = x; writeSlides_(links); }
    return slideItems_(links);
  } finally { lock.releaseLock(); }
};

/** Admin: {clinicPhone: Egyptian mobile 01xxxxxxxxx} -> replaces the number in the clinic-phone sheet
 *  (the first cell of column A that holds a number, else A1) and clears the 10-min cache. */
HANDLERS.setClinicPhone = function (req) {
  auth_(req, ['admin']);
  let d = normPhone_(req.clinicPhone);
  if (d.indexOf('0020') === 0) d = '0' + d.slice(4); else if (d.indexOf('20') === 0 && d.length === 12) d = '0' + d.slice(2);
  if (!/^01[0125]\d{8}$/.test(d)) throw new Error('رقم الموبايل غير صحيح');
  const sh = SpreadsheetApp.openById(CLINIC_PHONE_SHEET_ID).getSheets()[0];
  const vals = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  let row = 1;
  for (let i = 0; i < vals.length; i++) if (normPhone_(vals[i][0]).length >= 10) { row = i + 1; break; }
  sh.getRange(row, 1).setNumberFormat('@').setValue(d);
  CacheService.getScriptCache().remove('clinicPhone');
  return { phone: '20' + d.slice(1) };
};

/* ---------- Step 6: Doctors list + booking + queue ---------- */

function stripZ_(x) { return String(x).replace(/^0+/, ''); }

/* Booking days: a reservation is for one clinic day (yyyy-MM-dd, Cairo). Today's queue = waiting reservations whose day is today or
   earlier (an unserved one from a past day stays at the front until staff close or cancel it). Future ones wait for their day. */
const BOOK_DAYS_AHEAD_ = 7, PHARMA_DAYS_AHEAD_ = 60;
function todayKey_() { return Utilities.formatDate(new Date(), CLINIC_TZ_, 'yyyy-MM-dd'); }
function dayPlus_(n) { return Utilities.formatDate(new Date(Date.now() + n * 86400000), CLINIC_TZ_, 'yyyy-MM-dd'); }
function resDay_(r) { return String(r.day || '') || dayKey_(r.createdAt); }
const byDayThenTime_ = function (a, b) { return resDay_(a).localeCompare(resDay_(b)) || String(a.createdAt).localeCompare(String(b.createdAt)); };
/** A requested day ('' = today) checked against [today, today + ahead]. */
function cleanDay_(raw, ahead, required) {
  const d = String(raw || '').trim(), today = todayKey_();
  if (!d) { if (required) throw new Error('اختار اليوم'); return today; }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d) || d < today || d > dayPlus_(ahead)) throw new Error('اليوم غير صحيح، اختار يوم من النهارده لحد ' + ahead + ' يوم قدام');
  return d;
}

/** ALL waiting reservations of a doctor (any day), in order: day, then booking time. */
function allWaitingFor_(doctorId) {
  return readAll_('Reservations')
    .filter(function (r) { return String(r.doctorId) === String(doctorId) && String(r.status) === 'waiting'; })
    .sort(byDayThenTime_);
}
/** TODAY's queue of a doctor (waiting reservations for today or an earlier day), in queue order. */
function waitingFor_(doctorId) {
  const today = todayKey_();
  return allWaitingFor_(doctorId).filter(function (r) { return resDay_(r) <= today; });
}

/** Public: doctors list (no login phone exposed) + how many are waiting for each. */
HANDLERS.getDoctors = function () {
  const waiting = {}, today = todayKey_();
  readAll_('Reservations').forEach(function (r) {
    if (String(r.status) === 'waiting' && resDay_(r) <= today) waiting[r.doctorId] = (waiting[r.doctorId] || 0) + 1;
  });
  return readAll_('Doctors').filter(function (d) { return String(d.doctorId); }).map(function (d) {
    return { doctorId: String(d.doctorId), name: d.name, specialty: d.specialty, fee: d.fee, days: d.days, hours: d.hours,
             photoUrl: toImageUrl_(d.photoUrl), waiting: waiting[d.doctorId] || 0 };
  });
};

/* ---------- Clinic accounts · Stage 4: what the client chose when booking ---------- */
const VISIT_TYPES_ = ['exam', 'consult', 'follow'];

/** Validates the booking choice. At least one of: one visit type (exam|consult|follow) and/or one or more sessions. */
function bookingChoice_(req) {
  let vt = String(req.visitType || '');
  if (vt && VISIT_TYPES_.indexOf(vt) === -1) throw new Error('نوع الحجز غير صحيح');
  const ids = Array.isArray(req.sessionIds) ? req.sessionIds.map(String).filter(function (x, i, a) { return x && a.indexOf(x) === i; }) : [];
  if (ids.length > 30) throw new Error('نوع الحجز غير صحيح');
  const sess = [];
  if (ids.length) {
    const all = {}; readAll_('Sessions').forEach(function (x) { all[String(x.id)] = x.name; });
    ids.forEach(function (id) { if (!all[id]) throw new Error('الجلسة غير موجودة'); sess.push({ id: id, name: all[id] }); });
  }
  const laser = false;    // laser is now booked separately (bookLaser): it is no longer part of a doctor booking
  if (!vt && !sess.length) vt = 'exam';    // old app versions send nothing: treat as a normal exam
  return { visitType: vt, sessions: sess, laser: laser };
}

/** Choice of a Reservations row, for the queue / reservations screens. */
function resChoice_(r) {
  let sess = [];
  try { sess = JSON.parse(String(r.sessions || '[]')) || []; } catch (e) { sess = []; }
  return { visitType: String(r.visitType || ''), sessions: sess.map(function (x) { return { id: String(x.id), name: String(x.name) }; }), laser: String(r.laser) === 'true' };
}

/** Patient books for himself; assistant/admin book for a patient by phone. */
/** Doctor working days are stored as "w:0,3" (0 = Sunday .. 6 = Saturday). Old free text = not restricted. */
function worksOn_(doc, ymd) {
  const m = /^w:([0-6](,[0-6])*)$/.exec(String((doc && doc.days) || ''));
  return !m || m[1].split(',').indexOf(String(new Date(ymd + 'T12:00:00Z').getUTCDay())) > -1;
}
function checkDays_(days) { if (!/^w:[0-6](,[0-6])*$/.test(days)) throw new Error('اختار أيام العمل'); }

HANDLERS.book = function (req) {
  const u = auth_(req, ['patient', 'assistant', 'admin']);
  const doctorId = String(req.doctorId || '');
  const doc = readAll_('Doctors').filter(function (d) { return String(d.doctorId) === doctorId; })[0];
  if (!doc) throw new Error('الطبيب غير موجود');
  const p = u.role === 'patient' ? u : findUser_(normPhone_(req.patientPhone));
  if (!p || String(p.role) !== 'patient') throw new Error('المريض غير مسجل');
  const ch = bookingChoice_(req);
  const day = cleanDay_(req.day, BOOK_DAYS_AHEAD_, false), today = todayKey_(), isToday = day === today;
  if (!worksOn_(doc, day)) throw new Error('الطبيب مش متاح في اليوم ده');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let position, resId;
  try {
    if (allWaitingFor_(doctorId).some(function (r) { return stripZ_(r.patientPhone) === stripZ_(p.phone); })) throw new Error('في حجز قائم بالفعل لنفس المريض مع الطبيب ده');
    resId = newId_();
    appendRow_('Reservations', { id: resId, doctorId: doctorId, patientPhone: String(p.phone), createdAt: new Date().toISOString(), status: 'waiting', visitType: ch.visitType, sessions: JSON.stringify(ch.sessions), day: day, laser: ch.laser ? 'true' : '' });
    const line = isToday ? waitingFor_(doctorId) : allWaitingFor_(doctorId).filter(function (r) { return resDay_(r) === day; });
    position = line.map(function (r) { return stripZ_(r.patientPhone); }).indexOf(stripZ_(p.phone)) + 1;
  } finally { lock.releaseLock(); }
  notifyExamBooked_(resId, doc, p, u, ch, day);              // every assistant is told about every doctor booking
  if (isToday) notifyQueue_(doctorId);                      // booked as 1st or 2nd in line: tell him now
  return { doctorName: doc.name, patientName: p.name, position: position, ahead: position - 1, day: day, today: isToday };
};

HANDLERS.lookupPatient = function (req) {
  auth_(req, ['assistant', 'admin']);
  const p = findUser_(normPhone_(req.patientPhone));
  if (!p || String(p.role) !== 'patient') return null;
  return { phone: String(p.phone), name: p.name, age: p.age, address: p.address };
};

/** Staff adds a patient who has no password yet (the patient can claim the account later by registering with the same phone). */
HANDLERS.addPatient = function (req) {
  auth_(req, ['assistant', 'admin']);
  const phone = normPhone_(req.patientPhone), name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const age = normPhone_(req.age), address = String(req.address || '').trim();
  if (name.length < 2) throw new Error('اسم المريض مطلوب');
  if (!age || Number(age) < 1 || Number(age) > 120) throw new Error('السن غير صحيح');
  if (!address) throw new Error('العنوان مطلوب');
  if (phone.length !== 11) throw new Error('رقم الموبايل لازم يكون 11 رقم');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (findUser_(phone)) throw new Error('رقم الموبايل ده مسجل بالفعل');
    appendRow_('Users', { phone: phone, name: name, age: age, address: address, role: 'patient', passwordHash: '', salt: '',
                          avatarUrl: '', pulses: 0, points: 0, doctorId: '', createdAt: new Date().toISOString() });
  } finally { lock.releaseLock(); }
  return { phone: phone, name: name, age: age, address: address };
};

/** Overrides the Step 2 register: also lets a patient CLAIM an account that staff created without a password. */
HANDLERS.register = function (req) {
  const phone = normPhone_(req.phone), name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const age = normPhone_(req.age), address = String(req.address || '').trim(), password = String(req.password || '');
  if (name.split(' ').length < 3) throw new Error('لازم الإسم ثلاثي');
  if (!age || Number(age) < 1 || Number(age) > 120) throw new Error('السن غير صحيح');
  if (!address) throw new Error('العنوان مطلوب');
  if (phone.length !== 11) throw new Error('رقم الموبايل لازم يكون 11 رقم');
  if (password.length < 8) throw new Error('كلمة السر لازم تكون 8 حروف أو أرقام على الأقل');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ex = findUser_(phone), salt = Utilities.getUuid(), hash = hash_(password, salt);
    if (ex) {
      if (String(ex.passwordHash) || String(ex.role) !== 'patient') throw new Error('رقم الموبايل ده مسجل بالفعل');
      setUserField_(ex.phone, 'name', name); setUserField_(ex.phone, 'age', age); setUserField_(ex.phone, 'address', address);
      setUserField_(ex.phone, 'salt', salt); setUserField_(ex.phone, 'passwordHash', hash);
    } else {
      appendRow_('Users', { phone: phone, name: name, age: age, address: address, role: 'patient', passwordHash: hash, salt: salt,
                            avatarUrl: '', pulses: 0, points: 0, doctorId: '', createdAt: new Date().toISOString() });
    }
  } finally { lock.releaseLock(); }
  return publicUser_(findUser_(phone));
};

/** A doctor booking was made (by the patient or by staff): one in-app notification + one push for every assistant
 *  (type 'exam_book', refId = reservation id). The assistant who made the booking himself is not notified.
 *  Silent on failure so a notification problem never fails the booking. */
function notifyExamBooked_(resId, doc, patient, by, ch, day) {
  try {
    const byPhone = stripZ_(by.phone);
    const staff = readAll_('Users').filter(function (x) { return String(x.role) === 'assistant' && stripZ_(x.phone) !== byPhone; });
    if (!staff.length) return;
    const now = new Date().toISOString();
    appendRows_('Notifications', staff.map(function (a) { return { id: newId_(), toPhone: String(a.phone), type: 'exam_book', refId: String(resId), read: 'false', createdAt: now }; }));
    const VT = { exam: 'كشف', consult: 'استشارة', follow: 'متابعة' };
    const what = [ch.visitType ? VT[ch.visitType] : ''].concat(ch.sessions.map(function (x) { return x.name; })).filter(Boolean).join('، ');
    pushTo_(staff.map(function (a) { return String(a.phone); }), 'حجز جديد مع ' + (doc.name || ''),
      (patient.name || '') + ' — ' + patient.phone + '\n' + (day === todayKey_() ? 'النهارده · ' : '') + dayAr_(day) + (what ? ' · ' + what : '') + (String(by.role) !== 'patient' ? '\n(اتحجز بواسطة ' + (by.name || '') + ')' : ''));
  } catch (e) { console.error('notifyExamBooked_ ' + e); }
}

/* ---------- Laser appointments (separate from doctor bookings) ---------- */
const LASER_DAYS_AHEAD_ = 60;    // up to two months ahead
function cleanTime_(raw) {
  const m = String(raw || '').trim().match(/^(\d{1,2}):(\d{2})$/);
  if (!m || +m[1] > 23 || +m[2] > 59) throw new Error('اختار الساعة');
  return ('0' + m[1]).slice(-2) + ':' + m[2];
}
function nowTimeKey_() { return Utilities.formatDate(new Date(), CLINIC_TZ_, 'HH:mm'); }
function laserOut_(r) { return { id: String(r.id), day: String(r.day), time: String(r.time), status: String(r.status), createdAt: String(r.createdAt) }; }
/** Waiting laser bookings in queue order: day, then hour, then who booked first. */
function laserWaiting_() {
  return readAll_('LaserBookings').filter(function (r) { return String(r.status) === 'waiting'; })
    .sort(function (a, b) { return String(a.day).localeCompare(String(b.day)) || String(a.time).localeCompare(String(b.time)) || String(a.createdAt).localeCompare(String(b.createdAt)); });
}

/** Patient books a laser appointment for himself; assistant/admin book for a patient by phone. Day: today .. +60 days. Time: HH:mm. */
HANDLERS.bookLaser = function (req) {
  const u = auth_(req, ['patient', 'assistant', 'admin']);
  const p = u.role === 'patient' ? u : findUser_(normPhone_(req.patientPhone));
  if (!p || String(p.role) !== 'patient') throw new Error('المريض غير مسجل');
  const day = cleanDay_(req.day, LASER_DAYS_AHEAD_, true), time = cleanTime_(req.time);
  if (day === todayKey_() && time <= nowTimeKey_()) throw new Error('الساعة دي عدّت، اختار ساعة بعد دلوقتي');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let row;
  try {
    if (laserWaiting_().some(function (r) { return stripZ_(r.patientPhone) === stripZ_(p.phone); })) throw new Error('في حجز ليزر قائم بالفعل لنفس المريض');
    row = { id: newId_(), patientPhone: String(p.phone), day: day, time: time, createdAt: new Date().toISOString(), status: 'waiting', bookedBy: String(u.phone), remindedAt: '' };
    appendRow_('LaserBookings', row);
  } finally { lock.releaseLock(); }
  notifyLaserBooked_(row, p, u);
  return { id: row.id, day: day, time: time, patientName: p.name };
};

/** Patient's own waiting laser bookings. */
HANDLERS.myLaserBookings = function (req) {
  const u = auth_(req, ['patient']), me = stripZ_(u.phone);
  return { items: laserWaiting_().filter(function (r) { return stripZ_(r.patientPhone) === me; }).map(laserOut_) };
};

/** Patient cancels his own waiting laser booking; assistant/admin can cancel any. */
HANDLERS.cancelLaserBooking = function (req) {
  const u = auth_(req, ['patient', 'assistant', 'admin']);
  const id = String(req.id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const r = readAll_('LaserBookings').filter(function (x) { return String(x.id) === id; })[0];
    if (!r || String(r.status) !== 'waiting') throw new Error('الحجز غير موجود');
    if (u.role === 'patient' && stripZ_(r.patientPhone) !== stripZ_(u.phone)) throw new Error('غير مصرح لك بهذه العملية');
    setCellById_('LaserBookings', id, 'status', 'cancelled');
  } finally { lock.releaseLock(); }
  return { ok: true };
};

/** '14:30' -> '2:30 م' (Arabic, used in push texts). */
function hmAr_(hm) {
  const h = +String(hm).slice(0, 2), m = String(hm).slice(3, 5);
  return (h % 12 || 12) + ':' + m + ' ' + (h >= 12 ? 'م' : 'ص');
}
/** 'yyyy-MM-dd' -> 'السبت ١٩ ديسمبر' (Arabic, used in push texts). */
function dayAr_(ymd) {
  const m = String(ymd || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return String(ymd || '');
  const D = ['الأحد', 'الاثنين', 'الثلاثاء', 'الأربعاء', 'الخميس', 'الجمعة', 'السبت'];
  const M = ['يناير', 'فبراير', 'مارس', 'أبريل', 'مايو', 'يونيو', 'يوليو', 'أغسطس', 'سبتمبر', 'أكتوبر', 'نوفمبر', 'ديسمبر'];
  const d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], 12));
  return D[d.getUTCDay()] + ' ' + (+m[3]) + ' ' + M[+m[2] - 1];
}
/** A laser booking was made: one in-app notification + one push for every assistant and admin (type 'laser_book', refId = booking id).
 *  Silent on failure so a notification problem never fails the booking. */
function notifyLaserBooked_(row, patient, by) {
  try {
    const staff = readAll_('Users').filter(function (x) { return ['assistant', 'admin'].indexOf(String(x.role)) > -1; });
    if (!staff.length) return;
    const now = new Date().toISOString();
    appendRows_('Notifications', staff.map(function (a) { return { id: newId_(), toPhone: String(a.phone), type: 'laser_book', refId: String(row.id), read: 'false', createdAt: now }; }));
    pushTo_(staff.map(function (a) { return String(a.phone); }), 'حجز ليزر جديد',
      (patient.name || '') + ' — ' + patient.phone + '\n' + dayAr_(row.day) + ' · ' + hmAr_(row.time) + (String(by.role) !== 'patient' ? '\n(اتحجز بواسطة ' + (by.name || '') + ')' : ''));
  } catch (e) { console.error('notifyLaserBooked_ ' + e); }
}

/** Staff: the laser queue. Only days that have waiting bookings, nearest day first; inside a day by hour, then by who booked first. */
HANDLERS.laserQueue = function (req) {
  auth_(req, ['assistant', 'admin']);
  const users = readAll_('Users'), byPhone = {};
  users.forEach(function (x) { byPhone[stripZ_(x.phone)] = x; });
  const days = [], idx = {};
  laserWaiting_().forEach(function (r) {
    const pt = byPhone[stripZ_(r.patientPhone)] || {};
    const d = String(r.day);
    if (idx[d] === undefined) { idx[d] = days.length; days.push({ day: d, items: [] }); }
    days[idx[d]].items.push({ id: String(r.id), patientName: String(pt.name || ''), patientPhone: String(r.patientPhone), time: String(r.time), createdAt: String(r.createdAt) });
  });
  return { days: days, today: todayKey_() };
};

/** Staff: the laser session of this appointment is finished (leaves the queue). */
HANDLERS.doneLaserBooking = function (req) {
  auth_(req, ['assistant', 'admin']);
  const id = String(req.id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const r = readAll_('LaserBookings').filter(function (x) { return String(x.id) === id; })[0];
    if (!r || String(r.status) !== 'waiting') throw new Error('الحجز غير موجود');
    setCellById_('LaserBookings', id, 'status', 'done');
  } finally { lock.releaseLock(); }
  return { ok: true };
};

/** Daily reminder (time trigger): every waiting laser booking whose day is TOMORROW gets one in-app notification (type 'laser_remind')
 *  + one push to the patient. remindedAt makes it once per booking. Install ONCE by running setupLaserTriggers() from the editor. */
function laserRemind_() {
  try {
    const tomorrow = Utilities.formatDate(new Date(Date.now() + 86400000), CLINIC_TZ_, 'yyyy-MM-dd');
    const due = [];
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const now = new Date().toISOString();
      laserWaiting_().forEach(function (r) {
        if (String(r.day) !== tomorrow || String(r.remindedAt)) return;
        appendRow_('Notifications', { id: newId_(), toPhone: String(r.patientPhone), type: 'laser_remind', refId: String(r.id), read: 'false', createdAt: now });
        setCellById_('LaserBookings', String(r.id), 'remindedAt', now);
        due.push(r);
      });
    } finally { lock.releaseLock(); }
    due.forEach(function (r) { pushTo_(String(r.patientPhone), 'تذكير بموعد الليزر', 'موعد الليزر بتاعك بكرة الساعة ' + hmAr_(r.time) + '. منتظرينك!'); });
  } catch (e) { console.error('laserRemind_ ' + e); }
}
function setupLaserTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'laserRemind_') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('laserRemind_').timeBased().atHour(10).nearMinute(0).everyDays(1).inTimezone(CLINIC_TZ_).create();
}

/* ---------- Step 7b: Patient inquiry ---------- */

/* Inquiries on/off (admin switch, takes effect at once). Stored in Script Properties, same idea as PHARMA_OPEN. */
function inquiryOpen_() { return PropertiesService.getScriptProperties().getProperty('INQUIRY_OPEN') !== '0'; }
HANDLERS.getInquiryStatus = function () { return { open: inquiryOpen_() }; };
HANDLERS.setInquiryOpen = function (req) {
  auth_(req, ['admin']);
  const open = req.open === true || req.open === 'true';
  PropertiesService.getScriptProperties().setProperty('INQUIRY_OPEN', open ? '1' : '0');
  return { open: open };
};
/** Admin: {id} — approves an answered client question so it shows on Home. -> {ok} */
HANDLERS.approveInquiry = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const q = readAll_('Inquiries').filter(function (x) { return String(x.id) === id; })[0];
    if (!q) throw new Error('السجل غير موجود');
    if (String(q.status) !== 'answered') throw new Error('رد على الاستفسار الأول');
    setCellById_('Inquiries', id, 'approved', 'true');
  } finally { lock.releaseLock(); }
  return { ok: true };
};

/** Patient sends a question. Saved as status 'new' (not shown on Home until an admin answers) + a notification for every admin. */
HANDLERS.sendInquiry = function (req) {
  const u = auth_(req, ['patient']);
  if (!inquiryOpen_()) throw new Error('الاستفسارات غير متاحة حالياً');
  const q = String(req.question || '').trim().replace(/\s+/g, ' ');
  if (q.length < 3) throw new Error('اكتب استفسارك');
  if (q.length > 500) throw new Error('الاستفسار طويل (الحد الأقصى 500 حرف)');
  const id = newId_(), now = new Date().toISOString();
  let admins = [];
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    appendRow_('Inquiries', { id: id, patientPhone: String(u.phone), question: q, answer: '', status: 'new', createdAt: now, answeredAt: '', approved: 'false' });
    admins = readAll_('Users').filter(function (x) { return String(x.role) === 'admin'; });
    admins.forEach(function (a) {
      appendRow_('Notifications', { id: newId_(), toPhone: String(a.phone), type: 'inquiry', refId: id, read: 'false', createdAt: now });
    });
  } finally { lock.releaseLock(); }
  pushTo_(admins.map(function (a) { return String(a.phone); }), 'استفسار جديد', (u.name || '') + ' — ' + u.phone + '\n' + q.slice(0, 120));
  return { id: id };
};

/* ---------- Pharma-company visit requests (public: no account) ---------- */

/** Anyone can send: name + company + job + optional message (max 50 words). Saved, then one notification + push for every admin, doctor and assistant.
 *  Anti-spam (no login to rely on): max 10 requests per 10 minutes for the whole clinic, and an identical request within 10 minutes is ignored. */
/* Pharma visits on/off (admin switch, takes effect at once). Stored in Script Properties. */
function pharmaOpen_() { return PropertiesService.getScriptProperties().getProperty('PHARMA_OPEN') !== '0'; }
HANDLERS.getPharmaStatus = function () { return { open: pharmaOpen_() }; };
HANDLERS.setPharmaOpen = function (req) {
  auth_(req, ['admin']);
  const open = req.open === true || req.open === 'true';
  PropertiesService.getScriptProperties().setProperty('PHARMA_OPEN', open ? '1' : '0');
  return { open: open };
};

HANDLERS.sendPharmaVisit = function (req) {
  if (!pharmaOpen_()) throw new Error('الزيارات غير متاحة حالياً');
  const clean = function (v, max) { return String(v || '').trim().replace(/\s+/g, ' ').slice(0, max); };
  const name = clean(req.name, 60), company = clean(req.company, 80), job = clean(req.job, 60);
  const message = String(req.message || '').trim().replace(/[ \t]+/g, ' ').slice(0, 600);
  if (name.length < 2 || company.length < 2 || job.length < 2) throw new Error('اكتب الإسم والشركة والوظيفة');
  if ((message.match(/\S+/g) || []).length > 50) throw new Error('الرسالة لازم تكون 50 كلمة أو أقل');
  const visitDay = cleanDay_(req.visitDay, PHARMA_DAYS_AHEAD_, true);
  const cache = CacheService.getScriptCache();
  const dupKey = 'ph_' + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, [name, company, job, message, visitDay].join('|'), Utilities.Charset.UTF_8));
  if (cache.get(dupKey)) return { id: '' };
  const n = +(cache.get('ph_rl') || 0);
  if (n >= 10) throw new Error('طلبات كتير في وقت قصير، حاول بعد شوية');
  cache.put('ph_rl', String(n + 1), 600); cache.put(dupKey, '1', 600);
  const id = newId_(), now = new Date().toISOString();
  let staff = [];
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    appendRow_('PharmaVisits', { id: id, name: name, company: company, job: job, message: message, createdAt: now, visitDay: visitDay });
    staff = readAll_('Users').filter(function (x) { return ['admin', 'doctor', 'assistant'].indexOf(String(x.role)) > -1; });
    appendRows_('Notifications', staff.map(function (a) { return { id: newId_(), toPhone: String(a.phone), type: 'pharma', refId: id, read: 'false', createdAt: now }; }));
  } finally { lock.releaseLock(); }
  pushTo_(staff.map(function (a) { return String(a.phone); }), 'زيارة شركة أدوية', name + ' (' + job + ') — ' + company + '\n' + dayAr_(visitDay) + (message ? '\n' + message.replace(/\s+/g, ' ').slice(0, 100) : ''));
  return { id: id };
};

/* ---------- Step 7c: Queue tracking ---------- */

/** Patient's own waiting reservations: one entry per doctor with his position and how many are ahead of him. */
HANDLERS.myQueue = function (req) {
  const u = auth_(req, ['patient']);
  const me = stripZ_(u.phone), out = [], today = todayKey_();
  readAll_('Doctors').forEach(function (d) {
    if (!String(d.doctorId)) return;
    const all = allWaitingFor_(d.doctorId);
    all.forEach(function (r) {
      if (stripZ_(r.patientPhone) !== me) return;
      const day = resDay_(r), future = day > today;
      const line = future ? all.filter(function (x) { return resDay_(x) === day; }) : all.filter(function (x) { return resDay_(x) <= today; });
      const i = line.indexOf(r);
      out.push({ doctorId: String(d.doctorId), doctorName: d.name, specialty: d.specialty, position: i + 1, ahead: i, total: line.length,
                 reservationId: String(r.id), choice: resChoice_(r), day: future ? day : today, future: future });
    });
  });
  // laser appointment: tracking opens only on the day of the appointment (position among today's waiting laser bookings)
  let laser = null;
  const lw = laserWaiting_().filter(function (r) { return String(r.day) === today; }), li = lw.map(function (r) { return stripZ_(r.patientPhone); }).indexOf(me);
  if (li > -1) laser = { id: String(lw[li].id), day: today, time: String(lw[li].time), position: li + 1, ahead: li, total: lw.length };
  return { items: out, laser: laser };
};

/* ---------- Step 7d: Notifications ---------- */

/** Update one cell of the row whose first column (id) matches. Used for Notifications.read / Requests.status. */
function setCellById_(name, id, field, value) {
  const sh = sheet_(name), values = sh.getDataRange().getValues();
  const col = SCHEMA[name].indexOf(field) + 1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      const cell = sh.getRange(i + 1, col);
      cell.setNumberFormat('@'); cell.setValue(String(value));
      return;
    }
  }
  throw new Error('السجل غير موجود');
}

/** Logged-in user's notifications (newest first, max 50), each enriched with what the card needs to show. */
HANDLERS.getNotifications = function (req) {
  const u = auth_(req);
  const me = stripZ_(u.phone);
  const byId = function (rows) { const m = {}; rows.forEach(function (r) { m[String(r.id)] = r; }); return m; };
  const inq = byId(readAll_('Inquiries')), reqs = byId(readAll_('Requests'));
  let pharma = null, resv = null, docs = null, visits = null, lasers = null;   // loaded only when this user has such a notification
  const nameOf = function (phone) { const x = findUser_(normPhone_(phone)); return x ? x.name : ''; };
  const mine = readAll_('Notifications')
    .filter(function (n) { return stripZ_(n.toPhone) === me; })
    .sort(function (a, b) { return String(b.createdAt).localeCompare(String(a.createdAt)); })
    .slice(0, 50);
  const items = mine.map(function (n) {
    const o = { id: String(n.id), type: String(n.type), refId: String(n.refId), read: String(n.read) === 'true', createdAt: String(n.createdAt) };
    if (o.type === 'inquiry_reply' || o.type === 'inquiry') {
      const q = inq[o.refId] || {};
      o.question = q.question || ''; o.answer = q.answer || '';
      if (o.type === 'inquiry') { o.patientName = nameOf(q.patientPhone); o.inqStatus = String(q.status); o.inqApproved = String(q.approved) !== 'false'; }
    } else if (o.type === 'pulses' || o.type === 'points') {
      const r = reqs[o.refId] || {};
      o.amount = r.amount || ''; o.status = r.status || ''; o.fromName = nameOf(r.fromPhone);    } else if (o.type === 'pharma') {
      if (!pharma) pharma = byId(readAll_('PharmaVisits'));
      const v = pharma[o.refId] || {};
      o.name = v.name || ''; o.company = v.company || ''; o.job = v.job || ''; o.message = v.message || ''; o.visitDay = String(v.visitDay || '');
      o.patientName = o.name + ' — ' + o.company;
    } else if (o.type === 'queue_now' || o.type === 'queue_next') {
      if (!resv) { resv = byId(readAll_('Reservations')); docs = {}; readAll_('Doctors').forEach(function (d) { docs[String(d.doctorId)] = d.name; }); }
      const r = resv[o.refId] || {};
      o.doctorName = docs[String(r.doctorId)] || ''; o.status = String(r.status || '');
    } else if (o.type === 'laser') {
      if (!visits) visits = byId(readAll_('Visits'));
      const v = visits[o.refId] || {};
      o.pulses = Number(v.laserPulses) || 0; o.covered = Number(v.laserCovered) || 0; o.doctorName = String(v.doctorName || '');
    } else if (o.type === 'laser_book' || o.type === 'laser_remind') {
      if (!lasers) lasers = byId(readAll_('LaserBookings'));
      const b = lasers[o.refId] || {};
      o.patientName = nameOf(b.patientPhone); o.patientPhone = String(b.patientPhone || ''); o.bookedAt = String(b.createdAt || ''); o.bookedByName = (b.bookedBy && stripZ_(b.bookedBy) !== stripZ_(b.patientPhone)) ? nameOf(b.bookedBy) : ''; o.day = String(b.day || ''); o.time = String(b.time || ''); o.status = String(b.status || '');
    } else if (o.type === 'exam_book') {
      if (!resv) { resv = byId(readAll_('Reservations')); docs = {}; readAll_('Doctors').forEach(function (d) { docs[String(d.doctorId)] = d.name; }); }
      const r = resv[o.refId] || {};
      o.doctorName = docs[String(r.doctorId)] || ''; o.status = String(r.status || '');
      o.patientName = nameOf(r.patientPhone); o.patientPhone = String(r.patientPhone || ''); o.day = resDay_(r);
      o.choice = resChoice_(r); o.bookedAt = String(r.createdAt || '');
    } else if (o.type === 'pkg') {
      const r = reqs[o.refId] || {};
      o.amount = r.amount || ''; o.status = r.status || ''; o.fromName = nameOf(r.patientPhone); o.fromPhone = String(r.patientPhone || '');
      o.pkg = String(r.type || '').replace('pkg_', ''); const pk = packageById_(o.pkg); o.pkgName = pk ? pk.name : '';
    }
    return o;
  });
  return { items: items, unread: items.filter(function (i) { return !i.read; }).length };
};

/** Cheap unread counter for the live badge (reads only the Notifications sheet). */
HANDLERS.unreadCount = function (req) {
  const u = auth_(req), me = stripZ_(u.phone);
  return { unread: readAll_('Notifications').filter(function (n) { return stripZ_(n.toPhone) === me && String(n.read) !== 'true'; }).length };
};

HANDLERS.markRead = function (req) {
  const u = auth_(req);
  const id = String(req.id || '');
  const n = readAll_('Notifications').filter(function (x) { return String(x.id) === id; })[0];
  if (!n || stripZ_(n.toPhone) !== stripZ_(u.phone)) throw new Error('السجل غير موجود');
  setCellById_('Notifications', id, 'read', 'true');
  return { ok: true };
};

/** Patient approves/rejects a pulses/points deduction request addressed to him. Approve = checks balance, deducts, marks approved. */
HANDLERS.respondRequest = function (req) {
  const u = auth_(req, ['patient']);
  const id = String(req.id || ''), approve = req.approve === true || req.approve === 'true';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let status, balance;
  try {
    const r = readAll_('Requests').filter(function (x) { return String(x.id) === id; })[0];
    if (!r || stripZ_(r.patientPhone) !== stripZ_(u.phone)) throw new Error('السجل غير موجود');
    if (String(r.status) !== 'pending') throw new Error('الطلب تم الرد عليه بالفعل');
    const field = String(r.type) === 'pulses' ? 'pulses' : String(r.type) === 'points' ? 'points' : '';
    if (!field) throw new Error('السجل غير موجود');
    const amount = Number(r.amount);
    if (!(amount > 0)) throw new Error('السجل غير موجود');
    const fresh = findUser_(normPhone_(u.phone));           // re-read inside the lock: balance may have changed
    balance = Number(fresh[field]) || 0;
    if (approve) {
      if (amount > balance) throw new Error('الرصيد غير كافي');
      balance -= amount;
      setUserField_(u.phone, field, balance);
    }
    status = approve ? 'approved' : 'rejected';
    setCellById_('Requests', id, 'status', status);
  } finally { lock.releaseLock(); }
  return { status: status, balance: balance };
};

/* ---------- Step 8a: Admin answers inquiries ---------- */

/** Admin answers a patient's inquiry: it becomes 'answered' (so it shows in Home QA and loses its "new" state) and the patient gets an 'inquiry_reply' notification. */
HANDLERS.answerInquiry = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || ''), ans = String(req.answer || '').trim();
  if (!ans) throw new Error('اكتب الرد');
  if (ans.length > 1000) throw new Error('الرد طويل (الحد الأقصى 1000 حرف)');
  let replyTo = '';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const q = readAll_('Inquiries').filter(function (x) { return String(x.id) === id; })[0];
    if (!q) throw new Error('السجل غير موجود');
    if (String(q.status) === 'answered') throw new Error('الاستفسار تم الرد عليه بالفعل');
    const now = new Date().toISOString();
    setCellById_('Inquiries', id, 'answer', ans);
    setCellById_('Inquiries', id, 'status', 'answered');
    setCellById_('Inquiries', id, 'answeredAt', now);
    appendRow_('Notifications', { id: newId_(), toPhone: String(q.patientPhone), type: 'inquiry_reply', refId: id, read: 'false', createdAt: now });
    replyTo = String(q.patientPhone);
  } finally { lock.releaseLock(); }
  pushTo_(replyTo, 'ردّ على استفسارك', 'تم الرد على استفسارك. افتح التطبيق لقراءة الرد.');
  return { ok: true };
};

/* ---------- Step 8b: Admin adds a doctor ---------- */


/** Stage 3: the doctor's prices (consultation / follow-up) and his percentages. `fee` = سعر الكشف. Percent = 0..100. */
function doctorRates_(req) {
  const num = function (x) { return Number(String(x == null ? '' : x).replace(/[^\d.]/g, '')); };
  const fee = num(req.fee), feeConsult = num(req.feeConsult), feeFollow = num(req.feeFollow), pctFee = num(req.pctFee), pctSession = num(req.pctSession);
  if (!(fee > 0) || fee > 100000) throw new Error('سعر الكشف غير صحيح');
  if (!(feeConsult > 0) || feeConsult > 100000) throw new Error('سعر الاستشارة غير صحيح');
  if (!(feeFollow > 0) || feeFollow > 100000) throw new Error('سعر المتابعة غير صحيح');
  if (!(pctFee >= 0 && pctFee <= 100) || String(req.pctFee) === '') throw new Error('نسبة الكشف غير صحيحة');
  if (!(pctSession >= 0 && pctSession <= 100) || String(req.pctSession) === '') throw new Error('نسبة الجلسات غير صحيحة');
  const pctLaser = req.pctLaser == null || String(req.pctLaser) === '' ? 0 : num(req.pctLaser);     // older app versions don't send it
  if (!(pctLaser >= 0 && pctLaser <= 100)) throw new Error('نسبة الليزر غير صحيحة');
  return { fee: fee, feeConsult: feeConsult, feeFollow: feeFollow, pctFee: pctFee, pctSession: pctSession, pctLaser: pctLaser };
}

/** Admin only: rates of every doctor (kept out of the public getDoctors, which shows the consultation fee only). */
HANDLERS.getDoctorRates = function (req) {
  const users = readAll_('Users');
  auth_(req, ['admin'], users);
  const out = {};
  readAll_('Doctors').filter(function (d) { return String(d.doctorId); }).forEach(function (d) {
    const acc = findUserIn_(users, String(d.phone)) || {};
    out[String(d.doctorId)] = { username: String(acc.username || ''), phone: String(d.phone).charAt(0) === '9' ? '' : String(d.phone), fee: Number(d.fee) || 0, feeConsult: Number(d.feeConsult) || 0, feeFollow: Number(d.feeFollow) || 0, pctFee: Number(d.pctFee) || 0, pctSession: Number(d.pctSession) || 0, pctLaser: Number(d.pctLaser) || 0 };
  });
  return { rates: out };
};

/** Admin only. Creates the doctor's login (Users, role 'doctor', doctorId) + his row in Doctors. Schedule (days/hours) and fee are set here by the admin only. */
HANDLERS.addDoctor = function (req) {
  auth_(req, ['admin']);
  const name = String(req.name || '').trim().replace(/\s+/g, ' ');
  let phone = normPhone_(req.staffPhone);            // NOT req.phone/password: those are the ADMIN's own credentials used by auth_. Optional now.
  const password = String(req.staffPassword || '');
  const specialty = String(req.specialty || '').trim();
  const days = String(req.days || '').trim();
  const hours = String(req.hours || '').trim();
  if (name.length < 2) throw new Error('اسم الطبيب مطلوب');
  if (phone && !/^01[0125]\d{8}$/.test(phone)) throw new Error('رقم الموبايل لازم يكون 11 رقم');
  if (!phone && !String(req.username || '').trim()) throw new Error('اكتب رقم الموبايل أو اسم المستخدم');
  if (password.length < 8) throw new Error('كلمة السر لازم تكون 8 حروف أو أرقام على الأقل');
  if (!specialty || !days || !hours) throw new Error('املأ كل الحقول');
  checkDays_(days);
  if (name.length > 80 || specialty.length > 80 || days.length > 120 || hours.length > 120) throw new Error('أحد الحقول طويل جداً');
  const r = doctorRates_(req);
  const doctorId = newId_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const users = readAll_('Users');
    const username = cleanUsername_(req.username, users, '');
    if (!phone) phone = newInternalPhone_(users);
    createStaff_(phone, name, 'doctor', password, username);  // throws if the phone is already registered
    setUserField_(phone, 'doctorId', doctorId);
    appendRow_('Doctors', { doctorId: doctorId, phone: phone, name: name, specialty: specialty, fee: r.fee, days: days, hours: hours, photoUrl: '', createdAt: new Date().toISOString(), feeConsult: r.feeConsult, feeFollow: r.feeFollow, pctFee: r.pctFee, pctSession: r.pctSession, pctLaser: r.pctLaser });
  } finally { lock.releaseLock(); }
  return { doctorId: doctorId, name: name };
};

/* ---------- Step 8c: Admin adds an assistant ---------- */

/** Admin only. Registers an assistant account (Users, role 'assistant'). The phone is the username. */
HANDLERS.addAssistant = function (req) {
  auth_(req, ['admin']);
  const name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const phone = normPhone_(req.staffPhone);          // NOT req.phone/password: those are the ADMIN's own credentials used by auth_
  const password = String(req.staffPassword || '');
  if (name.length < 2) throw new Error('اسم الأسيستنت مطلوب');
  if (name.length > 80) throw new Error('أحد الحقول طويل جداً');
  if (phone.length !== 11) throw new Error('رقم الموبايل لازم يكون 11 رقم');
  if (password.length < 8) throw new Error('كلمة السر لازم تكون 8 حروف أو أرقام على الأقل');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { createStaff_(phone, name, 'assistant', password); }   // throws if the phone is already registered
  finally { lock.releaseLock(); }
  return { name: name };
};

/** Admin only. Registers another admin account (Users, role 'admin'). Same fields and checks as addAssistant. */
HANDLERS.addAdmin = function (req) {
  auth_(req, ['admin']);
  const name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const phone = normPhone_(req.staffPhone);
  const password = String(req.staffPassword || '');
  if (name.length < 2) throw new Error('اسم المدير مطلوب');
  if (name.length > 80) throw new Error('أحد الحقول طويل جداً');
  if (phone.length !== 11) throw new Error('رقم الموبايل لازم يكون 11 رقم');
  if (password.length < 8) throw new Error('كلمة السر لازم تكون 8 حروف أو أرقام على الأقل');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { createStaff_(phone, name, 'admin', password); }
  finally { lock.releaseLock(); }
  return { name: name };
};

/* ---------- Admins: list / edit / delete (any admin) ---------- */

/** Admin: every admin account -> {items:[{phone,name,me,createdAt}]} (no hashes). */
HANDLERS.listAdmins = function (req) {
  const users = readAll_('Users');
  const me = auth_(req, ['admin'], users);
  return { items: users.filter(function (u) { return String(u.role) === 'admin'; }).map(function (u) {
    return { phone: String(u.phone), name: String(u.name || ''), me: stripZ_(u.phone) === stripZ_(me.phone), createdAt: String(u.createdAt || '') };
  }).sort(function (a, b) { return String(a.createdAt).localeCompare(String(b.createdAt)); }) };
};

/** Admin: edit an admin (himself or another). {targetPhone, name, newPassword?}. The phone is the account ID and does not change.
 *  A new password for himself goes through changePassword (needs the current one), so newPassword is refused for "me". */
HANDLERS.updateAdmin = function (req) {
  const me = auth_(req, ['admin']);
  const phone = normPhone_(req.targetPhone);
  const name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const np = String(req.newPassword || '');
  if (name.length < 2) throw new Error('اسم المدير مطلوب');
  if (name.length > 80) throw new Error('أحد الحقول طويل جداً');
  if (np && np.length < 8) throw new Error('كلمة السر لازم تكون 8 حروف أو أرقام على الأقل');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const t = findUser_(phone);
    if (!t || String(t.role) !== 'admin') throw new Error('المدير غير موجود');
    const self = stripZ_(t.phone) === stripZ_(me.phone);
    if (np && self) throw new Error('غيّر كلمة السر بتاعتك من "تغيير كلمة السر"');
    setUserField_(t.phone, 'name', name);
    if (np) setPassword_(t.phone, np);
  } finally { lock.releaseLock(); }
  return { name: name };
};

/** Admin: delete ANOTHER admin (never himself, so at least one admin always remains). Also removes his push devices and notifications. */
HANDLERS.deleteAdmin = function (req) {
  const me = auth_(req, ['admin']);
  const ph = stripZ_(normPhone_(req.targetPhone));
  if (ph === stripZ_(me.phone)) throw new Error('مينفعش تمسح حسابك');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const t = findUser_(ph);
    if (!t || String(t.role) !== 'admin') throw new Error('المدير غير موجود');
    deleteRowsWhere_('Users', function (r) { return stripZ_(r[0]) === ph && String(r[4]) === 'admin'; });
    deleteRowsWhere_('Devices', function (r) { return stripZ_(r[SCHEMA.Devices.indexOf('phone')]) === ph; });
    deleteRowsWhere_('Notifications', function (r) { return stripZ_(r[SCHEMA.Notifications.indexOf('toPhone')]) === ph; });
  } finally { lock.releaseLock(); }
  return { ok: true };
};

/* ---------- Passwords ---------- */

function setPassword_(phone, password) {
  const salt = Utilities.getUuid();
  setUserField_(phone, 'salt', salt); setUserField_(phone, 'passwordHash', hash_(password, salt));
}

/** Any logged-in user: change his own password. {currentPassword, newPassword}. The client then stores the new password in its session. */
HANDLERS.changePassword = function (req) {
  const u = auth_(req);
  const np = String(req.newPassword || '');
  if (hash_(String(req.currentPassword || ''), String(u.salt)) !== String(u.passwordHash)) throw new Error('كلمة السر الحالية غير صحيحة');
  if (np.length < 8) throw new Error('كلمة السر لازم تكون 8 حروف أو أرقام على الأقل');
  if (np === String(req.currentPassword)) throw new Error('كلمة السر الجديدة لازم تختلف عن الحالية');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { setPassword_(u.phone, np); } finally { lock.releaseLock(); }
  return { ok: true };
};

/** Moves an account to a new mobile: the account id (phone) is rewritten everywhere a staff account is referenced by it. */
function renamePhone_(oldP, newP) {
  [['Users', 'phone'], ['Doctors', 'phone'], ['Devices', 'phone'], ['Notifications', 'toPhone']].forEach(function (x) {
    const sh = sheet_(x[0]), last = sh.getLastRow();
    if (last < 2) return;
    const rg = sh.getRange(2, SCHEMA[x[0]].indexOf(x[1]) + 1, last - 1, 1), v = rg.getValues();
    let changed = false;
    v.forEach(function (r) { if (stripZ_(r[0]) === stripZ_(oldP)) { r[0] = newP; changed = true; } });
    if (changed) { rg.setNumberFormat('@'); rg.setValues(v); }
  });
}

/** Any logged-in user: "My account". {name, username, newPhone?, age?, address?} -> the updated user.
 *  Username can be added/changed/removed (unique). A mobile can only be ADDED by an account that has none (doctor with an internal id), and must not belong to anyone else. */
HANDLERS.updateMe = function (req) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const users = readAll_('Users'), u = auth_(req, null, users), patient = String(u.role) === 'patient';
    const noPhone = String(u.phone).charAt(0) === '9';
    const name = String(req.name || '').trim().replace(/\s+/g, ' ');
    if (patient ? name.split(' ').length < 3 : name.length < 2) throw new Error(patient ? 'لازم الإسم ثلاثي' : 'الاسم مطلوب');
    if (name.length > 80) throw new Error('الاسم طويل جداً');
    const un = cleanUsername_(req.username, users, u.phone);
    let phone = String(u.phone);
    const np = normPhone_(req.newPhone);
    if (np) {
      if (!noPhone) throw new Error('رقم الموبايل مينفعش يتغير');
      if (!/^01\d{9}$/.test(np)) throw new Error('رقم الموبايل لازم يكون 11 رقم ويبدأ بـ 01');
      if (findUserIn_(users, np)) throw new Error('رقم الموبايل ده مسجل بالفعل');
    }
    if (!un && noPhone && !np) throw new Error('حسابك ملوش رقم موبايل، فلازم يكون له اسم مستخدم');
    if (patient) {
      const age = normPhone_(req.age), address = String(req.address || '').trim();
      if (!age || Number(age) < 1 || Number(age) > 120) throw new Error('السن غير صحيح');
      if (!address) throw new Error('العنوان مطلوب');
      if (address.length > 200) throw new Error('العنوان طويل جداً');
      setUserField_(phone, 'age', age); setUserField_(phone, 'address', address);
    }
    setUserField_(phone, 'name', name);
    setUserField_(phone, 'username', un);
    if (String(u.role) === 'doctor' && u.doctorId) try { setCellById_('Doctors', String(u.doctorId), 'name', name); } catch (e) { /* no doctor row: ignore */ }
    if (np) { renamePhone_(phone, np); phone = np; }
    return publicUser_(findUser_(phone));
  } finally { lock.releaseLock(); }
};

/** Admin only: set a new password for a user who forgot his (by phone). Not for another admin (an admin changes his own with changePassword). {targetPhone, newPassword} -> {name} */
HANDLERS.resetPassword = function (req) {
  const me = auth_(req, ['admin']);
  const phone = normPhone_(req.targetPhone), np = String(req.newPassword || '');
  if (phone.length !== 11) throw new Error('رقم الموبايل لازم يكون 11 رقم');
  if (np.length < 8) throw new Error('كلمة السر لازم تكون 8 حروف أو أرقام على الأقل');
  let name = '';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const t = findUser_(phone);
    if (!t) throw new Error('المستخدم غير موجود');
    if (!String(t.passwordHash)) throw new Error('المستخدم ده لسه ما سجلش حساب');
    if (String(t.role) === 'admin' && String(t.phone) !== String(me.phone)) throw new Error('مينفعش تغيّر كلمة سر مدير تاني');
    setPassword_(phone, np); name = String(t.name || '');
  } finally { lock.releaseLock(); }
  return { name: name };
};

/* ---------- Step 8d: Admin edits / deletes a doctor, sets his photo ---------- */

function doctorById_(id) {
  return readAll_('Doctors').filter(function (d) { return String(d.doctorId) === String(id); })[0];
}

/** Delete every row of a sheet for which test(rowValues) is true (header row is skipped). Returns how many were deleted. */
function deleteRowsWhere_(name, test) {
  const sh = sheet_(name), values = sh.getDataRange().getValues();
  let n = 0;
  for (let i = values.length - 1; i >= 1; i--) {
    if (test(values[i])) { sh.deleteRow(i + 1); n++; }
  }
  return n;
}

/** Admin only: change name / specialty / schedule / fee. A new name is copied to the doctor's login account too. */
HANDLERS.updateDoctor = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const specialty = String(req.specialty || '').trim();
  const days = String(req.days || '').trim();
  const hours = String(req.hours || '').trim();
  if (name.length < 2) throw new Error('اسم الطبيب مطلوب');
  if (!specialty || !days || !hours) throw new Error('املأ كل الحقول');
  checkDays_(days);
  if (name.length > 80 || specialty.length > 80 || days.length > 120 || hours.length > 120) throw new Error('أحد الحقول طويل جداً');
  const r = doctorRates_(req);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = doctorById_(id);
    if (!d) throw new Error('الطبيب غير موجود');
    setCellById_('Doctors', id, 'name', name);
    setCellById_('Doctors', id, 'specialty', specialty);
    setCellById_('Doctors', id, 'fee', r.fee);
    setCellById_('Doctors', id, 'feeConsult', r.feeConsult);
    setCellById_('Doctors', id, 'feeFollow', r.feeFollow);
    setCellById_('Doctors', id, 'pctFee', r.pctFee);
    setCellById_('Doctors', id, 'pctSession', r.pctSession);
    if (req.pctLaser != null && String(req.pctLaser) !== '') setCellById_('Doctors', id, 'pctLaser', r.pctLaser);
    setCellById_('Doctors', id, 'days', days);
    setCellById_('Doctors', id, 'hours', hours);
    try { setUserField_(d.phone, 'name', name); } catch (e) { /* login account missing: ignore */ }
    if (req.username !== undefined) {
      const users = readAll_('Users'), un = cleanUsername_(req.username, users, d.phone);
      if (!un && String(d.phone).charAt(0) === '9') throw new Error('الطبيب ده ملوش رقم موبايل، فلازم يكون له اسم مستخدم');
      setUserField_(d.phone, 'username', un);
    }
  } finally { lock.releaseLock(); }
  return { ok: true };
};

/** Admin only: upload the doctor's photo (already cropped on the client). Also used as the doctor's own avatar. */
HANDLERS.setDoctorPhoto = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const d = doctorById_(id);
  if (!d) throw new Error('الطبيب غير موجود');
  const url = saveImage_(String(req.data || ''), String(req.mime || ''), 'doctor_' + id + '.jpg');
  setCellById_('Doctors', id, 'photoUrl', url);
  try { setUserField_(d.phone, 'avatarUrl', url); } catch (e) { /* ignore */ }
  return { photoUrl: url };
};

/** Admin only: removes the doctor and his login account. Refused while patients are still waiting for him. */
HANDLERS.deleteDoctor = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = doctorById_(id);
    if (!d) throw new Error('الطبيب غير موجود');
    if (allWaitingFor_(id).length > 0) throw new Error('فيه حجوزات منتظرة مع الطبيب ده');
    const strip = function (x) { return String(x).replace(/^0+/, ''); };
    deleteRowsWhere_('Doctors', function (r) { return String(r[0]) === id; });
    deleteRowsWhere_('Users', function (r) { return String(r[4]) === 'doctor' && strip(r[0]) === strip(d.phone); });
  } finally { lock.releaseLock(); }
  return { ok: true };
};

/* ---------- Step 8e: Privacy policy text (shown inside the app) ---------- */

/** Google Sites page chrome that is not part of the policy (menu / footer labels). */
const PRIVACY_JUNK_ = /^(search this site|embedded files|google sites|report abuse|page details|page updated|skip to (main )?content|skip to navigation|dr alyaa beauty clinic privacy policy)$/i;

/** Turns a page's HTML into plain text: headings -> "## title", list items -> "• item", everything else -> paragraphs. */
function htmlToText_(html) {
  let h = String(html || '');
  h = h.replace(/<!--[\s\S]*?-->/g, '').replace(/<(script|style|noscript|svg|head|nav|footer|button|iframe)\b[\s\S]*?<\/\1>/gi, '');
  h = h.replace(/<h[1-4]\b[^>]*>([\s\S]*?)<\/h[1-4]>/gi, function (m, t) { return '\n\n## ' + t.replace(/<[^>]+>/g, ' ') + '\n'; });
  h = h.replace(/<li\b[^>]*>/gi, '\n• ').replace(/<br\s*\/?>/gi, '\n').replace(/<\/(p|div|li|ul|ol|tr|section|article|table)>/gi, '\n');
  h = h.replace(/<[^>]+>/g, '');
  h = h.replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;|&#x27;|&apos;/g, "'")
       .replace(/&#(\d+);/g, function (m, n) { return String.fromCharCode(+n); })
       .replace(/&#x([0-9a-f]+);/gi, function (m, n) { return String.fromCharCode(parseInt(n, 16)); })
       .replace(/&amp;/g, '&');
  const out = [];
  h.split('\n').forEach(function (line) {
    line = line.replace(/[ \t\u00a0]+/g, ' ').trim();
    if (!line) { if (out.length && out[out.length - 1] !== '') out.push(''); return; }
    if (PRIVACY_JUNK_.test(line)) return;                   // Google Sites menu/footer labels
    if (line === out[out.length - 1]) return;               // drop consecutive duplicates
    out.push(line);
  });
  return out.join('\n').trim();
};

/** Arabic policy -> English with the built-in LanguageApp (free). Only lines that contain Arabic are translated (headings keep their "## "); batches of ~3000 chars, falling back to line-by-line if a batch comes back with a different number of lines. Returns '' on failure. */
function translatePolicy_(ar) {
  try {
    const lines = ar.split('\n'), todo = [];
    lines.forEach(function (l, i) {
      if (!/[\u0600-\u06FF]/.test(l)) return;
      const h = l.indexOf('## ') === 0;
      todo.push({ i: i, pre: h ? '## ' : '', txt: h ? l.slice(3) : l });
    });
    let k = 0;
    while (k < todo.length) {
      const chunk = []; let n = 0;
      while (k < todo.length && (n + todo[k].txt.length < 3000 || !chunk.length)) { chunk.push(todo[k]); n += todo[k].txt.length + 1; k++; }
      let parts = LanguageApp.translate(chunk.map(function (c) { return c.txt; }).join('\n'), 'ar', 'en').split('\n');
      if (parts.length !== chunk.length) parts = chunk.map(function (c) { return LanguageApp.translate(c.txt, 'ar', 'en'); });
      chunk.forEach(function (c, x) { lines[c.i] = c.pre + parts[x].trim(); });
    }
    return lines.join('\n');
  } catch (e) { console.error('translatePolicy_ ' + e); return ''; }
}

/** Public. {lang: 'ar'|'en'} Fetches the privacy-policy page server-side (the browser can't: CORS), returns its text only (English = machine translation); cached 6 hours. */
HANDLERS.getPrivacy = function (req) {
  const en = String((req && req.lang) || '') === 'en', cache = CacheService.getScriptCache();
  let text = cache.get(en ? 'privacyTextEn2' : 'privacyText2') || '';
  if (!text) {
    let ar = cache.get('privacyText2') || '';
    if (!ar) {
      try {
        const resp = UrlFetchApp.fetch(PRIVACY_URL_, { muteHttpExceptions: true, followRedirects: true });
        if (resp.getResponseCode() === 200) ar = htmlToText_(resp.getContentText('UTF-8'));
      } catch (e) { ar = ''; }
      if (ar.length >= 200) cache.put('privacyText2', ar.slice(0, 45000), 21600);   // 100KB cache limit; Arabic = 2 bytes/char
      else ar = '';                                                                  // too short = page not readable as HTML -> client shows the link fallback
    }
    text = en && ar ? translatePolicy_(ar) : ar;
    if (en && text) cache.put('privacyTextEn2', text.slice(0, 45000), 21600);
  }
  return { text: text };
};

/* ---------- Step 9a: All Patients list + search ---------- */

/** Lowercase + strip Arabic diacritics + unify alef/yaa/taa-marbuta so searches match loosely. */
function normName_(s) {
  return String(s || '').toLowerCase()
    .replace(/[\u064B-\u065F\u0670\u0640]/g, '')
    .replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه')
    .replace(/\s+/g, ' ').trim();
}

/** admin / assistant: every patient. doctor: only patients who have a reservation or a visit with him.
 *  {q?: search text (name or phone), limit?: 1-200 (default 100), all?: true = every match, no limit (the app caches it and searches locally)}.
 *  Sorted by name. Never returns hashes. Users is read once (auth + list). */
HANDLERS.listPatients = function (req) {
  const users = readAll_('Users');
  const u = auth_(req, ['admin', 'assistant', 'doctor'], users);
  let allowed = null;   // null = no restriction
  if (u.role === 'doctor') {
    const did = String(u.doctorId || '');
    if (!did) throw new Error('حساب الطبيب غير مرتبط بملف طبيب');
    allowed = {};
    readAll_('Reservations').forEach(function (r) { if (String(r.doctorId) === did) allowed[stripZ_(r.patientPhone)] = true; });
    readAll_('Visits').forEach(function (v) { if (String(v.doctorId) === did) allowed[stripZ_(v.patientPhone)] = true; });
  }
  const q = String(req.q || '').trim();
  const qName = normName_(q), qDigits = stripZ_(normPhone_(q));
  const limit = Math.max(1, Math.min(200, Number(req.limit) || 100));
  const out = [];
  users.forEach(function (p) {
    if (String(p.role) !== 'patient') return;
    if (allowed && !allowed[stripZ_(p.phone)]) return;
    if (q) {
      const byName = qName && normName_(p.name).indexOf(qName) !== -1;
      const byPhone = qDigits && stripZ_(p.phone).indexOf(qDigits) !== -1;
      if (!byName && !byPhone) return;
    }
    out.push({ phone: String(p.phone), name: p.name, age: p.age, address: p.address, avatarUrl: toImageUrl_(p.avatarUrl),
              pulses: Number(p.pulses) || 0, points: Number(p.points) || 0, claimed: !!String(p.passwordHash || '') });
  });
  out.sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'ar'); });
  if (req.all) return { total: out.length, items: out, all: true };
  return { total: out.length, items: out.slice(0, limit) };
};

/* ---------- Step 9c: Edit / delete a patient ---------- */

/** Throws unless the caller may manage this patient. admin: any. assistant: any (edit only, see deletePatient).
 *  doctor: only patients that have a reservation or a visit with him. Returns the patient's Users row. */
function patientFor_(u, rawPhone) {
  const p = findUser_(normPhone_(rawPhone));
  if (!p || String(p.role) !== 'patient') throw new Error('المريض غير مسجل');
  if (u.role === 'doctor') {
    const did = String(u.doctorId || ''), ph = stripZ_(p.phone);
    const mine = readAll_('Reservations').some(function (r) { return String(r.doctorId) === did && stripZ_(r.patientPhone) === ph; }) ||
                 readAll_('Visits').some(function (v) { return String(v.doctorId) === did && stripZ_(v.patientPhone) === ph; });
    if (!did || !mine) throw new Error('غير مصرح لك بهذه العملية');
  }
  return p;
}

/** admin / assistant / doctor(his patients): change name, age, address. The phone is the account ID and cannot be changed. */
HANDLERS.updatePatient = function (req) {
  const u = auth_(req, ['admin', 'assistant', 'doctor']);
  const name = String(req.name || '').trim().replace(/\s+/g, ' '), age = normPhone_(req.age), address = String(req.address || '').trim();
  if (name.length < 2) throw new Error('اسم المريض مطلوب');
  if (!age || Number(age) < 1 || Number(age) > 120) throw new Error('السن غير صحيح');
  if (!address) throw new Error('العنوان مطلوب');
  if (name.length > 80 || address.length > 200) throw new Error('أحد الحقول طويل جداً');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = patientFor_(u, req.patientPhone);
    setUserField_(p.phone, 'name', name);
    setUserField_(p.phone, 'age', age);
    setUserField_(p.phone, 'address', address);
    return { phone: String(p.phone), name: name, age: age, address: address };
  } finally { lock.releaseLock(); }
};

/** admin / doctor(his patients) only. Refuses while the patient has a waiting reservation.
 *  Removes the account + his notifications + pending requests. Past reservations / visits / inquiries stay in the sheet as history. */
HANDLERS.deletePatient = function (req) {
  const u = auth_(req, ['admin', 'doctor']);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = patientFor_(u, req.patientPhone), ph = stripZ_(p.phone);
    if (readAll_('Reservations').some(function (r) { return stripZ_(r.patientPhone) === ph && String(r.status) === 'waiting'; }))
      throw new Error('فيه حجوزات منتظرة للمريض ده');
    deleteRowsWhere_('Notifications', function (row) { return stripZ_(row[SCHEMA.Notifications.indexOf('toPhone')]) === ph; });
    deleteRowsWhere_('Requests', function (row) { return stripZ_(row[SCHEMA.Requests.indexOf('patientPhone')]) === ph && String(row[SCHEMA.Requests.indexOf('status')]) === 'pending'; });
    deleteRowsWhere_('Users', function (row) { return stripZ_(row[0]) === ph; });
    return { deleted: true };
  } finally { lock.releaseLock(); }
};

/* ---------- Step 9d: Pulses / points deduction request ---------- */

/** admin / assistant: pulses or points. doctor: pulses only, and only for his own patients.
 *  Deducts AT ONCE (no approval by the client any more), keeps a Requests row (status 'approved') as the record,
 *  and tells the client (in-app notification type = request type, refId = Requests.id, + push). -> {id, balance} */
HANDLERS.createRequest = function (req) {
  const u = auth_(req, ['admin', 'assistant', 'doctor']);
  const type = String(req.type || '');
  if (type !== 'pulses' && type !== 'points') throw new Error('نوع الطلب غير صحيح');
  if (type === 'points' && u.role === 'doctor') throw new Error('غير مصرح لك بهذه العملية');
  const amount = parseInt(normPhone_(req.amount), 10);
  if (!(amount >= 1 && amount <= 100000)) throw new Error('الكمية غير صحيحة');
  // pulses: the laser was done by a doctor (the doctor himself, or chosen by admin / assistant): he gets his laser % of the value used
  let doc = null;
  if (type === 'pulses') {
    const did = u.role === 'doctor' ? String(u.doctorId || '') : String(req.doctorId || '');
    if (!did) throw new Error('اختار الطبيب');
    doc = doctorById_(did);
    if (!doc) throw new Error('الطبيب غير موجود');
  }
  let reqPhone = '', reqId = '', balance = 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p0 = patientFor_(u, req.patientPhone), p = findUser_(normPhone_(p0.phone)) || p0;   // fresh balance inside the lock
    if (amount > (Number(p[type]) || 0)) throw new Error('الرصيد غير كافي');
    if (type === 'pulses') {
      const taken = takePulses_(p.phone, amount); balance = taken.balance;
      const pct = Number(doc.pctLaser) || 0, share = r2_(taken.value * pct / 100);
      appendRow_('Billing', { id: newId_(), reservationId: '', visitId: '', doctorId: String(doc.doctorId), doctorName: String(doc.name), patientPhone: String(p.phone), date: new Date().toISOString(),
        visitType: 'laser', fee: 0, sessions: '[]', consumables: '[]', sessionsTotal: 0, consumablesTotal: 0, pctFee: Number(doc.pctFee) || 0, pctSession: Number(doc.pctSession) || 0,
        doctorShare: share, revenue: 0, net: r2_(-share), laserPulses: amount, laserCovered: amount, laserValue: taken.value, pctLaser: pct, laserShare: share });
    }
    else { balance = (Number(p.points) || 0) - amount; setUserField_(p.phone, 'points', balance); }
    const id = newId_(), now = new Date().toISOString();
    appendRow_('Requests', { id: id, type: type, patientPhone: String(p.phone), amount: String(amount), fromPhone: String(u.phone), status: 'approved', createdAt: now });
    appendRow_('Notifications', { id: newId_(), toPhone: String(p.phone), type: type, refId: id, read: 'false', createdAt: now });
    reqPhone = String(p.phone);
    reqId = id;
  } finally { lock.releaseLock(); }
  if (type === 'pulses') try { refreshDay_(todayKey_()); } catch (e) { /* the nightly rebuild will fix it */ }
  pushTo_(reqPhone, type === 'pulses' ? 'خصم نبضات' : 'خصم نقاط', 'تم خصم ' + amount + (type === 'pulses' ? ' نبضة' : ' نقطة') + ' من رصيدك. رصيدك دلوقتي ' + balance + '.');
  return { id: reqId, balance: balance };
};

/* ---------- Step 10-1: Doctor's own queue ---------- */

/** Doctor only: his waiting reservations in queue order (oldest first) with each patient's basic data.
 *  {items:[{reservationId, position, createdAt, patient:{phone,name,age,address,avatarUrl,pulses,points}}]} */
HANDLERS.doctorQueue = function (req) {
  const u = auth_(req, ['doctor']);
  const did = String(u.doctorId || '');
  if (!did) throw new Error('الطبيب غير موجود');
  const items = [];
  waitingFor_(did).forEach(function (r) {
    const p = findUser_(normPhone_(r.patientPhone));
    if (!p) return;                                   // patient account gone: skip (deletePatient refuses while waiting, so this is just a guard)
    items.push({
      reservationId: String(r.id), position: items.length + 1, createdAt: String(r.createdAt), choice: resChoice_(r),
      patient: { phone: String(p.phone), name: p.name, age: p.age, address: p.address, avatarUrl: p.avatarUrl, pulses: Number(p.pulses) || 0, points: Number(p.points) || 0 }
    });
  });
  // today's finished reservations (queue order: they stay in the queue marked as done), with the laser pulses of each
  const today = todayKey_(), laserOf = laserByReservation_(), billed = billedDayByReservation_(), users = readAll_('Users');
  const done = readAll_('Reservations').filter(function (r) { return String(r.doctorId) === did && doneToday_(r, billed, today); })
    .sort(byDayThenTime_).slice(-60)
    .map(function (r) {
      const p = findUserIn_(users, r.patientPhone) || {};
      return { reservationId: String(r.id), choice: resChoice_(r), laser: laserOf[String(r.id)] || null,
               patient: { phone: String(r.patientPhone), name: p.name || '', age: p.age || '', address: p.address || '', pulses: Number(p.pulses) || 0, points: Number(p.points) || 0 } };
    });
  return { items: items, done: done };
};

/* ---------- Step 10-2: Staff edits his own personal data ---------- */

/** doctor / assistant / admin: change his OWN name only (the caller is identified by auth_, never by a body field).
 *  The phone is the account ID. A doctor can NOT touch fee / days / hours here — those stay admin-only (updateDoctor).
 *  For a doctor the name is mirrored to the Doctors row so the doctors list stays consistent. */
HANDLERS.updateMyProfile = function (req) {
  const u = auth_(req, ['doctor', 'assistant', 'admin']);
  const name = String(req.name || '').trim().replace(/\s+/g, ' ');
  if (name.length < 2) throw new Error('الاسم مطلوب (حرفين على الأقل)');
  if (name.length > 80) throw new Error('أحد الحقول طويل جداً');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    setUserField_(u.phone, 'name', name);
    if (u.role === 'doctor' && String(u.doctorId || '') && doctorById_(String(u.doctorId))) setCellById_('Doctors', String(u.doctorId), 'name', name);
  } finally { lock.releaseLock(); }
  return publicUser_(findUser_(normPhone_(u.phone)));
};

/* ---------- Step 10-3a: finish / cancel a waiting reservation ---------- */

/** Closes a WAITING reservation: status -> 'done' (visit finished) or 'cancelled'. Runs inside a Lock.
 *  Ownership: a doctor only touches his own doctor's reservations; a patient only his own; admin/assistant any.
 *  Reservations keep their row (history) — only the status changes, so the doctor's queue / patient's queue drop it automatically. */
function closeReservation_(u, id, status) {
  id = String(id || '');
  if (!id) throw new Error('الحجز غير موجود');
  let did = '';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const r = readAll_('Reservations').filter(function (x) { return String(x.id) === id; })[0];
    if (!r) throw new Error('الحجز غير موجود');
    if (String(r.status) !== 'waiting') throw new Error('الحجز مش منتظر');
    if (u.role === 'doctor' && String(r.doctorId) !== String(u.doctorId || '')) throw new Error('غير مصرح لك بهذه العملية');
    if (u.role === 'patient' && stripZ_(r.patientPhone) !== stripZ_(u.phone)) throw new Error('غير مصرح لك بهذه العملية');
    setCellById_('Reservations', id, 'status', status);
    did = String(r.doctorId);
  } finally { lock.releaseLock(); }
  notifyQueue_(did);
  return { id: id, status: status };
}

/** "تم الكشف": doctor (own queue) / assistant / admin. (Step 11 will also call closeReservation_ automatically when a Diagnose is saved.) */
/* ---------- Clinic accounts · Stage 5: billing snapshot of a completed visit ---------- */
const r2_ = function (x) { return Math.round((Number(x) || 0) * 100) / 100; };

/** Prices ALWAYS come from the sheets, never from the client. Returns the numbers + snapshots for one visit.
 *  vt: exam|consult|follow|'' ; sessionIds: ids the doctor says were done ; consItems: [{id, qty}] */
function billingCalc_(doc, vt, sessionIds, consItems) {
  doc = doc || {};
  const fee = vt === 'exam' ? Number(doc.fee) : vt === 'consult' ? Number(doc.feeConsult) : vt === 'follow' ? Number(doc.feeFollow) : 0;
  const ids = Array.isArray(sessionIds) ? sessionIds.map(String).filter(function (x, i, a) { return x && a.indexOf(x) === i; }) : [];
  const items = Array.isArray(consItems) ? consItems : [];
  if (ids.length > 30 || items.length > 100) throw new Error('بيانات غير صحيحة');
  const allS = {}; readAll_('Sessions').forEach(function (x) { allS[String(x.id)] = x; });
  const sess = ids.map(function (id) { const x = allS[id]; if (!x) throw new Error('الجلسة غير موجودة'); return { id: id, name: String(x.name), price: Number(x.price) || 0 }; });
  const allC = {}; readAll_('Consumables').forEach(function (x) { allC[String(x.id)] = x; });
  const seen = {}, cons = [];
  items.forEach(function (it) {
    const id = String(it && it.id || ''), qty = parseInt(it && it.qty, 10);
    if (!(qty >= 1 && qty <= 999)) throw new Error('الكمية غير صحيحة');
    const c = allC[id]; if (!c) throw new Error('المستهلك غير موجود');
    if (seen[id]) throw new Error('بيانات غير صحيحة'); seen[id] = true;
    cons.push({ id: id, name: String(c.name), unit: String(c.unit), price: Number(c.price) || 0, qty: qty, kind: consKind_(c) });
  });
  const sessionsTotal = r2_(sess.reduce(function (a, x) { return a + x.price; }, 0));
  const consumablesTotal = r2_(cons.reduce(function (a, x) { return a + x.price * x.qty; }, 0));
  const consLaser = r2_(cons.reduce(function (a, x) { return a + (x.kind === 'laser' ? x.price * x.qty : 0); }, 0)), consSession = r2_(consumablesTotal - consLaser);
  const pctFee = Number(doc.pctFee) || 0, pctSession = Number(doc.pctSession) || 0;
  const revenue = r2_((fee || 0) + sessionsTotal);
  const sessionBase = Math.max(0, sessionsTotal - consSession);       // session consumables are paid out of the sessions' value first; only the rest is split (laser ones: out of the laser value, in addVisit)
  const doctorShare = r2_((fee || 0) * pctFee / 100 + sessionBase * pctSession / 100);
  return { visitType: vt, fee: r2_(fee), sessions: sess, consumables: cons, sessionsTotal: sessionsTotal, consumablesTotal: consumablesTotal,
           pctFee: pctFee, pctSession: pctSession, doctorShare: doctorShare, revenue: revenue, net: r2_(revenue - doctorShare - consumablesTotal), consLaser: consLaser };
}

/** Appends the Billing row (call inside the script lock). One row per reservation: a second call for the same reservation is ignored. */
function appendBilling_(resId, visitId, doc, did, phone, calc) {
  if (resId && readAll_('Billing').some(function (b) { return String(b.reservationId) === String(resId); })) return;
  appendRow_('Billing', { id: newId_(), reservationId: resId || '', visitId: visitId || '', doctorId: did, doctorName: doc ? doc.name : '', patientPhone: String(phone), date: new Date().toISOString(),
    visitType: calc.visitType, fee: calc.fee, sessions: JSON.stringify(calc.sessions), consumables: JSON.stringify(calc.consumables), sessionsTotal: calc.sessionsTotal,
    consumablesTotal: calc.consumablesTotal, pctFee: calc.pctFee, pctSession: calc.pctSession, doctorShare: calc.doctorShare, revenue: calc.revenue, net: calc.net,
    laserPulses: calc.laserPulses || 0, laserCovered: calc.laserCovered || 0, laserValue: calc.laserValue || 0, pctLaser: calc.pctLaser || 0, laserShare: calc.laserShare || 0 });
  try { refreshDay_(dayKey_(new Date().toISOString())); } catch (e) { /* the nightly rebuild will fix it; accounts must never block a visit */ }
}

/** The waiting reservation this visit belongs to: the given id if it matches, else the patient's first waiting one with this doctor. */
function pickReservation_(did, phone, reservationId) {
  const rows = allWaitingFor_(did).filter(function (r) { return stripZ_(r.patientPhone) === stripZ_(phone); });
  if (reservationId) { const m = rows.filter(function (r) { return String(r.id) === String(reservationId); })[0]; if (m) return m; }
  const today = todayKey_();
  return rows.filter(function (r) { return resDay_(r) <= today; })[0] || null;
}

/** "تم الكشف" pressed WITHOUT a diagnose: bill only the visit type the client booked (no sessions / consumables known). Never breaks the main action. */
function billDoneReservation_(resId) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const r = readAll_('Reservations').filter(function (x) { return String(x.id) === String(resId); })[0];
    if (!r) return;
    const doc = doctorById_(r.doctorId);
    appendBilling_(String(r.id), '', doc, String(r.doctorId), r.patientPhone, billingCalc_(doc, String(r.visitType || ''), [], []));
  } finally { lock.releaseLock(); }
}

HANDLERS.finishReservation = function (req) {
  const res = closeReservation_(auth_(req, ['doctor', 'assistant', 'admin']), req.reservationId, 'done');
  try { billDoneReservation_(req.reservationId); } catch (e) { /* accounts must never block the visit */ }
  return res;
};

/** "إلغاء الحجز": doctor / assistant / admin, or the patient for his own booking. */
HANDLERS.cancelReservation = function (req) {
  return closeReservation_(auth_(req, ['doctor', 'assistant', 'admin', 'patient']), req.reservationId, 'cancelled');
};

/* ---------- Step 11a: Diagnose (add a visit) + Patient history ---------- */

const VISIT_POINTS_ = 3;                       // points the patient earns per recorded visit

function visitInt_(v, lo, hi, msg) {
  const n = parseInt(normPhone_(v), 10);
  if (!(n >= lo && n <= hi)) throw new Error(msg);
  return n;
}

/** Doctor (for a patient that has a reservation/visit with him — patientFor_), or assistant (for a WAITING reservation:
 *  reservationId is required and gives the doctor). The app no longer sends weight / blood pressure / sugar; they are
 *  optional here (validated only if sent) so old visits and older app versions keep working.
 *  {patientPhone, reservationId?, diagnosis, weight?, bpSys?, bpDia?, sugar?, prescription?:{data,mime}, images?:[{data,mime}] (max 3)}
 *  Images are already shrunk to ~20% in the browser; here they are only validated and saved to Drive (saveImage_).
 *  In one Lock: appends the Visits row (doctorName is stored so history survives a deleted doctor), gives the patient +3 points,
 *  and closes the patient's WAITING reservation(s) with this doctor as 'done' (automatic "تم الكشف"). */
HANDLERS.addVisit = function (req) {
  const u = auth_(req, ['doctor', 'assistant']);
  let did = String(u.doctorId || '');
  if (u.role === 'assistant') {
    const rid = String(req.reservationId || '');
    const r = rid && readAll_('Reservations').filter(function (x) { return String(x.id) === rid; })[0];
    if (!r) throw new Error('الحجز غير موجود');
    if (String(r.status) !== 'waiting') throw new Error('الحجز مش منتظر');
    if (stripZ_(r.patientPhone) !== stripZ_(normPhone_(req.patientPhone))) throw new Error('الحجز غير موجود');
    did = String(r.doctorId);
  }
  if (!did) throw new Error('الطبيب غير موجود');
  const weight = String(req.weight || '').trim();
  if (weight.length > 20) throw new Error('الوزن غير صحيح');
  const has = function (v) { return String(v == null ? '' : v).trim() !== ''; };
  let sys = '', dia = '', sugar = '';
  if (has(req.bpSys) || has(req.bpDia)) {
    sys = visitInt_(req.bpSys, 50, 260, 'ضغط الدم غير صحيح'); dia = visitInt_(req.bpDia, 30, 160, 'ضغط الدم غير صحيح');
    if (dia >= sys) throw new Error('ضغط الدم غير صحيح');
  }
  if (has(req.sugar)) sugar = visitInt_(req.sugar, 20, 800, 'السكر غير صحيح');
  const diagnosis = String(req.diagnosis || '').trim();
  if (diagnosis.length < 2) throw new Error('اكتب التشخيص');
  if (diagnosis.length > 2000) throw new Error('التشخيص طويل جداً');
  const extra = Array.isArray(req.images) ? req.images : [];
  if (extra.length > 3) throw new Error('الحد الأقصى 3 صور إضافية');
  const laserPulses = has(req.laserPulses) ? visitInt_(req.laserPulses, 0, 100000, 'عدد نبضات الليزر غير صحيح') : 0;
  const p = patientFor_(u, req.patientPhone);                       // permission check before any upload
  const doc = readAll_('Doctors').filter(function (d) { return String(d.doctorId) === did; })[0];
  const resv = pickReservation_(did, p.phone, req.reservationId);
  const calc = billingCalc_(doc, resv ? String(resv.visitType || '') : 'exam', req.sessionIds, req.consumables);   // validated BEFORE any upload
  const id = newId_();
  const up = function (img, tag) { return img && img.data ? saveImage_(String(img.data), String(img.mime || 'image/jpeg'), 'visit_' + id + '_' + tag + '.jpg') : ''; };
  const prescriptionUrl = up(req.prescription, 'rx'), urls = [0, 1, 2].map(function (i) { return up(extra[i], 'img' + (i + 1)); });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let points, closed = 0, laser = null;
  try {
    if (laserPulses > 0) {                      // laser: take what the client has in his balance at once; the rest is paid at the desk
      const bal = Number(findUser_(normPhone_(p.phone)).pulses) || 0, covered = Math.min(bal, laserPulses);
      const taken = covered > 0 ? takePulses_(p.phone, covered) : { value: 0, balance: bal };
      const pct = Number(doc && doc.pctLaser) || 0, share = r2_(Math.max(0, taken.value - (calc.consLaser || 0)) * pct / 100);   // laser consumables come out of the laser value first
      calc.laserPulses = laserPulses; calc.laserCovered = covered; calc.laserValue = taken.value; calc.pctLaser = pct; calc.laserShare = share;
      calc.doctorShare = r2_(calc.doctorShare + share); calc.net = r2_(calc.net - share);   // package money is already revenue: the doctor's part comes out of it
      laser = { pulses: laserPulses, covered: covered, desk: laserPulses - covered, balance: taken.balance };
      if (covered > 0) appendRow_('Notifications', { id: newId_(), toPhone: String(p.phone), type: 'laser', refId: id, read: 'false', createdAt: new Date().toISOString() });
    }
    appendRow_('Visits', { id: id, patientPhone: String(p.phone), doctorId: did, date: new Date().toISOString(), weight: weight, bpSys: sys, bpDia: dia, sugar: sugar,
      diagnosis: diagnosis, prescriptionUrl: prescriptionUrl, img1: urls[0], img2: urls[1], img3: urls[2], doctorName: doc ? doc.name : u.name,
      laserPulses: laserPulses || '', laserCovered: laser ? laser.covered : '' });
    appendBilling_(resv ? String(resv.id) : '', id, doc, did, p.phone, calc);
    points = (Number(findUser_(normPhone_(p.phone)).points) || 0) + VISIT_POINTS_;
    setUserField_(p.phone, 'points', points);
    waitingFor_(did).forEach(function (r) {
      if (stripZ_(r.patientPhone) === stripZ_(p.phone)) { setCellById_('Reservations', r.id, 'status', 'done'); closed++; }
    });
    if (resv && resDay_(resv) > todayKey_()) { setCellById_('Reservations', resv.id, 'status', 'done'); closed++; }   // visit added from a reservation for a later day
  } finally { lock.releaseLock(); }
  if (closed) notifyQueue_(did);
  if (laser && laser.covered > 0) pushTo_(String(p.phone), 'خصم نبضات ليزر', 'تم خصم ' + laser.covered + ' نبضة من رصيدك. رصيدك دلوقتي ' + laser.balance + ' نبضة.');
  return { id: id, points: points, closed: closed, laser: laser };
};

/** Patient history. patient: his own (the phone in the body is ignored). doctor: patients allowed by patientFor_. admin/assistant: any.
 *  -> {patient:{phone,name,age,address,avatarUrl,pulses,points}, visits:[{id,date,doctorName,weight,bpSys,bpDia,sugar,diagnosis,prescriptionUrl,images[]}]} newest first, max 100. */
HANDLERS.getHistory = function (req) {
  const u = auth_(req, ['patient', 'doctor', 'assistant', 'admin']);
  const p = u.role === 'patient' ? u : patientFor_(u, req.patientPhone);
  const ph = stripZ_(p.phone), names = {};
  readAll_('Doctors').forEach(function (d) { names[String(d.doctorId)] = d.name; });
  const visits = readAll_('Visits').filter(function (v) { return stripZ_(v.patientPhone) === ph; })
    .sort(function (a, b) { return String(b.date).localeCompare(String(a.date)); }).slice(0, 100)
    .map(function (v) {
      return { id: String(v.id), date: String(v.date), doctorName: v.doctorName || names[String(v.doctorId)] || '', weight: String(v.weight || ''),
        bpSys: v.bpSys, bpDia: v.bpDia, sugar: v.sugar, diagnosis: String(v.diagnosis || ''), prescriptionUrl: String(v.prescriptionUrl || ''),
        images: [v.img1, v.img2, v.img3].filter(function (x) { return x; }).map(String) };
    });
  return { patient: { phone: String(p.phone), name: p.name, age: p.age, address: p.address, avatarUrl: p.avatarUrl, pulses: Number(p.pulses) || 0, points: Number(p.points) || 0 }, visits: visits };
};

/* ---------- Step 12a: Laser pulses packages + one-time PIN codes ---------- */

const PKG_KEYS_ = ['bronze', 'silver', 'gold', 'diamond'];      // = columns A, B, C, D in both sheets
const PIN_MAX_FAILS_ = 5, PIN_FAIL_TTL_ = 900;      // 5 wrong codes per patient per 15 minutes

/** Packages sheet, one column per package: the FIRST positive number = its pulses, the SECOND positive number (the cell under it) = its price in EGP.
 *  (A text header above them is skipped.) Cached 10 min. -> {pulses:[4], prices:[4]} (0 = not set) */
function packageInfo_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('pkgInfo5');
  if (hit) return JSON.parse(hit);
  const sh = SpreadsheetApp.openById(PACKAGES_SHEET_ID).getSheets()[0];
  const vals = sh.getRange(1, 1, Math.max(sh.getLastRow(), 2), PKG_KEYS_.length).getValues();
  const out = { pulses: [], prices: [] };
  PKG_KEYS_.forEach(function (k, c) {
    const nums = [];
    for (let r = 0; r < vals.length && nums.length < 2; r++) { const n = Number(normPhone_(vals[r][c])); if (n > 0) nums.push(n); }
    out.pulses.push(nums[0] || 0); out.prices.push(nums[1] || 0);
  });
  cache.put('pkgInfo5', JSON.stringify(out), 600);
  return out;
}
const PKG_NAMES_ = { bronze: 'الباقة البرونزية', silver: 'الباقة الفضية', gold: 'الباقة الذهبية', diamond: 'الباقة الماسية' };
const PKG_MAX_ = 12;
/** The laser packages (Packages tab), fewest pulses first. The first time, it is filled from the old packages sheet (ids bronze/silver/gold/diamond,
 *  so older requests and PIN codes keep matching). Cached 10 min; savePackage / deletePackage clear the cache. -> [{id, name, pulses, price}] */
function packageList_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('pkgList1');
  if (hit) return JSON.parse(hit);
  let rows = readAll_('Packages').filter(function (r) { return String(r.id); });
  if (!rows.length) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      rows = readAll_('Packages').filter(function (r) { return String(r.id); });
      if (!rows.length) {
        let old = { pulses: [], prices: [] };
        try { old = packageInfo_(); } catch (e) { /* old sheet unreachable: start empty */ }
        PKG_KEYS_.forEach(function (k, i) {
          if (old.pulses[i] > 0) appendRow_('Packages', { id: k, name: PKG_NAMES_[k], pulses: old.pulses[i], price: old.prices[i] || 0, createdAt: new Date().toISOString() });
        });
        rows = readAll_('Packages').filter(function (r) { return String(r.id); });
      }
    } finally { lock.releaseLock(); }
  }
  const out = rows.map(function (r) { return { id: String(r.id), name: String(r.name || ''), pulses: Number(r.pulses) || 0, price: Number(r.price) || 0 }; })
    .sort(function (a, b) { return a.pulses - b.pulses || a.price - b.price; });
  cache.put('pkgList1', JSON.stringify(out), 600);
  return out;
}
function packageById_(id) { return packageList_().filter(function (p) { return p.id === String(id); })[0] || null; }
/** Average EGP value of one pulse over the packages that have a price (used for balances from before prices were recorded). */
function avgPulseRate_() {
  let n = 0, sum = 0;
  packageList_().forEach(function (p) { if (p.pulses > 0 && p.price > 0) { sum += p.price / p.pulses; n++; } });
  return n ? sum / n : 0;
}
/* Each client's pulses balance keeps its money value (Users.pulsesValue): a package adds its price, using pulses takes a proportional part.
   So a doctor's laser share is always on what those pulses were really bought for, even from a part of a package. */
function pulsesValueOf_(u) {
  const bal = Number(u.pulses) || 0, v = String(u.pulsesValue == null ? '' : u.pulsesValue);
  return v === '' ? bal * avgPulseRate_() : Math.max(0, Number(v) || 0);
}
/** Adds pulses + their price to a client (call inside the script lock). -> new balance */
function addPulses_(phone, add, price) {
  const u = findUser_(normPhone_(phone)); if (!u) throw new Error('المريض غير مسجل');
  const value = pulsesValueOf_(u), bal = (Number(u.pulses) || 0) + add;
  setUserField_(u.phone, 'pulses', bal); setUserField_(u.phone, 'pulsesValue', r2_(value + (Number(price) || 0)));
  return bal;
}
/** Takes k pulses from a client's balance (call inside the script lock; k <= balance). -> {value: EGP value of those pulses, balance} */
function takePulses_(phone, k) {
  const u = findUser_(normPhone_(phone)); if (!u) throw new Error('المريض غير مسجل');
  const bal = Number(u.pulses) || 0; if (k > bal) throw new Error('الرصيد غير كافي');
  const total = pulsesValueOf_(u), value = bal ? r2_(total * k / bal) : 0;
  setUserField_(u.phone, 'pulses', bal - k); setUserField_(u.phone, 'pulsesValue', r2_(Math.max(0, total - value)));
  return { value: value, balance: bal - k };
}
/** A package bought = clinic revenue (a Billing row of type 'pkg', no doctor). Call inside the script lock. */
function billPackage_(phone, pulses, price) {
  if (!(price > 0)) return;
  appendRow_('Billing', { id: newId_(), reservationId: '', visitId: '', doctorId: '', doctorName: '', patientPhone: String(phone), date: new Date().toISOString(),
    visitType: 'pkg', fee: 0, sessions: '[]', consumables: '[]', sessionsTotal: 0, consumablesTotal: 0, pctFee: 0, pctSession: 0, doctorShare: 0,
    revenue: r2_(price), net: r2_(price), laserPulses: pulses, laserCovered: 0, laserValue: 0, pctLaser: 0, laserShare: 0 });
  try { refreshDay_(todayKey_()); } catch (e) { /* the nightly rebuild will fix it */ }
}

/** Patient: the 4 packages with their pulses count. */
HANDLERS.getPackages = function (req) {
  auth_(req, ['patient']);
  return { items: packageList_().map(function (p) { return { key: p.id, name: p.name, pulses: p.pulses, price: p.price }; }) };
};

/** Patient redeems a code: {pkg: 'bronze'|'silver'|'gold'|'diamond', code: 6 digits}.
 *  The code must be in the package's own column of the PIN sheet. It is used ONCE: the cell is cleared (and the use is logged in PinLog), then the pulses are added.
 *  Wrong codes are rate-limited (5 per 15 min per patient) so a 6-digit code can't be brute-forced. -> {added, pulses} */
HANDLERS.redeemPackage = function (req) {
  const u = auth_(req, ['patient']);
  const col = PKG_KEYS_.indexOf(String(req.pkg || ''));
  if (col < 0) throw new Error('الباقة غير صحيحة');
  const code = normPhone_(req.code);
  if (code.length !== 6) throw new Error('الكود لازم يكون 6 أرقام');
  const pk = packageById_(PKG_KEYS_[col]), add = pk ? pk.pulses : 0;
  if (!(add > 0)) throw new Error('الباقة غير متاحة حالياً');
  const cache = CacheService.getScriptCache(), failKey = 'pinfail_' + stripZ_(u.phone);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  let balance;
  try {
    const fails = Number(cache.get(failKey)) || 0;
    if (fails >= PIN_MAX_FAILS_) throw new Error('محاولات غلط كتير، جرّب بعد 15 دقيقة');
    const sh = SpreadsheetApp.openById(PIN_SHEET_ID).getSheets()[0];
    const range = sh.getRange(1, col + 1, Math.max(sh.getLastRow(), 1), 1), vals = range.getValues();
    let row = -1;
    for (let i = 0; i < vals.length && row < 0; i++) {
      const d = normPhone_(vals[i][0]);
      if (d && ('000000' + d).slice(-6) === code) row = i + 1;        // tolerant to a lost leading 0
    }
    if (row < 0) { cache.put(failKey, String(fails + 1), PIN_FAIL_TTL_); throw new Error('الكود غير صحيح أو مستخدم من قبل'); }
    const cell = sh.getRange(row, col + 1), original = cell.getValue();
    cell.clearContent();                                              // consume first: a failure below puts it back
    try {
      const price = pk.price;
      balance = addPulses_(u.phone, add, price);
      billPackage_(u.phone, add, price);
      appendRow_('PinLog', { id: newId_(), patientPhone: String(u.phone), pkg: PKG_KEYS_[col], code: code, pulses: add, createdAt: new Date().toISOString() });
    } catch (e) { cell.setValue(original); throw e; }
    cache.remove(failKey);
  } finally { lock.releaseLock(); }
  return { added: add, pulses: balance };
};

/* ---------- Step 12c: Package subscription by admin approval (replaces typing a code) ---------- */

/** Patient asks to subscribe to a package: {pkg}. Saves a pending Requests row (type 'pkg_<key>', amount = the package's pulses NOW),
 *  notifies every admin (in-app + push). Nothing is added here. One open package request per patient. -> {id} */
HANDLERS.requestPackage = function (req) {
  const u = auth_(req, ['patient']);
  const key = String(req.pkg || ''), pk = packageById_(key);
  if (!pk) throw new Error('الباقة غير صحيحة');
  const add = pk.pulses;
  if (!(add > 0)) throw new Error('الباقة غير متاحة حالياً');
  let id = '', admins = [];
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (readAll_('Requests').some(function (r) { return stripZ_(r.patientPhone) === stripZ_(u.phone) && String(r.type).indexOf('pkg_') === 0 && String(r.status) === 'pending'; }))
      throw new Error('طلب اشتراكك السابق لسه ماتردش عليه');
    id = newId_();
    const now = new Date().toISOString();
    appendRow_('Requests', { id: id, type: 'pkg_' + key, patientPhone: String(u.phone), amount: String(add), fromPhone: String(u.phone), status: 'pending', createdAt: now });
    admins = readAll_('Users').filter(function (x) { return String(x.role) === 'admin'; });
    appendRows_('Notifications', admins.map(function (a) { return { id: newId_(), toPhone: String(a.phone), type: 'pkg', refId: id, read: 'false', createdAt: now }; }));
  } finally { lock.releaseLock(); }
  pushTo_(admins.map(function (a) { return String(a.phone); }), 'طلب اشتراك في باقة', (u.name || '') + ' - ' + u.phone + ' (' + add + ' نبضة)');
  return { id: id };
};

/** Admin approves / rejects a package request: {id, approve}. Approve = adds the request's pulses to the patient (inside the lock, once). -> {status} */
HANDLERS.respondPackage = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || ''), approve = req.approve === true || req.approve === 'true';
  let status, phone = '', add = 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const r = readAll_('Requests').filter(function (x) { return String(x.id) === id; })[0];
    if (!r || String(r.type).indexOf('pkg_') !== 0) throw new Error('السجل غير موجود');
    if (String(r.status) !== 'pending') throw new Error('الطلب تم الرد عليه بالفعل');
    phone = String(r.patientPhone);
    if (approve) {
      add = Number(r.amount);
      const fresh = findUser_(normPhone_(phone));
      if (!(add > 0) || !fresh) throw new Error('السجل غير موجود');
      const pk = packageById_(String(r.type).replace('pkg_', '')), price = pk ? pk.price : 0;
      addPulses_(phone, add, price);
      billPackage_(phone, add, price);
    }
    status = approve ? 'approved' : 'rejected';
    setCellById_('Requests', id, 'status', status);
  } finally { lock.releaseLock(); }
  pushTo_(phone, approve ? 'تم قبول طلب الاشتراك' : 'تم رفض طلب الاشتراك', approve ? 'تمت إضافة ' + add + ' نبضة لرصيدك.' : 'تم رفض طلب اشتراكك في الباقة.');
  return { status: status };
};

/* ---------- Laser packages: admin manages them in the app ---------- */

/** Admin: the packages list. */
HANDLERS.listPackagesAdmin = function (req) { auth_(req, ['admin']); return { items: packageList_() }; };

/** Admin: add (no id) or edit a package. {id?, name, pulses, price} -> {items} */
HANDLERS.savePackage = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || ''), name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const pulses = parseInt(normPhone_(req.pulses), 10), price = Number(String(req.price == null ? '' : req.price).replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); }).replace(/[^\d.]/g, ''));
  if (name.length < 2 || name.length > 40) throw new Error('اسم الباقة لازم يكون من 2 لـ 40 حرف');
  if (!(pulses >= 1 && pulses <= 1000000)) throw new Error('عدد النبضات غير صحيح');
  if (!(price > 0 && price <= 10000000)) throw new Error('سعر الباقة غير صحيح');
  packageList_();                                         // makes sure the tab is filled from the old sheet first
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rows = readAll_('Packages').filter(function (r) { return String(r.id); });
    if (rows.some(function (r) { return String(r.id) !== id && normUser_(r.name) === normUser_(name); })) throw new Error('في باقة بنفس الاسم');
    if (id) {
      if (!rows.some(function (r) { return String(r.id) === id; })) throw new Error('الباقة غير موجودة');
      setCellById_('Packages', id, 'name', name); setCellById_('Packages', id, 'pulses', pulses); setCellById_('Packages', id, 'price', r2_(price));
    } else {
      if (rows.length >= PKG_MAX_) throw new Error('الحد الأقصى ' + PKG_MAX_ + ' باقة');
      appendRow_('Packages', { id: newId_(), name: name, pulses: pulses, price: r2_(price), createdAt: new Date().toISOString() });
    }
  } finally { lock.releaseLock(); }
  CacheService.getScriptCache().remove('pkgList1');
  return { items: packageList_() };
};

/** Admin: delete a package. Clients' balances and pending requests are not touched. {id} -> {items} */
HANDLERS.deletePackage = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!readAll_('Packages').some(function (r) { return String(r.id) === id; })) throw new Error('الباقة غير موجودة');
    deleteRowsWhere_('Packages', function (r) { return String(r[0]) === id; });
  } finally { lock.releaseLock(); }
  CacheService.getScriptCache().remove('pkgList1');
  return { items: packageList_() };
};

/* ---------- Laser: pulses used in visits ---------- */

/** reservationId -> the day (yyyy-MM-dd) its visit was billed (= when it was finished). */
function billedDayByReservation_() {
  const m = {};
  readAll_('Billing').forEach(function (b) { if (String(b.reservationId)) m[String(b.reservationId)] = dayKey_(b.date); });
  return m;
}
/** A reservation finished TODAY: billed today, or (no bill) booked for today. */
function doneToday_(r, billed, today) {
  if (String(r.status) !== 'done') return false;
  const bd = billed[String(r.id)];
  return bd ? bd === today : resDay_(r) === today;
}

/** reservationId -> {pulses, covered, desk, date} from Billing (rows that have laser pulses). */
function laserByReservation_() {
  const m = {};
  readAll_('Billing').forEach(function (b) {
    const n = Number(b.laserPulses) || 0;
    if (n > 0 && String(b.reservationId) && String(b.visitType) !== 'pkg') {
      const c = Number(b.laserCovered) || 0; m[String(b.reservationId)] = { pulses: n, covered: c, desk: n - c, date: String(b.date) };
    }
  });
  return m;
}

/** admin / assistant: every laser use (recorded in a visit, or a manual pulses deduction for a doctor), newest first (max 300).
 *  -> {items:[{date, patientName, patientPhone, doctorName, pulses, covered (from his balance), desk (paid at the desk)}]} */
HANDLERS.listLaserLog = function (req) {
  const users = readAll_('Users');
  auth_(req, ['admin', 'assistant'], users);
  const items = readAll_('Billing').filter(function (b) { return String(b.visitType) !== 'pkg' && (Number(b.laserPulses) || 0) > 0; })
    .sort(function (a, b) { return String(b.date).localeCompare(String(a.date)); }).slice(0, 300)
    .map(function (b) {
      const p = findUserIn_(users, b.patientPhone) || {}, n = Number(b.laserPulses) || 0, c = Number(b.laserCovered) || 0;
      return { date: String(b.date), patientName: String(p.name || ''), patientPhone: String(b.patientPhone), doctorName: String(b.doctorName || ''), pulses: n, covered: c, desk: n - c,
               manual: String(b.visitType) === 'laser' };
    });
  return { items: items };
};

/* ---------- Step 13a: All Reservations ---------- */

/** admin / assistant. {doctorId?: '' = all doctors, status?: 'waiting' (default) | 'done' | 'cancelled' | 'all', limit?: 1-300 (default 150)}
 *  -> {total, items:[{reservationId, doctorId, doctorName, status, createdAt, position (waiting only, per doctor), patient:{phone,name,age,address}}]}
 *  'waiting' = queue order (oldest first); other filters = newest first. Reservation rows are kept as history. */
HANDLERS.listReservations = function (req) {
  auth_(req, ['admin', 'assistant']);
  const did = String(req.doctorId || '');
  const status = String(req.status || 'waiting');
  if (['waiting', 'done', 'cancelled', 'all'].indexOf(status) === -1) throw new Error('الحالة غير صحيحة');
  const limit = Math.max(1, Math.min(300, Number(req.limit) || 150));
  const docs = {}; readAll_('Doctors').forEach(function (d) { docs[String(d.doctorId)] = d.name; });
  const users = {}; readAll_('Users').forEach(function (u) { if (String(u.role) === 'patient') users[stripZ_(u.phone)] = u; });
  const all = readAll_('Reservations').filter(function (r) { return String(r.id); });
  const pos = {}, seen = {}, today = todayKey_();                    // position of each waiting reservation in its doctor's line for its day (today's queue for today / past days)
  all.filter(function (r) { return String(r.status) === 'waiting'; })
     .sort(byDayThenTime_)
     .forEach(function (r) { const d = resDay_(r), k = String(r.doctorId) + '|' + (d <= today ? today : d); seen[k] = (seen[k] || 0) + 1; pos[String(r.id)] = seen[k]; });
  let rows = all.filter(function (r) { return (!did || String(r.doctorId) === did) && (status === 'all' || String(r.status) === status); });
  const total = rows.length;
  if (status === 'waiting' && (req.withDone === true || req.withDone === 'true')) {   // today's finished ones stay in the queue, marked as done
    const billed = billedDayByReservation_();
    rows = all.filter(function (r) { return (!did || String(r.doctorId) === did) && doneToday_(r, billed, today); }).sort(byDayThenTime_).concat(rows.sort(byDayThenTime_));
  } else if (status === 'waiting') rows.sort(byDayThenTime_);
  else rows.sort(function (a, b) { return String(b.createdAt).localeCompare(String(a.createdAt)); });
  const laserOf = laserByReservation_();
  const items = rows.slice(0, limit).map(function (r) {
    const p = users[stripZ_(r.patientPhone)];
    return { laser: laserOf[String(r.id)] || null,
      reservationId: String(r.id), doctorId: String(r.doctorId), doctorName: docs[String(r.doctorId)] || '', status: String(r.status), createdAt: String(r.createdAt),
      position: pos[String(r.id)] || 0, choice: resChoice_(r), day: resDay_(r) > today ? resDay_(r) : today, future: resDay_(r) > today,
      patient: p ? { phone: String(p.phone), name: p.name, age: p.age, address: p.address } : { phone: String(r.patientPhone), name: '', age: '', address: '' }
    };
  });
  return { total: total, items: items };
};


/* ---------- Clinic accounts · Stage 1: Consumables (admin manages, staff reads) ---------- */

function consumableClean_(req) {
  const name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const unit = String(req.unit || '').trim();
  const price = Number(String(req.price || '').replace(/[^\d.]/g, ''));
  if (name.length < 2) throw new Error('اسم المستهلك مطلوب');
  if (!unit) throw new Error('الوحدة مطلوبة');
  if (!(price > 0) || price > 1000000) throw new Error('سعر المستهلك غير صحيح');
  if (name.length > 80 || unit.length > 30) throw new Error('أحد الحقول طويل جداً');
  const kind = String(req.kind || 'session');
  if (kind !== 'session' && kind !== 'laser') throw new Error('نوع المستهلك غير صحيح');
  return { name: name, unit: unit, price: price, kind: kind };
}

function consKind_(c) { return String(c.kind) === 'laser' ? 'laser' : 'session'; }
function consumableOut_(c) {
  return { id: String(c.id), name: c.name, price: Number(c.price) || 0, unit: c.unit, imageUrl: toImageUrl_(c.imageUrl), kind: consKind_(c) };
}

/** Admin + doctor + assistant: the consumables list (doctor needs it in the visit page, stage 5). */
HANDLERS.listConsumables = function (req) {
  auth_(req, ['admin', 'doctor', 'assistant']);
  return { items: readAll_('Consumables').filter(function (c) { return String(c.id); })
    .sort(function (a, b) { return String(a.createdAt).localeCompare(String(b.createdAt)); }).map(consumableOut_) };
};

/** Admin only. Image is optional (req.data = base64 jpeg already cropped on the client, req.mime). */
HANDLERS.addConsumable = function (req) {
  auth_(req, ['admin']);
  const v = consumableClean_(req);
  const id = newId_();
  const url = req.data ? saveImage_(String(req.data), String(req.mime || 'image/jpeg'), 'consumable_' + id + '.jpg') : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { appendRow_('Consumables', { id: id, name: v.name, price: v.price, unit: v.unit, imageUrl: url, createdAt: new Date().toISOString(), kind: v.kind }); }
  finally { lock.releaseLock(); }
  return { id: id };
};

/** Admin only. Send req.data to replace the image, req.removeImage=true to clear it, nothing to keep it. */
HANDLERS.updateConsumable = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const v = consumableClean_(req);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!readAll_('Consumables').some(function (c) { return String(c.id) === id; })) throw new Error('المستهلك غير موجود');
    setCellById_('Consumables', id, 'name', v.name);
    setCellById_('Consumables', id, 'price', v.price);
    setCellById_('Consumables', id, 'unit', v.unit);
    setCellById_('Consumables', id, 'kind', v.kind);
    if (req.data) setCellById_('Consumables', id, 'imageUrl', saveImage_(String(req.data), String(req.mime || 'image/jpeg'), 'consumable_' + id + '.jpg'));
    else if (req.removeImage) setCellById_('Consumables', id, 'imageUrl', '');
  } finally { lock.releaseLock(); }
  return { ok: true };
};

/** Admin only. Old visits keep their own copy of name/price (stage 5), so deleting never changes past accounts. */
HANDLERS.deleteConsumable = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!deleteRowsWhere_('Consumables', function (r) { return String(r[0]) === id; })) throw new Error('المستهلك غير موجود');
  } finally { lock.releaseLock(); }
  return { ok: true };
};


/* ---------- Clinic accounts · Stage 2: Sessions (admin manages; everyone signed-in reads names, staff also see prices) ---------- */

function sessionClean_(req) {
  const name = String(req.name || '').trim().replace(/\s+/g, ' ');
  const price = Number(String(req.price || '').replace(/[^\d.]/g, ''));
  if (name.length < 2) throw new Error('اسم الجلسة مطلوب');
  if (name.length > 80) throw new Error('أحد الحقول طويل جداً');
  if (!(price > 0) || price > 1000000) throw new Error('سعر الجلسة غير صحيح');
  return { name: name, price: price };
}

/** Patients get id+name only (booking popup); admin/doctor/assistant also get the price. */
HANDLERS.listSessions = function (req) {
  const u = auth_(req, ['admin', 'doctor', 'assistant', 'patient']);
  const staff = String(u.role) !== 'patient';
  return { items: readAll_('Sessions').filter(function (x) { return String(x.id); })
    .sort(function (a, b) { return String(a.createdAt).localeCompare(String(b.createdAt)); })
    .map(function (x) { const o = { id: String(x.id), name: x.name }; if (staff) o.price = Number(x.price) || 0; return o; }) };
};

HANDLERS.addSession = function (req) {
  auth_(req, ['admin']);
  const v = sessionClean_(req), id = newId_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { appendRow_('Sessions', { id: id, name: v.name, price: v.price, createdAt: new Date().toISOString() }); }
  finally { lock.releaseLock(); }
  return { id: id };
};

HANDLERS.updateSession = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || ''), v = sessionClean_(req);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!readAll_('Sessions').some(function (x) { return String(x.id) === id; })) throw new Error('الجلسة غير موجودة');
    setCellById_('Sessions', id, 'name', v.name);
    setCellById_('Sessions', id, 'price', v.price);
  } finally { lock.releaseLock(); }
  return { ok: true };
};

/** Past visits keep their own copy of name/price (stage 5), so deleting never changes old accounts. */
HANDLERS.deleteSession = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { if (!deleteRowsWhere_('Sessions', function (r) { return String(r[0]) === id; })) throw new Error('الجلسة غير موجودة'); }
  finally { lock.releaseLock(); }
  return { ok: true };
};


/* ---------- Clinic accounts · Stage 6a: daily revenue / net profit / per-doctor details (admin) ---------- */
const CLINIC_TZ_ = 'Africa/Cairo';
function dayKey_(iso) { const d = new Date(iso); return isNaN(d) ? '' : Utilities.formatDate(d, CLINIC_TZ_, 'yyyy-MM-dd'); }

/** Billing rows as numbers, each tagged with its clinic-local day (yyyy-MM-dd). Reused by the chart (6b), reports (6c) and the doctor's own accounts (7). */
function billingRows_() {
  return readAll_('Billing').filter(function (b) { return String(b.id); }).map(function (b) {
    const n = function (x) { return Number(x) || 0; };
    return { id: String(b.id), doctorId: String(b.doctorId), doctorName: String(b.doctorName || ''), day: dayKey_(b.date), date: String(b.date), visitType: String(b.visitType || ''),
      fee: n(b.fee), sessionsTotal: n(b.sessionsTotal), consumablesTotal: n(b.consumablesTotal), pctFee: n(b.pctFee), pctSession: n(b.pctSession),
      doctorShare: n(b.doctorShare), revenue: n(b.revenue), net: n(b.net), sessions: String(b.sessions || '[]'), consumables: String(b.consumables || '[]'),
      laserPulses: n(b.laserPulses), laserCovered: n(b.laserCovered), laserValue: n(b.laserValue), laserShare: n(b.laserShare) };
  });
}

/** Totals + one entry per doctor (every current doctor appears, even with zero visits). */
function aggBilling_(rows) {
  const names = {}, per = {};
  readAll_('Doctors').forEach(function (d) { if (String(d.doctorId)) { names[String(d.doctorId)] = d.name; per[String(d.doctorId)] = null; } });
  const tot = { visits: 0, revenue: 0, net: 0, doctorShare: 0, consumables: 0, sessionsTotal: 0, feeTotal: 0, pkgRevenue: 0, pkgCount: 0, laserShare: 0, laserPulses: 0 };
  rows.forEach(function (r) {
    if (r.visitType === 'pkg') { tot.revenue += r.revenue; tot.net += r.net; tot.pkgRevenue += r.revenue; tot.pkgCount++; return; }   // a package bought: clinic revenue, no doctor
    const p = per[r.doctorId] || (per[r.doctorId] = { doctorId: r.doctorId, name: names[r.doctorId] || r.doctorName, visits: 0, sessionsCount: 0, revenue: 0, feeRevenue: 0, sessionsRevenue: 0, shareFee: 0, shareSession: 0, share: 0 });
    let sc = 0; try { sc = (JSON.parse(r.sessions) || []).length; } catch (e) { sc = 0; }
    p.visits++; p.sessionsCount += sc; p.revenue += r.revenue; p.feeRevenue += r.fee; p.sessionsRevenue += r.sessionsTotal;
    p.shareFee += r.fee * r.pctFee / 100; p.shareSession += Math.max(0, r.doctorShare - r.fee * r.pctFee / 100 - r.laserShare); p.share += r.doctorShare;
    p.shareLaser = (p.shareLaser || 0) + r.laserShare; p.laserPulses = (p.laserPulses || 0) + r.laserPulses;
    tot.laserShare += r.laserShare; tot.laserPulses += r.laserPulses;
    tot.visits++; tot.revenue += r.revenue; tot.net += r.net; tot.doctorShare += r.doctorShare; tot.consumables += r.consumablesTotal; tot.sessionsTotal += r.sessionsTotal; tot.feeTotal += r.fee;
  });
  const list = Object.keys(per).map(function (id) {
    const p = per[id] || { doctorId: id, name: names[id] || '', visits: 0, sessionsCount: 0, revenue: 0, feeRevenue: 0, sessionsRevenue: 0, shareFee: 0, shareSession: 0, share: 0 };
    p.shareLaser = p.shareLaser || 0; p.laserPulses = p.laserPulses || 0;
    ['revenue', 'feeRevenue', 'sessionsRevenue', 'shareFee', 'shareSession', 'share', 'shareLaser'].forEach(function (k) { p[k] = r2_(p[k]); });
    return p;
  }).sort(function (a, b) { return b.revenue - a.revenue || String(a.name).localeCompare(String(b.name)); });
  Object.keys(tot).forEach(function (k) { if (k !== 'visits' && k !== 'pkgCount' && k !== 'laserPulses') tot[k] = r2_(tot[k]); });
  return { totals: tot, doctors: list };
}

/** Admin only. {day?:'yyyy-MM-dd'} (default: today in clinic time) -> {day, totals:{revenue,net,...}, doctors:[...]} */
HANDLERS.getClinicAccounts = function (req) {
  auth_(req, ['admin']);
  const today = Utilities.formatDate(new Date(), CLINIC_TZ_, 'yyyy-MM-dd');
  const day = String(req.day || today);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Error('التاريخ غير صحيح');
  const agg = aggBilling_(billingRows_().filter(function (r) { return r.day === day; }));
  return { day: day, today: today, totals: agg.totals, doctors: agg.doctors };
};

/* ---------- Clinic accounts · Stage 6b: revenue series for the chart (admin) ---------- */

/** Keys of the last periods ending today: 'week' = 7 days, 'month' = 30 days (yyyy-MM-dd), 'year' = 12 months (yyyy-MM). Oldest first. */
function lastKeys_(scale, today) {
  const p = today.split('-').map(Number), keys = [];
  if (scale === 'year') {
    for (let i = 11; i >= 0; i--) { const d = new Date(Date.UTC(p[0], p[1] - 1 - i, 1)); keys.push(d.toISOString().slice(0, 7)); }
  } else {
    const n = scale === 'week' ? 7 : 30;
    for (let i = n - 1; i >= 0; i--) { const d = new Date(Date.UTC(p[0], p[1] - 1, p[2] - i)); keys.push(d.toISOString().slice(0, 10)); }
  }
  return keys;
}

/** Admin only. {scale:'week'|'month'|'year'} -> {scale, today, points:[{key, revenue, net, visits}]} (year = monthly totals). */
HANDLERS.getRevenueSeries = function (req) {
  auth_(req, ['admin']);
  const scale = String(req.scale || 'week');
  if (['week', 'month', 'year'].indexOf(scale) === -1) throw new Error('بيانات غير صحيحة');
  const today = Utilities.formatDate(new Date(), CLINIC_TZ_, 'yyyy-MM-dd');
  const keys = lastKeys_(scale, today), sums = {};
  keys.forEach(function (k) { sums[k] = { revenue: 0, net: 0, visits: 0 }; });
  billingRows_().forEach(function (r) {
    const k = scale === 'year' ? r.day.slice(0, 7) : r.day, a = sums[k];
    if (a) { a.revenue += r.revenue; a.net += r.net; a.visits++; }
  });
  return { scale: scale, today: today, points: keys.map(function (k) { return { key: k, revenue: r2_(sums[k].revenue), net: r2_(sums[k].net), visits: sums[k].visits }; }) };
};

/* ---------- Clinic accounts · Stage 6c: DailyStats (background pre-computation) + clinic reports (admin) ---------- */
const STAT_NUM_ = ['visits', 'exams', 'consult', 'follow', 'sessionsCount', 'revenue', 'fee', 'sessionsRevenue', 'shareFee', 'shareSession', 'share', 'shareLaser', 'laserPulses'];

function emptyStats_() {
  return { t: { visits: 0, revenue: 0, net: 0, doctorShare: 0, consumables: 0, sessionsRevenue: 0, feeRevenue: 0, sessionsCount: 0, pkgRevenue: 0, pkgCount: 0, laserShare: 0, laserPulses: 0 }, doctors: {}, cons: {}, sess: {}, types: { exam: 0, consult: 0, follow: 0, sessOnly: 0 } };
}
function emptyDoc_(name, pf, ps) {
  const o = { name: name, pctFee: pf, pctSession: ps }; STAT_NUM_.forEach(function (k) { o[k] = 0; }); return o;
}

/** Stats object of the given Billing rows (rows must already be in chronological order). */
function dayStats_(rows) {
  const st = emptyStats_();
  rows.forEach(function (r) {
    if (r.visitType === 'pkg') { st.t.revenue += r.revenue; st.t.net += r.net; st.t.pkgRevenue += r.revenue; st.t.pkgCount++; return; }   // a package bought: clinic revenue, no doctor
    const d = st.doctors[r.doctorId] || (st.doctors[r.doctorId] = emptyDoc_(r.doctorName, r.pctFee, r.pctSession));
    d.name = r.doctorName || d.name; d.pctFee = r.pctFee; d.pctSession = r.pctSession;
    let sess = [], cons = [];
    try { sess = JSON.parse(r.sessions) || []; } catch (e) { sess = []; }
    try { cons = JSON.parse(r.consumables) || []; } catch (e) { cons = []; }
    const shF = r.fee * r.pctFee / 100, shS = Math.max(0, r.doctorShare - shF - r.laserShare);
    d.shareLaser = (d.shareLaser || 0) + r.laserShare; d.laserPulses = (d.laserPulses || 0) + r.laserPulses; st.t.laserShare += r.laserShare; st.t.laserPulses += r.laserPulses;
    d.visits++; d.sessionsCount += sess.length; d.revenue += r.revenue; d.fee += r.fee; d.sessionsRevenue += r.sessionsTotal; d.shareFee += shF; d.shareSession += shS; d.share += r.doctorShare;
    if (r.visitType === 'exam') { d.exams++; st.types.exam++; } else if (r.visitType === 'consult') { d.consult++; st.types.consult++; } else if (r.visitType === 'follow') { d.follow++; st.types.follow++; } else if (r.visitType !== 'laser') st.types.sessOnly++;
    if (r.laserPulses > 0) st.types.laser = (st.types.laser || 0) + 1;
    sess.forEach(function (x) { const a = st.sess[x.id] || (st.sess[x.id] = { name: x.name, count: 0, total: 0 }); a.name = x.name; a.count++; a.total += Number(x.price) || 0; });
    cons.forEach(function (x) { const a = st.cons[x.id] || (st.cons[x.id] = { name: x.name, unit: x.unit, qty: 0, total: 0 }); a.name = x.name; a.unit = x.unit; a.qty += Number(x.qty) || 0; a.total += (Number(x.price) || 0) * (Number(x.qty) || 0); });
    st.t.visits++; st.t.revenue += r.revenue; st.t.net += r.net; st.t.doctorShare += r.doctorShare; st.t.consumables += r.consumablesTotal; st.t.sessionsRevenue += r.sessionsTotal; st.t.feeRevenue += r.fee; st.t.sessionsCount += sess.length;
  });
  return st;
}

/** Adds stats `b` (a LATER day) into `a`. */
function mergeStats_(a, b) {
  Object.keys(b.t).forEach(function (k) { a.t[k] = (a.t[k] || 0) + (b.t[k] || 0); });
  Object.keys(b.types).forEach(function (k) { a.types[k] = (a.types[k] || 0) + (b.types[k] || 0); });
  Object.keys(b.doctors).forEach(function (id) {
    const x = b.doctors[id], d = a.doctors[id] || (a.doctors[id] = emptyDoc_(x.name, x.pctFee, x.pctSession));
    STAT_NUM_.forEach(function (k) { d[k] = (d[k] || 0) + (x[k] || 0); }); d.name = x.name || d.name; d.pctFee = x.pctFee; d.pctSession = x.pctSession;
  });
  Object.keys(b.sess).forEach(function (id) { const x = b.sess[id], d = a.sess[id] || (a.sess[id] = { name: x.name, count: 0, total: 0 }); d.count += x.count; d.total += x.total; d.name = x.name; });
  Object.keys(b.cons).forEach(function (id) { const x = b.cons[id], d = a.cons[id] || (a.cons[id] = { name: x.name, unit: x.unit, qty: 0, total: 0 }); d.qty += x.qty; d.total += x.total; d.name = x.name; d.unit = x.unit; });
  return a;
}

/** Upserts DailyStats rows for {day: statsObject}. One read of the day column, one write per row. Call inside the script lock when possible. */
function writeStats_(map) {
  const sh = sheet_('DailyStats'), last = sh.getLastRow(), idx = {};
  if (last > 1) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) { idx[String(r[0])] = i + 2; });
  const nCols = SCHEMA.DailyStats.length;
  Object.keys(map).forEach(function (day) {
    const st = map[day], t = st.t;
    const row = [day, t.visits, r2_(t.revenue), r2_(t.net), r2_(t.doctorShare), r2_(t.consumables), JSON.stringify(st)].map(String);
    let at = idx[day];
    if (!at) { at = sh.getLastRow() + 1; idx[day] = at; }
    const rg = sh.getRange(at, 1, 1, nCols); rg.setNumberFormat('@'); rg.setValues([row]);
  });
}

/** Recomputes ONE day from Billing (called after every completed visit). */
function refreshDay_(day) {
  const rows = billingRows_().filter(function (r) { return r.day === day; }).sort(function (a, b) { return a.date.localeCompare(b.date); });
  const m = {}; m[day] = dayStats_(rows); writeStats_(m);
}

/** Recomputes the given days (also writes empty days) with a single read of Billing. */
function rebuildStats_(days) {
  const by = {}; days.forEach(function (d) { by[d] = []; });
  billingRows_().forEach(function (r) { if (by[r.day]) by[r.day].push(r); });
  const m = {}; days.forEach(function (d) { by[d].sort(function (a, b) { return a.date.localeCompare(b.date); }); m[d] = dayStats_(by[d]); });
  writeStats_(m);
}

function statsDaysBack_(n) { const today = Utilities.formatDate(new Date(), CLINIC_TZ_, 'yyyy-MM-dd'); return lastKeys_('month', today).slice(-Math.min(n, 30)); }

/** Nightly safety net: rebuild the last 30 days. Install ONCE by running setupReportTriggers() from the Apps Script editor. */
function nightlyStats_() { rebuildStats_(statsDaysBack_(30)); }
function setupReportTriggers() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'nightlyStats_') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('nightlyStats_').timeBased().atHour(2).nearMinute(0).everyDays(1).inTimezone(CLINIC_TZ_).create();
  setupLaserTriggers();
}
/** One-off backfill of every day found in Billing (run from the editor if needed). */
function rebuildAllStats() {
  const days = {}; billingRows_().forEach(function (r) { if (r.day) days[r.day] = true; });
  rebuildStats_(Object.keys(days).sort());
}

/** Admin only. {period:'day'|'week'|'month'} -> the numbers of the clinic report. day = today, week = last 7 days, month = last 30 days (same ranges as the chart). */
HANDLERS.getClinicReport = function (req) {
  auth_(req, ['admin']);
  const period = String(req.period || 'day');
  if (['day', 'week', 'month'].indexOf(period) === -1) throw new Error('بيانات غير صحيحة');
  const today = Utilities.formatDate(new Date(), CLINIC_TZ_, 'yyyy-MM-dd');
  const days = period === 'day' ? [today] : lastKeys_(period, today);
  const have = {};
  readAll_('DailyStats').forEach(function (r) { if (String(r.day)) { try { have[String(r.day)] = JSON.parse(String(r.payload)); } catch (e) { /* recomputed below */ } } });
  const missing = days.filter(function (d) { return !have[d]; });
  if (missing.length) {                       // first time only (or a damaged row): compute from Billing and keep it for next time
    const by = {}; missing.forEach(function (d) { by[d] = []; });
    billingRows_().forEach(function (r) { if (by[r.day]) by[r.day].push(r); });
    const m = {}; missing.forEach(function (d) { by[d].sort(function (a, b) { return a.date.localeCompare(b.date); }); m[d] = dayStats_(by[d]); have[d] = m[d]; });
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try { writeStats_(m); } finally { lock.releaseLock(); }
  }
  const sum = emptyStats_();
  days.forEach(function (d) { mergeStats_(sum, have[d]); });
  // every current doctor appears, even with zero visits
  readAll_('Doctors').forEach(function (d) { const id = String(d.doctorId); if (id && !sum.doctors[id]) sum.doctors[id] = emptyDoc_(d.name, Number(d.pctFee) || 0, Number(d.pctSession) || 0); });
  const rnd = function (o, keys) { keys.forEach(function (k) { o[k] = r2_(o[k]); }); return o; };
  const doctors = Object.keys(sum.doctors).map(function (id) { const d = sum.doctors[id]; d.doctorId = id; return rnd(d, ['revenue', 'fee', 'sessionsRevenue', 'shareFee', 'shareSession', 'share', 'shareLaser']); })
    .sort(function (a, b) { return b.revenue - a.revenue || String(a.name).localeCompare(String(b.name)); });
  const consumables = Object.keys(sum.cons).map(function (id) { const c = sum.cons[id]; c.id = id; return rnd(c, ['total']); }).sort(function (a, b) { return b.total - a.total; });
  const sessions = Object.keys(sum.sess).map(function (id) { const c = sum.sess[id]; c.id = id; return rnd(c, ['total']); }).sort(function (a, b) { return b.total - a.total; });
  return { period: period, from: days[0], to: days[days.length - 1], today: today, totals: rnd(sum.t, ['revenue', 'net', 'doctorShare', 'consumables', 'sessionsRevenue', 'feeRevenue', 'pkgRevenue', 'laserShare']), types: sum.types, doctors: doctors, consumables: consumables, sessions: sessions };
};

/* ---------- Clinic accounts · Stage 7: the doctor's own accounts (doctor sees ONLY his numbers) ---------- */
/** Doctor only. {period:'day'|'week'|'month'} -> his revenue, what he did (visit types, sessions) and his net profit (= his percentage share). */
HANDLERS.getMyAccounts = function (req) {
  const u = auth_(req, ['doctor']);
  const did = String(u.doctorId || '');
  const period = String(req.period || 'day');
  if (['day', 'week', 'month'].indexOf(period) === -1) throw new Error('بيانات غير صحيحة');
  const today = Utilities.formatDate(new Date(), CLINIC_TZ_, 'yyyy-MM-dd');
  const days = period === 'day' ? [today] : lastKeys_(period, today), set = {};
  days.forEach(function (d) { set[d] = true; });
  const rows = billingRows_().filter(function (r) { return r.doctorId === did && set[r.day]; }).sort(function (a, b) { return a.date.localeCompare(b.date); });
  const st = dayStats_(rows);
  const doc = readAll_('Doctors').filter(function (d) { return String(d.doctorId) === did; })[0] || {};
  const d = st.doctors[did] || emptyDoc_(String(doc.name || u.name || ''), Number(doc.pctFee) || 0, Number(doc.pctSession) || 0);
  ['revenue', 'fee', 'sessionsRevenue', 'shareFee', 'shareSession', 'share', 'shareLaser'].forEach(function (k) { d[k] = r2_(d[k] || 0); });
  d.laserPulses = d.laserPulses || 0;
  const sessions = Object.keys(st.sess).map(function (id) { const c = st.sess[id]; return { id: id, name: c.name, count: c.count, total: r2_(c.total) }; }).sort(function (a, b) { return b.total - a.total; });
  return { period: period, from: days[0], to: days[days.length - 1], today: today, doctor: d, types: st.types, sessions: sessions };
};

/* ---------- Announcements: admin publishes text -> push to every registered device + ticker bar on the home screen ---------- */
const ANN_DAYS_ = 30, ANN_MAX_ = 15;

/** Newest first; only the last 30 days and at most 15, so the ticker never grows forever. Public (home screen). */
function getAnnouncements_() {
  const cutoff = new Date(Date.now() - ANN_DAYS_ * 86400000).toISOString();
  return readAll_('Announcements').filter(function (a) { return String(a.id) && String(a.createdAt) >= cutoff; })
    .sort(function (a, b) { return String(b.createdAt).localeCompare(String(a.createdAt)); }).slice(0, ANN_MAX_)
    .map(function (a) { return { id: String(a.id), text: String(a.text), createdAt: String(a.createdAt) }; });
}

HANDLERS.listAnnouncements = function () { return { items: getAnnouncements_() }; };

/** Admin only. Saves the announcement, then pushes it to every registered device (never blocks or fails the publish). */
HANDLERS.publishAnnouncement = function (req) {
  auth_(req, ['admin']);
  const text = String(req.text || '').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/[ \t]+/g, ' ').trim();
  if (text.length < 3) throw new Error('نص الإعلان مطلوب');
  if (text.length > 300) throw new Error('نص الإعلان طويل جداً');
  const id = newId_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { appendRow_('Announcements', { id: id, text: text, createdAt: new Date().toISOString() }); }
  finally { lock.releaseLock(); }
  pushTo_('*', 'إعلان جديد', text.length > 180 ? text.slice(0, 177) + '…' : text);
  return { id: id };
};

HANDLERS.deleteAnnouncement = function (req) {
  auth_(req, ['admin']);
  const id = String(req.id || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { if (!deleteRowsWhere_('Announcements', function (r) { return String(r[0]) === id; })) throw new Error('الإعلان غير موجود'); }
  finally { lock.releaseLock(); }
  return { ok: true };
};

/* ---------- Push notifications (FCM HTTP v1) ----------
 * Script Properties required: FCM_SERVICE_ACCOUNT (full service-account JSON, one line), APP_URL (https://.../ with trailing slash, optional).
 * Failures here NEVER break the main action: every push call is wrapped in try/catch. */

function fcmAccessToken_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('fcm_token');
  if (hit) return hit;
  const sa = JSON.parse(PropertiesService.getScriptProperties().getProperty('FCM_SERVICE_ACCOUNT'));
  const b64 = function (x) { return Utilities.base64EncodeWebSafe(x).replace(/=+$/, ''); };
  const now = Math.floor(Date.now() / 1000);
  const head = b64(JSON.stringify({ alg: 'RS256', typ: 'JWT' }));
  const claim = b64(JSON.stringify({ iss: sa.client_email, scope: 'https://www.googleapis.com/auth/firebase.messaging', aud: 'https://oauth2.googleapis.com/token', iat: now, exp: now + 3600 }));
  const sig = b64(Utilities.computeRsaSha256Signature(head + '.' + claim, sa.private_key));
  const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/token', { method: 'post', muteHttpExceptions: true,
    payload: { grant_type: 'urn:ietf:params:oauth:grant-type:jwt-bearer', assertion: head + '.' + claim + '.' + sig } });
  const tok = JSON.parse(res.getContentText()).access_token;
  if (!tok) throw new Error('fcm auth failed');
  cache.put('fcm_token', tok, 3000);
  return tok;
}

/** Sends a notification to every registered device of a phone (or of a list of phones). All sends go out IN PARALLEL (one round trip),
 *  with HIGH priority so Android/Chrome deliver immediately instead of batching in Doze. Dead tokens are removed. Silent on any failure. */
function pushTo_(phones, title, body) {
  try {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('FCM_SERVICE_ACCOUNT')) return;
    const all = phones === '*', want = {};          // '*' = broadcast to every registered device (announcements)
    if (!all) [].concat(phones).forEach(function (p) { if (p) want[stripZ_(p)] = 1; });
    if (!all && !Object.keys(want).length) return;
    const seen = {};
    const tokens = readAll_('Devices').filter(function (d) { return all || want[stripZ_(d.phone)]; })
      .map(function (d) { return String(d.token); }).filter(function (tk) { return !seen[tk] && (seen[tk] = 1); });
    if (!tokens.length) return;
    const sa = JSON.parse(props.getProperty('FCM_SERVICE_ACCOUNT')), app = props.getProperty('APP_URL') || '';
    const access = fcmAccessToken_();
    const url = 'https://fcm.googleapis.com/v1/projects/' + sa.project_id + '/messages:send';
    const reqs = tokens.map(function (tk) {
      const msg = { token: tk, notification: { title: title, body: body },
        android: { priority: 'high', ttl: '86400s', notification: { channel_id: 'clinic', sound: 'default', default_vibrate_timings: true, notification_priority: 'PRIORITY_MAX', visibility: 'PUBLIC' } },
        webpush: { headers: { Urgency: 'high', TTL: '86400' }, notification: { icon: app + 'icon-192.png', dir: 'rtl', lang: 'ar',
          vibrate: [300, 150, 300, 150, 500], requireInteraction: true, silent: false } } };
      if (app) msg.webpush.fcm_options = { link: app };
      return { url: url, method: 'post', muteHttpExceptions: true, contentType: 'application/json', headers: { Authorization: 'Bearer ' + access }, payload: JSON.stringify({ message: msg }) };
    });
    const res = [], dead = {};
    for (let i = 0; i < reqs.length; i += 100) UrlFetchApp.fetchAll(reqs.slice(i, i + 100)).forEach(function (r) { res.push(r); });
    res.forEach(function (r, i) {
      const code = r.getResponseCode();
      if (code === 404 || code === 400 && /UNREGISTERED|INVALID_ARGUMENT/.test(r.getContentText())) dead[tokens[i]] = 1;
    });
    if (Object.keys(dead).length) deleteRowsWhere_('Devices', function (row) { return !!dead[String(row[0])]; });
  } catch (e) { console.error('pushTo_ ' + e); }
}

/** After a reservation leaves the queue: tell the patient who now has exactly ONE patient ahead (once per reservation, 6h dedupe). */
/** Queue notices for a doctor's waiting list, after a booking or after a reservation is closed:
 *  1st in line -> "queue_now" (your turn now), 2nd -> "queue_next" (one client before you).
 *  Each is sent ONCE per reservation: a row in Notifications (shows inside the app) + a push to the phone. */
function notifyQueue_(doctorId) {
  try {
    const q = waitingFor_(doctorId);
    if (!q.length) return;
    const doc = doctorById_(doctorId), dn = doc ? String(doc.name || '') : '';
    const todo = [{ r: q[0], type: 'queue_now', title: 'دورك دلوقتي', body: 'اتفضل، دورك مع ' + dn + ' دلوقتي.' }];
    if (q.length > 1) todo.push({ r: q[1], type: 'queue_next', title: 'دورك قرب', body: 'فاضل عميل واحد قبل دورك مع ' + dn + '. جهّز نفسك.' });
    const send = [];
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sent = {};
      readAll_('Notifications').forEach(function (n) { if (String(n.type).indexOf('queue_') === 0) sent[String(n.type) + '|' + String(n.refId)] = 1; });
      const now = new Date().toISOString();
      todo.forEach(function (x) {
        if (sent[x.type + '|' + String(x.r.id)]) return;
        appendRow_('Notifications', { id: newId_(), toPhone: String(x.r.patientPhone), type: x.type, refId: String(x.r.id), read: 'false', createdAt: now });
        send.push(x);
      });
    } finally { lock.releaseLock(); }
    send.forEach(function (x) { pushTo_(String(x.r.patientPhone), x.title, x.body); });
  } catch (e) { console.error('notifyQueue_ ' + e); }
}

/** Any logged-in role: store this device's FCM token for the caller (token moves to the new account if the phone logs in on a shared device). */
HANDLERS.registerPush = function (req) {
  const u = auth_(req);
  const token = String(req.token || '');
  if (token.length < 20 || token.length > 4096) throw new Error('بيانات غير صحيحة');
  // A phone can keep several accounts (switch account): the same token is kept for each of them, so switching never
  // stops the other accounts' notifications. Nothing is written if this pair is already there.
  const me = stripZ_(u.phone);
  if (readAll_('Devices').some(function (d) { return String(d.token) === token && stripZ_(d.phone) === me; })) return { ok: true };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (!readAll_('Devices').some(function (d) { return String(d.token) === token && stripZ_(d.phone) === me; }))
      appendRow_('Devices', { token: token, phone: String(u.phone), createdAt: new Date().toISOString() });
  } finally { lock.releaseLock(); }
  return { ok: true };
};

/** Called on logout so the device stops receiving this account's pushes. */
HANDLERS.unregisterPush = function (req) {
  const token = String(req.token || '');
  const u = auth_(req), me = stripZ_(u.phone);
  if (token) deleteRowsWhere_('Devices', function (row) { return String(row[0]) === token && stripZ_(row[1]) === me; });   // only THIS account on this phone
  return { ok: true };
};

/* ---------- Waiting-room screen (display.html) ---------- */
HANDLERS.queueScreen = function (req) {
  const key = PropertiesService.getScriptProperties().getProperty('SCREEN_KEY');
  if (!key || String(req.key || '') !== key) throw new Error('كود الشاشة غير صحيح');
  const today = todayKey_(), names = {}, docs = {};
  readAll_('Users').forEach(function (u) { names[stripZ_(u.phone)] = String(u.name || '').trim().split(/\s+/).slice(0, 2).join(' '); });
  readAll_('Doctors').forEach(function (d) { docs[String(d.doctorId)] = d; });
  // number = place among all of today's bookings, so it does not change when others finish
  const line = function (rows) {
    return rows.map(function (r, i) { return { id: String(r.id), status: String(r.status), number: i + 1, name: names[stripZ_(r.patientPhone)] || 'مريض' }; })
      .filter(function (x) { return x.status === 'waiting'; }).slice(0, 2);
  };
  const billed = billedDayByReservation_();
  const exam = readAll_('Reservations').filter(function (r) {
    const d = docs[String(r.doctorId)], day = resDay_(r);
    if (!d || (day !== today && !worksOn_(d, today))) return false;
    return day === today || (day < today && String(r.status) === 'waiting') || doneToday_(r, billed, today);
  }).sort(byDayThenTime_);
  const laser = readAll_('LaserBookings').filter(function (r) { return String(r.day) === today; })
    .sort(function (a, b) { return String(a.time).localeCompare(String(b.time)) || String(a.createdAt).localeCompare(String(b.createdAt)); });
  return { laser: line(laser), exam: line(exam) };
};

/** MP3 (base64) of one screen call. The sentence is built here, so the screen cannot request any other text. */
HANDLERS.queueSpeech = function (req) {
  const screen = HANDLERS.queueScreen(req);   // also checks the screen key
  let text = 'أهلاً بيكم في عيادة دكتورة علياء';
  if (!req.test) {
    const kind = ['laser', 'exam'].filter(function (k) { return screen[k][0] && screen[k][0].id === String(req.id); })[0];
    if (!kind) return { audio: '' };              // no longer the current turn
    const x = screen[kind][0];
    text = x.name + '، رقم ' + x.number + '، الدور على حضرتك في ' + (kind === 'laser' ? 'الليزر' : 'الكشف') + '.';
  }
  const cache = CacheService.getScriptCache();
  const id = 'tts2_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, text, Utilities.Charset.UTF_8));
  let audio = cache.get(id);
  if (!audio) {
    const apiKey = PropertiesService.getScriptProperties().getProperty('TTS_KEY');
    if (!apiKey) throw new Error('TTS_KEY مش متسجل');
    const res = UrlFetchApp.fetch('https://texttospeech.googleapis.com/v1/text:synthesize?key=' + apiKey, {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ input: { text: text }, voice: { languageCode: 'ar-XA', name: 'ar-XA-Chirp3-HD-Aoede' },
        audioConfig: { audioEncoding: 'MP3', speakingRate: 0.9 } }) });
    if (res.getResponseCode() !== 200) throw new Error('تعذر توليد الصوت (' + res.getResponseCode() + ')');
    audio = JSON.parse(res.getContentText()).audioContent;
    if (audio.length < 100000) cache.put(id, audio, 21600);
  }
  return { audio: audio };
};

/* ---------- Room numbers (portal: admin, assistant, doctor) ---------- */
HANDLERS.getRooms = function (req) {
  auth_(req, ['admin', 'assistant', 'doctor']);
  sheet_('Doctors');   // adds the room column if it is missing
  return readAll_('Doctors').filter(function (d) { return String(d.doctorId); })
    .map(function (d) { return { doctorId: String(d.doctorId), name: String(d.name), room: String(d.room || '') }; });
};

HANDLERS.setRoom = function (req) {
  auth_(req, ['admin', 'assistant', 'doctor']);
  const room = String(req.room || '').trim();
  if (room.length > 10) throw new Error('رقم العيادة طويل جداً');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { setCellById_('Doctors', String(req.doctorId), 'room', room); } finally { lock.releaseLock(); }
  return true;
};
