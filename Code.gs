/**
 * Smart PR Journal AI — Code.gs (Backend)
 * หน้าที่: Web App, ฐานข้อมูล Google Sheets, จัดการวารสาร/เทมเพลต/ตั้งค่า, Gemini API, Google Drive, ความปลอดภัย, Log
 * Frontend (index.html) เรียกฟังก์ชันที่ลงท้ายด้วยชื่อ api* / generate* / check* ผ่าน google.script.run
 * ทุกฟังก์ชันที่ Frontend เรียกจะคืนค่า {ok:true, ...} หรือ {ok:false, error:"ข้อความภาษาไทย"} เสมอ
 */

/* ===================== CONFIGURATION ===================== */
var APP_NAME = 'Smart PR Journal AI';
var SHEETS = {
  Settings: ['key', 'value', 'updatedAt'],
  Journals: ['journalId', 'title', 'type', 'content', 'headline', 'eventDate', 'createdAt', 'updatedAt', 'createdBy', 'status', 'templateId', 'size', 'layoutJson', 'thumbFileId', 'exportUrl'],
  Templates: ['templateId', 'name', 'category', 'size', 'layoutJson', 'primaryColor', 'secondaryColor', 'createdBy', 'createdAt', 'updatedAt'],
  Assets: ['assetId', 'fileId', 'journalId', 'name', 'mime', 'bytes', 'uploadedBy', 'uploadedAt', 'folderId'],
  ActivityLogs: ['logId', 'timestamp', 'user', 'action', 'entityId', 'detail']
};
var STATUSES = ['Draft', 'Ready', 'Published', 'Archived'];
var DEFAULT_SETTINGS = {
  systemName: APP_NAME, schoolName: 'โรงเรียนตัวอย่าง', schoolNameEn: 'Example School',
  logoFileId: '', primaryColor: '#0B2A5B', secondaryColor: '#1F6FEB', accentColor: '#22D3EE',
  director: '', address: '', website: '', facebook: '', phone: '',
  footerText: 'ขอบคุณที่ติดตามข่าวสารจากโรงเรียนของเรา', dateFormat: 'th-long',
  defaultFont: 'Sarabun', defaultSize: 'fb-portrait',
  adminEmails: '', editorEmails: '', viewerEmails: ''
};
var MAX_IMAGE_BYTES = 6 * 1024 * 1024;
var ALLOWED_MIME = ['image/jpeg', 'image/png', 'image/webp'];
var MAX_LAYOUT_CHARS = 48000; // เซลล์ Google Sheets เก็บได้ไม่เกิน 50,000 ตัวอักษร
var GEMINI_DEFAULT_MODEL = 'gemini-4-hydrogen'; // Current stable Gemini 4 workhorse model
var GEMINI_API_VERSION = 'v1beta';

/* ===================== WEB APP ===================== */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

/* ===================== DATABASE ===================== */
function getSpreadsheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  var ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('ไม่พบ Google Sheets: กรุณาสร้างสคริปต์จากเมนู Extensions > Apps Script ในไฟล์ Sheets หรือกำหนด SPREADSHEET_ID ใน Script Properties');
  return ss;
}

/** เตรียมระบบครั้งแรกโดย Admin ที่ระบุไว้เท่านั้น; ไม่สร้าง Admin อัตโนมัติ */
function initializeSystem() {
  var email = activeUserEmail_();
  if (!email) throw new Error('ไม่สามารถยืนยันอีเมลผู้ใช้ได้ กรุณา Deploy โดย Execute as: Me และจำกัดผู้ใช้ใน Google Workspace domain เดียวกับเจ้าของ Script หรือให้ผู้ดูแล Workspace ตรวจนโยบายการยืนยันอีเมล');
  var ss = getSpreadsheet_();
  var existingAdmins = [];
  var existingSettings = ss.getSheetByName('Settings');
  if (existingSettings && existingSettings.getLastRow() > 1) {
    var values = existingSettings.getDataRange().getValues();
    for (var i = 1; i < values.length; i++) if (String(values[i][0]) === 'adminEmails') existingAdmins = parseEmailList_(values[i][1]);
  }
  var props = PropertiesService.getScriptProperties();
  var bootstrapAdmins = parseEmailList_(props.getProperty('BOOTSTRAP_ADMIN_EMAILS') || '');
  var allowedAdmins = existingAdmins.length ? existingAdmins : bootstrapAdmins;
  if (allowedAdmins.indexOf(email.toLowerCase()) < 0) {
    throw new Error(existingAdmins.length
      ? 'เฉพาะผู้ดูแลที่อยู่ใน adminEmails เท่านั้นที่เตรียมระบบได้'
      : 'กรุณากำหนด Script Property ชื่อ BOOTSTRAP_ADMIN_EMAILS ให้มีอีเมล Admin ของคุณก่อน แล้วจึง Run initializeSystem');
  }

  var report = [];
  Object.keys(SHEETS).forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); report.push('สร้างชีต ' + name); }
    validateSheetHeaders_(sh, SHEETS[name]);
    sh.setFrozenRows(1);
  });
  var st = ss.getSheetByName('Settings');
  var existing = readRecords_('Settings').map(function (r) { return r.key; });
  var rows = [];
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
    if (existing.indexOf(k) < 0) rows.push([k, DEFAULT_SETTINGS[k], new Date()]);
  });
  if (rows.length) st.getRange(st.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
  if (!existingAdmins.length) updateRecord_('Settings', 'adminEmails', { value: bootstrapAdmins.join(', '), updatedAt: nowIso_() });
  getUploadFolder_(true, true);
  props.setProperty('SYSTEM_INITIALIZED', 'true');
  props.deleteProperty('BOOTSTRAP_ADMIN_EMAILS');
  return { ok: true, report: report.concat(['กำหนดผู้ดูแลระบบแล้ว', 'ตรวจสอบระบบเรียบร้อย']) };
}

function getSheet_(name) {
  var ss = getSpreadsheet_();
  var sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); }
  validateSheetHeaders_(sh, SHEETS[name]);
  return sh;
}

/** ตรวจหัวตาราง: ถ้าว่างให้เขียนใหม่ ถ้ามีอยู่แล้วเติมคอลัมน์ที่ขาดต่อท้าย (ไม่แตะข้อมูลเดิม) */
function validateSheetHeaders_(sh, headers) {
  var lastCol = Math.max(sh.getLastColumn(), 1);
  var current = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  if (current.join('') === '') {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#0B2A5B').setFontColor('#ffffff');
    return true;
  }
  var missing = headers.filter(function (h) { return current.indexOf(h) < 0; });
  if (missing.length) {
    var start = current.filter(String).length + 1;
    sh.getRange(1, start, 1, missing.length).setValues([missing]).setFontWeight('bold').setBackground('#0B2A5B').setFontColor('#ffffff');
  }
  return true;
}

function headerMap_(sh) {
  var lastCol = sh.getLastColumn();
  var heads = sh.getRange(1, 1, 1, lastCol).getValues()[0];
  var map = {};
  heads.forEach(function (h, i) { if (h) map[String(h)] = i; });
  return { heads: heads, map: map };
}

/** อ่านข้อมูลทั้งชีตเป็นชุดเดียว (batch) */
function readRecords_(name) {
  var sh = getSheet_(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var hm = headerMap_(sh);
  var values = sh.getRange(2, 1, last - 1, hm.heads.length).getValues();
  return values.map(function (row) {
    var o = {};
    SHEETS[name].forEach(function (h) {
      var v = row[hm.map[h]];
      o[h] = v instanceof Date ? v.toISOString() : (v === undefined ? '' : v);
    });
    return o;
  }).filter(function (o) { return o[SHEETS[name][0]] !== ''; });
}

function rowFromRecord_(name, hm, rec) {
  var row = new Array(hm.heads.length).fill('');
  SHEETS[name].forEach(function (h) { if (hm.map[h] !== undefined) row[hm.map[h]] = rec[h] === undefined ? '' : rec[h]; });
  return row;
}

function insertRecord_(name, rec) {
  var sh = getSheet_(name);
  var hm = headerMap_(sh);
  sh.getRange(sh.getLastRow() + 1, 1, 1, hm.heads.length).setValues([rowFromRecord_(name, hm, rec)]);
  return rec;
}

function findRowIndex_(sh, hm, idHeader, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, hm.map[idHeader] + 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return -1;
}

/** อัปเดตตาม ID (ไม่ใช้เลขแถวเป็นรหัส) — ฟิลด์ที่ไม่ได้ส่งมาจะคงค่าเดิม */
function updateRecord_(name, id, patch) {
  var sh = getSheet_(name);
  var hm = headerMap_(sh);
  var idH = SHEETS[name][0];
  var r = findRowIndex_(sh, hm, idH, id);
  if (r < 0) return null;
  var range = sh.getRange(r, 1, 1, hm.heads.length);
  var row = range.getValues()[0];
  Object.keys(patch).forEach(function (k) { if (hm.map[k] !== undefined && k !== idH) row[hm.map[k]] = patch[k]; });
  range.setValues([row]);
  return true;
}

function deleteRecord_(name, id) {
  var sh = getSheet_(name);
  var hm = headerMap_(sh);
  var r = findRowIndex_(sh, hm, SHEETS[name][0], id);
  if (r < 0) return false;
  sh.deleteRow(r);
  return true;
}

/* ===================== SECURITY ===================== */
function sanitizeInput_(v, max) {
  var s = (v === null || v === undefined) ? '' : String(v);
  s = s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
  if (/^[=+\-@]/.test(s) && s.length < 300) s = "'" + s;
  return s.substring(0, max || 5000);
}
function validateInput_(obj, rules) {
  var errors = [];
  Object.keys(rules).forEach(function (k) {
    var r = rules[k], v = obj ? obj[k] : undefined;
    var empty = v === undefined || v === null || String(v).trim() === '';
    if (r.required && empty) errors.push(r.label + ' ไม่ควรเว้นว่าง');
    if (!empty && r.max && String(v).length > r.max) errors.push(r.label + ' ยาวเกิน ' + r.max + ' ตัวอักษร');
    if (!empty && r.oneOf && r.oneOf.indexOf(v) < 0) errors.push(r.label + ' ไม่ถูกต้อง');
  });
  if (errors.length) throw new Error(errors.join(', '));
}
function validateFileMetadata_(name, mime, bytes) {
  if (ALLOWED_MIME.indexOf(mime) < 0) throw new Error('รองรับเฉพาะไฟล์ JPG, PNG และ WebP');
  if (!bytes || bytes > MAX_IMAGE_BYTES) throw new Error('ไฟล์ภาพต้องไม่เกิน ' + Math.round(MAX_IMAGE_BYTES / 1048576) + ' MB');
  if (!name) throw new Error('ไม่พบชื่อไฟล์');
}
function activeUserEmail_() {
  try { return String(Session.getActiveUser().getEmail() || '').trim().toLowerCase(); }
  catch (e) { return ''; }
}
function parseEmailList_(value) {
  return Array.from(new Set(String(value || '').toLowerCase().split(/[\s,;]+/).map(function (x) { return x.trim(); }).filter(function (x) { return x && /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(x); })));
}
function roleLists_(settings) {
  return {
    admin: parseEmailList_(settings.adminEmails),
    editor: parseEmailList_(settings.editorEmails),
    viewer: parseEmailList_(settings.viewerEmails)
  };
}
/** ระบุผู้ใช้จาก Session ฝั่ง Server เท่านั้น; อีเมลว่างจะไม่ได้สิทธิ์ใด ๆ */
function getCurrentUser_() {
  var email = activeUserEmail_();
  var s = settingsMap_();
  var lists = roleLists_(s);
  var role = 'None';
  if (email && lists.admin.indexOf(email) >= 0) role = 'Admin';
  else if (email && lists.editor.indexOf(email) >= 0) role = 'Editor';
  else if (email && lists.viewer.indexOf(email) >= 0) role = 'Viewer';
  return { email: email || 'ไม่สามารถยืนยันอีเมลได้', role: role, verified: !!email, openAdmin: false };
}
function requireRole_(roles) {
  var u = getCurrentUser_();
  if (!u.verified || roles.indexOf(u.role) < 0) throw new Error('คุณไม่มีสิทธิ์ดำเนินการนี้ (บทบาทปัจจุบัน: ' + u.role + ')');
  return u;
}
function requireInitialized_() {
  if (PropertiesService.getScriptProperties().getProperty('SYSTEM_INITIALIZED') !== 'true') {
    throw new Error('ระบบยังไม่พร้อมใช้งาน กรุณาตั้ง BOOTSTRAP_ADMIN_EMAILS แล้ว Run initializeSystem จาก Apps Script Editor ก่อน');
  }
}
function respond_(fn) {
  try { var r = fn(); r = r || {}; r.ok = true; return r; }
  catch (e) { return { ok: false, error: friendlyError_(e) }; }
}
function friendlyError_(e) {
  var m = (e && e.message) ? e.message : String(e);
  if (/Authorization|permission|Access denied/i.test(m)) return 'ไม่มีสิทธิ์เข้าถึงบริการของ Google กรุณาอนุญาตสิทธิ์แล้วลองใหม่';
  if (/Service invoked too many times|quota/i.test(m)) return 'ใช้งานเกินโควตาของ Google ชั่วคราว กรุณารอสักครู่แล้วลองใหม่';
  return m;
}

/* ===================== UTILITIES ===================== */
function newId_(prefix) { return prefix + '-' + Utilities.getUuid().replace(/-/g, '').substring(0, 12).toUpperCase(); }
function nowIso_() { return new Date().toISOString(); }
function parseJson_(s, fallback) { try { return JSON.parse(s); } catch (e) { return fallback; } }
function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('ระบบกำลังบันทึกข้อมูลของผู้ใช้อื่น กรุณาลองใหม่อีกครั้ง');
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ===================== ACTIVITY LOGS ===================== */
function logActivity_(action, entityId, detail) {
  try {
    insertRecord_('ActivityLogs', { logId: newId_('LOG'), timestamp: nowIso_(), user: getCurrentUser_().email, action: action, entityId: entityId || '', detail: sanitizeInput_(detail || '', 500) });
  } catch (e) { console.warn('log failed: ' + e.message); }
}

/* ===================== SETTINGS ===================== */
function settingsMap_() {
  var map = {};
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { map[k] = DEFAULT_SETTINGS[k]; });
  try {
    readRecords_('Settings').forEach(function (r) {
      if (Object.prototype.hasOwnProperty.call(DEFAULT_SETTINGS, r.key)) map[r.key] = r.value;
    });
  } catch (e) {}
  return map;
}
function publicSettings_(settings) {
  var out = {};
  Object.keys(settings).forEach(function (k) { out[k] = settings[k]; });
  delete out.adminEmails; delete out.editorEmails; delete out.viewerEmails;
  return out;
}
function validateRoleLists_(settings) {
  var lists = roleLists_(settings);
  if (!lists.admin.length) throw new Error('ต้องมี Admin อย่างน้อย 1 บัญชี เพื่อป้องกันการล็อกผู้ดูแลออกจากระบบ');
  var all = {};
  [['Admin', lists.admin], ['Editor', lists.editor], ['Viewer', lists.viewer]].forEach(function (pair) {
    pair[1].forEach(function (email) {
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('รูปแบบอีเมลไม่ถูกต้อง: ' + email);
      if (all[email]) throw new Error('อีเมล ' + email + ' ถูกกำหนดมากกว่าหนึ่งบทบาท');
      all[email] = pair[0];
    });
  });
  return lists;
}
function getSettings() {
  return respond_(function () {
    requireInitialized_(); requireRole_(['Admin']);
    return { settings: settingsMap_() };
  });
}
function saveSettings(obj) {
  return respond_(function () {
    requireInitialized_();
    requireRole_(['Admin']);
    validateInput_(obj, { schoolName: { required: true, max: 150, label: 'ชื่อโรงเรียน' } });
    var merged = settingsMap_();
    Object.keys(DEFAULT_SETTINGS).forEach(function (k) { if (obj[k] !== undefined) merged[k] = obj[k]; });
    var lists = validateRoleLists_(merged);
    merged.adminEmails = lists.admin.join(', ');
    merged.editorEmails = lists.editor.join(', ');
    merged.viewerEmails = lists.viewer.join(', ');
    return withLock_(function () {
      var exist = readRecords_('Settings').map(function (r) { return r.key; });
      Object.keys(DEFAULT_SETTINGS).forEach(function (k) {
        if (obj[k] === undefined && ['adminEmails', 'editorEmails', 'viewerEmails'].indexOf(k) < 0) return;
        var v = sanitizeInput_(merged[k], 500);
        if (exist.indexOf(k) >= 0) updateRecord_('Settings', k, { value: v, updatedAt: nowIso_() });
        else insertRecord_('Settings', { key: k, value: v, updatedAt: nowIso_() });
      });
      logActivity_('saveSettings', '', 'อัปเดตการตั้งค่าระบบ');
      return { settings: settingsMap_() };
    });
  });
}

/* ===================== BOOTSTRAP ===================== */
function apiBootstrap() {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor', 'Viewer']);
    var settings = settingsMap_();
    return { user: u, settings: u.role === 'Admin' ? settings : publicSettings_(settings), gemini: checkGeminiConfiguration_(true) };
  });
}

/* ===================== JOURNAL MANAGEMENT ===================== */
function journalPublic_(j, withLayout) {
  var o = {}; Object.keys(j).forEach(function (k) { o[k] = j[k]; });
  if (!withLayout) delete o.layoutJson;
  return o;
}

function getJournals() {
  return respond_(function () {
    requireInitialized_();
    requireRole_(['Admin', 'Editor', 'Viewer']);
    var list = readRecords_('Journals').map(function (j) { return journalPublic_(j, false); });
    list.sort(function (a, b) { return String(b.updatedAt).localeCompare(String(a.updatedAt)); });
    return { journals: list };
  });
}

function getJournalById(id) {
  return respond_(function () {
    requireInitialized_();
    requireRole_(['Admin', 'Editor', 'Viewer']);
    var j = readRecords_('Journals').filter(function (r) { return r.journalId === id; })[0];
    if (!j) throw new Error('ไม่พบวารสารที่ต้องการ (อาจถูกลบไปแล้ว)');
    return { journal: j };
  });
}

function validateJournal_(j) {
  validateInput_(j, {
    title: { required: true, max: 200, label: 'ชื่อวารสาร' }, type: { max: 100, label: 'ประเภท' },
    status: { oneOf: STATUSES, label: 'สถานะ' }, size: { max: 40, label: 'ขนาดงาน' }
  });
  if (!j.layoutJson || typeof j.layoutJson !== 'string') throw new Error('ไม่พบข้อมูล Layout');
  if (j.layoutJson.length > MAX_LAYOUT_CHARS) throw new Error('Layout ใหญ่เกินกว่าที่ Google Sheets เก็บได้ กรุณาลดจำนวนองค์ประกอบ');
  if (!parseJson_(j.layoutJson, null)) throw new Error('รูปแบบ Layout ไม่ถูกต้อง');
}

/** สร้างใหม่ (journalId ว่าง) หรืออัปเดต (มี journalId) */
function createJournal(j) { return saveJournal(j); }
function updateJournal(j) { return saveJournal(j); }
function saveJournal(j) {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor']);
    validateJournal_(j);
    var layoutDoc = parseJson_(j.layoutJson, null);
    var referencedAssets = collectAssetIds_(layoutDoc);
    if (j.thumbFileId) referencedAssets.push(String(j.thumbFileId));
    assertRegisteredAssets_(referencedAssets);
    return withLock_(function () {
      var rec = {
        title: sanitizeInput_(j.title, 200), type: sanitizeInput_(j.type || 'ข่าวประชาสัมพันธ์', 100),
        content: sanitizeInput_(j.content, 20000), headline: sanitizeInput_(j.headline, 300),
        eventDate: sanitizeInput_(j.eventDate, 40), status: j.status || 'Draft', templateId: sanitizeInput_(j.templateId, 60),
        size: sanitizeInput_(j.size || 'fb-portrait', 40), layoutJson: j.layoutJson, updatedAt: nowIso_()
      };
      if (j.thumbFileId) rec.thumbFileId = sanitizeInput_(j.thumbFileId, 80);
      if (j.exportUrl) rec.exportUrl = sanitizeInput_(j.exportUrl, 500);
      if (j.journalId) {
        var old = readRecords_('Journals').filter(function (r) { return r.journalId === j.journalId; })[0];
        if (!old) throw new Error('ไม่พบวารสารที่จะบันทึก (อาจถูกลบไปแล้ว)');
        if (u.role !== 'Admin' && String(old.createdBy || '').toLowerCase() !== u.email.toLowerCase()) throw new Error('Editor แก้ไขได้เฉพาะวารสารที่ตนเองสร้าง');
        updateRecord_('Journals', j.journalId, rec);
        attachAssetsToJournal_(j.journalId, referencedAssets, u.email);
        logActivity_('updateJournal', j.journalId, rec.title);
        return { journalId: j.journalId, updatedAt: rec.updatedAt };
      }
      rec.journalId = newId_('JN'); rec.createdAt = rec.updatedAt; rec.createdBy = u.email;
      insertRecord_('Journals', rec);
      attachAssetsToJournal_(rec.journalId, referencedAssets, u.email);
      logActivity_('createJournal', rec.journalId, rec.title);
      return { journalId: rec.journalId, updatedAt: rec.updatedAt };
    });
  });
}

function duplicateJournal(id) {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor']);
    return withLock_(function () {
      var j = readRecords_('Journals').filter(function (r) { return r.journalId === id; })[0];
      if (!j) throw new Error('ไม่พบวารสารต้นฉบับ');
      j.journalId = newId_('JN'); j.title = ('สำเนา - ' + j.title).substring(0, 200);
      j.status = 'Draft'; j.createdAt = j.updatedAt = nowIso_(); j.createdBy = u.email; j.exportUrl = '';
      insertRecord_('Journals', j);
      logActivity_('duplicateJournal', j.journalId, 'จาก ' + id);
      return { journal: journalPublic_(j, false) };
    });
  });
}

function setJournalStatus(id, status) {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor']);
    validateInput_({ status: status }, { status: { required: true, oneOf: STATUSES, label: 'สถานะ' } });
    var j = readRecords_('Journals').filter(function (r) { return r.journalId === id; })[0];
    if (!j) throw new Error('ไม่พบวารสาร');
    if (u.role !== 'Admin' && String(j.createdBy || '').toLowerCase() !== u.email.toLowerCase()) throw new Error('Editor เปลี่ยนสถานะได้เฉพาะวารสารที่ตนเองสร้าง');
    if (!updateRecord_('Journals', id, { status: status, updatedAt: nowIso_() })) throw new Error('ไม่พบวารสาร');
    logActivity_('setStatus', id, status);
    return {};
  });
}

function deleteJournal(id) {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor']);
    return withLock_(function () {
      var j = readRecords_('Journals').filter(function (r) { return r.journalId === id; })[0];
      if (!j) throw new Error('ไม่พบวารสาร (อาจถูกลบไปแล้ว)');
      if (u.role !== 'Admin' && String(j.createdBy || '').toLowerCase() !== u.email.toLowerCase()) throw new Error('Editor ลบได้เฉพาะวารสารที่ตนเองสร้าง');
      deleteRecord_('Journals', id);
      logActivity_('deleteJournal', id, j.title);
      return {};
    });
  });
}

/** นำเข้าวารสารจากไฟล์สำรอง: สร้างรหัสใหม่ทุกฉบับ ไม่ทับของเดิม ข้ามฉบับที่ข้อมูลไม่ครบ */
function importJournals(list) {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor']);
    if (!Array.isArray(list) || !list.length) throw new Error('ไม่พบข้อมูลวารสารในไฟล์');
    if (list.length > 200) throw new Error('นำเข้าได้ไม่เกิน 200 ฉบับต่อครั้ง');
    return withLock_(function () {
      var n = 0, skipped = 0;
      list.forEach(function (j) {
        try {
          validateJournal_(j);
          var importedDoc = parseJson_(j.layoutJson, null);
          var importedAssets = collectAssetIds_(importedDoc);
          if (j.thumbFileId) importedAssets.push(String(j.thumbFileId));
          assertRegisteredAssets_(importedAssets);
          insertRecord_('Journals', {
            journalId: newId_('JN'), title: sanitizeInput_(j.title, 200), type: sanitizeInput_(j.type || 'ข่าวประชาสัมพันธ์', 100),
            content: sanitizeInput_(j.content, 20000), headline: sanitizeInput_(j.headline, 300), eventDate: sanitizeInput_(j.eventDate, 40),
            createdAt: nowIso_(), updatedAt: nowIso_(), createdBy: u.email,
            status: STATUSES.indexOf(j.status) >= 0 ? j.status : 'Draft', templateId: sanitizeInput_(j.templateId, 60),
            size: sanitizeInput_(j.size || 'fb-portrait', 40), layoutJson: j.layoutJson, thumbFileId: '', exportUrl: ''
          });
          n++;
        } catch (e) { skipped++; }
      });
      logActivity_('importJournals', '', n + ' ฉบับ');
      return { imported: n, skipped: skipped };
    });
  });
}

/* ===================== TEMPLATE MANAGEMENT ===================== */
function getTemplates() {
  return respond_(function () {
    requireInitialized_();
    requireRole_(['Admin', 'Editor', 'Viewer']);
    return { templates: readRecords_('Templates') };
  });
}
function saveTemplate(t) { return t && t.templateId ? updateTemplate(t) : createTemplate_(t); }
function createTemplate_(t) {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor']);
    validateInput_(t, { name: { required: true, max: 120, label: 'ชื่อเทมเพลต' } });
    if (!parseJson_(t.layoutJson, null)) throw new Error('Layout ไม่ถูกต้อง');
    if (t.layoutJson.length > MAX_LAYOUT_CHARS) throw new Error('เทมเพลตใหญ่เกินไป');
    var rec = { templateId: newId_('TP'), name: sanitizeInput_(t.name, 120), category: sanitizeInput_(t.category || 'กำหนดเอง', 80), size: sanitizeInput_(t.size, 40), layoutJson: t.layoutJson, primaryColor: sanitizeInput_(t.primaryColor, 20), secondaryColor: sanitizeInput_(t.secondaryColor, 20), createdBy: u.email, createdAt: nowIso_(), updatedAt: nowIso_() };
    withLock_(function () { insertRecord_('Templates', rec); });
    logActivity_('saveTemplate', rec.templateId, rec.name);
    return { template: rec };
  });
}
function updateTemplate(t) {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor']);
    validateInput_(t, { name: { required: true, max: 120, label: 'ชื่อเทมเพลต' } });
    if (!parseJson_(t.layoutJson, null) || String(t.layoutJson).length > MAX_LAYOUT_CHARS) throw new Error('Layout เทมเพลตไม่ถูกต้องหรือมีขนาดใหญ่เกินไป');
    var old = readRecords_('Templates').filter(function (r) { return r.templateId === t.templateId; })[0];
    if (!old) throw new Error('ไม่พบเทมเพลต');
    if (u.role !== 'Admin' && String(old.createdBy || '').toLowerCase() !== u.email.toLowerCase()) throw new Error('Editor แก้ไขได้เฉพาะเทมเพลตที่ตนเองสร้าง');
    var ok = withLock_(function () { return updateRecord_('Templates', t.templateId, { name: sanitizeInput_(t.name, 120), layoutJson: t.layoutJson, size: sanitizeInput_(t.size, 40), primaryColor: sanitizeInput_(t.primaryColor, 20), secondaryColor: sanitizeInput_(t.secondaryColor, 20), updatedAt: nowIso_() }); });
    if (!ok) throw new Error('ไม่พบเทมเพลต');
    logActivity_('updateTemplate', t.templateId, t.name);
    return {};
  });
}
function deleteTemplate(id) {
  return respond_(function () {
    requireInitialized_();
    requireRole_(['Admin']);
    if (!withLock_(function () { return deleteRecord_('Templates', id); })) throw new Error('ไม่พบเทมเพลต');
    logActivity_('deleteTemplate', id, '');
    return {};
  });
}

/* ===================== GOOGLE DRIVE ===================== */
function getUploadFolder_(createIfMissing, enforcePrivate) {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('UPLOAD_FOLDER_ID');
  if (id) {
    try {
      var existing = DriveApp.getFolderById(id);
      if (existing.isTrashed()) throw new Error('โฟลเดอร์อัปโหลดถูกย้ายไปถังขยะ');
      if (enforcePrivate === true) {
        try { existing.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE); }
        catch (shareError) { throw new Error('ไม่สามารถตั้งโฟลเดอร์อัปโหลดเดิมเป็น Private ได้ กรุณาตรวจสิทธิ์/Shared Drive และการตั้งค่าองค์กร: ' + shareError.message); }
      }
      return existing;
    } catch (e) {
      if (e && /ไม่สามารถตั้งโฟลเดอร์อัปโหลดเดิมเป็น Private/.test(String(e.message || e))) throw e;
      throw new Error('ไม่สามารถเข้าถึงโฟลเดอร์อัปโหลดเดิมได้ กรุณาตรวจ UPLOAD_FOLDER_ID และสิทธิ์ Drive; ระบบจะไม่สร้างโฟลเดอร์ใหม่ทับข้อมูลเดิม');
    }
  }
  if (createIfMissing !== true) throw new Error('ยังไม่ได้ตั้งค่าโฟลเดอร์ภาพ กรุณา Run initializeSystem จาก Apps Script Editor');
  var folder = DriveApp.createFolder('SmartPRJournal_Uploads');
  folder.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
  props.setProperty('UPLOAD_FOLDER_ID', folder.getId());
  return folder;
}
function sniffImageMime_(bytes) {
  if (bytes.length >= 3 && bytes[0] === 0xFF && bytes[1] === 0xD8 && bytes[2] === 0xFF) return 'image/jpeg';
  if (bytes.length >= 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4E && bytes[3] === 0x47 && bytes[4] === 0x0D && bytes[5] === 0x0A && bytes[6] === 0x1A && bytes[7] === 0x0A) return 'image/png';
  if (bytes.length >= 12 && bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 && bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50) return 'image/webp';
  return '';
}
function collectAssetIds_(doc) {
  var ids = [];
  if (!doc || typeof doc !== 'object') return ids;
  if (doc.bg && doc.bg.fileId) ids.push(String(doc.bg.fileId));
  (Array.isArray(doc.elements) ? doc.elements : []).forEach(function (el) { if (el && el.fileId) ids.push(String(el.fileId)); });
  (Array.isArray(doc.gallery) ? doc.gallery : []).forEach(function (id) { if (id) ids.push(String(id)); });
  return Array.from(new Set(ids));
}
function assertRegisteredAssets_(ids) {
  var wanted = (ids || []).filter(function (id) { return id && !String(id).startsWith('data:'); });
  if (!wanted.length) return;
  var assets = readRecords_('Assets');
  var registered = {};
  assets.forEach(function (a) { registered[String(a.fileId)] = true; });
  var missing = wanted.filter(function (id) { return !registered[String(id)]; });
  if (missing.length) throw new Error('พบไฟล์ภาพที่ไม่ได้ลงทะเบียนในระบบ กรุณาอัปโหลดภาพใหม่ก่อนบันทึก (' + missing.length + ' ไฟล์)');
}
function attachAssetsToJournal_(journalId, ids, email) {
  var wanted = {};
  (ids || []).forEach(function (id) { wanted[String(id)] = true; });
  if (!Object.keys(wanted).length) return;
  readRecords_('Assets').forEach(function (a) {
    if (wanted[String(a.fileId)] && (!a.journalId || a.journalId === journalId) && String(a.uploadedBy || '').toLowerCase() === String(email || '').toLowerCase()) {
      updateRecord_('Assets', a.assetId, { journalId: journalId });
    }
  });
}
function uploadImage(p) {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor']);
    p = p || {};
    var base64 = String(p.base64 || '').replace(/^data:[^,]*,/, '');
    if (!base64 || base64.length > Math.ceil(MAX_IMAGE_BYTES * 4 / 3) + 8 || !/^[A-Za-z0-9+/]*={0,2}$/.test(base64) || base64.length % 4 !== 0) throw new Error('ข้อมูลภาพ Base64 ไม่ถูกต้องหรือมีขนาดเกินกำหนด');
    var bytes;
    try { bytes = Utilities.base64Decode(base64); } catch (e) { throw new Error('ไม่สามารถถอดรหัสไฟล์ภาพได้'); }
    validateFileMetadata_(p.name, p.mime, bytes.length);
    var detected = sniffImageMime_(bytes);
    if (!detected || detected !== p.mime) throw new Error('ชนิดไฟล์ภาพไม่ตรงกับข้อมูลจริง กรุณาเลือกไฟล์ JPG, PNG หรือ WebP ใหม่');
    var journalId = sanitizeInput_(p.journalId || '', 60);
    if (journalId) {
      var target = readRecords_('Journals').filter(function (r) { return r.journalId === journalId; })[0];
      if (!target) throw new Error('ไม่พบวารสารที่ต้องการผูกไฟล์ภาพ');
      if (u.role !== 'Admin' && String(target.createdBy || '').toLowerCase() !== u.email.toLowerCase()) throw new Error('Editor อัปโหลดภาพได้เฉพาะวารสารที่ตนเองสร้าง');
    }
    var safeName = sanitizeInput_(String(p.name).replace(/[\\/\r\n]/g, '_'), 100) || 'image';
    var folder = getUploadFolder_(false);
    var file = folder.createFile(Utilities.newBlob(bytes, detected, safeName));
    try {
      file.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
      insertRecord_('Assets', { assetId: newId_('AS'), fileId: file.getId(), journalId: journalId, name: file.getName(), mime: detected, bytes: bytes.length, uploadedBy: u.email, uploadedAt: nowIso_(), folderId: folder.getId() });
    } catch (e) {
      try { file.setTrashed(true); } catch (ignore) {}
      throw new Error('บันทึกภาพใน Google Drive ไม่สำเร็จ: ' + (e && e.message ? e.message : e));
    }
    logActivity_('uploadImage', file.getId(), file.getName());
    return { fileId: file.getId(), mime: detected, bytes: bytes.length };
  });
}
function journalReferencesAsset_(journal, id) {
  if (String(journal.thumbFileId || '') === id) return true;
  var doc = parseJson_(journal.layoutJson, null);
  return collectAssetIds_(doc).indexOf(id) >= 0;
}
function getImageData(fileId) {
  return respond_(function () {
    requireInitialized_();
    var u = requireRole_(['Admin', 'Editor', 'Viewer']);
    var id = sanitizeInput_(fileId, 120);
    if (!id) throw new Error('ไม่พบรหัสภาพ');
    var asset = readRecords_('Assets').filter(function (a) { return String(a.fileId) === id; })[0];
    if (!asset) throw new Error('ไม่พบภาพที่ลงทะเบียนไว้ในระบบ');
    var folder = getUploadFolder_(false);
    if (String(asset.folderId) !== folder.getId()) throw new Error('ข้อมูลอ้างอิงโฟลเดอร์ของภาพไม่ถูกต้อง');
    var file = DriveApp.getFileById(id);
    if (file.isTrashed() || file.getMimeType() !== asset.mime || file.getSize() !== Number(asset.bytes) || file.getSize() > MAX_IMAGE_BYTES) throw new Error('ไฟล์ภาพไม่พร้อมใช้งานหรือข้อมูลไม่ตรงกับทะเบียน');
    var inFolder = false, it = file.getParents();
    while (it.hasNext()) if (it.next().getId() === folder.getId()) inFolder = true;
    if (!inFolder) throw new Error('ไฟล์นี้ไม่ได้อยู่ในโฟลเดอร์ส่วนตัวของระบบ');
    var settings = settingsMap_();
    var isLogo = String(settings.logoFileId || '') === id;
    var isReferenced = isLogo;
    if (!isReferenced) {
      var journals = readRecords_('Journals');
      for (var i = 0; i < journals.length; i++) if (journalReferencesAsset_(journals[i], id)) { isReferenced = true; break; }
    }
    var isUploader = String(asset.uploadedBy || '').toLowerCase() === u.email.toLowerCase();
    if (u.role !== 'Admin' && !isReferenced && !isUploader) throw new Error('คุณไม่มีสิทธิ์ดูภาพนี้ เพราะไม่ได้ผูกกับวารสารที่เข้าถึงได้');
    var b = file.getBlob();
    return { dataUrl: 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) };
  });
}
function apiAuditDriveAssets() {
  return respond_(function () {
    requireInitialized_(); requireRole_(['Admin']);
    var folder = getUploadFolder_(false), registered = readRecords_('Assets'), map = {};
    registered.forEach(function (a) { map[String(a.fileId)] = a; });
    var journals = readRecords_('Journals'), settings = settingsMap_();
    var it = folder.getFiles(), total = 0, unregistered = 0, missing = 0, trashed = 0, mismatched = 0, shared = 0, outsideFolder = 0, orphaned = 0;
    while (it.hasNext()) {
      var f = it.next(); total++;
      var asset = map[f.getId()];
      if (!asset) unregistered++;
      else if (f.getMimeType() !== asset.mime || f.getSize() !== Number(asset.bytes) || f.getSize() > MAX_IMAGE_BYTES) mismatched++;
      try { if (f.getSharingAccess() !== DriveApp.Access.PRIVATE) shared++; } catch (shareErr) { shared++; }
    }
    registered.forEach(function (a) {
      try {
        var f = DriveApp.getFileById(a.fileId);
        if (f.isTrashed()) trashed++;
        var inside = false, parents = f.getParents();
        while (parents.hasNext()) if (parents.next().getId() === folder.getId()) inside = true;
        if (!inside) outsideFolder++;
      } catch (e) { missing++; }
      var referenced = String(settings.logoFileId || '') === String(a.fileId);
      if (!referenced) {
        for (var j = 0; j < journals.length; j++) {
          if (journalReferencesAsset_(journals[j], String(a.fileId))) { referenced = true; break; }
        }
      }
      if (!referenced) orphaned++;
    });
    var folderShared = false;
    try { folderShared = folder.getSharingAccess() !== DriveApp.Access.PRIVATE; } catch (folderShareErr) { folderShared = true; }
    return { audit: {
      folderId: folder.getId(), filesInFolder: total, registeredAssets: registered.length,
      unregisteredFiles: unregistered, missingRegisteredFiles: missing, trashedRegisteredFiles: trashed,
      metadataMismatch: mismatched, externallySharedFiles: shared, folderNotPrivate: folderShared,
      registeredFilesOutsideFolder: outsideFolder, unreferencedAssets: orphaned, destructiveActions: false
    } };
  });
}

/** ปิด General access (Anyone/Domain) ของทุกไฟล์ในโฟลเดอร์อัปโหลด — เฉพาะ Admin; ไม่ลบหรือเปลี่ยนชื่อไฟล์ */
function apiSecureDriveAssets() {
  return respond_(function () {
    requireInitialized_(); requireRole_(['Admin']);
    var folder = getUploadFolder_(false, true), it = folder.getFiles();
    var secured = 0, failed = 0, details = [];
    while (it.hasNext()) {
      var f = it.next();
      try {
        f.setSharing(DriveApp.Access.PRIVATE, DriveApp.Permission.NONE);
        secured++;
      } catch (e) {
        failed++;
        if (details.length < 5) details.push(String(f.getName() || f.getId()) + ': ' + String(e.message || e));
      }
    }
    logActivity_('secureDriveAssets', '', 'secured=' + secured + ', failed=' + failed);
    return { secured: secured, failed: failed, folderPrivate: true, details: details };
  });
}

/* ===================== GEMINI AI ===================== */
function getGeminiConfig_() {
  var p = PropertiesService.getScriptProperties();
  return { key: p.getProperty('GEMINI_API_KEY') || '', model: p.getProperty('GEMINI_MODEL') || GEMINI_DEFAULT_MODEL };
}

/** ตรวจว่าตั้งค่า API Key แล้วหรือยัง (ไม่ส่ง Key กลับ) ถ้า live=true จะทดสอบเรียกจริง */
function checkGeminiConfiguration_(skipLive) {
  var c = getGeminiConfig_();
  if (!c.key) return { ok: true, configured: false, model: c.model, message: 'ยังไม่ได้ตั้งค่า GEMINI_API_KEY ใน Script Properties — ยังใช้สร้างวารสารด้วยตนเองได้ตามปกติ' };
  if (skipLive === true) return { ok: true, configured: true, model: c.model, message: 'ตั้งค่า API Key แล้ว' };
  try {
    callGeminiAPI_('ตอบคำว่า OK', { maxTokens: 20 });
    return { ok: true, configured: true, working: true, model: c.model, message: 'เชื่อมต่อ Gemini สำเร็จ' };
  } catch (e) { return { ok: true, configured: true, working: false, model: c.model, message: friendlyError_(e) }; }
}
function apiCheckGemini() { return respond_(function () { requireInitialized_(); requireRole_(['Admin']); return checkGeminiConfiguration_(false); }); }

function callGeminiAPI_(prompt, opt) {
  opt = opt || {};
  var c = getGeminiConfig_();
  if (!c.key) throw new Error('ยังไม่ได้ตั้งค่า Gemini API Key (ผู้ดูแลระบบตั้งค่าใน Script Properties ชื่อ GEMINI_API_KEY)');
  var url = 'https://generativelanguage.googleapis.com/' + GEMINI_API_VERSION + '/models/' + encodeURIComponent(c.model) + ':generateContent';
  var body = {
    systemInstruction: { parts: [{ text: 'คุณเป็นนักประชาสัมพันธ์โรงเรียนไทย เขียนภาษาไทยถูกต้อง สุภาพ ห้ามแต่งชื่อบุคคล ตำแหน่ง วันที่ ตัวเลข สถานที่ หรือข้อเท็จจริงที่ผู้ใช้ไม่ได้ให้มาเด็ดขาด หากข้อมูลไม่พอให้เขียนเท่าที่มีและระบุในรายการ "ควรตรวจสอบ" ' }] },
    contents: [{ role: 'user', parts: [{ text: String(prompt).substring(0, 20000) }] }],
    generationConfig: { maxOutputTokens: opt.maxTokens || 2048, thinkingConfig: { thinkingLevel: 'LOW' } }
  };
  if (opt.json) body.generationConfig.responseMimeType = 'application/json';
  var res;
  try {
    res = UrlFetchApp.fetch(url, { method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': c.key }, payload: JSON.stringify(body), muteHttpExceptions: true });
  } catch (e) { throw new Error('เชื่อมต่อ Gemini ไม่ได้ กรุณาตรวจสอบอินเทอร์เน็ตหรือสิทธิ์ UrlFetch'); }
  var code = res.getResponseCode(), text = res.getContentText();
  if (code === 429) throw new Error('Gemini ถูกจำกัดจำนวนคำขอชั่วคราว กรุณารอ 1 นาทีแล้วลองใหม่');
  if (code === 400 && /API key/i.test(text)) throw new Error('Gemini API Key ไม่ถูกต้อง กรุณาตรวจสอบค่าใน Script Properties');
  if (code === 401 || code === 403) throw new Error('Gemini ปฏิเสธการเข้าถึง (API Key ไม่ถูกต้องหรือไม่มีสิทธิ์)');
  if (code === 404) throw new Error('ไม่พบโมเดล "' + c.model + '" กรุณาตรวจชื่อโมเดลในเอกสาร Gemini แล้วตั้ง GEMINI_MODEL ใหม่');
  if (code >= 500) throw new Error('บริการ Gemini ขัดข้องชั่วคราว (HTTP ' + code + ')');
  if (code !== 200) throw new Error('Gemini ตอบกลับผิดปกติ (HTTP ' + code + ')');
  var data = parseJson_(text, null);
  var cand = data && data.candidates && data.candidates[0];
  if (!cand || !cand.content || !cand.content.parts) throw new Error('Gemini ไม่ส่งข้อความกลับมา (อาจถูกกรองเนื้อหา) ลองปรับข้อมูลแล้วสั่งใหม่');
  return cand.content.parts.map(function (p) { return p.text || ''; }).join('').trim();
}

function parseAiJson_(txt) {
  var t = String(txt).replace(/^```(?:json)?/i, '').replace(/```$/, '').trim();
  var o = parseJson_(t, null);
  if (!o) throw new Error('AI ตอบกลับในรูปแบบที่อ่านไม่ได้ กรุณาลองใหม่');
  return o;
}
function strList_(a, n) { return (Array.isArray(a) ? a : []).slice(0, n || 10).map(function (x) { return sanitizeInput_(x, 300); }).filter(String); }

function generatePRNews(f) {
  return respond_(function () {
    requireInitialized_(); requireRole_(['Admin', 'Editor']);
    validateInput_(f, { eventName: { required: true, max: 200, label: 'ชื่อกิจกรรม' }, details: { required: true, max: 4000, label: 'รายละเอียดกิจกรรม' }, school: { max: 200, label: 'ชื่อโรงเรียน' } });
    var lines = ['ชื่อกิจกรรม: ' + f.eventName, 'วันที่: ' + (f.date || 'ไม่ได้ระบุ'), 'สถานที่: ' + (f.place || 'ไม่ได้ระบุ'), 'โรงเรียน/หน่วยงาน: ' + (f.school || 'ไม่ได้ระบุ'), 'บุคคลสำคัญ: ' + (f.people || 'ไม่ได้ระบุ'), 'รายละเอียด: ' + f.details, 'วัตถุประสงค์: ' + (f.objective || 'ไม่ได้ระบุ'), 'ผลที่เกิดขึ้น: ' + (f.result || 'ไม่ได้ระบุ'), 'ผู้เข้าร่วม: ' + (f.audience || 'ไม่ได้ระบุ')];
    var p = 'เขียนข่าวประชาสัมพันธ์จากข้อมูลต่อไปนี้ (ห้ามเติมข้อมูลที่ "ไม่ได้ระบุ")\nรูปแบบข่าว: ' + sanitizeInput_(f.style || 'ข่าวประชาสัมพันธ์ทางการ', 80) + '\nระดับภาษา: ' + sanitizeInput_(f.tone || 'สุภาพ', 60) + '\nความยาว: ' + sanitizeInput_(f.length || 'ปานกลาง', 40) + '\nช่องทางเผยแพร่: ' + sanitizeInput_(f.channel || 'วารสาร', 60) + '\n\n' + lines.join('\n') +
      '\n\nตอบเป็น JSON เท่านั้น: {"headline":"","lead":"","body":"","caption":"","hashtags":["#..."],"needsReview":["ข้อมูลที่ผู้ใช้ควรตรวจสอบ/เพิ่มเติม"]}';
    var n = parseAiJson_(callGeminiAPI_(p, { json: true, maxTokens: 3000 }));
    var versions = Math.min(parseInt(f.versions, 10) || 1, 3);
    logActivity_('generatePRNews', '', f.eventName);
    return { news: { headline: sanitizeInput_(n.headline, 300), lead: sanitizeInput_(n.lead, 600), body: sanitizeInput_(n.body, 8000), caption: sanitizeInput_(n.caption, 2000), hashtags: strList_(n.hashtags, 12), needsReview: strList_(n.needsReview, 10) }, versions: versions };
  });
}

function aiText_(prompt, max) { return sanitizeInput_(callGeminiAPI_(prompt, { maxTokens: max || 1500 }), 8000); }
function needNews_(t) { validateInput_({ t: t }, { t: { required: true, max: 8000, label: 'เนื้อหาข่าว' } }); }

function generateHeadline(newsContent) {
  return respond_(function () { requireInitialized_(); requireRole_(['Admin', 'Editor']); needNews_(newsContent);
    var o = parseAiJson_(callGeminiAPI_('เสนอพาดหัวข่าวสั้น กระชับ 5 แบบ จากข่าวนี้ (ห้ามเพิ่มข้อเท็จจริงใหม่)\n' + newsContent + '\nตอบ JSON: {"items":["..."]}', { json: true }));
    return { items: strList_(o.items, 5) }; });
}
function generateSocialCaption(newsContent) {
  return respond_(function () { requireInitialized_(); requireRole_(['Admin', 'Editor']); needNews_(newsContent);
    return { text: aiText_('ปรับข่าวนี้เป็นโพสต์ Facebook อ่านง่าย เป็นกันเองแต่สุภาพ ไม่เพิ่มข้อเท็จจริงใหม่ ไม่ใส่อีโมจิเกิน 3 ตัว:\n' + newsContent) }; });
}
function generateHashtags(newsContent) {
  return respond_(function () { requireInitialized_(); requireRole_(['Admin', 'Editor']); needNews_(newsContent);
    var o = parseAiJson_(callGeminiAPI_('สร้างแฮชแท็กภาษาไทย/อังกฤษ 6-8 อัน จากข่าวนี้\n' + newsContent + '\nตอบ JSON: {"items":["#..."]}', { json: true }));
    return { items: strList_(o.items, 10) }; });
}
function generateLead(newsContent) {
  return respond_(function () { requireInitialized_(); requireRole_(['Admin', 'Editor']); needNews_(newsContent);
    return { text: aiText_('เขียนคำโปรย 1-2 ประโยค จากข่าวนี้ ห้ามเพิ่มข้อเท็จจริงใหม่:\n' + newsContent, 500) }; });
}
var IMPROVE_INSTRUCTIONS = {
  formal: 'ปรับภาษาให้เป็นทางการ', easy: 'ปรับให้อ่านง่ายขึ้น', shorten: 'สรุปให้กระชับ',
  spellcheck: 'ตรวจและแก้คำผิด/เว้นวรรคโดยไม่เปลี่ยนเนื้อหา', facebook: 'ปรับให้เหมาะกับโพสต์ Facebook'
};
function improvePRNews(newsContent, instruction) {
  return respond_(function () { requireInitialized_(); requireRole_(['Admin', 'Editor']); needNews_(newsContent);
    var ins = IMPROVE_INSTRUCTIONS[instruction]; if (!ins) throw new Error('คำสั่งปรับข่าวไม่ถูกต้อง');
    return { text: aiText_(ins + ' (ห้ามเพิ่มชื่อ ตัวเลข วันที่ หรือข้อเท็จจริงที่ไม่มีในต้นฉบับ) ตอบเฉพาะข้อความผลลัพธ์:\n' + newsContent) }; });
}

/** ให้ AI ออกแบบเป็น JSON ตามโครงสร้างตายตัว แล้วตรวจสอบ (whitelist) ก่อนส่งให้ Frontend — ไม่รันโค้ดจาก AI */
function generateDesignPlan(prompt) {
  return respond_(function () {
    requireInitialized_(); requireRole_(['Admin', 'Editor']);
    validateInput_({ prompt: prompt }, { prompt: { required: true, max: 1500, label: 'คำสั่งออกแบบ' } });
    var schema = '{"templateName":"","concept":"","primaryColor":"#RRGGBB","secondaryColor":"#RRGGBB","accentColor":"#RRGGBB","backgroundColor":"#RRGGBB","headlineStyle":"band|big|plain|boxed","layout":"hero|grid|split|list","photoCount":0-6,"fontAdvice":"","footerStyle":"bar|line|none","footerText":"","imagePrompt":""}';
    var o = parseAiJson_(callGeminiAPI_('ออกแบบแนวทางวารสารตามคำสั่งนี้: ' + prompt + '\nตอบ JSON ตามโครงสร้างนี้เท่านั้น: ' + schema + '\nimagePrompt คือคำสั่งสำหรับสร้างภาพประกอบด้วยเครื่องมือ AI ภาพ (เขียนเป็นภาษาอังกฤษ)', { json: true }));
    var hex = function (v, d) { return /^#[0-9a-fA-F]{6}$/.test(String(v)) ? String(v) : d; };
    var pick = function (v, a, d) { return a.indexOf(v) >= 0 ? v : d; };
    var plan = {
      templateName: sanitizeInput_(o.templateName || 'แบบ AI', 80), concept: sanitizeInput_(o.concept, 600),
      primaryColor: hex(o.primaryColor, '#0B2A5B'), secondaryColor: hex(o.secondaryColor, '#1F6FEB'), accentColor: hex(o.accentColor, '#22D3EE'), backgroundColor: hex(o.backgroundColor, '#FFFFFF'),
      headlineStyle: pick(o.headlineStyle, ['band', 'big', 'plain', 'boxed'], 'band'), layout: pick(o.layout, ['hero', 'grid', 'split', 'list'], 'hero'),
      photoCount: Math.max(0, Math.min(6, parseInt(o.photoCount, 10) || 0)), fontAdvice: sanitizeInput_(o.fontAdvice, 300),
      footerStyle: pick(o.footerStyle, ['bar', 'line', 'none'], 'bar'), footerText: sanitizeInput_(o.footerText, 200), imagePrompt: sanitizeInput_(o.imagePrompt, 800)
    };
    logActivity_('generateDesignPlan', '', prompt);
    return { plan: plan };
  });
}

/** ภาพจาก AI: ระบบนี้ไม่ได้เปิดใช้การสร้างภาพผ่าน API (ไม่อ้างว่าสร้างภาพสำเร็จ) ให้คัดลอก imagePrompt ไปใช้กับเครื่องมือสร้างภาพแทน */
