/**
 * Financeboom – หลังบ้านโปรแกรมผ่อนบ้าน (Google Apps Script)
 * - เก็บข้อมูลใน Google Sheet (แท็บ Settings / Payments / Archive)
 * - เก็บสลิปในโฟลเดอร์ Google Drive
 * - ส่งอีเมลแจ้งเตือนจาก Gmail ของเจ้าของสคริปต์
 * - เตือนทุกเช้าด้วย trigger รายวัน (dailyReminder)
 *
 * ติดตั้ง: ดู README.md ในโฟลเดอร์หลักของ repo
 */

/* ================= ตั้งค่า ================= */
const CONFIG = {
  SPREADSHEET_ID: '1nDIlX1cHVZMrMDNoTRTQJG8NLxXngq-aTEI7_AO8hsw',
  SLIP_FOLDER_ID: '18TweeX0TgFMPt3XAwZd5x8siuDTGB3JX',
  SITE_URL: 'https://ohomeework.github.io/financeboom/',
  TIMEZONE: 'Asia/Bangkok',
  REMINDER_HOUR: 8
};
// รหัสเข้าใช้งานเก็บใน Script Properties ชื่อ ACCESS_CODE (ตั้งด้วยฟังก์ชัน setAccessCode)

const SHEETS = {
  settings: { name: 'Settings', header: ['key', 'value'] },
  payments: { name: 'Payments', header: ['id', 'month', 'amount', 'kind', 'other', 'date', 'note', 'slipId', 'slipType', 'createdAt', 'emailedAt', 'emailedTo'] },
  archive:  { name: 'Archive',  header: ['id', 'resetAt', 'json'] },
  log:      { name: 'Log',      header: ['time', 'action', 'actor', 'reason', 'detail'] }
};

/* ================= Web API ================= */
function doGet() {
  return json_({ ok: true, app: 'financeboom', time: new Date().toISOString() });
}

function doPost(e) {
  let req;
  try { req = JSON.parse(e.postData.contents || '{}'); }
  catch (err) { return json_({ ok: false, error: 'bad_json' }); }
  if (!checkCode_(req.code)) return json_({ ok: false, error: 'unauthorized' });
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const out = route_(req);
    return json_(Object.assign({ ok: true }, out || {}));
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function route_(req) {
  switch (req.action) {
    case 'ping': return {};
    case 'state': return { settings: getSettings_(), payments: listPayments_(), archive: listArchive_() };
    case 'setSettings': setSettings_(req.settings || {}, req.audit || null); return {};
    case 'addPayment': return { id: addPayment_(req.rec || {}, req.id) };
    case 'updatePayment': updatePayment_(req.id, req.patch || {}); return {};
    case 'deletePayment': deletePayment_(req.id, req.audit || null); return {};
    case 'reset': reset_(req); return {};
    case 'uploadSlip': return uploadSlip_(req);
    case 'getSlip': return getSlip_(req.id);
    case 'addArchive': addArchive_(req.id, req.data); return {};
    case 'sendMail': sendMail_(req.mail || {}); return {};
    default: throw new Error('unknown_action');
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function checkCode_(code) {
  const want = PropertiesService.getScriptProperties().getProperty('ACCESS_CODE');
  if (!want) throw new Error('ยังไม่ได้ตั้ง ACCESS_CODE ให้รันฟังก์ชัน setAccessCode ก่อน');
  return typeof code === 'string' && code === want;
}

/** รันครั้งเดียวจากหน้า Apps Script เพื่อตั้งรหัสเข้าใช้งาน (แก้ตัวเลขก่อนรัน) */
function setAccessCode() {
  const code = 'เปลี่ยนเป็นรหัสของคุณ';
  if (code.indexOf('เปลี่ยน') === 0) throw new Error('แก้ค่า code ในฟังก์ชัน setAccessCode ก่อนรัน');
  PropertiesService.getScriptProperties().setProperty('ACCESS_CODE', code);
  Logger.log('ตั้งรหัสเรียบร้อย');
}

/* ================= Sheet helpers ================= */
function ss_() { return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID); }

function sheet_(key) {
  const def = SHEETS[key], ss = ss_();
  let sh = ss.getSheetByName(def.name);
  if (!sh) {
    sh = ss.insertSheet(def.name);
    sh.getRange(1, 1, 1, def.header.length).setValues([def.header]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function rows_(key) {
  const sh = sheet_(key), def = SHEETS[key];
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const vals = sh.getRange(2, 1, n, def.header.length).getValues();
  return vals.map((r, i) => { const o = { _row: i + 2 }; def.header.forEach((h, j) => o[h] = r[j]); return o; });
}

/* ---- Settings: เก็บเป็น key/value (value เป็น JSON) ---- */
function getSettings_() {
  const out = {};
  rows_('settings').forEach(r => { if (r.key) { try { out[r.key] = JSON.parse(r.value); } catch (_) { out[r.key] = r.value; } } });
  return out;
}

function setSettings_(s, audit, opts) {
  opts = opts || {};
  const old = getSettings_();
  // สัญญาที่ล็อกล่าสุด: หลังบ้านเก็บเอง (หน้าเว็บไม่ได้ส่งมา)
  if (old.lockedContract && s.lockedContract === undefined) s.lockedContract = old.lockedContract;
  if (!opts.skipAudit && s.contractLocked === true && s.contract) {
    if (s.lockedContract && contractDiff_(s.lockedContract, s.contract).length) {
      mailContractChange_(s.lockedContract, s.contract, audit, s, false);
    }
    s.lockedContract = s.contract;
  }
  writeSettings_(s);
}

function writeSettings_(s) {
  const sh = sheet_('settings');
  const keys = Object.keys(s).sort();
  sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).clearContent();
  if (!keys.length) return;
  const vals = keys.map(k => [k, JSON.stringify(s[k])]);
  sh.getRange(2, 1, vals.length, 2).setValues(vals);
}

/* ---- Payments ---- */
function payObj_(r) {
  const s = v => (v === null || v === undefined) ? '' : String(v);
  const d = v => v instanceof Date ? Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM-dd') : s(v);
  const m = v => v instanceof Date ? Utilities.formatDate(v, CONFIG.TIMEZONE, 'yyyy-MM') : s(v);
  const o = {
    id: s(r.id), month: m(r.month), amount: Number(r.amount) || 0, kind: s(r.kind) || 'installment',
    date: d(r.date), note: s(r.note), slipId: s(r.slipId) || null, slipType: s(r.slipType) || null,
    createdAt: Number(r.createdAt) || 0
  };
  if (r.other === true || String(r.other).toUpperCase() === 'TRUE') o.other = true;
  if (r.emailedAt) o.emailedAt = Number(r.emailedAt) || 0;
  if (r.emailedTo) o.emailedTo = String(r.emailedTo).split(',').map(x => x.trim()).filter(String);
  return o;
}

function listPayments_() { return rows_('payments').filter(r => r.id).map(payObj_); }

function payRow_(id, rec) {
  return SHEETS.payments.header.map(h => {
    if (h === 'id') return id;
    const v = rec[h];
    if (h === 'emailedTo') return Array.isArray(v) ? v.join(', ') : (v || '');
    if (h === 'other') return v ? true : '';
    return v === null || v === undefined ? '' : v;
  });
}

function addPayment_(rec, wantId) {
  const id = wantId || Utilities.getUuid().replace(/-/g, '').slice(0, 20);
  const sh = sheet_('payments');
  // ข้อความ เช่น 2026-11 ให้เก็บเป็นข้อความ ไม่ให้ชีตแปลงเป็นวันที่
  const row = payRow_(id, rec).map((v, i) => ['month', 'date', 'id', 'slipId'].indexOf(SHEETS.payments.header[i]) >= 0 && v ? "'" + v : v);
  sh.appendRow(row);
  return id;
}

function findPay_(id) { return rows_('payments').filter(r => String(r.id) === String(id))[0]; }

function updatePayment_(id, patch) {
  const r = findPay_(id);
  if (!r) throw new Error('not_found');
  const cur = payObj_(r);
  Object.keys(patch).forEach(k => cur[k] = patch[k]);
  const row = payRow_(id, cur).map((v, i) => ['month', 'date', 'id', 'slipId'].indexOf(SHEETS.payments.header[i]) >= 0 && v ? "'" + v : v);
  sheet_('payments').getRange(r._row, 1, 1, row.length).setValues([row]);
}

function deletePayment_(id, audit) {
  const r = findPay_(id);
  if (!r) return;
  const rec = payObj_(r);
  sheet_('payments').deleteRow(r._row);   // ไม่ลบไฟล์สลิปใน Drive
  audit = audit || {};
  log_('delete', audit, { payment: rec, after: audit.after || null });
  const s = getSettings_();
  const rows = [
    ['เดือน', thMonth_(rec.month) + (audit.installmentNo ? ' (งวดที่ ' + audit.installmentNo + ')' : '')],
    ['ประเภท', kindTh_(rec)],
    ['ยอด', '<b>' + fmt_(rec.amount) + ' บาท</b>'],
    ['วันที่โอน', rec.date ? thDate_(rec.date) : '–'],
    ['บันทึกไว้เมื่อ', rec.createdAt ? thDateTime_(new Date(rec.createdAt)) : '–']
  ];
  if (rec.note) rows.push(['หมายเหตุ', esc_(rec.note)]);
  const sections = [{ title: 'รายการที่ถูกลบ', rows }];
  if (Array.isArray(audit.after) && audit.after.length) sections.push({ title: 'หลังลบ', rows: audit.after.map(x => [esc_(x[0]), esc_(x[1])]) });
  const att = [];
  if (rec.slipId) { try { const b = DriveApp.getFileById(rec.slipId).getBlob(); att.push(b); } catch (e) {} }
  sendAudit_(s, '[แจ้งเตือน] มีการลบรายการผ่อนบ้าน · ' + thMonthShort_(rec.month) + ' · ' + fmt_(rec.amount) + ' บาท',
    'มีการลบรายการจ่าย 1 รายการ', '#fbe3e0', '#9c2f24', audit, sections,
    (rec.slipId ? 'แนบสลิปของรายการที่ถูกลบ (ไฟล์ยังอยู่ใน Google Drive) · ' : '') + 'ข้อมูลเดิมเก็บไว้ในแท็บ Log ของชีต', att);
}

/* รีเซ็ตเริ่มผ่อนใหม่: เก็บสำเนา → ล้างรายการ → บันทึกค่าใหม่ → แจ้งเตือน */
function reset_(req) {
  const snap = req.snapshot || {};
  const id = 'r' + (snap.resetAt || Date.now());
  addArchive_(id, snap);
  const sh = sheet_('payments');
  if (sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  const s = req.settings || {};
  s.lockedContract = null;
  writeSettings_(s);
  const audit = req.audit || {};
  log_('reset', audit, { archiveId: id, payments: (snap.payments || []).length, summary: req.summary || null });
  const rows = (req.summary || []).map(x => [esc_(x[0]), esc_(x[1])]);
  sendAudit_(getSettings_().emails ? getSettings_() : s, '[แจ้งเตือน] มีการรีเซ็ตเริ่มผ่อนบ้านใหม่',
    'ข้อมูลสัญญาและบันทึกการจ่ายทั้งหมดถูกล้าง เพื่อเริ่มผ่อนใหม่', '#fdf0dc', '#7a4510', audit,
    rows.length ? [{ title: 'ข้อมูลก่อนรีเซ็ต', rows }] : [],
    'รายการเดิมดูได้ที่ "ประวัติก่อนรีเซ็ต" ในหน้าเว็บ และในแท็บ Archive / Log ของชีต · สลิปทั้งหมดยังอยู่ใน Google Drive', []);
}

/* ================= Log + อีเมลแจ้งเตือนการเปลี่ยนแปลง ================= */
function log_(action, audit, detail) {
  audit = audit || {};
  sheet_('log').appendRow([new Date(), action, String(audit.actor || ''), String(audit.reason || ''), JSON.stringify(detail || {})]);
}

const CONTRACT_LABELS_ = {
  cLoan: 'ยอดกู้ (บาท)', cYears: 'ระยะเวลา (ปี)', cStart: 'งวดแรกเดือน', cRPromo: 'ดอกเบี้ยช่วงโปรฯ (%)',
  cPromoYears: 'จำนวนปีโปรฯ', cRAfter: 'ดอกเบี้ยหลังหมดโปรฯ (%)', cBankPay: 'ค่างวดช่วงโปรฯ', cBankPay2: 'ค่างวดหลังหมดโปรฯ',
  cAfterPrepay: 'เมื่อมีการโปะ', rateSteps: 'การปรับดอกเบี้ย', topups: 'กู้เพิ่ม'
};
function contractVal_(k, v) {
  if (k === 'cAfterPrepay') return v === 'pay' ? 'ลดค่างวด' : 'ผ่อนหมดเร็วขึ้น';
  if (k === 'cStart') return v ? thMonth_(v) : '–';
  if (k === 'rateSteps') {
    const a = (v || []).filter(x => x && x.after !== '' && x.rate !== '').map(x => 'หลังปีที่ ' + x.after + ' = ' + x.rate + '%');
    return a.length ? a.join(', ') : '–';
  }
  if (k === 'topups') {
    const a = (v || []).filter(x => x && x.month && x.amount).map(x => thMonthShort_(x.month) + ' ' + x.amount + ' บาท' + (x.rate ? ' ' + x.rate + '%' : '') + (x.pay ? ' ค่างวด ' + x.pay : ''));
    return a.length ? a.join(', ') : '–';
  }
  return (v === undefined || v === null || v === '') ? '–' : String(v);
}
function contractDiff_(a, b) {
  const out = [];
  Object.keys(CONTRACT_LABELS_).forEach(k => {
    const x = contractVal_(k, (a || {})[k]), y = contractVal_(k, (b || {})[k]);
    if (x !== y) out.push([CONTRACT_LABELS_[k], x, y]);
  });
  return out;
}
function mailContractChange_(before, after, audit, s, stillUnlocked) {
  const diff = contractDiff_(before, after);
  audit = audit || {};
  log_(stillUnlocked ? 'contract-unlocked' : 'contract', audit, { before, after, impact: audit.impact || null });
  const sections = [{ title: 'สิ่งที่เปลี่ยน', head: ['รายการ', 'เดิม', 'ใหม่'], rows3: diff.map(d => [esc_(d[0]), esc_(d[1]), esc_(d[2])]) }];
  if (Array.isArray(audit.impact) && audit.impact.length) sections.push({ title: 'ผลกระทบ', rows: audit.impact.map(x => [esc_(x[0]), esc_(x[1])]) });
  sendAudit_(s, stillUnlocked ? '[แจ้งเตือน] สัญญาผ่อนบ้านถูกแก้ไขและยังไม่ได้ล็อก' : '[แจ้งเตือน] มีการแก้ไขข้อมูลตามสัญญาผ่อนบ้าน',
    stillUnlocked ? 'ข้อมูลตามสัญญาถูกปลดล็อกค้างไว้ และมีการแก้ไข ' + diff.length + ' จุด' : 'ข้อมูลตามสัญญาถูกแก้ไข ' + diff.length + ' จุด',
    '#e6eef8', '#1d4f86', audit, sections, 'ข้อมูลเดิมเก็บไว้ในแท็บ Log ของชีต', []);
}
function sendAudit_(s, subject, banner, bg, fg, audit, sections, footNote, attachments) {
  const emails = ((s && s.emails) || []).filter(x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x));
  if (!emails.length) return;
  audit = audit || {};
  const td = 'padding:6px 8px;border-bottom:1px solid #eee;vertical-align:top;text-align:left';
  const table2 = rows => '<table style="border-collapse:collapse;width:100%">' + rows.map(r => '<tr><td style="' + td + ';color:#6b7478;width:40%">' + r[0] + '</td><td style="' + td + '">' + r[1] + '</td></tr>').join('') + '</table>';
  let html = '<div style="font-family:Arial,sans-serif;font-size:15px;color:#1f2a2e;max-width:560px">' +
    '<div style="padding:10px 12px;border-radius:8px;font-weight:bold;margin:4px 0 12px;background:' + bg + ';color:' + fg + '">' + esc_(banner) + '</div>' +
    table2([['เวลา', thDateTime_(new Date())], ['ทำรายการโดย', esc_(audit.actor || 'ไม่ระบุ')], ['เหตุผล', esc_(audit.reason || 'ไม่ระบุ')]]);
  let text = banner + '\nเวลา: ' + thDateTime_(new Date()) + '\nทำรายการโดย: ' + (audit.actor || 'ไม่ระบุ') + '\nเหตุผล: ' + (audit.reason || 'ไม่ระบุ');
  sections.forEach(sec => {
    html += '<p style="margin:16px 0 6px;font-weight:bold">' + esc_(sec.title) + '</p>';
    text += '\n\n' + sec.title + ':';
    if (sec.rows3) {
      html += '<table style="border-collapse:collapse;width:100%"><tr>' + sec.head.map(h => '<td style="' + td + ';color:#6b7478;font-size:13px">' + h + '</td>').join('') + '</tr>' +
        sec.rows3.map(r => '<tr><td style="' + td + '">' + r[0] + '</td><td style="' + td + ';color:#9c2f24;text-decoration:line-through">' + r[1] + '</td><td style="' + td + ';color:#17594a;font-weight:bold">' + r[2] + '</td></tr>').join('') + '</table>';
      text += sec.rows3.map(r => '\n- ' + strip_(r[0]) + ': ' + strip_(r[1]) + ' → ' + strip_(r[2])).join('');
    } else {
      html += table2(sec.rows);
      text += sec.rows.map(r => '\n- ' + strip_(r[0]) + ': ' + strip_(r[1])).join('');
    }
  });
  const foot = (footNote ? footNote + ' · ' : '') + 'ถ้าไม่ได้เป็นคนทำรายการนี้ ให้ติดต่อผู้ดูแลทันที';
  html += '<p style="font-size:12px;color:#888;margin-top:14px;line-height:1.5">' + esc_(foot) + '<br>ดูข้อมูลล่าสุด: ' + CONFIG.SITE_URL + '</p></div>';
  text += '\n\n' + foot + '\nดูข้อมูลล่าสุด: ' + CONFIG.SITE_URL;
  const opts = { htmlBody: html, name: 'โปรแกรมผ่อนบ้าน' };
  if (attachments && attachments.length) opts.attachments = attachments;
  MailApp.sendEmail(emails.join(','), subject, text, opts);
}

/* ---- ตัวช่วยจัดรูปแบบ ---- */
const TH_M_ = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
const TH_MS_ = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
function thMonth_(ym) { const p = String(ym || '').split('-').map(Number); return p.length < 2 || !p[1] ? String(ym || '–') : TH_M_[p[1] - 1] + ' ' + (p[0] + 543); }
function thMonthShort_(ym) { const p = String(ym || '').split('-').map(Number); return p.length < 2 || !p[1] ? String(ym || '–') : TH_MS_[p[1] - 1] + ' ' + String(p[0] + 543).slice(-2); }
function thDate_(d) { const p = String(d).split('-').map(Number); return p.length < 3 ? String(d) : p[2] + ' ' + TH_MS_[p[1] - 1] + ' ' + String(p[0] + 543).slice(-2); }
function thDateTime_(dt) { const d = Utilities.formatDate(dt, CONFIG.TIMEZONE, 'yyyy-MM-dd'), t = Utilities.formatDate(dt, CONFIG.TIMEZONE, 'HH:mm'); return thDate_(d) + ' ' + t + ' น.'; }
function fmt_(n) { return Math.round(Number(n) || 0).toLocaleString('th-TH'); }
function esc_(v) { return String(v === undefined || v === null ? '' : v).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function strip_(v) { return String(v).replace(/<[^>]*>/g, '').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'"); }
function kindTh_(r) { return r.kind === 'prepay' ? 'โปะ' : r.kind === 'fee' ? (r.other ? 'ค่าปรับอื่น' : 'ดอกเบี้ยผิดนัด') : 'ค่างวด'; }

/* ---- Archive (ประวัติก่อนรีเซ็ต) ---- */
function listArchive_() {
  return rows_('archive').map(r => { try { return JSON.parse(r.json); } catch (_) { return null; } }).filter(Boolean);
}

function addArchive_(id, data) {
  sheet_('archive').appendRow(["'" + (id || ('r' + Date.now())), Number(data && data.resetAt) || Date.now(), JSON.stringify(data || {})]);
}

/* ================= สลิปใน Drive ================= */
function uploadSlip_(req) {
  const folder = DriveApp.getFolderById(CONFIG.SLIP_FOLDER_ID);
  const bytes = Utilities.base64Decode(req.base64 || '');
  if (bytes.length > 20 * 1024 * 1024) throw new Error('ไฟล์ใหญ่เกิน 20 MB');
  const mime = req.mimeType || 'application/octet-stream';
  const ts = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyyMMdd-HHmmss');
  const ext = mime === 'application/pdf' ? '.pdf' : mime === 'image/png' ? '.png' : '.jpg';
  const name = 'slip-' + (req.month || '') + '-' + ts + ext;
  const file = folder.createFile(Utilities.newBlob(bytes, mime, name));
  return { id: file.getId(), mimeType: mime, name };
}

function getSlip_(id) {
  const file = DriveApp.getFileById(id);
  const blob = file.getBlob();
  return { mimeType: blob.getContentType(), base64: Utilities.base64Encode(blob.getBytes()), url: file.getUrl(), name: file.getName() };
}

/* ================= อีเมล ================= */
function sendMail_(m) {
  const to = (m.to || []).filter(x => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x));
  if (!to.length) throw new Error('no_recipients');
  const opts = { htmlBody: m.htmlBody || '', name: 'โปรแกรมผ่อนบ้าน' };
  const inline = {}, att = [];
  (m.attachments || []).forEach((a, i) => {
    let blob;
    if (a.slipId) blob = DriveApp.getFileById(a.slipId).getBlob();
    else blob = Utilities.newBlob(Utilities.base64Decode(a.content || ''), a.mimeType || 'application/octet-stream');
    blob.setName(a.filename || ('file' + i));
    if (a.inline) inline['att' + i] = blob;
    att.push(blob);
  });
  if (Object.keys(inline).length) opts.inlineImages = inline;
  if (att.length) opts.attachments = att;
  MailApp.sendEmail(to.join(','), m.subject || 'แจ้งเตือนผ่อนบ้าน', m.body || '', opts);
}

/* ================= เตือนรายวัน ================= */
/** รันครั้งเดียวเพื่อสร้าง trigger เตือนทุกเช้า */
function installDailyTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyReminder').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyReminder').timeBased().atHour(CONFIG.REMINDER_HOUR).everyDays(1).inTimezone(CONFIG.TIMEZONE).create();
  Logger.log('ตั้งเตือนทุกวันเวลา ' + CONFIG.REMINDER_HOUR + ':00 แล้ว');
}

function dailyReminder() {
  const s = getSettings_();
  try {
    const props = PropertiesService.getScriptProperties();
    if (s.contractLocked === false && s.lockedContract && s.contract && contractDiff_(s.lockedContract, s.contract).length) {
      const key = JSON.stringify(s.contract);
      if (props.getProperty('UNLOCK_NOTICE') !== key) {   // แจ้งครั้งเดียวต่อการแก้ไขชุดเดียวกัน
        mailContractChange_(s.lockedContract, s.contract, { actor: 'ไม่ระบุ (ยังไม่ได้กดบันทึกและล็อก)', reason: '–' }, s, true);
        props.setProperty('UNLOCK_NOTICE', key);
      }
    }
  } catch (e) {}
  const emails = (s.emails || []).filter(String);
  if (!emails.length || !s.startMonth || !Array.isArray(s.plan) || !s.plan.length) return;
  const tz = CONFIG.TIMEZONE;
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const dueDay = Number(s.dueDay) || 5, ov = s.dueOverrides || {}, before = Number(s.remindBefore);
  const remindBefore = isNaN(before) ? 5 : before, add = isNaN(Number(s.penaltyAdd)) ? 3 : Number(s.penaltyAdd);
  const pays = listPayments_();

  const addM = (ym, k) => { const p = ym.split('-').map(Number); const d = new Date(p[0], p[1] - 1 + k, 1); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2); };
  const idx = ym => { const a = s.startMonth.split('-').map(Number), b = ym.split('-').map(Number); return (b[0] - a[0]) * 12 + (b[1] - a[1]) + 1; };
  const dueOf = ym => { const p = ym.split('-').map(Number), last = new Date(p[0], p[1], 0).getDate(); return ym + '-' + ('0' + Math.min(ov[ym] || dueDay, last)).slice(-2); };
  const days = (a, b) => Math.round((new Date(b + 'T00:00:00') - new Date(a + 'T00:00:00')) / 864e5);
  const paidOf = ym => pays.filter(p => p.month === ym && (!p.kind || p.kind === 'installment')).reduce((a, p) => a + p.amount, 0);
  const isPaid = ym => paidOf(ym) >= (s.plan[idx(ym) - 1] || 0) - 1;
  const fmt = n => Math.round(n).toLocaleString('th-TH');
  const thM = ym => { const p = ym.split('-').map(Number); return ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'][p[1] - 1] + ' ' + (p[0] + 543); };
  const thD = d => { const p = d.split('-').map(Number); return p[2] + ' ' + ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'][p[1] - 1] + ' ' + String(p[0] + 543).slice(-2); };
  const footer = 'บันทึกการจ่ายและแนบสลิปได้ที่ ' + CONFIG.SITE_URL + ' (เมื่อบันทึกครบแล้วจะหยุดเตือน)';
  const send = (subject, rows, extra) => {
    const html = '<div style="font-family:Arial,sans-serif;font-size:15px;color:#1f2a2e">' + (extra.pre || '') +
      '<table style="border-collapse:collapse">' + rows.map(r => '<tr>' + r.map((c, i) => '<td style="padding:5px 10px;border:1px solid #ddd;' + (i ? 'text-align:right' : '') + '">' + c + '</td>').join('') + '</tr>').join('') + '</table>' +
      (extra.post || '') + '<p style="font-size:12px;color:#666">' + footer + '</p></div>';
    const text = rows.map(r => r.join(' | ')).join('\n') + '\n' + (extra.postText || '') + '\n\n' + footer;
    MailApp.sendEmail(emails.join(','), subject, text, { htmlBody: html, name: 'โปรแกรมผ่อนบ้าน' });
  };

  // 1) เตือนล่วงหน้า
  let ym = today.slice(0, 7);
  if (dueOf(ym) < today) ym = addM(ym, 1);
  const n = dueOf(ym);
  if (idx(ym) >= 1 && idx(ym) <= s.plan.length && days(today, n) === remindBefore && !isPaid(ym)) {
    send('อีก ' + remindBefore + ' วันครบกำหนดผ่อนบ้าน ' + thM(ym),
      [['งวดที่', String(idx(ym))], ['ครบกำหนด', thD(n)], ['ค่างวด', fmt(s.plan[idx(ym) - 1]) + ' บาท']], {});
  }

  // 2) ครบกำหนด / เลยกำหนด
  const unpaid = [];
  for (let m = s.startMonth, g = 0; g < 600 && idx(m) <= s.plan.length && dueOf(m) <= today; m = addM(m, 1), g++) {
    if (!isPaid(m)) unpaid.push(m);
  }
  if (unpaid.length) {
    let totalOut = 0, totalPen = 0, perDay = 0;
    const rows = [['เดือน', 'งวด', 'ครบกำหนด', 'ค่างวด', 'จ่ายแล้ว', 'เลยกำหนด', 'ดอกเบี้ยผิดนัด*']];
    unpaid.forEach(m => {
      const i = idx(m), plan = s.plan[i - 1], paid = paidOf(m), d = days(dueOf(m), today);
      let pen = 0, pd = 0;
      if (Array.isArray(s.planPrincipal) && Array.isArray(s.planInterest) && Array.isArray(s.planRate)) {
        const op = Math.max((s.planPrincipal[i - 1] || 0) - Math.max(paid - (s.planInterest[i - 1] || 0), 0), 0);
        pd = op * ((s.planRate[i - 1] || 0) + add) / 100 / 365; pen = pd * d;
      }
      totalOut += Math.max(plan - paid, 0); totalPen += pen; perDay += pen ? pd : 0;
      rows.push([thM(m), String(i), thD(dueOf(m)), fmt(plan), fmt(paid), d + ' วัน', fmt(pen)]);
    });
    const subj = unpaid.length === 1 && dueOf(unpaid[0]) === today
      ? 'วันนี้ครบกำหนดผ่อนบ้าน ' + thM(unpaid[0])
      : 'ยังไม่ได้ผ่อนบ้าน ' + unpaid.map(thM).join(', ') + ' (เลยกำหนด ' + days(dueOf(unpaid[0]), today) + ' วัน)';
    const post = '<p>ค่างวดค้างรวม <b>' + fmt(totalOut) + ' บาท</b>' + (totalPen >= 1 ? '<br>ดอกเบี้ยผิดนัดรวมประมาณ <b>' + fmt(totalPen) + ' บาท</b> เพิ่มขึ้นวันละประมาณ ' + perDay.toFixed(2) + ' บาท' : '') +
      '</p><p style="font-size:12px;color:#a33">* ประมาณการ ตัวเลขจริงดูจากธนาคาร</p>';
    send(subj, rows, { pre: '<p>มีงวดผ่อนบ้านที่ยังไม่ได้ชำระครบ</p>', post, postText: 'ค่างวดค้างรวม ' + fmt(totalOut) + ' บาท' + (totalPen >= 1 ? ' · ดอกเบี้ยผิดนัดประมาณ ' + fmt(totalPen) + ' บาท (ประมาณการ)' : '') });
  }
}

/** ทดสอบว่าตั้งค่าถูก: เปิดชีต โฟลเดอร์ และส่งอีเมลทดสอบถึงตัวเอง */
function testSetup() {
  sheet_('settings'); sheet_('payments'); sheet_('archive');
  const folder = DriveApp.getFolderById(CONFIG.SLIP_FOLDER_ID);
  Logger.log('ชีต: ' + ss_().getName() + ' · โฟลเดอร์สลิป: ' + folder.getName());
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'ทดสอบโปรแกรมผ่อนบ้าน', 'ตั้งค่าหลังบ้านเรียบร้อย');
  Logger.log('ส่งอีเมลทดสอบแล้ว');
}
