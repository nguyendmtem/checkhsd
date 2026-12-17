/** 
 * SYSTEM: QUẢN LÝ HẠN SỬ DỤNG SẢN PHẨM & NGUYÊN LIỆU (HSD)
 * Backend Google Apps Script - Hỗ trợ HSD theo Ngày & Giờ (Bao bì đã khui) + Báo cáo DM
 */

const CFG = {
  SS_ID: '1Tpdl3uyYaqriIsBpRonwVsfNXf2y1gkatf9VrGAU8XM', // Để trống nếu Script gắn trực tiếp vào file Google Sheet
  ADMIN_USER: 'admin',
  ADMIN_PASS: '123456',
  DM_EMAIL: '',         // Có thể điền sẵn email DM tại đây hoặc nhập trực tiếp trên tab Liên hệ của Admin
  WARN_DAYS: 3,         // Cảnh báo trước 3 ngày với hàng nguyên kiện
  WARN_OPENED_DAYS: 2,  // Cảnh báo trước 2 ngày (hoặc <24h) với bao bì đã khui
  SH_STORE: 'STORES',
  SH_HSD: 'HSD',
  SH_MASTER: 'MASTER_DATA'
};

const SEND_HOURS = [8, 21];
let _SS_CACHE = null;

/* ---------- TIẾP NHẬN YÊU CẦU TỪ WEB OUTSIDE (doPost) ---------- */
function doPost(e) {
  try {
    const action = e.parameter.action;
    const payload = JSON.parse(e.parameter.payload || '[]');
    
    let result;
    if (action === 'login') result = login(payload[0], payload[1]);
    else if (action === 'getStore') result = getStore(payload[0], payload[1]);
    else if (action === 'addItem') result = addItem(payload[0], payload[1], payload[2]);
    else if (action === 'openPackage') result = openPackage(payload[0], payload[1], payload[2], payload[3], payload[4], payload[5]);
    else if (action === 'updateItemQty') result = updateItemQty(payload[0], payload[1], payload[2]);
    else if (action === 'removeItem') result = removeItem(payload[0], payload[1]);
    else if (action === 'batchRemove') result = batchRemove(payload[0], payload[1], payload[2]);
    else if (action === 'sendMail') result = sendMail(payload[0], payload[1]);
    else if (action === 'sendAll') result = sendAll(payload[0]);
    else if (action === 'sendDmMail') result = sendDmMail(payload[0]);
    else if (action === 'updateDmEmail') result = updateDmEmail(payload[0], payload[1]);
    else if (action === 'getAdmin') result = getAdmin(payload[0]);
    else if (action === 'updateEmail') result = updateEmail(payload[0], payload[1], payload[2]);
    else if (action === 'addMasterProduct') result = addMasterProduct(payload[0], payload[1]);
    else if (action === 'removeMasterProduct') result = removeMasterProduct(payload[0], payload[1]);
    else throw new Error('Hành động không hợp lệ: ' + action);

    return ContentService.createTextOutput(JSON.stringify({ success: true, data: result }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Highlands Coffee · Quản lý HSD')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- HELPER FUNCTIONS (HỖ TRỢ NGÀY + GIỜ:PHÚT) ---------- */
function ss_() {
  if (!_SS_CACHE) {
    _SS_CACHE = CFG.SS_ID ? SpreadsheetApp.openById(CFG.SS_ID) : SpreadsheetApp.getActive();
  }
  return _SS_CACHE;
}
function tz_() { return 'Asia/Ho_Chi_Minh'; }
function pad_(v) { return ('00000' + String(v).trim()).slice(-5); }

function getDmEmail_() {
  const saved = PropertiesService.getScriptProperties().getProperty('DM_EMAIL');
  return String(saved !== null ? saved : (CFG.DM_EMAIL || '')).trim();
}

function getLastDmMail_() {
  return String(PropertiesService.getScriptProperties().getProperty('LAST_DM_MAIL') || '').trim();
}

// Kiểm tra đối tượng Date có mang thông tin Giờ:Phút cụ thể hay không (quy ước seconds === 1 là có giờ)
function hasExplicitTime_(v) {
  if (!(v instanceof Date) || isNaN(v.getTime())) return false;
  return v.getHours() !== 0 || v.getMinutes() !== 0 || v.getSeconds() === 1;
}

// Format Date hoặc chuỗi sang 'dd/MM/yyyy' hoặc 'dd/MM/yyyy HH:mm'
function fmtDT_(v, forceTime) {
  if (!v) return '';
  if (v instanceof Date) {
    if (isNaN(v.getTime())) return '';
    const withTime = forceTime || hasExplicitTime_(v);
    return Utilities.formatDate(v, tz_(), withTime ? 'dd/MM/yyyy HH:mm' : 'dd/MM/yyyy');
  }
  const s = String(v).trim();
  const parts = s.split(/[\sT]+/);
  const dPart = parts[0];
  const tPart = parts[1] ? parts[1].slice(0, 5) : '';
  let dFormatted = dPart;
  if (dPart.includes('-')) {
    const p = dPart.split('-');
    if (p.length === 3) dFormatted = `${p[2].padStart(2, '0')}/${p[1].padStart(2, '0')}/${p[0]}`;
  }
  return tPart ? `${dFormatted} ${tPart}` : dFormatted;
}

// Parse chuỗi 'dd/MM/yyyy [HH:mm]' hoặc 'yyyy-MM-dd [HH:mm]' thành Date object
function parseDT_(s, defaultEndOfDay) {
  if (!s) return new Date();
  if (s instanceof Date) {
    if (!hasExplicitTime_(s) && defaultEndOfDay) {
      return new Date(s.getFullYear(), s.getMonth(), s.getDate(), 23, 59, 59);
    }
    return s;
  }
  const str = String(s).trim();
  const parts = str.split(/[\sT]+/);
  const dPart = parts[0];
  const tPart = parts[1] || '';

  let y, m, d;
  if (dPart.includes('/')) {
    const p = dPart.split('/');
    d = +p[0]; m = +p[1]; y = +p[2];
  } else if (dPart.includes('-')) {
    const p = dPart.split('-');
    y = +p[0]; m = +p[1]; d = +p[2];
  } else {
    const dt = new Date(str);
    return isNaN(dt.getTime()) ? new Date() : dt;
  }

  if (tPart && tPart.includes(':')) {
    const tp = tPart.split(':');
    const hh = Math.min(23, Math.max(0, +tp[0] || 0));
    const mm = Math.min(59, Math.max(0, +tp[1] || 0));
    return new Date(y, m - 1, d, hh, mm, 1);
  }

  if (defaultEndOfDay) {
    return new Date(y, m - 1, d, 23, 59, 59);
  }
  return new Date(y, m - 1, d, 0, 0, 0);
}

function validateDateInput_(value, label) {
  const str = String(value || '').trim();
  const m = str.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}):(\d{2}))?$/);
  if (!m) throw new Error((label || 'Ngày') + ' không đúng định dạng');
  const d = Number(m[1]), mo = Number(m[2]), y = Number(m[3]);
  const hh = m[4] === undefined ? 0 : Number(m[4]);
  const mm = m[5] === undefined ? 0 : Number(m[5]);
  const dt = new Date(y, mo - 1, d, hh, mm, m[4] === undefined ? 0 : 1);
  if (dt.getFullYear() !== y || dt.getMonth() !== mo - 1 || dt.getDate() !== d || hh > 23 || mm > 59) {
    throw new Error((label || 'Ngày') + ' không hợp lệ');
  }
  return dt;
}

function todayDateOnly_() {
  const s = Utilities.formatDate(new Date(), tz_(), 'dd/MM/yyyy');
  return parseDT_(s, false);
}

function auth_(t, code) {
  const raw = CacheService.getScriptCache().get(t);
  if (!raw) throw new Error('Phiên đăng nhập hết hạn, vui lòng đăng nhập lại');
  const s = JSON.parse(raw);
  if (code !== undefined && s.role !== 'admin' && s.code !== pad_(code)) throw new Error('Không có quyền truy cập');
  return s;
}

function stores_(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get('cache_stores_v3');
    if (cached) return JSON.parse(cached);
  }
  const s = ss_().getSheetByName(CFG.SH_STORE);
  if (!s || s.getLastRow() < 2) return [];
  const res = s.getRange(2, 1, s.getLastRow() - 1, 4).getValues()
    .map((r, i) => ({
      row: i + 2,
      name: String(r[0] || '').trim(),
      code: pad_(r[1]),
      email: String(r[2] || '').trim(),
      lastMail: r[3] ? Utilities.formatDate(new Date(r[3]), tz_(), 'dd/MM/yyyy HH:mm') : ''
    }))
    .filter(x => x.name);
  try { cache.put('cache_stores_v3', JSON.stringify(res), 300); } catch (e) {}
  return res;
}

function ensureHsdHeaders_(h) {
  if (h.getLastColumn() < 8) {
    h.getRange(1, 6, 1, 3).setValues([['Loại', 'Thời điểm khui', 'Ghi chú HSD phụ']]);
  }
}

function items_(code) {
  const h = ss_().getSheetByName(CFG.SH_HSD);
  if (!h || h.getLastRow() < 2) return [];
  const lastCol = Math.min(9, Math.max(5, h.getLastColumn()));
  const now = new Date();
  const nowMs = now.getTime();
  const todayDayMs = todayDateOnly_().getTime();
  const targetCode = code ? pad_(code) : '';

  return h.getRange(2, 1, h.getLastRow() - 1, lastCol).getValues()
    .map((r, i) => {
      const rCode = pad_(r[0]);
      if (targetCode && rCode !== targetCode) return null;
      const name = String(r[1] || '').trim();
      if (!name || !r[2]) return null;

      const type = String(r[5] || '').trim() === 'opened' ? 'opened' : 'sealed';
      const hasTime = (r[2] instanceof Date) ? hasExplicitTime_(r[2]) : String(r[2]).includes(':');
      const expStr = fmtDT_(r[2], hasTime);
      if (!expStr) return null;

      const openedDate = type === 'opened' ? fmtDT_(r[6], false) : '';
      const shelfNote = type === 'opened' ? String(r[7] || '') : '';

      const expTarget = parseDT_(r[2], !hasTime);
      const minsLeft = Math.round((expTarget.getTime() - nowMs) / 60000);

      const expDayOnly = parseDT_(expStr.split(' ')[0], false);
      let days = Math.round((expDayOnly.getTime() - todayDayMs) / 864e5);
      if (hasTime && minsLeft < 0 && days >= 0) days = -1;

      return {
        row: i + 2,
        pushId: String(r[8] || ''),
        code: rCode,
        name: name,
        exp: expStr,
        hasTime: hasTime,
        qty: Number(r[3]) || 1,
        rec: fmtDT_(r[4], false),
        type: type,
        openedDate: openedDate,
        shelfNote: shelfNote,
        days: days,
        minsLeft: minsLeft
      };
    })
    .filter(Boolean)
    .sort((a, b) => a.minsLeft - b.minsLeft);
}

function masterData_(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get('cache_master_v3');
    if (cached) return JSON.parse(cached);
  }
  const m = ss_().getSheetByName(CFG.SH_MASTER);
  if (!m || m.getLastRow() < 2) return [];
  const res = [...new Set(m.getRange(2, 1, m.getLastRow() - 1, 1).getValues().flat().map(x => String(x || '').trim()).filter(Boolean))].sort();
  try { cache.put('cache_master_v3', JSON.stringify(res), 600); } catch (e) {}
  return res;
}

/* ---------- AUTH & STORE LOAD ---------- */
function login(u, p) {
  u = String(u || '').trim(); p = String(p || '').trim();
  let sess = null;
  if (u === CFG.ADMIN_USER && p === CFG.ADMIN_PASS) sess = { role: 'admin', code: '', name: 'Admin DM' };
  else {
    const st = stores_().find(x => x.code === pad_(u));
    if (st && u === p) sess = { role: 'store', code: st.code, name: st.name };
  }
  if (!sess) throw new Error('Sai tài khoản hoặc mật khẩu');
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put(token, JSON.stringify(sess), 21600);
  return Object.assign({ token: token }, sess);
}

function getStore(t, code) {
  auth_(t, code);
  const st = stores_().find(x => x.code === pad_(code));
  return {
    store: st,
    warn: CFG.WARN_DAYS,
    warnOpened: CFG.WARN_OPENED_DAYS,
    items: items_(code),
    masterProducts: masterData_()
  };
}

/* ---------- THÊM, KHUI BAO BÌ & CẬP NHẬT SỐ LƯỢNG ---------- */
function addItem(t, code, it) {
  auth_(t, code);
  if (!it || !String(it.name || '').trim() || !it.exp) throw new Error('Vui lòng nhập đầy đủ tên SP và ngày hết hạn');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const h = ss_().getSheetByName(CFG.SH_HSD);
    ensureHsdHeaders_(h);

    const addQty = Number(it.qty);
    if (!Number.isFinite(addQty) || addQty <= 0 || addQty > 100000) throw new Error('Số lượng phải lớn hơn 0 và không vượt quá 100.000');
    const hasTime = String(it.exp).includes(':');
    const expDateObj = validateDateInput_(it.exp, 'Ngày hết hạn');
    const formattedExp = fmtDT_(expDateObj, hasTime);

    const itemType = it.type === 'opened' ? 'opened' : 'sealed';
    const openedDateObj = itemType === 'opened' ? (it.openedDate ? validateDateInput_(it.openedDate, 'Ngày khui') : new Date()) : ''; 
    const shelfNote = itemType === 'opened' ? String(it.shelfNote || '') : '';
    const today = todayDateOnly_();

    if (h && h.getLastRow() >= 2) {
      const lastCol = Math.min(8, Math.max(5, h.getLastColumn()));
      const data = h.getRange(2, 1, h.getLastRow() - 1, lastCol).getValues();
      for (let i = 0; i < data.length; i++) {
        const rCode = pad_(data[i][0]);
        const rName = String(data[i][1]).trim();
        const rHasTime = (data[i][2] instanceof Date) ? hasExplicitTime_(data[i][2]) : String(data[i][2]).includes(':');
        const rExp = fmtDT_(data[i][2], rHasTime);
        const rType = String(data[i][5] || '').trim() === 'opened' ? 'opened' : 'sealed';

        if (rCode === pad_(code) && rType === itemType && rName.toLowerCase() === it.name.trim().toLowerCase() && rExp === formattedExp) {
          const currentQty = Number(data[i][3]) || 0;
          const newQty = currentQty + addQty;
          h.getRange(i + 2, 4, 1, 5).setValues([[newQty, today, itemType, openedDateObj, shelfNote]]);
          return { updated: true, msg: 'Đã cộng dồn số lượng thành ' + newQty, items: items_(code) };
        }
      }
    }

    h.appendRow([pad_(code), it.name.trim(), expDateObj, addQty, today, itemType, openedDateObj, shelfNote]);
    return { updated: false, msg: 'Đã ghi nhận sản phẩm mới', items: items_(code) };
  } finally {
    lock.releaseLock();
  }
}

function openPackage(t, code, row, customExpStr, openQty, openedAtStr) {
  auth_(t, code);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const h = ss_().getSheetByName(CFG.SH_HSD);
    if (!h || row < 2 || row > h.getLastRow()) throw new Error('Sản phẩm không tồn tại');
    ensureHsdHeaders_(h);

    const r = h.getRange(row, 1, 1, 8).getValues()[0];
    if (pad_(r[0]) !== pad_(code)) throw new Error('Không có quyền thao tác dòng này');
    const curType = String(r[5] || '').trim() === 'opened' ? 'opened' : 'sealed';
    if (curType !== 'sealed') throw new Error('Sản phẩm này đã được khui trước đó');

    const name = String(r[1]).trim();
    const curQty = Number(r[3]) || 1;
    const requestedOpenQty = Number(openQty);
    if (!Number.isInteger(requestedOpenQty) || requestedOpenQty < 1) throw new Error('Số lượng khui phải là số nguyên lớn hơn 0');
    const qtyToOpen = Math.min(curQty, requestedOpenQty);

    if (!customExpStr) throw new Error('Vui lòng chọn ngày giờ HSD phụ');
    const hasTime = String(customExpStr).includes(':');
    const expDateObj = validateDateInput_(customExpStr, 'HSD phụ');
    const formattedExp = fmtDT_(expDateObj, hasTime);
    const openedDateObj = openedAtStr ? validateDateInput_(openedAtStr, 'Thời điểm khui') : new Date();
    const today = todayDateOnly_();

    if (curQty - qtyToOpen <= 0) {
      h.deleteRow(row);
    } else {
      h.getRange(row, 4).setValue(curQty - qtyToOpen);
    }

    let merged = false;
    if (h.getLastRow() >= 2) {
      const data = h.getRange(2, 1, h.getLastRow() - 1, 8).getValues();
      for (let i = 0; i < data.length; i++) {
        const rCode = pad_(data[i][0]);
        const rName = String(data[i][1]).trim();
        const rHasTime = (data[i][2] instanceof Date) ? hasExplicitTime_(data[i][2]) : String(data[i][2]).includes(':');
        const rExp = fmtDT_(data[i][2], rHasTime);
        const rType = String(data[i][5] || '').trim() === 'opened' ? 'opened' : 'sealed';
        if (rCode === pad_(code) && rType === 'opened' && rName.toLowerCase() === name.toLowerCase() && rExp === formattedExp) {
          const newQty = (Number(data[i][3]) || 0) + qtyToOpen;
          h.getRange(i + 2, 4, 1, 5).setValues([[newQty, today, 'opened', openedDateObj, '']]);
          merged = true;
          break;
        }
      }
    }

    if (!merged) {
      h.appendRow([pad_(code), name, expDateObj, qtyToOpen, today, 'opened', openedDateObj, '']);
    }

    return {
      msg: `Đã khui ${qtyToOpen} "${name}" (HSD phụ: ${formattedExp})`,
      items: items_(code)
    };
  } finally {
    lock.releaseLock();
  }
}

function updateItemQty(t, row, newQty) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const h = ss_().getSheetByName(CFG.SH_HSD);
    if (!h || row < 2 || row > h.getLastRow()) throw new Error('Sản phẩm không tồn tại');
    
    const code = pad_(h.getRange(row, 1).getValue());
    auth_(t, code);

    const qty = Number(newQty);
    if (!Number.isFinite(qty)) throw new Error('Số lượng không hợp lệ');
    if (qty <= 0) {
      h.deleteRow(row);
      return { deleted: true, msg: 'Đã xóa sản phẩm khỏi danh sách', items: items_(code) };
    } else {
      if (qty > 100000) throw new Error('Số lượng không được vượt quá 100.000');
      h.getRange(row, 4).setValue(qty);
      return { deleted: false, msg: 'Đã cập nhật số lượng thành ' + qty, items: items_(code) };
    }
  } finally {
    lock.releaseLock();
  }
}

function removeItem(t, row) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const h = ss_().getSheetByName(CFG.SH_HSD);
    if (!h || row < 2 || row > h.getLastRow()) throw new Error('Sản phẩm không tồn tại');
    const code = pad_(h.getRange(row, 1).getValue());
    auth_(t, code);
    h.deleteRow(row);
    return { items: items_(code) };
  } finally {
    lock.releaseLock();
  }
}

function batchRemove(t, code, rows) {
  const sess = auth_(t, code);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const h = ss_().getSheetByName(CFG.SH_HSD);
    if (!h || h.getLastRow() < 2) return { count: 0, items: [] };
    const sortedRows = [...new Set((rows || []).map(Number))].filter(r => r >= 2 && r <= h.getLastRow()).sort((a, b) => b - a);
    let count = 0;
    sortedRows.forEach(r => {
      const rCode = pad_(h.getRange(r, 1).getValue());
      if (sess.role === 'admin' || rCode === pad_(code)) {
        h.deleteRow(r);
        count++;
      }
    });
    return { count: count, items: items_(code) };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- ADMIN FUNCTIONS ---------- */
function getAdmin(t) {
  if (auth_(t).role !== 'admin') throw new Error('Chỉ dành cho admin');
  const all = items_(), todayMs = todayDateOnly_().getTime();
  const list = stores_().map(s => {
    const its = all.filter(i => i.code === s.code);
    const openedCount = its.filter(i => i.type === 'opened').length;
    const soon = its.filter(i => {
      const w = i.type === 'opened' ? CFG.WARN_OPENED_DAYS : CFG.WARN_DAYS;
      return i.minsLeft >= 0 && i.days <= w;
    }).length;
    const expired = its.filter(i => i.minsLeft < 0).length;
    const recs = its.map(i => i.rec).filter(Boolean).sort((a, b) => parseDT_(a, false) - parseDT_(b, false));
    const last = recs.length ? recs[recs.length - 1] : '';
    const gap = last ? Math.round((todayMs - parseDT_(last, false).getTime()) / 864e5) : 999;
    const freq = new Set(recs.filter(r => Math.round((todayMs - parseDT_(r, false).getTime()) / 864e5) <= 30)).size;
    const status = expired ? 'danger' : soon ? 'warning' : gap > 7 ? 'secondary' : 'success';
    return {
      code: s.code, name: s.name, email: s.email, lastMail: s.lastMail,
      total: its.length, opened: openedCount, soon: soon, expired: expired,
      last: last, freq: freq, status: status
    };
  });
  return {
    list: list,
    masterList: masterData_(),
    dmEmail: getDmEmail_(),
    lastDmMail: getLastDmMail_(),
    warnDays: CFG.WARN_DAYS
  };
}

function addMasterProduct(t, name) {
  if (auth_(t).role !== 'admin') throw new Error('Chỉ dành cho admin');
  name = String(name || '').trim();
  if (!name || name.length > 120) throw new Error('Tên sản phẩm không hợp lệ (tối đa 120 ký tự)');
  let m = ss_().getSheetByName(CFG.SH_MASTER) || ss_().insertSheet(CFG.SH_MASTER);
  const existing = m.getLastRow() >= 2 ? m.getRange(2, 1, m.getLastRow() - 1, 1).getValues().flat().map(x => String(x).trim().toLowerCase()) : [];
  if (existing.includes(name.toLowerCase())) throw new Error('Sản phẩm đã có trong danh mục');
  m.appendRow([name]);
  CacheService.getScriptCache().remove('cache_master_v3');
  return true;
}

function removeMasterProduct(t, name) {
  if (auth_(t).role !== 'admin') throw new Error('Chỉ dành cho admin');
  let m = ss_().getSheetByName(CFG.SH_MASTER);
  if (!m || m.getLastRow() < 2) return true;
  const values = m.getRange(2, 1, m.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < values.length; i++) {
    if (String(values[i][0]).trim() === String(name).trim()) { m.deleteRow(i + 2); break; }
  }
  CacheService.getScriptCache().remove('cache_master_v3');
  return true;
}

function updateEmail(t, code, email) {
  if (auth_(t).role !== 'admin') throw new Error('Chỉ dành cho admin');
  const st = stores_(true).find(x => x.code === pad_(code));
  if (!st) throw new Error('Không tìm thấy cửa hàng');
  const clean = String(email || '').trim();
  if (clean && !/^[^\s@,;]+@[^\s@,;]+\.[^\s@,;]+$/.test(clean)) throw new Error('Email không hợp lệ');
  ss_().getSheetByName(CFG.SH_STORE).getRange(st.row, 3).setValue(clean);
  CacheService.getScriptCache().remove('cache_stores_v3');
  return true;
}

function updateDmEmail(t, email) {
  if (auth_(t).role !== 'admin') throw new Error('Chỉ dành cho admin');
  const val = String(email || '').trim();
  PropertiesService.getScriptProperties().setProperty('DM_EMAIL', val);
  return { ok: true, dmEmail: val };
}

/* ---------- EMAIL SERVICES (STORE & DM SUMMARY) ---------- */
function formatRemainMail_(i) {
  if (i.minsLeft < 0) {
    const absM = Math.abs(i.minsLeft);
    if (i.hasTime && absM < 1440) {
      const h = Math.floor(absM / 60), m = absM % 60;
      return 'Quá hạn ' + (h ? h + ' giờ ' : '') + (m ? m + ' phút' : '');
    }
    return 'Đã hết hạn (' + Math.max(1, Math.abs(i.days)) + ' ngày)';
  }
  if (i.hasTime && i.minsLeft < 1440) {
    const h = Math.floor(i.minsLeft / 60), m = i.minsLeft % 60;
    return 'Còn ' + (h ? h + ' giờ ' : '') + (m ? m + ' phút' : 'dưới 1 phút');
  }
  return i.days === 0 ? 'Hết hạn hôm nay' : 'Còn ' + i.days + ' ngày';
}

function _internalSendMail(code) {
  const st = stores_().find(x => x.code === pad_(code));
  if (!st || !st.email) return { ok: false, msg: 'Cửa hàng ' + code + ' chưa cấu hình email' };

  const cleanEmail = String(st.email).replace(/;/g, ',').split(',').map(e => e.trim()).filter(Boolean).join(',');
  if (!cleanEmail.includes('@')) return { ok: false, msg: 'Email không hợp lệ: ' + st.email };

  if (MailApp.getRemainingDailyQuota() < 1) {
    return { ok: false, msg: 'Đã hết hạn mức gửi mail trong ngày của Google' };
  }

  const warn = items_(code).filter(i => {
    const w = i.type === 'opened' ? CFG.WARN_OPENED_DAYS : CFG.WARN_DAYS;
    return i.minsLeft < 0 || i.days <= w;
  });
  if (!warn.length) return { ok: false, msg: 'Không có sản phẩm nào cần cảnh báo' };

  const rows = warn.map(i => {
    const typeTag = i.type === 'opened'
      ? `<span style="background:#fef3c7;color:#92400e;padding:2px 6px;border-radius:4px;font-size:11px;font-weight:bold">Đã khui${i.openedDate ? ' (' + i.openedDate + ')' : ''}</span>`
      : `<span style="background:#f3f4f6;color:#374151;padding:2px 6px;border-radius:4px;font-size:11px">Nguyên kiện</span>`;
    return '<tr><td style="padding:8px;border:1px solid #ddd">' + i.name + ' ' + typeTag +
      '</td><td style="padding:8px;border:1px solid #ddd;text-align:center">' + i.exp +
      '</td><td style="padding:8px;border:1px solid #ddd;text-align:center">' + i.qty +
      '</td><td style="padding:8px;border:1px solid #ddd;color:#c0182f;font-weight:bold">' +
      formatRemainMail_(i) + '</td></tr>';
  }).join('');

  try {
    MailApp.sendEmail({
      to: cleanEmail,
      subject: '[CẢNH BÁO HSD] ' + st.name + ' - Có ' + warn.length + ' sản phẩm cần xử lý',
      htmlBody: '<div style="font-family:Arial,sans-serif;line-height:1.5;color:#3a2218">' +
        '<h3 style="color:#a6192e">Thông báo hạn sử dụng - Cửa hàng ' + st.name + ' (' + st.code + ')</h3>' +
        '<p>Các sản phẩm nguyên kiện & bao bì đã khui sau đang sắp hết hạn hoặc đã quá hạn:</p>' +
        '<table style="border-collapse:collapse;width:100%;max-width:680px">' +
        '<tr style="background:#a6192e;color:#fff"><th style="padding:8px;border:1px solid #ddd;text-align:left">Sản phẩm / Tình trạng khui</th><th style="padding:8px;border:1px solid #ddd">HSD</th><th style="padding:8px;border:1px solid #ddd">SL</th><th style="padding:8px;border:1px solid #ddd;text-align:left">Trạng thái</th></tr>' +
        rows + '</table></div>'
    });

    ss_().getSheetByName(CFG.SH_STORE).getRange(st.row, 4).setValue(new Date());
    CacheService.getScriptCache().remove('cache_stores_v3');
    return { ok: true, msg: 'Đã gửi mail tới ' + cleanEmail };
  } catch (err) {
    return { ok: false, msg: 'Lỗi Google Mail (' + st.code + '): ' + err.message };
  }
}

/* Tổng hợp & gửi email cho DM nếu có cửa hàng có sản phẩm HSD dưới 3 ngày (hoặc quá hạn) */
function _internalSendDmSummary() {
  const rawDm = getDmEmail_();
  if (!rawDm) return { ok: false, needEmail: true, msg: 'Chưa cấu hình email DM' };

  const cleanEmail = rawDm.replace(/;/g, ',').split(',').map(e => e.trim()).filter(Boolean).join(',');
  if (!cleanEmail.includes('@')) return { ok: false, needEmail: true, msg: 'Email DM không hợp lệ: ' + rawDm };

  if (MailApp.getRemainingDailyQuota() < 1) {
    return { ok: false, msg: 'Đã hết hạn mức gửi mail trong ngày của Google' };
  }

  const allStores = stores_();
  const allItems = items_();
  const reports = [];
  let totalExp = 0, totalSoon = 0, totalOpened = 0;

  allStores.forEach(st => {
    const warnItems = allItems.filter(i => {
      if (i.code !== st.code) return false;
      const w = i.type === 'opened' ? CFG.WARN_OPENED_DAYS : CFG.WARN_DAYS;
      return i.minsLeft < 0 || i.days <= w;
    });
    if (!warnItems.length) return;

    const expCnt = warnItems.filter(i => i.minsLeft < 0).length;
    const soonCnt = warnItems.filter(i => i.minsLeft >= 0).length;
    const openedCnt = warnItems.filter(i => i.type === 'opened').length;

    totalExp += expCnt;
    totalSoon += soonCnt;
    totalOpened += openedCnt;

    reports.push({
      store: st,
      items: warnItems,
      expCnt: expCnt,
      soonCnt: soonCnt,
      openedCnt: openedCnt
    });
  });

  if (!reports.length) {
    return {
      ok: false,
      noWarn: true,
      msg: 'Hiện không có cửa hàng nào có sản phẩm HSD dưới ' + CFG.WARN_DAYS + ' ngày hoặc quá hạn'
    };
  }

  reports.sort((a, b) => (b.expCnt - a.expCnt) || (b.soonCnt - a.soonCnt));
  const nowStr = Utilities.formatDate(new Date(), tz_(), 'dd/MM/yyyy HH:mm');

  // Bảng 1: Tổng quan từng cửa hàng
  const summaryRows = reports.map(r =>
    '<tr>' +
      '<td style="padding:8px;border:1px solid #ddd;font-weight:bold">' + r.store.code + '</td>' +
      '<td style="padding:8px;border:1px solid #ddd">' + r.store.name + '</td>' +
      '<td style="padding:8px;border:1px solid #ddd;text-align:center;color:#c0182f;font-weight:bold">' + r.expCnt + '</td>' +
      '<td style="padding:8px;border:1px solid #ddd;text-align:center;color:#b45309;font-weight:bold">' + r.soonCnt + '</td>' +
      '<td style="padding:8px;border:1px solid #ddd;text-align:center;color:#0369a1">' + r.openedCnt + '</td>' +
      '<td style="padding:8px;border:1px solid #ddd;text-align:center;font-weight:bold">' + r.items.length + '</td>' +
    '</tr>'
  ).join('');

  // Bảng 2: Chi tiết sản phẩm theo từng cửa hàng
  const detailRows = reports.flatMap(r => r.items.map(i => {
    const typeTag = i.type === 'opened'
      ? `<span style="background:#fef3c7;color:#92400e;padding:2px 6px;border-radius:4px;font-size:11px;font-weight:bold">Đã khui${i.openedDate ? ' (' + i.openedDate + ')' : ''}</span>`
      : `<span style="background:#f3f4f6;color:#374151;padding:2px 6px;border-radius:4px;font-size:11px">Nguyên kiện</span>`;
    const stColor = i.minsLeft < 0 ? '#c0182f' : '#b45309';
    return '<tr>' +
      '<td style="padding:8px;border:1px solid #ddd;font-weight:bold">' + r.store.name + ' (' + r.store.code + ')</td>' +
      '<td style="padding:8px;border:1px solid #ddd">' + i.name + ' ' + typeTag + '</td>' +
      '<td style="padding:8px;border:1px solid #ddd;text-align:center">' + i.exp + '</td>' +
      '<td style="padding:8px;border:1px solid #ddd;text-align:center">' + i.qty + '</td>' +
      '<td style="padding:8px;border:1px solid #ddd;color:' + stColor + ';font-weight:bold">' + formatRemainMail_(i) + '</td>' +
    '</tr>';
  })).join('');

  const htmlBody =
    '<div style="font-family:Arial,sans-serif;line-height:1.5;color:#3a2218;max-width:780px">' +
      '<div style="background:#a6192e;color:#fff;padding:14px 18px;border-radius:8px 8px 0 0">' +
        '<h2 style="margin:0;font-size:18px">HIGHLANDS COFFEE · BÁO CÁO TỔNG HỢP HSD CHO DM</h2>' +
        '<div style="font-size:12px;opacity:.9;margin-top:4px">Thời điểm tổng hợp: ' + nowStr + ' · Ngưỡng cảnh báo: ≤ ' + CFG.WARN_DAYS + ' ngày</div>' +
      '</div>' +
      '<div style="border:1px solid #e4d9cc;border-top:0;padding:16px;border-radius:0 0 8px 8px">' +
        '<p style="margin-top:0">Kính gửi <b>DM</b>, hiện có <b>' + reports.length + '/' + allStores.length + ' cửa hàng</b> đang có sản phẩm hết hạn hoặc HSD dưới ' + CFG.WARN_DAYS + ' ngày cần ưu tiên xử lý:</p>' +
        '<div style="background:#f7f1ea;padding:10px 14px;border-radius:6px;margin-bottom:16px;font-size:13px">' +
          '• <b>Đã quá hạn:</b> <span style="color:#c0182f;font-weight:bold">' + totalExp + '</span> SP &nbsp;|&nbsp; ' +
          '• <b>Sắp hết hạn (≤ ' + CFG.WARN_DAYS + ' ngày):</b> <span style="color:#b45309;font-weight:bold">' + totalSoon + '</span> SP &nbsp;|&nbsp; ' +
          '• <b>Bao bì đã khui:</b> <span style="color:#0369a1;font-weight:bold">' + totalOpened + '</span> SP' +
        '</div>' +
        '<h3 style="color:#a6192e;margin:14px 0 8px;font-size:15px">1. Tóm tắt tình hình theo cửa hàng</h3>' +
        '<table style="border-collapse:collapse;width:100%;font-size:13px">' +
          '<tr style="background:#3d2314;color:#fff">' +
            '<th style="padding:8px;border:1px solid #ddd;text-align:left">Mã CH</th>' +
            '<th style="padding:8px;border:1px solid #ddd;text-align:left">Tên cửa hàng</th>' +
            '<th style="padding:8px;border:1px solid #ddd">Quá hạn</th>' +
            '<th style="padding:8px;border:1px solid #ddd">Sắp hết (≤' + CFG.WARN_DAYS + 'N)</th>' +
            '<th style="padding:8px;border:1px solid #ddd">Đã khui</th>' +
            '<th style="padding:8px;border:1px solid #ddd">Tổng SP</th>' +
          '</tr>' +
          summaryRows +
        '</table>' +
        '<h3 style="color:#a6192e;margin:18px 0 8px;font-size:15px">2. Chi tiết sản phẩm HSD dưới ' + CFG.WARN_DAYS + ' ngày / quá hạn</h3>' +
        '<table style="border-collapse:collapse;width:100%;font-size:13px">' +
          '<tr style="background:#a6192e;color:#fff">' +
            '<th style="padding:8px;border:1px solid #ddd;text-align:left">Cửa hàng</th>' +
            '<th style="padding:8px;border:1px solid #ddd;text-align:left">Sản phẩm / Tình trạng</th>' +
            '<th style="padding:8px;border:1px solid #ddd">HSD</th>' +
            '<th style="padding:8px;border:1px solid #ddd">SL</th>' +
            '<th style="padding:8px;border:1px solid #ddd;text-align:left">Trạng thái</th>' +
          '</tr>' +
          detailRows +
        '</table>' +
      '</div>' +
    '</div>';

  try {
    MailApp.sendEmail({
      to: cleanEmail,
      subject: '[BÁO CÁO HSD - DM] ' + reports.length + ' cửa hàng có sản phẩm cần xử lý (' + totalExp + ' quá hạn, ' + totalSoon + ' sắp hết hạn)',
      htmlBody: htmlBody
    });
    PropertiesService.getScriptProperties().setProperty('LAST_DM_MAIL', nowStr);
    return {
      ok: true,
      msg: 'Đã gửi báo cáo tổng hợp (' + reports.length + ' CH) tới DM: ' + cleanEmail,
      lastDmMail: nowStr
    };
  } catch (err) {
    return { ok: false, msg: 'Lỗi gửi mail DM: ' + err.message };
  }
}

function sendMail(t, code) {
  auth_(t, code);
  return _internalSendMail(code);
}

function sendDmMail(t) {
  if (auth_(t).role !== 'admin') throw new Error('Chỉ dành cho admin');
  return _internalSendDmSummary();
}

function sendAll(t) {
  if (auth_(t).role !== 'admin') throw new Error('Chỉ dành cho admin');
  let okCount = 0;
  let errors = [];
  stores_().forEach(s => {
    const res = _internalSendMail(s.code);
    if (res.ok) okCount++;
    else if (!res.msg.includes('Không có sản phẩm')) errors.push(res.msg);
  });
  if (okCount === 0 && errors.length > 0) {
    return { ok: false, msg: 'Thất bại: ' + errors[0] };
  }
  return { ok: true, msg: 'Đã gửi mail cho ' + okCount + ' cửa hàng' + (errors.length ? ' (Lỗi: ' + errors.length + ')' : '') };
}

/* ---------- TRIGGER TỰ ĐỘNG GỬI MAIL THEO GIỜ VIỆT NAM ---------- */
function autoSendMailTrigger() {
  const currentHour = Number(Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'H'));
  if (!SEND_HOURS.includes(currentHour)) return;

  let n = 0;
  stores_().forEach(s => {
    const res = _internalSendMail(s.code);
    if (res.ok) n++;
  });
  const dmRes = _internalSendDmSummary();
  console.log('AutoSendMail [' + currentHour + 'h VN]: Đã gửi cho ' + n + ' cửa hàng. DM: ' + dmRes.msg);
}

function setupTriggerAndAuth() {
  // Tao quyen UrlFetchApp truoc khi trigger nen chay lan dau.
  try { UrlFetchApp.fetch('https://api.onesignal.com', { method: 'get', muteHttpExceptions: true }); } catch (e) {}
  const quota = MailApp.getRemainingDailyQuota();
  console.log('Hạn mức gửi mail còn lại hôm nay: ' + quota);
  ScriptApp.getProjectTriggers().forEach(tr => {
    if (['autoSendMailTrigger', 'sendDueHsdPushTrigger'].includes(tr.getHandlerFunction())) ScriptApp.deleteTrigger(tr);
  });
  ScriptApp.newTrigger('autoSendMailTrigger')
    .timeBased()
    .everyHours(1)
    .nearMinute(5)
    .create();
  ScriptApp.newTrigger('sendDueHsdPushTrigger')
    .timeBased()
    .everyMinutes(1)
    .create();
}
/* ---------- ONESIGNAL WEB PUSH: HSD EXPIRY ALERTS ---------- */
function ensureHsdPushIds_() {
  const h = ss_().getSheetByName(CFG.SH_HSD);
  if (!h || h.getLastRow() < 2) return;
  if (h.getMaxColumns() < 9) h.insertColumnAfter(h.getMaxColumns());
  h.getRange(1, 9).setValue('PushEventID');
  const count = h.getLastRow() - 1;
  const range = h.getRange(2, 9, count, 1);
  const values = range.getValues();
  let changed = false;
  for (let i = 0; i < values.length; i++) {
    if (!String(values[i][0] || '').trim()) {
      values[i][0] = Utilities.getUuid();
      changed = true;
    }
  }
  if (changed) range.setValues(values);
}

function oneSignalExternalIdForStore_(code) {
  return 'hsd_store_' + String(code || '').replace(/\D/g, '');
}

function oneSignalSend_(externalIds, title, body, eventKey) {
  const props = PropertiesService.getScriptProperties();
  const appId = String(props.getProperty('ONESIGNAL_APP_ID') || '').trim();
  const apiKey = String(props.getProperty('ONESIGNAL_REST_API_KEY') || '').trim();
  if (!appId || !apiKey) throw new Error('Thiếu ONESIGNAL_APP_ID hoặc ONESIGNAL_REST_API_KEY trong Script Properties');

  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, eventKey);
  const hash = digest.map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
  const dedupeKey = 'HSD_PUSH_SENT_' + hash;
  if (props.getProperty(dedupeKey)) return { ok: true, duplicate: true };

  const payload = {
    app_id: appId,
    include_aliases: { external_id: externalIds },
    target_channel: 'push',
    headings: { vi: title, en: title },
    contents: { vi: body, en: body },
    url: 'https://checkhsd.netlify.app/',
    data: { type: 'hsd_expiry', event_key: eventKey }
  };
  const response = UrlFetchApp.fetch('https://api.onesignal.com/notifications', {
    method: 'post',
    contentType: 'application/json; charset=utf-8',
    headers: { Authorization: 'Key ' + apiKey },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const status = response.getResponseCode();
  const responseText = response.getContentText();
  if (status < 200 || status >= 300) {
    console.error('OneSignal API error ' + status + ': ' + responseText);
    return { ok: false, status: status, response: responseText };
  }

  let responseJson = {};
  try { responseJson = JSON.parse(responseText || '{}'); } catch (e) {}
  if (!responseJson.id) {
    // OneSignal can return HTTP 200 with no notification ID when no subscribed
    // recipients match these external IDs. Do not lock the event as delivered.
    console.log('OneSignal chưa tạo notification (không có subscriber phù hợp): ' + responseText);
    return { ok: false, noRecipients: true, response: responseText };
  }

  props.setProperty(dedupeKey, Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm:ss'));
  return { ok: true, id: responseJson.id, response: responseText };
}

/**
 * Runs once per minute. Date-only HSD alerts are sent during 07:00-07:59
 * on the expiry day. Time-specific HSD alerts are sent on the first run
 * that detects 30 minutes or less remaining (but still before expiry).
 * Email triggers remain independent and unchanged at 08:00 / 21:00.
 */
function sendDueHsdPushTrigger() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;
  try {
  ensureHsdPushIds_();
  const now = new Date();
  const hour = Number(Utilities.formatDate(now, tz_(), 'H'));
  const all = items_();
  const stores = stores_();
  let sent = 0;

  all.forEach(item => {
    let milestone = '';
    if (item.hasTime) {
      if (item.minsLeft > 0 && item.minsLeft <= 30) milestone = 'TIME_30M';
    } else if (item.days === 0 && hour === 7) {
      milestone = 'DATE_BEFORE_0800';
    }
    if (!milestone || !item.pushId) return;

    const store = stores.find(s => s.code === item.code);
    if (!store) return;
    const eventKey = [item.pushId, milestone, item.exp].join('|');
    const title = item.hasTime ? 'Sắp đến giờ hết hạn HSD' : 'Sản phẩm hết hạn hôm nay';
    const typeText = item.type === 'opened' ? 'Bao bì đã khui' : 'Nguyên kiện';
    const body = store.name + ' (' + store.code + ') · ' + item.name +
      ' · HSD: ' + item.exp + ' · SL: ' + item.qty + ' · ' + typeText;

    try {
      const result = oneSignalSend_(['hsd_admin', oneSignalExternalIdForStore_(item.code)], title, body, eventKey);
      if (result.ok) sent++;
    } catch (err) {
      console.error('HSD Push failed for ' + item.code + '/' + item.name + ': ' + err.message);
    }
  });
  console.log('HSD OneSignal push check: ' + sent + ' event(s) sent.');
  } finally {
    lock.releaseLock();
  }
}
