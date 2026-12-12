/**
 * 頒獎典禮套印 API（綁定在「頒獎典禮套印資料庫」試算表）
 * 指令碼屬性（專案設定 → 指令碼屬性）：
 *   VIEW_PASSWORD  查看密碼：讀取總表（含姓名）時需要
 *   ADMIN_PASSWORD 管理密碼：儲存後台設定、上傳總表、儲存席位調整時需要（也可當查看密碼）
 * 部署：部署 → 新增部署作業 → 類型「網頁應用程式」
 *   執行身分：我　／　誰可以存取：所有人
 */
const DATA_SHEET = '總表';
const SET_SHEET = '設定';
const CHUNK = 45000; // 一格最多 50000 字，留一點空間

function doGet(e) { return handle_((e && e.parameter) || {}); }
function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_request' }); }
  return handle_(p);
}

function handle_(p) {
  try {
    switch (p.action) {
      case 'ping':
        return out_({ ok: true, configured: !!prop_('ADMIN_PASSWORD') && !!prop_('VIEW_PASSWORD') });
      case 'settings':
        return out_({ ok: true, settings: readCell_('settings'), logo: readCell_('logo') });
      case 'data':
        if (!canView_(p.key)) return denied_('view_denied');
        return out_(Object.assign({ ok: true }, readData_()));
      case 'check':
        if (!isAdmin_(p.admin)) return denied_('admin_denied');
        return out_({ ok: true });
      case 'saveSettings':
        if (!isAdmin_(p.admin)) return denied_('admin_denied');
        return withLock_(function () {
          writeCell_('settings', String(p.settings || ''));
          if (p.logo !== undefined) writeCell_('logo', String(p.logo || ''));
          return out_({ ok: true, at: new Date().toISOString() });
        });
      case 'saveData':
        if (!isAdmin_(p.admin)) return denied_('admin_denied');
        if (!Array.isArray(p.rows) || !p.rows.length) return out_({ ok: false, error: 'no_rows' });
        return withLock_(function () {
          const n = writeData_(p.rows, String(p.file || ''));
          return out_({ ok: true, rows: n });
        });
      case 'seatMoves':
        if (!canView_(p.key)) return denied_('view_denied');
        return out_(Object.assign({ ok: true }, readMoves_()));
      case 'saveSeatMoves':
        if (!isAdmin_(p.admin)) return denied_('admin_denied');
        return withLock_(function () {
          const cur = readMoves_();
          // 以版本號防止兩個人同時調整互相覆蓋：不是以最新版為基礎的儲存一律退回
          if (Number(p.rev || 0) !== cur.rev) return out_(Object.assign({ ok: false, error: 'conflict' }, cur));
          let mv;
          try { mv = JSON.parse(String(p.moves || '{}')); } catch (err) { return out_({ ok: false, error: 'bad_moves' }); }
          const clean = {};
          Object.keys(mv || {}).forEach(function (k) {
            const v = mv[k];
            if (/^[A-Z]+-\d+-\d+$/.test(k) && v) clean[k] = { b: Math.max(0, v.b | 0), r: Math.max(1, v.r | 0), c: Math.max(1, v.c | 0) };
          });
          const rec = { moves: JSON.stringify(clean), rev: cur.rev + 1, at: new Date().toISOString(), n: Object.keys(clean).length };
          writeCell_('seatMoves', JSON.stringify(rec));
          return out_(Object.assign({ ok: true }, rec));
        });
      default:
        return out_({ ok: false, error: 'unknown_action' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }
function isAdmin_(pw) { const a = prop_('ADMIN_PASSWORD'); return !!a && pw === a; }
function canView_(pw) { const v = prop_('VIEW_PASSWORD'); return isAdmin_(pw) || (!!v && pw === v); }
function denied_(code) { Utilities.sleep(800); return out_({ ok: false, error: code }); }
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function setSheet_() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(SET_SHEET) || ss.insertSheet(SET_SHEET);
}
function rowOf_(sh, key) {
  const last = sh.getLastRow();
  if (last >= 1) {
    const keys = sh.getRange(1, 1, last, 1).getValues();
    for (let i = 0; i < keys.length; i++) if (keys[i][0] === key) return i + 1;
  }
  const r = Math.max(last, 1) + 1;
  sh.getRange(r, 1).setValue(key);
  return r;
}
function readCell_(key) {
  const sh = setSheet_(), r = rowOf_(sh, key), lc = sh.getLastColumn();
  if (lc < 2) return '';
  return sh.getRange(r, 2, 1, lc - 1).getDisplayValues()[0].join('');
}
function writeCell_(key, text) {
  const sh = setSheet_(), r = rowOf_(sh, key);
  const parts = [];
  for (let i = 0; i < text.length; i += CHUNK) parts.push(text.slice(i, i + CHUNK));
  if (!parts.length) parts.push('');
  const lc = sh.getLastColumn();
  if (lc > 1) sh.getRange(r, 2, 1, lc - 1).clearContent();
  const need = parts.length + 1;
  if (sh.getMaxColumns() < need) sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  const rng = sh.getRange(r, 2, 1, parts.length);
  rng.setNumberFormat('@');
  rng.setValues([parts]);
}

/** 席位圖的手動調整：{ moves: '{"B-3-12":{"b":0,"r":5,"c":3}}', rev, at } */
function readMoves_() {
  try {
    const o = JSON.parse(readCell_('seatMoves') || '{}');
    return { moves: o.moves || '{}', rev: Number(o.rev) || 0, at: o.at || '', n: Number(o.n) || 0 };
  } catch (e) { return { moves: '{}', rev: 0, at: '', n: 0 }; }
}

function readData_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(DATA_SHEET);
  if (!sh || sh.getLastRow() < 1) return { rows: [], file: '', at: '' };
  const rows = sh.getRange(1, 1, sh.getLastRow(), Math.max(1, sh.getLastColumn())).getDisplayValues();
  let info = {};
  try { info = JSON.parse(readCell_('dataInfo') || '{}'); } catch (e) {}
  return { rows: rows, file: info.file || '', at: info.at || '' };
}
function writeData_(rows, file) {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(DATA_SHEET) || ss.insertSheet(DATA_SHEET, 0);
  const w = rows.reduce(function (m, r) { return Math.max(m, (r || []).length); }, 1);
  const data = rows.map(function (r) {
    const a = (r || []).map(function (v) { return v === null || v === undefined ? '' : String(v); });
    while (a.length < w) a.push('');
    return a;
  });
  sh.clearContents();
  if (sh.getMaxRows() < data.length) sh.insertRowsAfter(sh.getMaxRows(), data.length - sh.getMaxRows());
  if (sh.getMaxColumns() < w) sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
  const rng = sh.getRange(1, 1, data.length, w);
  rng.setNumberFormat('@');
  rng.setValues(data);
  writeCell_('dataInfo', JSON.stringify({ file: file, at: new Date().toISOString() }));
  return data.length;
}

/** 在編輯器裡執行一次，確認密碼都設好了 */
function checkSetup() {
  Logger.log('VIEW_PASSWORD：' + (prop_('VIEW_PASSWORD') ? '已設定' : '未設定'));
  Logger.log('ADMIN_PASSWORD：' + (prop_('ADMIN_PASSWORD') ? '已設定' : '未設定'));
  Logger.log('席位調整：' + readMoves_().n + ' 席（版本 ' + readMoves_().rev + '）');
  Logger.log('總表列數：' + (SpreadsheetApp.getActive().getSheetByName(DATA_SHEET) || { getLastRow: function () { return 0; } }).getLastRow());
}
