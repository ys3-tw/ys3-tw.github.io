/**
 * 援手 3.0 培訓平台：教官與承辦人員登入後端（Google Apps Script）
 *
 * 安裝：打開「援手3.0 培訓平台資料庫」試算表 → 擴充功能 → Apps Script，
 *       把這整份貼進 Code.gs，儲存。重新整理試算表後會出現「援手 3.0」選單。
 *
 * 資料：
 *   「帳號」工作表：一列一個帳號（承辦人員、教官）。學員不需要帳號。
 *   「登入紀錄」工作表：每次登入、登出、改密碼自動記一列。
 *
 * 安全設計：
 *   - 試算表只存「鹽＋SHA-256 雜湊」，不存原本的密碼。
 *   - 連錯 5 次鎖 15 分鐘；產生臨時密碼會一併解鎖。
 *   - 登入後拿到一組隨機 token，存在伺服器快取，閒置 2 小時失效；登出立即作廢。
 *   - 承辦人員專用的功能（建帳號、重設密碼、停用）都會先檢查 token 的身分。
 *
 * 前端呼叫方式（之後網頁改成 Apps Script 網頁應用程式時使用）：
 *   google.script.run.withSuccessHandler(cb).login(email, password, '教官')
 *   google.script.run.withSuccessHandler(cb).whoami(token)
 *   google.script.run.withSuccessHandler(cb).logout(token)
 *   google.script.run.withSuccessHandler(cb).changePassword(token, oldPw, newPw)
 *   承辦人員：listAccounts(token)、createAccount(token, {...})、resetPassword(token, id)、setActive(token, id, true/false)
 *   每個函式都回傳 {ok:true, ...} 或 {ok:false, error:'給使用者看的訊息'}
 */

const SHEET_ACCOUNTS = '帳號';
const SHEET_LOG = '登入紀錄';
const SESSION_SECONDS = 2 * 60 * 60; // 閒置 2 小時登出
const MAX_FAIL = 5;
const LOCK_MINUTES = 15;
const ROLES = ['承辦人員', '教官'];

// 「帳號」工作表欄位（從 1 開始）
const C = { id: 1, email: 2, name: 3, role: 4, iid: 5, status: 6, must: 7, salt: 8, hash: 9, fail: 10, lock: 11, last: 12, created: 13 };
const NCOL = 13;

/* ---------- 試算表選單 ---------- */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('援手 3.0')
    .addItem('為選取的帳號產生臨時密碼', 'menuTempPassword')
    .addToUi();
}

/** 選取「帳號」工作表的某一列，產生臨時密碼並顯示（只顯示這一次） */
function menuTempPassword() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActiveSheet();
  const row = sh.getActiveRange().getRow();
  if (sh.getName() !== SHEET_ACCOUNTS || row < 2) {
    ui.alert('請先到「帳號」工作表，點選要設定密碼的那一列。');
    return;
  }
  const r = readRow_(sh, row);
  if (!isEmail_(r.email)) { ui.alert('這一列的 Email 格式不正確，請先填好 Email。'); return; }
  if (ROLES.indexOf(r.role) < 0) { ui.alert('「身分」請選「承辦人員」或「教官」。'); return; }
  if (countEmail_(sh, r.email) > 1) { ui.alert('這個 Email 在帳號表裡出現不只一次，請先刪掉重複的列。'); return; }
  const ok = ui.alert('為 ' + (r.name || r.email) + ' 產生臨時密碼？', '舊密碼會立刻失效，對方下次登入要改成自己的密碼。', ui.ButtonSet.OK_CANCEL);
  if (ok !== ui.Button.OK) return;

  const pw = withLock_(function () {
    if (!r.id) sh.getRange(row, C.id).setValue(newId_(sh));
    if (!r.status) sh.getRange(row, C.status).setValue('啟用');
    if (!r.created) sh.getRange(row, C.created).setValue(now_());
    return setTempPassword_(sh, row);
  });
  log_(r.email, r.role, true, '試算表產生臨時密碼');
  ui.alert('臨時密碼：' + pw, '請用電話或當面告訴 ' + (r.name || r.email) + '。這組密碼不會再顯示。', ui.ButtonSet.OK);
}

/* ---------- 登入／登出 ---------- */

function login(email, password, role) {
  email = String(email || '').trim().toLowerCase();
  const sh = sheet_(SHEET_ACCOUNTS);
  const row = findRowByEmail_(sh, email);
  const fail = function (msg, note) { log_(email, role, false, note || msg); return { ok: false, error: msg }; };

  if (!row) return fail('Email 或密碼不正確', '查無帳號');
  const r = readRow_(sh, row);
  if (role && r.role !== role) return fail('這個帳號是' + r.role + '，請改從「' + r.role + '」登入', '身分不符');
  if (r.status !== '啟用') return fail('此帳號已停用，請聯絡承辦人員');
  if (!r.hash) return fail('此帳號還沒有設定密碼，請聯絡承辦人員', '未設密碼');
  const lockUntil = Number(r.lock) || 0;
  if (lockUntil > Date.now()) {
    return fail('登入失敗太多次，請 ' + Math.ceil((lockUntil - Date.now()) / 60000) + ' 分鐘後再試，或請承辦人員重設密碼', '鎖定中');
  }

  if (hash_(r.salt, password) !== r.hash) {
    let msg = 'Email 或密碼不正確';
    withLock_(function () {
      let n = (Number(sh.getRange(row, C.fail).getValue()) || 0) + 1;
      if (n >= MAX_FAIL) {
        sh.getRange(row, C.lock).setValue(String(Date.now() + LOCK_MINUTES * 60000));
        n = 0;
        msg = '密碼錯誤 ' + MAX_FAIL + ' 次，帳號鎖定 ' + LOCK_MINUTES + ' 分鐘';
      } else if (MAX_FAIL - n <= 2) {
        msg += '（再錯 ' + (MAX_FAIL - n) + ' 次將鎖定 ' + LOCK_MINUTES + ' 分鐘）';
      }
      sh.getRange(row, C.fail).setValue(n);
    });
    return fail(msg, '密碼錯誤');
  }

  withLock_(function () {
    sh.getRange(row, C.fail, 1, 3).setValues([[0, '', now_()]]); // 失敗次數、鎖定至、最後登入
  });
  const token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, '');
  putSession_(token, { id: r.id, email: r.email });
  log_(r.email, r.role, true, '登入成功');
  return { ok: true, token: token, user: publicUser_(r), mustChangePassword: r.must === '是' };
}

function logout(token) {
  const s = getSession_(token);
  CacheService.getScriptCache().remove(cacheKey_(token));
  if (s) log_(s.email, '', true, '登出');
  return { ok: true };
}

/** 檢查登入狀態，並延長閒置時間。前端每次換頁或操作時可呼叫。 */
function whoami(token) {
  const u = auth_(token);
  if (!u) return { ok: false, error: '登入已逾時，請重新登入' };
  return { ok: true, user: publicUser_(u.r), mustChangePassword: u.r.must === '是' };
}

function changePassword(token, oldPw, newPw) {
  const u = auth_(token);
  if (!u) return { ok: false, error: '登入已逾時，請重新登入' };
  if (hash_(u.r.salt, oldPw) !== u.r.hash) return { ok: false, error: '目前密碼不正確' };
  const err = checkPasswordRule_(newPw, oldPw);
  if (err) return { ok: false, error: err };
  withLock_(function () { writePassword_(u.sh, u.row, newPw, false); });
  log_(u.r.email, u.r.role, true, '修改密碼');
  return { ok: true };
}

/* ---------- 承辦人員專用：帳號管理 ---------- */

function listAccounts(token) {
  const u = auth_(token, '承辦人員');
  if (!u) return { ok: false, error: '需要承辦人員登入' };
  const sh = u.sh, n = sh.getLastRow() - 1;
  if (n < 1) return { ok: true, accounts: [] };
  const rows = sh.getRange(2, 1, n, NCOL).getValues();
  return {
    ok: true,
    accounts: rows.filter(function (v) { return v[C.email - 1]; }).map(function (v) {
      const r = rowObj_(v);
      return Object.assign(publicUser_(r), {
        status: r.status, mustChangePassword: r.must === '是',
        locked: (Number(r.lock) || 0) > Date.now(), lastLogin: r.last, hasPassword: !!r.hash
      });
    })
  };
}

/** acc: {email, name, role:'承辦人員'|'教官', instructorId} → 回傳臨時密碼（只回傳這一次） */
function createAccount(token, acc) {
  const u = auth_(token, '承辦人員');
  if (!u) return { ok: false, error: '需要承辦人員登入' };
  const email = String(acc && acc.email || '').trim().toLowerCase();
  if (!isEmail_(email)) return { ok: false, error: 'Email 格式不正確' };
  if (ROLES.indexOf(acc.role) < 0) return { ok: false, error: '身分只能是承辦人員或教官' };
  if (!String(acc.name || '').trim()) return { ok: false, error: '請填姓名' };
  return withLock_(function () {
    if (findRowByEmail_(u.sh, email)) return { ok: false, error: '這個 Email 已經有帳號' };
    const id = newId_(u.sh);
    u.sh.appendRow([id, email, String(acc.name).trim(), acc.role, acc.instructorId || '', '啟用', '是', '', '', 0, '', '', now_()]);
    const row = u.sh.getLastRow();
    u.sh.getRange(row, 1, 1, NCOL).setNumberFormat('@');
    const pw = setTempPassword_(u.sh, row);
    log_(email, acc.role, true, '建立帳號（' + u.r.name + '）');
    return { ok: true, id: id, tempPassword: pw };
  });
}

function resetPassword(token, accountId) {
  const u = auth_(token, '承辦人員');
  if (!u) return { ok: false, error: '需要承辦人員登入' };
  const row = findRowById_(u.sh, accountId);
  if (!row) return { ok: false, error: '找不到這個帳號' };
  const r = readRow_(u.sh, row);
  const pw = withLock_(function () { return setTempPassword_(u.sh, row); });
  log_(r.email, r.role, true, '重設密碼（' + u.r.name + '）');
  return { ok: true, tempPassword: pw };
}

function setActive(token, accountId, active) {
  const u = auth_(token, '承辦人員');
  if (!u) return { ok: false, error: '需要承辦人員登入' };
  if (accountId === u.r.id) return { ok: false, error: '不能停用自己的帳號' };
  const row = findRowById_(u.sh, accountId);
  if (!row) return { ok: false, error: '找不到這個帳號' };
  const r = readRow_(u.sh, row);
  withLock_(function () { u.sh.getRange(row, C.status).setValue(active ? '啟用' : '停用'); });
  log_(r.email, r.role, true, (active ? '啟用' : '停用') + '帳號（' + u.r.name + '）');
  return { ok: true };
}

/* ---------- 內部工具 ---------- */

function auth_(token, needRole) {
  const s = getSession_(token);
  if (!s) return null;
  const sh = sheet_(SHEET_ACCOUNTS);
  const row = findRowById_(sh, s.id);
  if (!row) return null;
  const r = readRow_(sh, row);
  if (r.status !== '啟用' || r.email !== s.email) { CacheService.getScriptCache().remove(cacheKey_(token)); return null; }
  if (needRole && r.role !== needRole) return null;
  putSession_(token, s); // 延長閒置時間
  return { sh: sh, row: row, r: r };
}

function cacheKey_(token) { return 'sess_' + String(token || ''); }
function putSession_(token, s) { CacheService.getScriptCache().put(cacheKey_(token), JSON.stringify(s), SESSION_SECONDS); }
function getSession_(token) {
  if (!token) return null;
  const v = CacheService.getScriptCache().get(cacheKey_(token));
  return v ? JSON.parse(v) : null;
}

function hash_(salt, pw) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(salt) + ':' + String(pw), Utilities.Charset.UTF_8);
  return bytes.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}
function newSalt_() { return Utilities.getUuid().replace(/-/g, '').slice(0, 16); }

function writePassword_(sh, row, pw, mustChange) {
  const salt = newSalt_();
  sh.getRange(row, C.must).setValue(mustChange ? '是' : '否');
  sh.getRange(row, C.salt, 1, 4).setValues([[salt, hash_(salt, pw), 0, '']]); // 鹽、雜湊、失敗次數、鎖定至
}

function setTempPassword_(sh, row) {
  const chars = 'abcdefghjkmnpqrstuvwxyz';
  let pw = '';
  for (let i = 0; i < 6; i++) pw += chars.charAt(Math.floor(Math.random() * chars.length));
  pw += String(10 + Math.floor(Math.random() * 90));
  writePassword_(sh, row, pw, true);
  return pw;
}

function checkPasswordRule_(pw, oldPw) {
  pw = String(pw || '');
  if (pw.length < 8 || !/[A-Za-z]/.test(pw) || !/\d/.test(pw)) return '新密碼至少 8 碼，且要同時有英文和數字';
  if (pw === oldPw) return '新密碼不能和目前密碼相同';
  return '';
}

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('找不到工作表：' + name);
  return sh;
}
function rowObj_(v) {
  const o = {};
  Object.keys(C).forEach(function (k) { o[k] = v[C[k] - 1]; });
  o.email = String(o.email || '').trim().toLowerCase();
  o.id = String(o.id || '');
  return o;
}
function readRow_(sh, row) { return rowObj_(sh.getRange(row, 1, 1, NCOL).getValues()[0]); }
function publicUser_(r) { return { id: r.id, email: r.email, name: r.name, role: r.role, instructorId: r.iid }; }

function findRowBy_(sh, col, value) {
  const n = sh.getLastRow() - 1;
  if (n < 1 || !value) return 0;
  const vals = sh.getRange(2, col, n, 1).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim().toLowerCase() === String(value).trim().toLowerCase()) return i + 2;
  }
  return 0;
}
function findRowByEmail_(sh, email) { return findRowBy_(sh, C.email, email); }
function findRowById_(sh, id) { return findRowBy_(sh, C.id, id); }
function countEmail_(sh, email) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  return sh.getRange(2, C.email, n, 1).getValues().filter(function (v) {
    return String(v[0]).trim().toLowerCase() === email;
  }).length;
}
function newId_(sh) {
  const n = sh.getLastRow() - 1;
  let max = 0;
  if (n > 0) sh.getRange(2, C.id, n, 1).getValues().forEach(function (v) {
    const m = /^U(\d+)$/.exec(String(v[0])); if (m) max = Math.max(max, Number(m[1]));
  });
  return 'U' + (max + 1);
}
function isEmail_(s) { return /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(s || '').trim()); }
function now_() { return Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm'); }

function log_(email, role, ok, note) {
  try { sheet_(SHEET_LOG).appendRow([now_(), email, role || '', ok ? '成功' : '失敗', note || '']); } catch (e) { }
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}
