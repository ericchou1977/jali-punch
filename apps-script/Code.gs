/**
 * 佳麗果物 LINE 打卡系統 — Google Apps Script 後端
 * 放在「LINE打卡紀錄」Google 試算表裡(擴充功能 > Apps Script),部署成網頁應用程式。
 *
 * 工作表(第一次執行選單「LINE打卡 > 第一次使用:建立工作表」會自動建立):
 *   設定      A 欄項目 / B 欄數值
 *   員工      編號 | 姓名 | 部門 | 語言 | 角色 | 固定休假日 | LINE綁定ID | 狀態 | 申請時間
 *             角色:員工 / 主管(主管可以在 LINE 裡核准加班和請假)
 *             狀態:待核准 / 核准 / 停用(只有「核准」的人可以使用)
 *   打卡紀錄  時間 | 員工編號 | 員工姓名 | 動作 | 緯度 | 經度 | 距離(公尺) | 定位誤差(公尺) | 結果
 *   加班申請  單號 | 申請時間 | 員工編號 | 員工姓名 | 加班日期 | 開始 | 結束 | 加班內容 | 狀態 | 審核人 | 審核時間 | 審核備註
 *   請假申請  單號 | 申請時間 | 員工編號 | 員工姓名 | 假別 | 開始日期 | 結束日期 | 每日時數 | 原因 | 狀態 | 審核人 | 審核時間 | 審核備註
 */

const TZ = 'Asia/Taipei';
const SHEET = { SET: '設定', EMP: '員工', LOG: '打卡紀錄', OT: '加班申請', LV: '請假申請', FIX: '補卡申請', ANN: '公告', SLIP: '薪資單', PUB: '薪資單發布' };
const SLIP_HEAD = ['月份', '編號', '姓名', '區塊', '順序', '項目_中', '項目_印尼', '項目_越南', '數值', '單位'];
const HEAD = {
  EMP: ['編號', '姓名', '部門', '語言', '角色', '固定休假日', 'LINE綁定ID', '狀態', '申請時間', '特休剩餘(天)', '特休計算至', '去年未休(天)'],
  LOG: ['時間', '員工編號', '員工姓名', '動作', '緯度', '經度', '距離(公尺)', '定位誤差(公尺)', '結果', '方式'],
  OT: ['單號', '申請時間', '員工編號', '員工姓名', '加班日期', '開始', '結束', '加班內容', '狀態', '審核人', '審核時間', '審核備註'],
  LV: ['單號', '申請時間', '員工編號', '員工姓名', '假別', '開始日期', '結束日期', '每日時數', '原因', '狀態', '審核人', '審核時間', '審核備註'],
  FIX: ['單號', '申請時間', '員工編號', '員工姓名', '日期', '動作', '時間', '原因', '狀態', '審核人', '審核時間', '審核備註'],
  ANN: ['開始日期', '結束日期', '公告內容(中文)', '印尼文(空白=自動翻譯)', '越南文(空白=自動翻譯)'],
};
const E = { id: 0, name: 1, dept: 2, lang: 3, role: 4, rest: 5, uid: 6, state: 7, applied: 8, al: 9, alAsOf: 10, alCarry: 11 };
const DEFAULT_SETTINGS = [
  ['工廠緯度', ''],
  ['工廠經度', ''],
  ['打卡範圍(公尺)', 200],
  ['LINE Login Channel ID', ''],
  ['LINE 訊息 Channel Access Token(可空白)', ''],
  ['重複打卡間隔(分鐘)', 1],
  ['未核准加班是否計入(是/否)', '否'],
  ['下班時間', '17:00'],
  ['國定假日(yyyy/MM/dd,逗號分隔)', ''],
  ['加班審核人(姓名,逗號分隔)', '莊素女'],
  ['請假初審人(姓名,逗號分隔;空白=不用初審)', '莊素女'],
  ['請假審核人(姓名,逗號分隔,可審核自己)', '周文國'],
  ['加班檢視人(只能看、不能審,姓名逗號分隔)', '周文國'],
  ['補卡審核人(姓名,逗號分隔)', '莊素女'],
  ['忘打卡提醒開始日(yyyy/MM/dd)', '2026/12/27'],
  ['上班未打卡提醒時間(空白=不提醒)', '08:15'],
  ['下班未打卡提醒時間(空白=不提醒)', '21:00'],
  ['每日缺卡清單時間(空白=不發)', '09:00'],
  ['缺卡清單通知(姓名,逗號分隔)', '莊素女'],
  ['上班時間(晚於此時間算遲到)', '08:00'],
  ['跨夜下班歸前一天(此時間以前的下班卡)', '05:00'],
  ['今日出勤摘要時間(空白=不發)', '09:30'],
  ['加班待審核彙總時間(空白=每件即時通知)', '20:00'],
  ['訊息額度警示通知(姓名)', '周文國'],
  ['不算加班人員(姓名,逗號分隔)', '莊素女,吳建康'],
  ['去年未休期限(yyyy/MM/dd)', '2027/06/30'],
  ['特休延休同意書(開/關)', '關'],
  ['主管選單人員(姓名,逗號分隔)', '莊素女,周文國'],
  ['今日出勤摘要通知(姓名,逗號分隔)', '莊素女,周文國'],
  ['打卡時提醒申請加班(是/否)', '是'],
  ['出勤統計排除(姓名,逗號分隔;不列入摘要、缺卡清單、忘打卡提醒、員工出勤)', '周文國'],
];
const LEAVE_TYPES = ['特休', '病假', '事假', '加班換休', '公假', '婚假', '喪假', '產假', '生理假', '其他'];

/* ---------- 試算表選單 ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('LINE打卡')
    .addItem('第一次使用:建立工作表', 'setupSheets')
    .addItem('匯出月報(給薪資系統)', 'exportMonthDialog')
    .addSeparator()
    .addItem('上傳並發布薪資單', 'uploadSlipDialog')
    .addItem('取消發布某月薪資單', 'unpublishSlipDialog')
    .addSeparator()
    .addItem('開啟忘打卡提醒', 'installReminders')
    .addItem('關閉忘打卡提醒', 'removeReminders')
    .addItem('立即發送今日出勤摘要(測試)', 'sendSummaryNow')
    .addItem('立即發送待審核彙總(加班、補卡)(測試)', 'sendOtDigestNow')
    .addItem('建立/更新 LINE 圖文選單', 'setupRichMenus')
    .addToUi();
}

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const list = (vals) => SpreadsheetApp.newDataValidation().requireValueInList(vals).build();
  let s = ss.getSheetByName(SHEET.SET);
  if (!s) { s = ss.insertSheet(SHEET.SET); s.getRange(1, 1, DEFAULT_SETTINGS.length, 2).setValues(DEFAULT_SETTINGS); s.setColumnWidth(1, 300); s.getRange('B:B').setNumberFormat('@'); }
  const make = (name, head, fn) => {
    let sh = ss.getSheetByName(name);
    if (!sh) { sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1); sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#fde9d9'); if (fn) fn(sh); }
  };
  make(SHEET.EMP, HEAD.EMP, (sh) => {
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('D2:D500').setDataValidation(list(['中文', '印尼', '越南']));
    sh.getRange('E2:E500').setDataValidation(list(['員工', '主管']));
    sh.getRange('H2:H500').setDataValidation(list(['待核准', '核准', '停用']));
  });
  make(SHEET.LOG, HEAD.LOG);
  sh_(SHEET.FIX); sh_(SHEET.ANN);
  make(SHEET.OT, HEAD.OT, (sh) => sh.getRange('I2:I2000').setDataValidation(list(['待審核', '核准', '退回', '取消'])));
  make(SHEET.LV, HEAD.LV, (sh) => sh.getRange('J2:J2000').setDataValidation(list(['待審核', '初審通過', '核准', '退回', '取消'])));
  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);
  try { SpreadsheetApp.getUi().alert('工作表已建立。\n1. 到「設定」填入工廠經緯度與 LINE Login Channel ID。\n2. 到「員工」填入編號、姓名、部門、語言、角色(主管/員工)。'); } catch (e) { Logger.log('工作表已建立'); }
}

function settings_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET.SET);
  const rows = sh.getDataRange().getValues();
  const keyOf = (v) => String(v).replace(/[((].*$/, '').trim();
  const m = {}; rows.forEach((r) => (m[keyOf(r[0])] = r[1]));
  DEFAULT_SETTINGS.forEach(([k, v]) => { if (!(keyOf(k) in m)) { sh.appendRow([k, v]); m[keyOf(k)] = v; } });  // 舊版設定表自動補上新項目
  const names = (v) => String(v || '').split(/[,,、\s]+/).map((x) => x.trim()).filter(Boolean);
  return {
    lat: Number(m['工廠緯度']), lng: Number(m['工廠經度']),
    radius: Number(m['打卡範圍']) || 200,
    channelId: String(m['LINE Login Channel ID'] || '').trim(),
    token: String(m['LINE 訊息 Channel Access Token'] || '').trim(),
    dupMin: Number(m['重複打卡間隔']) || 1,
    countUnapprovedOT: String(m['未核准加班是否計入'] || '否').trim() === '是',
    endTime: normHM_(m['下班時間']) || '17:00',
    otApprovers: names(m['加班審核人']), leaveApprovers: names(m['請假審核人']), leaveFirst: names(m['請假初審人']), otViewers: names(m['加班檢視人']),
    fixApprovers: names(m['補卡審核人']), remindFrom: normDate_(m['忘打卡提醒開始日']) || '2026/12/27',
    remindIn: normHM_(m['上班未打卡提醒時間']), remindOut: normHM_(m['下班未打卡提醒時間']), digestAt: normHM_(m['每日缺卡清單時間']), digestTo: names(m['缺卡清單通知']),
    startTime: normHM_(m['上班時間']) || '08:00', ovn: normHM_(m['跨夜下班歸前一天']) || '05:00', summaryAt: normHM_(m['今日出勤摘要時間']), menuSup: names(m['主管選單人員'] === undefined ? '莊素女,周文國' : m['主管選單人員']), consentOn: String(m['特休延休同意書'] || '關').trim() === '開', carryUntil: m['去年未休期限'] === undefined ? '2027/06/30' : normDate_(m['去年未休期限']), noOT: names(m['不算加班人員'] === undefined ? '莊素女,吳建康' : m['不算加班人員']), quotaTo: names(m['訊息額度警示通知'] === undefined ? '周文國' : m['訊息額度警示通知']), otDigestAt: m['加班待審核彙總時間'] === undefined ? '20:00' : normHM_(m['加班待審核彙總時間']), summaryTo: names(m['今日出勤摘要通知']), statExclude: names(m['出勤統計排除']), restOtRemind: String(m['打卡時提醒申請加班'] || '是').trim() !== '否',
    holidays: new Set(String(m['國定假日'] || '').split(/[,,\s]+/).map(normDate_).filter(Boolean)),
  };
}

/* ---------- 網頁 API(LIFF 頁面呼叫) ---------- */
function doPost(e) {
  return ContentService.createTextOutput(JSON.stringify(handle_(e.postData.contents))).setMimeType(ContentService.MimeType.JSON);
}

// 手機 LINE 瀏覽器用 JSONP(GET + callback)呼叫,避開跨網域限制
function doGet(e) {
  const p = e && e.parameter || {};
  if (!p.p) return ContentService.createTextOutput('佳麗果物 LINE 打卡系統運作中');
  const cb = /^[A-Za-z_$][\w$]{0,40}$/.test(p.cb || '') ? p.cb : 'callback';
  return ContentService.createTextOutput(cb + '(' + JSON.stringify(handle_(p.p)) + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function handle_(text) {
  let out;
  try {
    const req = JSON.parse(text);
    const cfg = settings_();
    const uid = verifyIdToken_(req.idToken, cfg.channelId);
    const A = {
      status: () => status_(uid),
      register: () => register_(uid, req),
      consent: () => consent_(uid, req),
      punch: () => punch_(uid, req, cfg),
      requestOT: () => requestOT_(uid, req, cfg),
      requestLeave: () => requestLeave_(uid, req, cfg),
      cancel: () => cancel_(uid, req),
      pending: () => pendingList_(uid),
      review: () => review_(uid, req, cfg),
      slips: () => mySlips_(uid, req),
      requestFix: () => requestFix_(uid, req, cfg),
      attendance: () => attendance_(uid, req, cfg),
      teamDay: () => teamDay_(uid, req, cfg),
    };
    out = A[req.action] ? A[req.action]() : { ok: false, code: 'bad_action' };
  } catch (err) {
    out = { ok: false, code: 'error', message: String((err && err.message) || err) };
  }
  return out;
}

// 向 LINE 驗證 ID token,取得使用者 ID(避免有人偽造身分)
function verifyIdToken_(idToken, channelId) {
  if (!idToken) throw new Error('no_token');
  if (!channelId) throw new Error('設定缺少 LINE Login Channel ID');
  const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post', payload: { id_token: idToken, client_id: channelId }, muteHttpExceptions: true,
  });
  const j = JSON.parse(res.getContentText());
  if (res.getResponseCode() !== 200 || !j.sub) throw new Error('token_invalid');
  return j.sub;
}

/* ---------- 員工 ---------- */
function sh_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  const head = name === SHEET.FIX ? HEAD.FIX : name === SHEET.ANN ? HEAD.ANN : null;
  if (!sh && head) {  // 新功能的工作表:第一次用到時自動建立
    sh = ss.insertSheet(name); sh.appendRow(head); sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, head.length).setFontWeight('bold').setBackground('#fde9d9');
    if (name === SHEET.FIX) sh.getRange('I2:I2000').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['待審核', '核准', '退回', '取消']).build());
    if (name === SHEET.ANN) { sh.getRange('A:B').setNumberFormat('@'); sh.setColumnWidths(3, 3, 320); }
  }
  return sh;
}
function empRows_() {
  const sh = sh_(SHEET.EMP);
  if (String(sh.getRange(1, E.al + 1).getValue()) === '') sh.getRange(1, E.al + 1, 1, 2).setValues([['特休剩餘(天)', '特休計算至']]).setFontWeight('bold').setBackground('#fde9d9');  // 舊表補欄位
  if (String(sh.getRange(1, E.alCarry + 1).getValue()) === '') sh.getRange(1, E.alCarry + 1).setValue('去年未休(天)').setFontWeight('bold').setBackground('#fde9d9');
  return sh.getDataRange().getValues().slice(1).map((r, i) => ({
    row: i + 2, id: String(r[E.id]).trim(), name: String(r[E.name]).trim(), dept: String(r[E.dept]).trim(),
    lang: String(r[E.lang]).trim(), role: String(r[E.role]).trim(), rest: String(r[E.rest] || '六,日'),
    uid: String(r[E.uid]).trim(), state: String(r[E.state]).trim(),
    al: r[E.al] === '' || r[E.al] === undefined || r[E.al] === null || isNaN(Number(r[E.al])) ? null : Number(r[E.al]), alAsOf: normDate_(r[E.alAsOf]),
    alCarry: r[E.alCarry] === '' || r[E.alCarry] === undefined || r[E.alCarry] === null || isNaN(Number(r[E.alCarry])) ? 0 : Number(r[E.alCarry]),
  })).filter((r) => r.id || r.name);
}

/* ---------- 特休剩餘 ----------
 * 員工表:「特休剩餘(天)」= 今年的特休、「去年未休(天)」= 去年沒休完的天數,兩個都是到「特休計算至」那天為止的剩餘。
 * 去年未休要在「設定 去年未休期限」(例如 2027/06/30)以前休完,過了期限就不能再請(由薪資系統折現)。
 * 扣的順序:依請假日期,期限內的特休先扣去年未休,扣完或過了期限再扣今年的。每 8 小時算 1 天,休假日不算。 */
function leaveDays_(emp, from, to, hours, after, cfg) {
  return leaveDayList_(emp, from, to, hours, after, cfg).reduce((a, x) => a + x.d, 0);
}
function leaveDayList_(emp, from, to, hours, after, cfg) {
  const out = [];
  for (let t = new Date(from.replace(/\//g, '-') + 'T12:00:00+08:00'); ; t = new Date(t.getTime() + 86400000)) {
    const ds = Utilities.formatDate(t, TZ, 'yyyy/MM/dd'); if (ds > to) break;
    if ((!after || ds > after) && !isRestDay_(emp, ds, cfg)) out.push({ ds, d: hours / 8 });
  }
  return out;
}
// 依日期分配:回傳去年未休、今年各用了多少,以及可用剩餘
function alAlloc_(emp, cfg, extra) {
  const days = [];
  reqRows_(SHEET.LV).filter((r) => r.empId === emp.id && r.leaveType === '特休' && (r.state === '核准' || r.state === '待審核' || r.state === '初審通過'))
    .forEach((r) => days.push(...leaveDayList_(emp, r.from, r.to, r.hours, emp.alAsOf, cfg)));
  if (extra) days.push(...extra);
  days.sort((a, b) => a.ds.localeCompare(b.ds));
  const dl = cfg.carryUntil;
  let carry = emp.alCarry || 0, cur = emp.al || 0, usedCarry = 0, usedCur = 0;
  days.forEach((x) => {
    let need = x.d;
    if (dl && x.ds <= dl && carry > 0) { const u = Math.min(carry, need); carry -= u; usedCarry += u; need -= u; }
    cur -= need; usedCur += need;
  });
  const today = now_().slice(0, 10), expired = !dl || today > dl;
  const r2 = (n) => Math.round(n * 100) / 100;
  const carryRemain = expired ? 0 : r2(carry);
  return { carryRemain, curRemain: r2(cur), remain: r2(carryRemain + cur), usedCarry: r2(usedCarry), usedCur: r2(usedCur), minCur: cur };
}
function alInfo_(emp, cfg) {
  if (emp.al === null && !emp.alCarry) return null;
  const a = alAlloc_(emp, cfg);
  return { base: (emp.al || 0) + (emp.alCarry || 0), asOf: emp.alAsOf, used: r2_(a.usedCarry + a.usedCur), remain: a.remain,
    carry: emp.alCarry ? a.carryRemain : null, cur: a.curRemain, carryUntil: cfg.carryUntil };
}
// 從「特休計算至」到某一天為止,已經用掉多少去年未休
function usedCarryUpTo_(emp, cfg, upTo) {
  const days = [];
  reqRows_(SHEET.LV).filter((r) => r.empId === emp.id && r.leaveType === '特休' && (r.state === '核准' || r.state === '待審核' || r.state === '初審通過'))
    .forEach((r) => days.push(...leaveDayList_(emp, r.from, r.to, r.hours, emp.alAsOf, cfg).filter((x) => x.ds <= upTo)));
  days.sort((a, b) => a.ds.localeCompare(b.ds));
  let carry = emp.alCarry || 0, used = 0;
  days.forEach((x) => { if (cfg.carryUntil && x.ds <= cfg.carryUntil && carry > 0) { const u = Math.min(carry, x.d); carry -= u; used += u; } });
  return used;
}
/* ---------- 特休延休同意書 ----------
 * 「設定 特休延休同意書」= 開 時,有去年未休天數的員工在打卡頁會看到同意書(員工自己的語言),選「同意」或「不同意」。
 * 回覆寫進「特休同意」工作表,員工表 M 欄顯示最新回覆。天數比上次回覆時多(管理者改過)就要重新回覆。不用 LINE 推播。 */
const CONSENT_VER = '2027-01';
const CONSENT_HEAD = ['時間', '編號', '姓名', '去年未休(天)', '休完期限', '回覆', '語言', '同意書版本'];
function consentSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName('特休同意');
  if (!sh) { sh = ss.insertSheet('特休同意'); sh.appendRow(CONSENT_HEAD); sh.getRange(1, 1, 1, CONSENT_HEAD.length).setFontWeight('bold'); }
  return sh;
}
function consentInfo_(emp, cfg) {
  if (!cfg.consentOn || !(emp.alCarry > 0)) return null;
  const rows = consentSheet_().getDataRange().getValues().slice(1).filter((r) => String(r[1]) === emp.id && String(r[7]) === CONSENT_VER);
  const last = rows[rows.length - 1];
  const answered = last && Number(last[3]) >= emp.alCarry ? String(last[5]) : '';
  return { days: emp.alCarry, until: cfg.carryUntil, answered, ver: CONSENT_VER };
}
function consent_(uid, req) {
  const { emp, err } = approved_(uid); if (err) return err;
  const cfg = settings_(), info = consentInfo_(emp, cfg);
  if (!info) return { ok: false, code: 'bad_input' };
  const ans = req.agree === true ? '同意' : req.agree === false ? '不同意' : '';
  if (!ans) return { ok: false, code: 'bad_input' };
  return withLock_(() => {
    const t = now_();
    consentSheet_().appendRow([t, "'" + emp.id, emp.name, emp.alCarry, "'" + (cfg.carryUntil || ''), ans, emp.lang || '中文', CONSENT_VER]);
    const esh = sh_(SHEET.EMP);
    if (String(esh.getRange(1, 13).getValue()) === '') esh.getRange(1, 13).setValue('特休延休同意').setFontWeight('bold').setBackground('#fde9d9');
    esh.getRange(emp.row, 13).setValue(`${ans} ${t.slice(0, 10)}`);
    return { ok: true, consent: consentInfo_(me_(uid), cfg) };
  });
}
/* ---------- LINE 圖文選單(下方選單) ----------
 * 按試算表選單「建立/更新 LINE 圖文選單」:
 *   一般員工:8 格選單(預設給所有人)
 *   「設定 主管選單人員」:上方有「我要打卡|管理員」兩個分頁,可以切換
 * 圖片在 GitHub 的 richmenu/ 資料夾。不會用到訊息額度。新的主管綁定 LINE 後,再按一次就好。 */
const RM_IMG = 'https://raw.githubusercontent.com/ericchou1977/jali-punch/main/richmenu/';
function setupRichMenus() {
  const cfg = settings_(), ui = SpreadsheetApp.getUi();
  if (!cfg.token) return ui.alert('設定裡沒有 LINE 訊息 Token。');
  const H = { Authorization: 'Bearer ' + cfg.token };
  const call = (method, url, body, ctype) => {
    const o = { method, muteHttpExceptions: true, headers: H };
    if (body !== undefined) { o.contentType = ctype || 'application/json'; o.payload = ctype ? body : JSON.stringify(body); }
    const r = UrlFetchApp.fetch(url, o), code = r.getResponseCode(), txt = r.getContentText();
    if (code !== 200 && code !== 202) throw new Error(`${method} ${url.replace(/^https:\/\/api(-data)?\.line\.me/, '')} → ${code} ${txt.slice(0, 200)}`);
    return txt ? JSON.parse(txt) : {};
  };
  const uri = (tab) => ({ type: 'uri', uri: LIFF_URL + '?tab=' + tab });
  const TOP = 230, W = 2500, HH = 1686;
  const grid = (cols, rows, acts) => acts.map((a, i) => {
    const w = W / cols, h = (HH - TOP) / rows, c = i % cols, r = Math.floor(i / cols);
    return { bounds: { x: Math.round(c * w), y: Math.round(TOP + r * h), width: Math.round(w), height: Math.round(h) }, action: a };
  });
  const EMP = ['punch', 'att', 'leave', 'ot', 'att', 'mine', 'salary', 'leave'].map(uri);
  const tabs = [
    { bounds: { x: 0, y: 0, width: 1250, height: TOP }, action: { type: 'richmenuswitch', richMenuAliasId: 'jali-punch', data: 'tab=punch' } },
    { bounds: { x: 1250, y: 0, width: 1250, height: TOP }, action: { type: 'richmenuswitch', richMenuAliasId: 'jali-admin', data: 'tab=admin' } }];
  const defs = {
    emp: { img: 'menu_employee.png', areas: grid(4, 2, EMP) },
    supPunch: { img: 'menu_sup_punch.png', areas: tabs.concat(grid(4, 2, EMP)) },
    supAdmin: { img: 'menu_sup_admin.png', areas: tabs.concat(grid(2, 2, ['review', 'team', 'punch', 'leave'].map(uri))) },
  };
  try {
    // 先刪掉之前用這個按鈕建的分頁代號和選單
    ['jali-punch', 'jali-admin'].forEach((alias) => { try { call('delete', 'https://api.line.me/v2/bot/richmenu/alias/' + alias); } catch (e) { /* 第一次建立時還沒有 */ } });
    (call('get', 'https://api.line.me/v2/bot/richmenu/list').richmenus || []).filter((m) => /^jali-/.test(m.name))
      .forEach((m) => call('delete', 'https://api.line.me/v2/bot/richmenu/' + m.richMenuId));
    const ids = {};
    Object.keys(defs).forEach((k) => {
      const d = defs[k];
      ids[k] = call('post', 'https://api.line.me/v2/bot/richmenu', { size: { width: W, height: HH }, selected: true, name: 'jali-' + k, chatBarText: '打卡選單 Menu', areas: d.areas }).richMenuId;
      const img = UrlFetchApp.fetch(RM_IMG + d.img).getBlob();
      call('post', `https://api-data.line.me/v2/bot/richmenu/${ids[k]}/content`, img.getBytes(), 'image/png');
    });
    [['jali-punch', ids.supPunch], ['jali-admin', ids.supAdmin]].forEach(([alias, id]) => {
      call('post', 'https://api.line.me/v2/bot/richmenu/alias', { richMenuAliasId: alias, richMenuId: id });
    });
    call('post', `https://api.line.me/v2/bot/user/all/richmenu/${ids.emp}`);
    const sups = empRows_().filter((e) => e.uid && e.state === '核准' && cfg.menuSup.includes(e.name));
    if (sups.length) call('post', 'https://api.line.me/v2/bot/richmenu/bulk/link', { richMenuId: ids.supPunch, userIds: sups.map((e) => e.uid) });
    const miss = cfg.menuSup.filter((n) => !sups.some((e) => e.name === n));
    ui.alert(`圖文選單建立完成。\n\n一般員工:8 格選單\n主管選單:${sups.map((e) => e.name).join('、') || '(沒有)'}` +
      (miss.length ? `\n\n還沒綁定 LINE 的主管:${miss.join('、')}(綁定後再按一次)` : '') +
      '\n\n請到 LINE 官方帳號後台把原本的圖文選單關掉。手機上要把聊天室關掉再打開才會看到。');
  } catch (e) {
    ui.alert('建立失敗:' + e.message);
  }
}
function r2_(n) { return Math.round(n * 100) / 100; }
function me_(uid) { return empRows_().find((r) => r.uid === uid); }
function approved_(uid) {
  const m = me_(uid);
  if (!m) return { err: { ok: false, code: 'unbound' } };
  if (m.state !== '核准') return { err: { ok: false, code: m.state === '停用' ? 'disabled' : 'pending' } };
  return { emp: m };
}
function langCode_(s) { return s === '印尼' ? 'id' : s === '越南' ? 'vi' : 'zh'; }

function status_(uid) {
  const emp = me_(uid);
  if (!emp) return { ok: true, state: 'unbound' };
  const st = emp.state === '核准' ? 'approved' : emp.state === '停用' ? 'disabled' : 'pending';
  const cfg = settings_();
  const res = { ok: true, state: st, name: emp.name, id: emp.id, lang: langCode_(emp.lang), supervisor: isReviewer_(emp, cfg) };
  if (st === 'approved') {
    res.today = todayPunches_(emp.id);
    res.requests = myRequests_(emp.id);
    if (res.supervisor) res.pendingCount = pendingList_(uid, cfg).items.length;
    res.al = alInfo_(emp, cfg);
    res.notices = notices_();
    res.consent = consentInfo_(emp, cfg);
  }
  return res;
}

// 員工第一次使用:輸入編號 + 姓名,吻合就綁定,狀態設為「待核准」,等管理者在試算表改成「核准」
function register_(uid, req) {
  return withLock_(() => {
    if (me_(uid)) return status_(uid);
    const id = String(req.empId || '').trim(), name = String(req.name || '').replace(/\s/g, '');
    const emp = empRows_().find((r) => r.id === id && r.name.replace(/\s/g, '') === name);
    if (!emp) return { ok: false, code: 'not_found' };
    if (emp.uid) return { ok: false, code: 'already_bound' };
    sh_(SHEET.EMP).getRange(emp.row, E.uid + 1, 1, 3).setValues([[uid, '待核准', now_()]]);
    return { ok: true, state: 'pending', name: emp.name, id: emp.id, lang: langCode_(emp.lang) };
  });
}

/* ---------- 打卡 ---------- */
function punch_(uid, req, cfg) {
  const { emp, err } = approved_(uid); if (err) return err;
  if (req.type === 'auto') req.type = hm_() < cfg.ovn || todayPunches_(emp.id).some((p) => p.type === 'in') ? 'out' : 'in';  // 凌晨感應一律算下班(跨夜加班)  // 感應打卡:今天還沒上班卡就打上班,否則打下班
  const type = req.type === 'out' ? '下班' : '上班';
  const lat = Number(req.lat), lng = Number(req.lng), acc = Math.round(Number(req.accuracy) || 0);
  if (!isFinite(lat) || !isFinite(lng) || (!lat && !lng)) return { ok: false, code: 'no_gps' };
  if (!isFinite(cfg.lat) || !isFinite(cfg.lng) || (!cfg.lat && !cfg.lng)) throw new Error('設定缺少工廠經緯度');
  const dist = Math.round(distance_(lat, lng, cfg.lat, cfg.lng));
  const inRange = dist <= cfg.radius;
  return withLock_(() => {
    const log = sh_(SHEET.LOG), t = now_();
    if (req.src === 'nfc' && String(log.getRange(1, 10).getValue()) === '') log.getRange(1, 10).setValue('方式').setFontWeight('bold');
    if (inRange) {  // 防止連按:同一人同動作在間隔內只記一次
      const last = lastPunch_(log, emp.id, type);
      if (last && new Date() - last < cfg.dupMin * 60000) return { ok: true, dup: true, type: req.type, time: t.slice(11, 16), dist, today: todayPunches_(emp.id) };
    }
    log.appendRow([t, "'" + emp.id, emp.name, type, lat, lng, dist, acc, inRange ? '成功' : '超出範圍', req.src === 'nfc' ? '感應' : '']);
    if (!inRange) return { ok: false, code: 'out_of_range', dist, radius: cfg.radius };
    try { restOtRemind_(emp, cfg, t, type); } catch (e) { /* 提醒失敗不影響打卡 */ }
    return { ok: true, type: req.type, time: t.slice(11, 16), dist, today: todayPunches_(emp.id) };
  });
}

function lastPunch_(log, id, type) {
  const n = log.getLastRow(); if (n < 2) return null;
  const from = Math.max(2, n - 300);
  const v = log.getRange(from, 1, n - from + 1, 9).getValues();
  for (let i = v.length - 1; i >= 0; i--) {
    if (String(v[i][1]) === id && v[i][3] === type && v[i][8] === '成功') return parseTime_(v[i][0]);
  }
  return null;
}

function todayPunches_(id) {
  const log = sh_(SHEET.LOG), n = log.getLastRow(); if (n < 2) return [];
  const today = now_().slice(0, 10), from = Math.max(2, n - 500);
  return log.getRange(from, 1, n - from + 1, 9).getValues()
    .filter((r) => String(r[1]) === id && r[8] === '成功' && fmtTime_(r[0]).slice(0, 10) === today)
    .map((r) => ({ type: r[3] === '下班' ? 'out' : 'in', time: fmtTime_(r[0]).slice(11, 16) }));
}

/* ---------- 加班 / 請假申請 ---------- */
function requestOT_(uid, req, cfg) {
  const { emp, err } = approved_(uid); if (err) return err;
  const date = normDate_(req.date), start = normHM_(req.start) || cfg.endTime, end = normHM_(req.end);
  const content = String(req.content || '').trim().slice(0, 300);
  if (!date || !end) return { ok: false, code: 'bad_input' };
  if (!content) return { ok: false, code: 'need_content' };
  if (end <= start && end > cfg.ovn) return { ok: false, code: 'bad_time' };  // 結束早於開始 = 跨夜,最晚到設定的凌晨時間
  return withLock_(() => {
    const no = nextNo_(SHEET.OT, 'OT');
    sh_(SHEET.OT).appendRow([no, now_(), "'" + emp.id, emp.name, "'" + date, "'" + start, "'" + end, content, '待審核', '', '', '']);
    if (!cfg.otDigestAt) notifyReviewers_(cfg, { kind: 'ot', empId: emp.id }, reviewCard_('ot', '加班申請', emp, [['日期', date], ['時間', `${start}~${end}`], ['內容', content]], no));
    return { ok: true, no, requests: myRequests_(emp.id) };
  });
}

function requestLeave_(uid, req, cfg) {
  const { emp, err } = approved_(uid); if (err) return err;
  const type = LEAVE_TYPES.includes(req.leaveType) ? req.leaveType : '';
  const from = normDate_(req.from), to = normDate_(req.to) || from;
  const hours = Math.min(8, Math.max(0.5, Math.round((Number(req.hours) || 8) * 2) / 2));
  const reason = String(req.reason || '').trim().slice(0, 300);
  if (!type || !from || to < from) return { ok: false, code: 'bad_input' };
  return withLock_(() => {
    if (type === '特休') {  // 超過剩餘特休就擋下
      const al = alInfo_(emp, cfg);
      if (al) {
        const list = leaveDayList_(emp, from, to, hours, '', cfg), need = list.reduce((a, x) => a + x.d, 0);
        const after = alAlloc_(emp, cfg, list);  // 連這次一起分配,今年的不夠(變負數)就擋下
        if (after.minCur < -1e-9) return { ok: false, code: 'al_short', remain: al.remain, need };
      }
    }
    const no = nextNo_(SHEET.LV, 'LV');
    sh_(SHEET.LV).appendRow([no, now_(), "'" + emp.id, emp.name, type, "'" + from, "'" + to, hours, reason, '待審核', '', '', '']);
    notifyReviewers_(cfg, { kind: 'leave', empId: emp.id }, reviewCard_('leave', '請假申請', emp, [['假別', type], ['日期', from + (to !== from ? '~' + to : '')], ['時數', `每日 ${hours} 小時`], ['原因', reason || '-']], no));
    return { ok: true, no, requests: myRequests_(emp.id), al: alInfo_(emp, cfg) };
  });
}

// 員工可以取消自己還沒審核的申請
function cancel_(uid, req) {
  const { emp, err } = approved_(uid); if (err) return err;
  return withLock_(() => {
    const f = findReq_(req.no);
    if (!f || f.empId !== emp.id) return { ok: false, code: 'not_found' };
    if (f.state !== '待審核' && f.state !== '初審通過') return { ok: false, code: 'already_reviewed' };
    f.sh.getRange(f.row, f.stateCol).setValue('取消');
    return { ok: true, requests: myRequests_(emp.id) };
  });
}

function reqRows_(name) {
  const isOT = name === SHEET.OT, sh = sh_(name);
  return sh.getDataRange().getValues().slice(1).map((r, i) => isOT
    ? { kind: 'ot', row: i + 2, no: r[0], applied: fmtTime_(r[1]), empId: String(r[2]), name: r[3], date: normDate_(r[4]), start: normHM_(r[5]), end: normHM_(r[6]), content: r[7], state: r[8], reviewer: r[9], note: r[11] }
    : name === SHEET.FIX
    ? { kind: 'fix', row: i + 2, no: r[0], applied: fmtTime_(r[1]), empId: String(r[2]), name: r[3], date: normDate_(r[4]), action: r[5] === '下班' ? 'out' : 'in', time: normHM_(r[6]), reason: r[7], state: r[8], reviewer: r[9], note: r[11] }
    : { kind: 'leave', row: i + 2, no: r[0], applied: fmtTime_(r[1]), empId: String(r[2]), name: r[3], leaveType: r[4], from: normDate_(r[5]), to: normDate_(r[6]), hours: Number(r[7]), reason: r[8], state: r[9], reviewer: r[10], note: r[12] });
}

function myRequests_(id) {
  const cut = Utilities.formatDate(new Date(Date.now() - 45 * 86400000), TZ, 'yyyy/MM/dd');
  return reqRows_(SHEET.OT).concat(reqRows_(SHEET.LV), reqRows_(SHEET.FIX))
    .filter((r) => r.empId === id && r.applied.slice(0, 10) >= cut)
    .sort((a, b) => (b.applied > a.applied ? 1 : -1)).slice(0, 20)
    .map(({ row, ...r }) => r);
}

// 誰可以審核:加班 = 加班審核人(不能審自己;加班審核人自己的加班由其他主管審),請假 = 請假審核人(可審自己)
// 請假兩關:請假初審人先同意(狀態變「初審通過」),再由請假審核人核准。
// 請假審核人自己的請假、初審人自己的請假,都直接給請假審核人審。
function isReviewer_(m, cfg) { return m.role === '主管' || cfg.fixApprovers.includes(m.name) || cfg.otApprovers.includes(m.name) || cfg.leaveApprovers.includes(m.name) || cfg.leaveFirst.includes(m.name) || cfg.otViewers.includes(m.name); }
function leaveStage_(r, cfg, emps) {
  if (r.state === '初審通過') return 2;
  const requester = emps.find((e) => e.id === r.empId);
  const rn = requester ? requester.name : '';
  if (!cfg.leaveFirst.length || cfg.leaveApprovers.includes(rn) || cfg.leaveFirst.includes(rn)) return 2;
  return 1;
}
function canReview_(m, r, cfg, emps) {
  if (!m || m.state !== '核准') return false;
  if (r.kind === 'leave') {
    if (leaveStage_(r, cfg, emps) === 1) return cfg.leaveFirst.includes(m.name) && r.empId !== m.id;
    return cfg.leaveApprovers.length ? cfg.leaveApprovers.includes(m.name) : (m.role === '主管' && r.empId !== m.id);
  }
  if (r.kind === 'fix') {  // 補卡:補卡審核人審;補卡審核人或請假審核人自己的補卡,由請假審核人審
    const q = emps.find((e) => e.id === r.empId), qn = q ? q.name : '';
    if (cfg.fixApprovers.length && !cfg.fixApprovers.includes(qn) && !cfg.leaveApprovers.includes(qn)) return cfg.fixApprovers.includes(m.name) && r.empId !== m.id;
    return cfg.leaveApprovers.includes(m.name);
  }
  if (r.empId === m.id) return false;
  if (cfg.otApprovers.includes(m.name)) return true;
  const requester = emps.find((e) => e.id === r.empId);
  const requesterIsApprover = requester && cfg.otApprovers.includes(requester.name);
  return m.role === '主管' && (requesterIsApprover || !cfg.otApprovers.length);
}
function pendingList_(uid, cfg) {
  cfg = cfg || settings_();
  const m = me_(uid);
  if (!m || m.state !== '核准' || !isReviewer_(m, cfg)) return { ok: false, code: 'not_supervisor', items: [] };
  const emps = empRows_();
  const items = reqRows_(SHEET.OT).concat(reqRows_(SHEET.LV), reqRows_(SHEET.FIX))
    .filter((r) => (r.state === '待審核' || r.state === '初審通過') && canReview_(m, r, cfg, emps))
    .sort((a, b) => (a.applied > b.applied ? 1 : -1))
    .map(({ row, ...r }) => ({ ...r, canAct: true }));
  // 加班檢視人:看得到所有待審核的加班,以及近 14 天審核過的加班(只能看)
  const watch = [];
  if (cfg.otViewers.includes(m.name)) {
    const cut = Utilities.formatDate(new Date(Date.now() - 14 * 86400000), TZ, 'yyyy/MM/dd');
    const have = new Set(items.map((r) => r.no));
    reqRows_(SHEET.OT).filter((r) => !have.has(r.no) && r.state !== '取消' && (r.state === '待審核' || r.date >= cut))
      .sort((a, b) => (b.date + b.applied > a.date + a.applied ? 1 : -1))
      .forEach(({ row, ...r }) => watch.push({ ...r, canAct: false }));
  }
  return { ok: true, items, watch };
}

function review_(uid, req, cfg) {
  const m = me_(uid);
  if (!m || m.state !== '核准' || !isReviewer_(m, cfg)) return { ok: false, code: 'not_supervisor' };
  return withLock_(() => {
    const f = findReq_(req.no);
    if (!f) return { ok: false, code: 'not_found' };
    if (!canReview_(m, f, cfg, empRows_())) return { ok: false, code: 'not_supervisor' };
    if (f.state !== '待審核' && f.state !== '初審通過') return { ok: false, code: 'already_reviewed' };
    const ok = !!req.approve, note = String(req.note || '').trim().slice(0, 200);
    const emps = empRows_(), target = emps.find((r) => r.id === f.empId);
    if (f.kind === 'leave' && ok && leaveStage_(f, cfg, emps) === 1) {  // 初審同意 → 轉給請假審核人
      f.sh.getRange(f.row, f.stateCol, 1, 4).setValues([['初審通過', m.name, now_(), note]]);
      const nf = { ...f, state: '初審通過' };
      notifyReviewers_(cfg, nf, reviewCard_('leave', '請假待核准', { name: f.name, id: f.empId }, [['假別', f.leaveType], ['日期', f.from + (f.to !== f.from ? '~' + f.to : '')], ['時數', `每日 ${f.hours} 小時`], ['原因', f.reason || '-'], ['初審', `${m.name} 已同意${note ? '（' + note + '）' : ''}`]], f.no));  // 初審同意不通知員工,等最後核准或退回才發一次
      const pl0 = pendingList_(uid, cfg);
      return { ok: true, items: pl0.items, watch: pl0.watch };
    }
    const who = f.state === '初審通過' && f.reviewer ? f.reviewer + '→' + m.name : m.name;
    f.sh.getRange(f.row, f.stateCol, 1, 4).setValues([[ok ? '核准' : '退回', who, now_(), note]]);
    if (target && f.kind === 'leave') pushMsg_(cfg, target.uid, [resultCard_(f, ok ? '核准' : '退回', m.name, note, langCode_(target.lang))]);
    const pl = pendingList_(uid, cfg);
    return { ok: true, items: pl.items, watch: pl.watch };
  });
}

function findReq_(no) {
  no = String(no || '');
  const name = no.startsWith('OT') ? SHEET.OT : no.startsWith('LV') ? SHEET.LV : no.startsWith('MP') ? SHEET.FIX : null;
  if (!name) return null;
  const r = reqRows_(name).find((x) => x.no === no); if (!r) return null;
  return { ...r, sh: sh_(name), stateCol: name === SHEET.LV ? 10 : 9 };
}

function nextNo_(name, prefix) {
  const ym = now_().slice(2, 7).replace('/', '');
  const n = reqRows_(name).filter((r) => String(r.no).startsWith(prefix + ym)).length + 1;
  return `${prefix}${ym}-${String(n).padStart(3, '0')}`;
}

/* ---------- LINE 推播(有填 Channel Access Token 才會發) ---------- */
function notifyReviewers_(cfg, r, text) {
  const emps = empRows_();
  emps.filter((m) => m.uid && canReview_(m, r, cfg, emps)).forEach((m) => typeof text === 'string' ? pushTo_(cfg, m.uid, text) : pushMsg_(cfg, m.uid, [text]));
}
function pushTo_(cfg, to, text) { return pushMsg_(cfg, to, [{ type: 'text', text }]); }

/* ---------- 工具 ---------- */
function withLock_(fn) { const l = LockService.getScriptLock(); l.waitLock(10000); try { return fn(); } finally { l.releaseLock(); } }
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm:ss'); }
function fmtTime_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy/MM/dd HH:mm:ss') : String(v); }
function parseTime_(v) {
  if (v instanceof Date) return v;
  const m = String(v).match(/(\d{4})\/(\d{2})\/(\d{2}) (\d{2}):(\d{2}):(\d{2})/);
  return m ? new Date(`${m[1]}-${m[2]}-${m[3]}T${m[4]}:${m[5]}:${m[6]}+08:00`) : null;
}
function normDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy/MM/dd');
  const m = String(v || '').trim().match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/);
  return m ? `${m[1]}/${m[2].padStart(2, '0')}/${m[3].padStart(2, '0')}` : '';
}
function normHM_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'HH:mm');
  const m = String(v || '').trim().match(/^(\d{1,2}):(\d{2})/);
  return m ? `${m[1].padStart(2, '0')}:${m[2]}` : '';
}
function distance_(lat1, lng1, lat2, lng2) {
  const R = 6371000, rad = Math.PI / 180;
  const dLat = (lat2 - lat1) * rad, dLng = (lng2 - lng1) * rad;
  const a = Math.sin(dLat / 2) ** 2 + Math.cos(lat1 * rad) * Math.cos(lat2 * rad) * Math.sin(dLng / 2) ** 2;
  return 2 * R * Math.asin(Math.sqrt(a));
}
function isRestDay_(emp, date, cfg) {
  if (cfg.holidays.has(date)) return true;
  const wd = '日一二三四五六'[new Date(date.replace(/\//g, '-') + 'T12:00:00+08:00').getDay()];
  return String(emp ? emp.rest : '六,日').includes(wd);
}

/* ---------- 月報匯出 ---------- */
function exportMonthDialog() {
  const ui = SpreadsheetApp.getUi();
  const d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1);
  const def = Utilities.formatDate(d, TZ, 'yyyy-MM');
  const r = ui.prompt('匯出月報', `要匯出哪個月?(格式 yyyy-MM,直接按確定 = ${def})`, ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const ym = (r.getResponseText().trim() || def).replace('/', '-');
  if (!/^\d{4}-\d{2}$/.test(ym)) return ui.alert('月份格式要像 2026-12');
  const res = exportMonth(ym);
  const html = HtmlService.createHtmlOutput(
    `<div style="font-family:sans-serif;font-size:14px"><p>${ym} 月報已建立:打卡 ${res.punchRows} 筆、核准加班 ${res.otRows} 筆、核准請假 ${res.leaveRows} 筆、核准補卡 ${res.fixRows} 筆(已併進打卡時間)。</p>` +
    (res.capped ? `<p>有 ${res.capped} 天的加班沒有核准,簽退時間已改成下班時間(或該天不列入),明細在「加班調整」工作表。</p>` : '') +
    `<p><a href="${res.url}" target="_blank">按這裡下載 Excel 檔</a>,再到薪資系統「打卡匯入」匯入即可。</p></div>`
  ).setWidth(420).setHeight(200);
  ui.showModalDialog(html, '匯出完成');
}

/**
 * 「打卡」工作表:每人每天一列,欄位與薪資系統的打卡匯入相同(部門|編號|姓名|日期|簽到時間|簽退時間)。
 *   簽到 = 當天最早的「上班」打卡,簽退 = 當天最晚的「下班」打卡。
 *   設定「未核准加班是否計入」= 否 時:
 *     上班日沒有核准加班 → 簽退晚於下班時間就改成下班時間;有核准 → 簽退最晚到核准的結束時間。
 *     休假日(固定休假日、國定假日)沒有核准加班 → 這天不列入。
 * 另附「核准加班」「核准請假」「加班調整」工作表給您對照。回傳 Excel 下載網址與筆數。
 */
function exportMonth(ym) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), cfg = settings_();
  const ymS = ym.replace('-', '/');
  const emps = {}; empRows_().forEach((r) => (emps[r.id] = r));
  const days = {};
  sh_(SHEET.LOG).getDataRange().getValues().slice(1).forEach((r) => {
    if (r[8] !== '成功') return;
    const w = workOf_(fmtTime_(r[0]), r[3], cfg); if (w.date.slice(0, 7) !== ymS) return;
    const id = String(r[1]), key = id + '|' + w.date, hms = w.hms;
    const d = days[key] || (days[key] = { id, name: r[2], date: w.date, in: '', out: '' });
    if (r[3] === '上班') { if (!d.in || hms < d.in) d.in = hms; } else if (!d.out || hms > d.out) d.out = hms;
  });
  const fixes = reqRows_(SHEET.FIX).filter((r) => r.state === '核准' && r.date.slice(0, 7) === ymS);
  fixes.forEach((r) => {  // 核准的補卡併進當天的上下班時間
    const key = r.empId + '|' + r.date, hms = (r.action === 'out' ? extHM_(r.time, cfg) : r.time) + ':00';
    const d = days[key] || (days[key] = { id: r.empId, name: r.name, date: r.date, in: '', out: '' });
    if (r.action === 'in') { if (!d.in || hms < d.in) d.in = hms; } else if (!d.out || hms > d.out) d.out = hms;
  });
  const ot = reqRows_(SHEET.OT).filter((r) => r.state === '核准' && r.date.slice(0, 7) === ymS);
  const otBy = {}; ot.forEach((r) => { const k = r.empId + '|' + r.date; if (!otBy[k] || extHM_(r.end, cfg) > extHM_(otBy[k].end, cfg)) otBy[k] = r; });
  const adjust = [];
  const punchRows = [];
  Object.values(days).sort((a, b) => (a.id + a.date).localeCompare(b.id + b.date)).forEach((d) => {
    const emp = emps[d.id], k = d.id + '|' + d.date, appr = otBy[k];
    let out = d.out;
    if (!cfg.countUnapprovedOT) {
      if (isRestDay_(emp, d.date, cfg) && !appr) { adjust.push([d.id, d.name, d.date, d.in, d.out, '休假日未核准加班,不列入']); return; }
      const limit = appr ? extHM_(appr.end, cfg) + ':00' : (isRestDay_(emp, d.date, cfg) ? '' : cfg.endTime + ':00');
      if (limit && out && out > limit) { adjust.push([d.id, d.name, d.date, d.in, d.out, `簽退改為 ${showHM_(limit)}(${appr ? '核准加班到此' : '未核准加班'})`]); out = limit; }
    }
    punchRows.push([(emp || {}).dept || '', d.id, (emp || {}).name || d.name, d.date, d.in, out]);
  });
  const leave = [];
  reqRows_(SHEET.LV).filter((r) => r.state === '核准').forEach((r) => {
    for (let t = new Date(r.from.replace(/\//g, '-') + 'T12:00:00+08:00'); ; t = new Date(t.getTime() + 86400000)) {
      const ds = Utilities.formatDate(t, TZ, 'yyyy/MM/dd'); if (ds > r.to) break;
      if (ds.slice(0, 7) === ymS && !isRestDay_(emps[r.empId], ds, cfg)) leave.push([r.empId, r.name, ds, r.leaveType, r.hours, r.reason, r.no, r.reviewer]);
    }
  });
  leave.sort((a, b) => (a[0] + a[2]).localeCompare(b[0] + b[2]));

  const out = SpreadsheetApp.create(`LINE打卡月報_${ym}`);
  const put = (sh, head, rows) => {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    if (rows.length) sh.getRange(2, 1, rows.length, head.length).setNumberFormat('@').setValues(rows.map((r) => r.map(String)));
    sh.setFrozenRows(1);
  };
  const s1 = out.getSheets()[0]; s1.setName('打卡');
  put(s1, ['部門', '編號', '姓名', '日期', '簽到時間', '簽退時間'], punchRows);
  put(out.insertSheet('核准加班'), ['編號', '姓名', '加班日期', '開始', '結束', '加班內容', '單號', '審核人'],
    ot.map((r) => [r.empId, r.name, r.date, r.start, r.end, r.content, r.no, r.reviewer]));
  put(out.insertSheet('核准請假'), ['編號', '姓名', '請假日', '假別', '時數', '原因', '單號', '審核人'], leave);
  put(out.insertSheet('加班調整'), ['編號', '姓名', '日期', '原始上班', '原始下班', '調整'], adjust);
  put(out.insertSheet('核准補卡'), ['編號', '姓名', '日期', '動作', '時間', '原因', '單號', '審核人'],
    fixes.map((r) => [r.empId, r.name, r.date, r.action === 'in' ? '上班' : '下班', r.time, r.reason, r.no, r.reviewer]));
  const file = DriveApp.getFileById(out.getId());
  const parents = DriveApp.getFileById(ss.getId()).getParents();
  if (parents.hasNext()) file.moveTo(parents.next());
  SpreadsheetApp.flush();
  return { url: `https://docs.google.com/spreadsheets/d/${out.getId()}/export?format=xlsx`, punchRows: punchRows.length, otRows: ot.length, leaveRows: leave.length, fixRows: fixes.length, capped: adjust.length };
}


/* ---------- 薪資單(員工在 LINE 打卡頁查看自己的) ---------- */
function slipSheets_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sl = ss.getSheetByName(SHEET.SLIP);
  if (!sl) { sl = ss.insertSheet(SHEET.SLIP); sl.appendRow(SLIP_HEAD); sl.setFrozenRows(1); sl.getRange('A:C').setNumberFormat('@'); }
  let pb = ss.getSheetByName(SHEET.PUB);
  if (!pb) { pb = ss.insertSheet(SHEET.PUB); pb.appendRow(['月份', '發布時間', '人數', '發布者']); pb.setFrozenRows(1); pb.getRange('A:A').setNumberFormat('@'); }
  return { sl, pb };
}
function ymOf_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ, 'yyyy-MM');
  const m = String(v || '').match(/(\d{4})\D?(\d{1,2})/); return m ? `${m[1]}-${m[2].padStart(2, '0')}` : '';
}
function publishedMonths_() {
  const { pb } = slipSheets_();
  return pb.getDataRange().getValues().slice(1).map((r) => ymOf_(r[0])).filter(Boolean);
}

function uploadSlipDialog() {
  const html = HtmlService.createHtmlOutput(`
<div style="font-family:sans-serif;font-size:14px;line-height:1.6">
  <p>選擇薪資系統匯出的「LINE薪資單_年-月.xlsx」,按「上傳並發布」。<br>同一個月重新上傳會取代舊的。</p>
  <input type="file" id="f" accept=".xlsx,.xls"><br><br>
  <button id="b" style="font-size:15px;padding:6px 16px">上傳並發布</button>
  <p id="m" style="color:#a33"></p>
</div>
<script src="https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js"></script>
<script>
document.getElementById('b').onclick = function () {
  var f = document.getElementById('f').files[0], m = document.getElementById('m');
  if (!f) { m.textContent = '請先選擇檔案'; return; }
  m.style.color = '#555'; m.textContent = '讀取中…'; this.disabled = true; var btn = this;
  var rd = new FileReader();
  rd.onload = function () {
    try {
      var wb = XLSX.read(new Uint8Array(rd.result), { type: 'array' });
      var sn = wb.SheetNames.indexOf('LINE薪資單') >= 0 ? 'LINE薪資單' : wb.SheetNames[0];
      var rows = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: '' });
      m.textContent = '上傳中…';
      google.script.run.withSuccessHandler(function (r) { m.style.color = '#1f6e3f'; m.innerHTML = r; })
        .withFailureHandler(function (e) { m.style.color = '#a33'; m.textContent = e.message; btn.disabled = false; }).uploadSlips(rows);
    } catch (e) { m.style.color = '#a33'; m.textContent = '檔案讀取失敗:' + e.message; btn.disabled = false; }
  };
  rd.readAsArrayBuffer(f);
};
</script>`).setWidth(460).setHeight(260);
  SpreadsheetApp.getUi().showModalDialog(html, '上傳並發布薪資單');
}

// 由上傳視窗呼叫:寫入「薪資單」、記錄發布、通知員工
function uploadSlips(rows) {
  if (!rows || rows.length < 2) throw new Error('檔案裡沒有資料');
  const h = rows[0].map((x) => String(x).trim());
  const idx = SLIP_HEAD.map((k) => h.indexOf(k));
  if (idx.some((i) => i < 0)) throw new Error('欄位不對,請使用薪資系統「匯出 LINE 薪資單」產生的檔案');
  const data = rows.slice(1).map((r) => idx.map((i) => r[i])).filter((r) => r[0] && (r[1] || r[2]));
  data.forEach((r) => { r[0] = ymOf_(r[0]); r[1] = String(r[1]).trim(); r[2] = String(r[2]).trim(); });
  const months = [...new Set(data.map((r) => r[0]))];
  if (months.length !== 1) throw new Error('一個檔案只能有一個月份,目前有:' + months.join('、'));
  const ym = months[0];
  return withLock_(() => {
    const { sl, pb } = slipSheets_();
    const all = sl.getDataRange().getValues();
    const keep = all.slice(1).filter((r) => ymOf_(r[0]) !== ym);
    sl.getRange(2, 1, Math.max(sl.getLastRow() - 1, 1), SLIP_HEAD.length).clearContent();
    const out = keep.concat(data);
    if (out.length) sl.getRange(2, 1, out.length, SLIP_HEAD.length).setValues(out.map((r) => r.map((v) => (v === null || v === undefined ? '' : v))));
    const people = [...new Set(data.map((r) => r[1] || r[2]))].length;
    const pubRows = pb.getDataRange().getValues();
    const at = pubRows.findIndex((r, i) => i > 0 && ymOf_(r[0]) === ym);
    const rec = ["'" + ym, now_(), people, Session.getActiveUser().getEmail() || ''];
    if (at > 0) pb.getRange(at + 1, 1, 1, 4).setValues([rec]); else pb.appendRow(rec);
    // 依薪資單的「剩餘特休天數」更新員工表的特休剩餘(只會用較新的月份覆蓋)
    const [yy, mm] = ym.split('-').map(Number);
    const asOf = Utilities.formatDate(new Date(yy, mm, 0, 12), TZ, 'yyyy/MM/dd');
    const esh = sh_(SHEET.EMP);
    let alUpd = 0;
    empRows_().forEach((e) => {
      if (e.alAsOf && e.alAsOf > asOf) return;  // 只用較新的月份覆蓋
      const num = (re) => { const x = data.find((y) => y[2] === e.name && re.test(String(y[5])) && y[8] !== '' && !isNaN(Number(y[8]))); return x ? Number(x[8]) : null; };
      // 薪資系統 V28:「剩餘特休天數」= 合計;1~6 月另有「其中 2026 未休完剩餘(6/30 前休完)」
      const total = num(/^(?!.*(其中|未休完|折現)).*(剩餘特休|特休剩餘)/);
      const carryRow = num(/其中.*未休完剩餘|未休完剩餘/);
      let cur = null, carry = null;
      if (total !== null) {
        if (carryRow !== null) carry = carryRow;
        else if (cfg.carryUntil && asOf > cfg.carryUntil) carry = 0;  // 過了期限:剩下的已由薪資系統折現
        else carry = Math.max(0, r2_((e.alCarry || 0) - usedCarryUpTo_(e, cfg, asOf)));  // 薪資單沒列出來:自己推算
        cur = r2_(total - carry);
      }
      if (cur === null && carry === null) return;
      if (cur !== null) esh.getRange(e.row, E.al + 1).setValue(cur);
      if (carry !== null) esh.getRange(e.row, E.alCarry + 1).setValue(carry);
      esh.getRange(e.row, E.alAsOf + 1).setValue("'" + asOf); alUpd++;
    });
    // 通知有綁定 LINE 的員工(設定裡有填 Channel Access Token 才會發)
    const cfg = settings_(), [y, mo] = ym.split('-');
    const ids = new Set(data.map((r) => r[1])), names = new Set(data.map((r) => r[2]));
    const msg = { zh: `您的 ${y}年${+mo}月 薪資單已發布，請點下方選單「打卡」→「薪資單」查看。`,
      id: `Slip gaji ${mo}/${y} sudah terbit. Tekan menu "打卡" di bawah → "Slip Gaji".`,
      vi: `Phiếu lương tháng ${mo}/${y} đã phát hành. Nhấn menu "打卡" bên dưới → "Phiếu lương".` };
    let sent = 0;
    empRows_().filter((e) => e.uid && e.state === '核准' && (ids.has(e.id) || names.has(e.name))).forEach((e) => {
      if (cfg.token && pushMsg_(cfg, e.uid, [slipCard_(langCode_(e.lang), y, mo, msg[langCode_(e.lang)])]).ok) sent++;
    });
    return `已發布 ${ym} 薪資單,共 ${people} 人。` + (alUpd ? `<br>已更新 ${alUpd} 人的特休剩餘天數。` : '') + (cfg.token ? `<br>已用 LINE 通知 ${sent} 位員工。` : '<br>(設定裡沒有填 LINE 訊息 Token,所以沒有發通知,員工打開打卡頁「薪資單」就看得到。)') + '<br>可以關閉這個視窗了。';
  });
}

function unpublishSlipDialog() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('取消發布', '要取消哪個月的薪資單?(格式 yyyy-MM)員工將看不到該月,資料仍保留。', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  const ym = ymOf_(r.getResponseText());
  const { pb } = slipSheets_();
  const v = pb.getDataRange().getValues();
  for (let i = v.length - 1; i >= 1; i--) if (ymOf_(v[i][0]) === ym) pb.deleteRow(i + 1);
  ui.alert(`${ym} 已取消發布。要重新發布,再上傳一次即可。`);
}

// API:回傳自己已發布月份的薪資單(最近 12 個月)
function mySlips_(uid, req) {
  const { emp, err } = approved_(uid); if (err) return err;
  const pub = new Set(publishedMonths_());
  const { sl } = slipSheets_();
  const rows = sl.getDataRange().getValues().slice(1)
    .map((r) => ({ ym: ymOf_(r[0]), id: String(r[1]).trim(), name: String(r[2]).trim(), sec: String(r[3]), ord: Number(r[4]) || 0,
      zh: String(r[5]), id_: String(r[6]), vi: String(r[7]), v: r[8], unit: String(r[9]) }))
    .filter((r) => pub.has(r.ym) && (r.id ? r.id === emp.id && r.name === emp.name || r.name === emp.name : r.name === emp.name));
  const months = [...new Set(rows.map((r) => r.ym))].sort().reverse().slice(0, 12);
  const want = months.includes(req.month) ? req.month : months[0];
  const lines = rows.filter((r) => r.ym === want).sort((a, b) => a.ord - b.ord)
    .map((r) => ({ sec: r.sec, zh: r.zh, id: r.id_, vi: r.vi, v: r.v instanceof Date ? fmtTime_(r.v) : r.v, unit: r.unit }));
  return { ok: true, months, month: want || '', name: emp.name, empId: emp.id, dept: emp.dept, lines };
}


/* ---------- 補卡申請 ---------- */
function requestFix_(uid, req, cfg) {
  const { emp, err } = approved_(uid); if (err) return err;
  const date = normDate_(req.date), action = req.act === 'out' ? 'out' : 'in', time = normHM_(req.time);
  const reason = String(req.reason || '').trim().slice(0, 300);
  if (!date || !time) return { ok: false, code: 'bad_input' };
  if (!reason) return { ok: false, code: 'need_reason' };
  const today = now_().slice(0, 10), oldest = Utilities.formatDate(new Date(Date.now() - 31 * 86400000), TZ, 'yyyy/MM/dd');
  if (date > today || date < oldest) return { ok: false, code: 'fix_range' };
  return withLock_(() => {
    if (reqRows_(SHEET.FIX).some((r) => r.empId === emp.id && r.date === date && r.action === action && (r.state === '待審核' || r.state === '核准'))) return { ok: false, code: 'fix_dup' };
    const no = nextNo_(SHEET.FIX, 'MP'), act = action === 'in' ? '上班' : '下班';
    sh_(SHEET.FIX).appendRow([no, now_(), "'" + emp.id, emp.name, "'" + date, act, "'" + time, reason, '待審核', '', '', '']);
    if (!cfg.otDigestAt) notifyReviewers_(cfg, { kind: 'fix', empId: emp.id }, reviewCard_('fix', '補卡申請', emp, [['日期', date], ['補', `${act}卡 ${time}`], ['原因', reason]], no));
    return { ok: true, no, requests: myRequests_(emp.id) };
  });
}

/* ---------- 我的出勤:某月每天的上下班、補卡、請假、核准加班 ---------- */
function attendance_(uid, req, cfg) {
  const { emp: me, err } = approved_(uid); if (err) return err;
  let emp = me;
  if (req.empId && req.empId !== me.id) {  // 主管查看某位員工
    if (!isReviewer_(me, cfg)) return { ok: false, code: 'not_supervisor' };
    emp = empRows_().find((e) => e.id === String(req.empId));
    if (!emp) return { ok: false, code: 'not_found' };
  }
  const now = now_(), today = now.slice(0, 10), curYm = now.slice(0, 7);
  const months = [0, 1, 2].map((k) => { const d = new Date(+curYm.slice(0, 4), +curYm.slice(5, 7) - 1 - k, 15); return Utilities.formatDate(d, TZ, 'yyyy/MM'); });
  const ym = months.includes(String(req.month || '').replace('-', '/')) ? String(req.month).replace('-', '/') : curYm;
  const days = {};
  const day = (ds) => days[ds] || (days[ds] = { date: ds, in: '', out: '', fixIn: null, fixOut: null, leave: [], ot: [] });
  sh_(SHEET.LOG).getDataRange().getValues().slice(1).forEach((r) => {
    if (String(r[1]) !== emp.id || r[8] !== '成功') return;
    const w = workOf_(fmtTime_(r[0]), r[3], cfg); if (w.date.slice(0, 7) !== ym) return;
    const d = day(w.date), hm = w.hms.slice(0, 5);
    if (r[3] === '上班') { if (!d.in || hm < d.in) d.in = hm; } else if (!d.out || hm > d.out) d.out = hm;
  });
  Object.values(days).forEach((d) => { d.out = showHM_(d.out); });
  reqRows_(SHEET.FIX).filter((r) => r.empId === emp.id && r.date.slice(0, 7) === ym && (r.state === '核准' || r.state === '待審核'))
    .forEach((r) => { day(r.date)[r.action === 'in' ? 'fixIn' : 'fixOut'] = { time: r.action === 'out' ? showHM_(extHM_(r.time, cfg)) : r.time, state: r.state }; });
  reqRows_(SHEET.OT).filter((r) => r.empId === emp.id && r.date.slice(0, 7) === ym && (r.state === '核准' || r.state === '待審核'))
    .forEach((r) => { if (r.state === '核准') day(r.date).ot.push(r.start + '~' + r.end); else day(r.date).otPend = true; });
  reqRows_(SHEET.LV).filter((r) => r.empId === emp.id && ['核准', '待審核', '初審通過'].includes(r.state)).forEach((r) => {
    for (let t = new Date(r.from.replace(/\//g, '-') + 'T12:00:00+08:00'); ; t = new Date(t.getTime() + 86400000)) {
      const ds = Utilities.formatDate(t, TZ, 'yyyy/MM/dd'); if (ds > r.to) break;
      if (ds.slice(0, 7) === ym && !isRestDay_(emp, ds, cfg)) day(ds).leave.push({ type: r.leaveType, hours: r.hours, state: r.state });
    }
  });
  const list = [];
  const last = new Date(+ym.slice(0, 4), +ym.slice(5, 7), 0).getDate();
  for (let i = 1; i <= last; i++) {
    const ds = `${ym}/${String(i).padStart(2, '0')}`; if (ds > today) break;
    const d = day(ds), rest = isRestDay_(emp, ds, cfg);
    if (rest && !d.in && !d.out && !d.leave.length && !d.ot.length && !d.fixIn && !d.fixOut) continue;
    const leaveH = d.leave.reduce((a, x) => a + x.hours, 0);
    const hasIn = d.in || d.fixIn, hasOut = d.out || d.fixOut;
    d.rest = rest; d.holiday = cfg.holidays.has(ds);
    const chk = !rest && leaveH < 8 && ds >= cfg.remindFrom;  // 提醒開始日以前(舊打卡機並行期間)不標缺卡
    d.missIn = chk && !hasIn && (ds < today || hm_() > '09:00');
    d.missOut = chk && !hasOut && ds < today;
    d.wd = '日一二三四五六'[new Date(ds.replace(/\//g, '-') + 'T12:00:00+08:00').getDay()];
    list.push(d);
  }
  return { ok: true, month: ym, months, days: list.reverse(), empId: emp.id, name: emp.name, noOT: cfg.noOT.includes(emp.name) };
}

/* ---------- 公告:今天在開始~結束日期內的公告,印尼/越南文空白會自動翻譯並存回 ---------- */
function notices_() {
  const sh = sh_(SHEET.ANN), today = now_().slice(0, 10), out = [];
  const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    const r = v[i], zh = String(r[2] || '').trim(); if (!zh) continue;
    const a = normDate_(r[0]) || '0000/00/00', b = normDate_(r[1]) || '9999/99/99';
    if (today < a || today > b) continue;
    let id = String(r[3] || '').trim(), vi = String(r[4] || '').trim();
    try {
      if (!id) { id = LanguageApp.translate(zh, 'zh-TW', 'id'); sh.getRange(i + 1, 4).setValue(id); }
      if (!vi) { vi = LanguageApp.translate(zh, 'zh-TW', 'vi'); sh.getRange(i + 1, 5).setValue(vi); }
    } catch (e) { /* 翻譯失敗就只顯示中文 */ }
    out.push({ from: a.startsWith('0000') ? '' : a, zh, id, vi });
  }
  return out;
}

/* ---------- 忘打卡提醒(每 15 分鐘檢查一次) ---------- */
function installReminders() {
  removeReminders(true);
  ScriptApp.newTrigger('reminderTick').timeBased().everyMinutes(15).create();
  const c = settings_();
  SpreadsheetApp.getUi().alert(`已開啟忘打卡提醒。\n\n從 ${c.remindFrom} 起:\n・${c.remindIn || '(不提醒)'} 還沒打上班卡 → 提醒本人\n・${c.remindOut || '(不提醒)'} 還沒打下班卡 → 提醒本人\n・${c.digestAt || '(不發)'} 把昨天缺卡清單發給 ${c.digestTo.join('、') || '(無)'}\n\n時間可在「設定」修改;休假日和整天請假的人不會提醒。`);
}
function removeReminders(silent) {
  ScriptApp.getProjectTriggers().filter((t) => t.getHandlerFunction() === 'reminderTick').forEach((t) => ScriptApp.deleteTrigger(t));
  if (silent !== true) SpreadsheetApp.getUi().alert('已關閉忘打卡提醒。');
}
function reminderTick() {
  const cfg = settings_(); if (!cfg.token) return;
  const now = now_(), today = now.slice(0, 10), hm = now.slice(11, 16);
  if (today < cfg.remindFrom) return;
  const props = PropertiesService.getScriptProperties();
  const once = (key, at, fn) => {  // 每天到了設定時間只做一次(超過 3 小時就不補發)
    if (!at || hm < at || toMin_(hm) - toMin_(at) > 180) return;
    const k = 'rem_' + key + '_' + today; if (props.getProperty(k)) return;
    props.setProperty(k, '1'); fn();
  };
  const emps = empRows_().filter((e) => e.state === '核准' && !cfg.statExclude.includes(e.name));
  const msg = {
    in: { zh: '提醒您：今天還沒有上班打卡喔！到工廠請記得打卡。如果已經在上班但忘了，請到打卡頁「我的出勤」申請補卡。', id: 'Pengingat: Anda belum absen masuk hari ini. Jika lupa, ajukan koreksi absen di "Kehadiran".', vi: 'Nhắc nhở: Hôm nay bạn chưa chấm công vào ca. Nếu quên, hãy xin bổ sung ở "Chuyên cần của tôi".' },
    out: { zh: '提醒您：今天還沒有下班打卡喔！如果已經下班忘了打，請到打卡頁「我的出勤」申請補卡。', id: 'Pengingat: Anda belum absen pulang hari ini. Jika lupa, ajukan koreksi absen di "Kehadiran".', vi: 'Nhắc nhở: Hôm nay bạn chưa chấm công tan ca. Nếu quên, hãy xin bổ sung ở "Chuyên cần của tôi".' },
  };
  once('in', cfg.remindIn, () => {
    const st = dayStatus_(emps, today, cfg);
    emps.forEach((e) => { const x = st[e.id]; if (e.uid && x.work && !x.in) pushTo_(cfg, e.uid, msg.in[langCode_(e.lang)]); });
  });
  once('out', cfg.remindOut, () => {
    const st = dayStatus_(emps, today, cfg);
    emps.forEach((e) => { const x = st[e.id]; if (e.uid && x.in && !x.out) pushTo_(cfg, e.uid, msg.out[langCode_(e.lang)]); });
  });
  // 今日出勤摘要:上班日到時間就發;休假日要等有人打卡才發(當天最晚檢查到 18:00)
  if (cfg.summaryAt && hm >= cfg.summaryAt && hm <= '18:00') {
    const k = 'rem_summary_' + today;
    if (!props.getProperty(k)) { const n = sendSummary_(cfg, today); if (n) props.setProperty(k, '1'); }  // 發送失敗不標記,15 分鐘後再試
  }
  // 待審核加班彙總:每天固定時間發一張給能審的人(省訊息則數);發送失敗 15 分鐘後再試
  if (cfg.otDigestAt && hm >= cfg.otDigestAt && toMin_(hm) - toMin_(cfg.otDigestAt) <= 180) {
    const k = 'rem_otdigest_' + today;
    if (!props.getProperty(k)) { const n = sendOtDigest_(cfg); if (n !== 0) props.setProperty(k, '1'); }
  }
  // 訊息額度警示:每天 12:00 檢查一次,本月用到 80%、95% 各通知一次
  once('quota', '12:00', () => checkQuota_(cfg));
  once('digest', cfg.digestAt, () => {
    const y = Utilities.formatDate(new Date(Date.now() - 86400000), TZ, 'yyyy/MM/dd');
    if (y < cfg.remindFrom) return;
    const st = dayStatus_(emps, y, cfg), lines = [];
    emps.forEach((e) => {
      const x = st[e.id]; if (!x.work && !x.in && !x.out) return;
      const miss = !x.in && !x.out ? (x.work ? '整天沒打卡' : '') : !x.in ? '缺上班卡' : !x.out ? '缺下班卡' : '';
      if (miss) lines.push(`・${e.name}：${miss}`);
    });
    const pend = reqRows_(SHEET.FIX).filter((r) => r.state === '待審核').length;
    if (!lines.length && !pend) return;
    const text = `【${y} 缺卡清單】\n` + (lines.length ? lines.join('\n') : '沒有缺卡') + (pend ? `\n\n待審核補卡 ${pend} 筆，請到 LINE 打卡頁「主管審核」處理。` : '');
    empRows_().filter((e) => e.uid && e.state === '核准' && cfg.digestTo.includes(e.name)).forEach((e) => pushTo_(cfg, e.uid, text));
  });
}
// 某天每個人:要不要上班(非休假日、沒有整天請假)、有沒有上班/下班卡(含核准或待審的補卡)
function dayStatus_(emps, ds, cfg) {
  const st = {};
  emps.forEach((e) => (st[e.id] = { work: !isRestDay_(e, ds, cfg), rest: isRestDay_(e, ds, cfg), in: false, out: false, inAt: '', leaveH: 0 }));
  const log = sh_(SHEET.LOG), n = log.getLastRow();
  if (n >= 2) {
    const from = Math.max(2, n - 1500);
    log.getRange(from, 1, n - from + 1, 9).getValues().forEach((r) => {
      const x = st[String(r[1])]; if (!x || r[8] !== '成功') return;
      const w = workOf_(fmtTime_(r[0]), r[3], cfg); if (w.date !== ds) return;
      const hm = w.hms.slice(0, 5);
      if (r[3] === '上班') { x.in = true; if (!x.inAt || hm < x.inAt) x.inAt = hm; } else x.out = true;
    });
  }
  reqRows_(SHEET.FIX).forEach((r) => { const x = st[r.empId]; if (x && r.date === ds && (r.state === '核准' || r.state === '待審核')) { x[r.action] = true; if (r.action === 'in' && (!x.inAt || r.time < x.inAt)) x.inAt = r.time; } });
  reqRows_(SHEET.LV).forEach((r) => { const x = st[r.empId]; if (x && ['核准', '待審核', '初審通過'].includes(r.state) && r.from <= ds && ds <= r.to) x.leaveH += r.hours; });
  Object.values(st).forEach((x) => { if (x.leaveH >= 8) x.work = false; });
  return st;
}
function hm_() { return now_().slice(11, 16); }
/* 跨夜加班:凌晨(設定時間以前)的下班卡算前一天,時間寫成 24 以上(例如 02:30 → 26:30)方便比較與給薪資系統計算 */
function prevDay_(ds) { return Utilities.formatDate(new Date(new Date(ds.replace(/\//g, '-') + 'T12:00:00+08:00').getTime() - 86400000), TZ, 'yyyy/MM/dd'); }
function extHM_(hm, cfg) { return hm && hm < cfg.ovn ? String(+hm.slice(0, 2) + 24) + hm.slice(2) : hm; }
function showHM_(hm) { if (!hm) return hm; const h = +hm.slice(0, 2); return h >= 24 ? String(h - 24).padStart(2, '0') + hm.slice(2, 5) + ' (+1)' : hm.slice(0, 5); }
// 打卡紀錄一筆 → 歸屬的工作日與時間(下班卡在凌晨就算前一天)
function workOf_(t, type, cfg) {
  const ds = t.slice(0, 10), hms = t.slice(11, 19);
  if (type === '下班' && hms.slice(0, 5) < cfg.ovn) return { date: prevDay_(ds), hms: extHM_(hms.slice(0, 5), cfg) + hms.slice(5) };
  return { date: ds, hms };
}
function toMin_(hm) { return +hm.slice(0, 2) * 60 + +hm.slice(3, 5); }


/* ---------- 主管:某一天全部員工的出勤 ---------- */
function teamDay_(uid, req, cfg) {
  const { emp: me, err } = approved_(uid); if (err) return err;
  if (!isReviewer_(me, cfg)) return { ok: false, code: 'not_supervisor' };
  const today = now_().slice(0, 10);
  let ds = normDate_(req.date) || today; if (ds > today) ds = today;
  const emps = empRows_().filter((e) => e.state !== '停用' && !cfg.statExclude.includes(e.name));
  const rows = {};
  emps.forEach((e) => (rows[e.id] = { empId: e.id, name: e.name, dept: e.dept, noOT: cfg.noOT.includes(e.name), rest: isRestDay_(e, ds, cfg), in: '', out: '', fixIn: null, fixOut: null, leave: [], ot: [] }));
  const log = sh_(SHEET.LOG), n = log.getLastRow();
  if (n >= 2) log.getRange(2, 1, n - 1, 9).getValues().forEach((r) => {
    const x = rows[String(r[1])]; if (!x || r[8] !== '成功') return;
    const w = workOf_(fmtTime_(r[0]), r[3], cfg); if (w.date !== ds) return;
    const hm = w.hms.slice(0, 5);
    if (r[3] === '上班') { if (!x.in || hm < x.in) x.in = hm; } else if (!x.out || hm > x.out) x.out = hm;
  });
  Object.values(rows).forEach((x) => { x.out = showHM_(x.out); });
  reqRows_(SHEET.FIX).forEach((r) => { const x = rows[r.empId]; if (x && r.date === ds && (r.state === '核准' || r.state === '待審核')) x[r.action === 'in' ? 'fixIn' : 'fixOut'] = { time: r.action === 'out' ? showHM_(extHM_(r.time, cfg)) : r.time, state: r.state }; });
  reqRows_(SHEET.OT).forEach((r) => { const x = rows[r.empId]; if (x && r.date === ds) { if (r.state === '核准') x.ot.push(r.start + '~' + r.end); else if (r.state === '待審核') x.otPend = true; } });
  reqRows_(SHEET.LV).forEach((r) => { const x = rows[r.empId]; if (x && ['核准', '待審核', '初審通過'].includes(r.state) && r.from <= ds && ds <= r.to && !x.rest) x.leave.push({ type: r.leaveType, hours: r.hours, state: r.state }); });
  const hm = now_().slice(11, 16);
  Object.values(rows).forEach((x) => {
    const leaveH = x.leave.reduce((a, l) => a + l.hours, 0);
    const chk = !x.rest && leaveH < 8 && ds >= cfg.remindFrom;
    x.missIn = chk && !x.in && !x.fixIn && (ds < today || hm > '09:00');
    x.missOut = chk && !x.out && !x.fixOut && ds < today;
  });
  return { ok: true, date: ds, holiday: cfg.holidays.has(ds), list: Object.values(rows) };
}


/* ---------- 今日出勤摘要(每天固定時間發給主管,LINE 卡片) ---------- */
function sendSummaryNow() {
  const cfg = settings_();
  if (!cfg.token) return SpreadsheetApp.getUi().alert('設定裡沒有 LINE 訊息 Token,無法發送。');
  sendSummary_.last = [];
  const n = sendSummary_(cfg, now_().slice(0, 10), true), res = sendSummary_.last || [];
  const q = lineQuota_(cfg);
  const lines = res.length ? res.map((x) => `${x.name}:${x.r.ok ? '✅ LINE 已收下' : '❌ ' + pushErrText_(x.r)}`) : ['「今日出勤摘要通知」裡的人都還沒綁定 LINE,沒有發送。'];
  const quota = q.code === 200 ? `本月訊息額度:${q.type === 'limited' ? q.limit + ' 則' : '不限'},已用 ${q.used == null ? '?' : q.used} 則` : `查不到額度(代碼 ${q.code} ${q.err})`;
  SpreadsheetApp.getUi().alert(`成功 ${n} 位 / 共 ${res.length} 位\n\n${lines.join('\n')}\n\n${quota}`);
}
// 休假日來上班的人:依當天加班申請分成 已核准 / 待審核 / 未申請
function otStateOf_(empId, ds) {
  const rs = reqRows_(SHEET.OT).filter((r) => r.empId === empId && r.date === ds);
  if (rs.some((r) => r.state === '核准')) return 'ok';
  if (rs.some((r) => r.state === '待審核')) return 'pending';
  return 'none';
}
function summaryData_(cfg, ds) {
  const emps = empRows_().filter((e) => (e.state === '核准' || e.state === '待核准') && !cfg.statExclude.includes(e.name));
  const st = dayStatus_(emps, ds, cfg);
  const expected = [], arrived = [], late = [], absent = [], leave = [], restOT = { ok: [], pending: [], none: [] };
  emps.forEach((e) => {
    const x = st[e.id];
    if (!x.rest && x.leaveH > 0) leave.push(`${e.name}（${x.leaveH >= 8 ? '整天' : x.leaveH + 'h'}）`);
    if (x.rest) { if ((x.in || x.out) && !cfg.noOT.includes(e.name)) restOT[otStateOf_(e.id, ds)].push(e.name); return; }  // 不算加班的人不列  // 自己的休假日來上班 → 休假日加班
    if (x.work) expected.push(e.name);
    if (x.in) { arrived.push(e.name); if (x.work && x.inAt > cfg.startTime) late.push(`${e.name} ${x.inAt}`); }
    else if (x.work) absent.push(e.name);
  });
  restOT.count = restOT.ok.length + restOT.pending.length + restOT.none.length;
  return { expected, arrived, late, absent, leave, restOT };
}
function sendSummary_(cfg, ds, force) {
  const d = summaryData_(cfg, ds), ro = d.restOT;
  if (!force && !d.expected.length && !ro.count) return null;  // 休假日還沒人打卡:先不發,之後再檢查
  const wd = '日一二三四五六'[new Date(ds.replace(/\//g, '-') + 'T12:00:00+08:00').getDay()];
  const row = (icon, label, val, sub) => ({ type: 'box', layout: 'vertical', margin: 'lg', contents: [
    { type: 'box', layout: 'horizontal', contents: [
      { type: 'text', text: icon + ' ' + label, weight: 'bold', size: 'lg', flex: 3, gravity: 'center' },
      { type: 'text', text: val + ' 人', weight: 'bold', size: 'xxl', align: 'end', flex: 2, color: '#e8762c' }] }]
    .concat(sub ? [{ type: 'text', text: sub, size: 'sm', color: '#888888', wrap: true }] : []) });
  const small = (label, arr, color, bold) => arr.length ? [{ type: 'text', text: `${label}：${arr.join('、')}`, size: 'sm', color: color || '#555555', wrap: true, margin: 'sm', weight: bold ? 'bold' : 'regular' }] : [];
  const contents = [];
  if (d.expected.length) {
    contents.push(row('👥', '今日已到', d.arrived.length, `（應到 ${d.expected.length} 人，遲到 ${d.late.length} 人）`), row('🌴', '今日請假', d.leave.length));
    contents.push(...small('遲到', d.late), ...small('未到', d.absent), ...small('請假', d.leave));
  }
  if (ro.count) {
    if (contents.length) contents.push({ type: 'separator', margin: 'lg' });
    contents.push(row('⏰', '休假日加班', ro.count, d.expected.length ? '' : '（今天是休假日）'));
    contents.push(...small('已核准', ro.ok, '#2e9d5b'), ...small('待審核', ro.pending, '#c98a00'), ...small('未申請', ro.none, '#d64545', true));
  }
  if (!contents.length) contents.push({ type: 'text', text: '今天沒有人排班，也沒有人打卡。', size: 'sm', color: '#888888' });
  const bubble = { type: 'bubble', size: 'mega',
    header: { type: 'box', layout: 'vertical', backgroundColor: '#e8762c', paddingAll: '14px', contents: [
      { type: 'text', text: '佳麗果物 今日出勤', color: '#ffffff', weight: 'bold', size: 'md' },
      { type: 'text', text: `${ds}(${wd}) ${now_().slice(11, 16)} 統計`, color: '#ffffff', size: 'xs' }] },
    body: { type: 'box', layout: 'vertical', contents },
    footer: { type: 'box', layout: 'vertical', contents: [
      { type: 'button', style: 'primary', color: '#e8762c', height: 'sm', action: { type: 'uri', label: '查看員工出勤', uri: LIFF_URL + '?tab=team' } }] } };
  const alt = (d.expected.length ? `今日已到 ${d.arrived.length} 人（應到 ${d.expected.length}，遲到 ${d.late.length}），今日請假 ${d.leave.length} 人` : '') + (ro.count ? `${d.expected.length ? '；' : ''}休假日加班 ${ro.count} 人${ro.none.length ? '（未申請 ' + ro.none.length + ' 人）' : ''}` : '');
  let sent = 0; const results = [];
  empRows_().filter((e) => e.uid && e.state === '核准' && cfg.summaryTo.includes(e.name)).forEach((e) => {
    const r = pushMsg_(cfg, e.uid, [{ type: 'flex', altText: alt || '今日出勤', contents: bubble }]);
    results.push({ name: e.name, r }); if (r.ok) sent++;
  });
  sendSummary_.last = results;
  return sent;
}

/* ---------- 加班申請提醒(打卡當下提醒本人,一天一次,員工自己的語言) ----------
 * 休假日:打卡時當天還沒有加班申請 → 提醒申請
 * 上班日:下班卡比下班時間晚 30 分鐘以上且沒有申請 → 提醒申請;
 *         有申請但實際下班比申請的結束時間晚 30 分鐘以上 → 提醒確認時間
 * 凌晨(跨夜)的下班卡算前一天。 */
function restOtRemind_(emp, cfg, t, type) {
  const w = workOf_(t, type, cfg), wd = w.date;
  if (!cfg.restOtRemind || !cfg.token || !emp.uid || wd < cfg.remindFrom || cfg.statExclude.includes(emp.name) || cfg.noOT.includes(emp.name)) return;
  const toMin = (hm) => +hm.slice(0, 2) * 60 + +hm.slice(3, 5);
  let kind, outHM = '', reqEnd = '';
  if (isRestDay_(emp, wd, cfg)) {
    if (otStateOf_(emp.id, wd) !== 'none') return;
    kind = 'rest';
  } else {
    if (type !== '下班') return;
    outHM = w.hms.slice(0, 5);
    const rs = reqRows_(SHEET.OT).filter((r) => r.empId === emp.id && r.date === wd && (r.state === '核准' || r.state === '待審核'));
    if (!rs.length) {
      if (toMin(outHM) < toMin(cfg.endTime) + 30) return;
      kind = 'none';
    } else {
      reqEnd = rs.map((r) => extHM_(r.end, cfg)).sort().pop();
      if (toMin(outHM) < toMin(reqEnd) + 30) return;
      kind = 'short';
    }
  }
  const props = PropertiesService.getScriptProperties(), k = 'rem_ot_' + emp.id + '_' + wd;
  if (props.getProperty(k)) return;
  props.setProperty(k, '1');
  pushMsg_(cfg, emp.uid, [otRemindCard_(langCode_(emp.lang), kind, wd, showHM_(outHM), showHM_(reqEnd))]);
}
function otRemindCard_(lg, kind, wd, out, end) {
  const md = wd.slice(5);
  const L = {
    zh: { h: '佳麗果物股份有限公司', b: '申請加班',
      rest: ['今天是您的休假日', '系統已記錄您的打卡。\n請記得申請加班，主管核准後才會計算加班費。'],
      none: ['還沒有申請加班', `您 ${md} 的下班時間是 ${out}，還沒有申請加班。\n如果是加班，請補申請。只是晚走就不用理會。`],
      short: ['請確認加班時間', `您 ${md} 申請加班到 ${end}，實際 ${out} 下班。\n如果加班時間比較長，請再申請不夠的時段。`] },
    id: { h: 'Beautifruits', b: 'Ajukan lembur',
      rest: ['Hari ini hari libur Anda', 'Absen Anda sudah tercatat.\nJangan lupa ajukan lembur. Uang lembur dihitung setelah disetujui atasan.'],
      none: ['Belum ajukan lembur', `Tanggal ${md} Anda pulang jam ${out}, tetapi belum ajukan lembur.\nJika lembur, silakan ajukan. Jika hanya pulang terlambat, abaikan pesan ini.`],
      short: ['Cek jam lembur', `Tanggal ${md} Anda ajukan lembur sampai ${end}, tetapi pulang jam ${out}.\nJika lembur lebih lama, ajukan lagi untuk jam yang kurang.`] },
    vi: { h: 'Beautifruits', b: 'Xin tăng ca',
      rest: ['Hôm nay là ngày nghỉ của bạn', 'Đã ghi nhận chấm công của bạn.\nHãy nhớ xin tăng ca. Tiền tăng ca chỉ được tính sau khi quản lý duyệt.'],
      none: ['Chưa xin tăng ca', `Ngày ${md} bạn tan ca lúc ${out} nhưng chưa xin tăng ca.\nNếu là tăng ca, hãy xin bổ sung. Nếu chỉ về muộn thì bỏ qua tin này.`],
      short: ['Kiểm tra giờ tăng ca', `Ngày ${md} bạn xin tăng ca đến ${end}, nhưng tan ca lúc ${out}.\nNếu tăng ca lâu hơn, hãy xin thêm phần giờ còn thiếu.`] },
  };
  const T = L[lg] || L.zh;
  const [title, sub] = T[kind];
  return { type: 'flex', altText: title, contents: { type: 'bubble',
    header: { type: 'box', layout: 'vertical', backgroundColor: KIND_COLOR.ot, paddingAll: '12px', contents: [{ type: 'text', text: T.h, color: '#ffffff', weight: 'bold', size: 'sm' }] },
    body: { type: 'box', layout: 'vertical', contents: [
      { type: 'text', text: '⏰ ' + title, weight: 'bold', size: 'lg', wrap: true },
      { type: 'text', text: sub, size: 'sm', color: '#555555', wrap: true, margin: 'md' }] },
    footer: { type: 'box', layout: 'vertical', contents: [{ type: 'button', style: 'primary', color: KIND_COLOR.ot, height: 'sm', action: { type: 'uri', label: T.b, uri: LIFF_URL + '?tab=ot&date=' + wd.replace(/\//g, '-') } }] } } };
}
// 待審核彙總卡片(加班 + 補卡):每位審核人一張。回傳:null=沒有待審核(不用發),否則=成功發送的人數
function sendOtDigest_(cfg) {
  const byDate = (a, b) => (a.date + (a.start || a.time || '')).localeCompare(b.date + (b.start || b.time || ''));
  const pOT = reqRows_(SHEET.OT).filter((r) => r.state === '待審核').sort(byDate);
  const pFix = reqRows_(SHEET.FIX).filter((r) => r.state === '待審核').sort(byDate);
  if (!pOT.length && !pFix.length) return null;
  const emps = empRows_();
  let sent = 0, tried = 0;
  const item = (name, when, sub) => ({ type: 'box', layout: 'vertical', margin: 'md', contents: [
    { type: 'box', layout: 'horizontal', contents: [
      { type: 'text', text: name, weight: 'bold', size: 'sm', flex: 4 },
      { type: 'text', text: when, size: 'sm', color: '#555555', align: 'end', flex: 6 }] },
    { type: 'text', text: String(sub || '-'), size: 'xs', color: '#888888', wrap: true }] });
  const section = (kind, title, list, fmt) => {
    if (!list.length) return [];
    const show = list.slice(0, 10), out = [
      { type: 'text', text: `${KIND_ICON[kind]} ${title} ${list.length} 件`, weight: 'bold', size: 'md', color: KIND_COLOR[kind], margin: 'lg' },
      { type: 'separator', margin: 'sm' }].concat(show.map(fmt));
    if (list.length > show.length) out.push({ type: 'text', text: `…還有 ${list.length - show.length} 件`, size: 'sm', color: '#888888', margin: 'md' });
    return out;
  };
  emps.filter((m) => m.uid && m.state === '核准').forEach((m) => {
    const ot = pOT.filter((r) => canReview_(m, r, cfg, emps)), fx = pFix.filter((r) => canReview_(m, r, cfg, emps));
    const n = ot.length + fx.length; if (!n) return;
    tried++;
    const body = section('ot', '加班', ot, (r) => item(r.name, `${r.date.slice(5)} ${r.start}~${r.end}`, r.content))
      .concat(section('fix', '補卡', fx, (r) => item(r.name, `${r.date.slice(5)} ${r.action === 'out' ? '下班' : '上班'} ${r.time}`, r.reason)));
    const bubble = { type: 'bubble',
      header: { type: 'box', layout: 'vertical', backgroundColor: '#e8762c', paddingAll: '14px', contents: [
        { type: 'text', text: `📋 待審核 ${n} 件`, color: '#ffffff', weight: 'bold', size: 'lg' },
        { type: 'text', text: `${now_().slice(0, 16)} 彙總`, color: '#ffffffcc', size: 'xs' }] },
      body: { type: 'box', layout: 'vertical', contents: body },
      footer: { type: 'box', layout: 'vertical', contents: [
        { type: 'button', style: 'primary', color: '#e8762c', height: 'sm', action: { type: 'uri', label: '前往審核', uri: LIFF_URL + '?tab=review' } }] } };
    const alt = `待審核:` + [ot.length ? `加班 ${ot.length} 件` : '', fx.length ? `補卡 ${fx.length} 件` : ''].filter(Boolean).join('、');
    if (pushMsg_(cfg, m.uid, [{ type: 'flex', altText: alt.replace(':', '：'), contents: bubble }]).ok) sent++;
  });
  return tried ? sent : null;
}
function sendOtDigestNow() {
  const cfg = settings_();
  if (!cfg.token) return SpreadsheetApp.getUi().alert('設定裡沒有 LINE 訊息 Token,無法發送。');
  const n = sendOtDigest_(cfg);
  SpreadsheetApp.getUi().alert(n === null ? '目前沒有待審核的加班或補卡，不用發。' : `已成功發送給 ${n} 位審核人。失敗的原因會記在「推播紀錄」工作表。`);
}
// 推播並回傳 LINE 實際的結果 { ok, code, msg };失敗會寫進「推播紀錄」工作表(不記 Token)
function pushMsg_(cfg, to, messages) {
  if (!cfg.token || !to) return { ok: false, code: 0, msg: !cfg.token ? '沒有 Token' : '沒有 LINE 帳號' };
  let res;
  try {
    const r = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + cfg.token }, payload: JSON.stringify({ to, messages }),
    });
    const code = r.getResponseCode();
    res = { ok: code === 200, code, msg: code === 200 ? 'OK' : String(r.getContentText()).slice(0, 500) };
  } catch (e) { res = { ok: false, code: -1, msg: String(e && e.message || e).slice(0, 300) }; }
  if (!res.ok) try {
    const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName('推播紀錄');
    if (!sh) { sh = ss.insertSheet('推播紀錄'); sh.appendRow(['時間', '對象', '代碼', 'LINE 回應']); sh.getRange(1, 1, 1, 4).setFontWeight('bold'); }
    const emp = empRows_().find((e) => e.uid === to);
    sh.appendRow([now_(), emp ? emp.name : to.slice(0, 6) + '…', res.code, res.msg]);
  } catch (e) { /* 記錄失敗不影響其他功能 */ }
  return res;
}
// 本月訊息額度 / 已用則數
function lineQuota_(cfg) {
  const get = (u) => { try { const r = UrlFetchApp.fetch(u, { muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + cfg.token } }); return { code: r.getResponseCode(), j: JSON.parse(r.getContentText() || '{}') }; } catch (e) { return { code: -1, j: {} }; } };
  const q = get('https://api.line.me/v2/bot/message/quota'), c = get('https://api.line.me/v2/bot/message/quota/consumption');
  return { code: q.code, type: q.j.type, limit: q.j.value, used: c.j.totalUsage, err: q.code !== 200 ? (q.j.message || '') : '' };
}
function checkQuota_(cfg) {
  const q = lineQuota_(cfg);
  if (q.code !== 200 || q.type !== 'limited' || !q.limit || q.used == null) return;
  const pct = q.used / q.limit, ym = now_().slice(0, 7), props = PropertiesService.getScriptProperties();
  const level = pct >= 0.95 ? '95' : pct >= 0.8 ? '80' : '';
  if (!level || props.getProperty('quota_' + level + '_' + ym)) return;
  props.setProperty('quota_' + level + '_' + ym, '1'); if (level === '95') props.setProperty('quota_80_' + ym, '1');
  const text = `【LINE 訊息額度提醒】本月已用 ${q.used} / ${q.limit} 則（${Math.round(pct * 100)}%）。` + (level === '95' ? '快用完了，用完後所有通知都會發不出去，打卡和申請不受影響。' : '請留意，可考慮減少通知或升級方案。');
  empRows_().filter((e) => e.uid && e.state === '核准' && cfg.quotaTo.includes(e.name)).forEach((e) => pushTo_(cfg, e.uid, text));
}
function pushErrText_(r) {
  const hint = r.code === 429 ? '本月免費訊息額度已用完(或發送太頻繁)' : r.code === 401 ? 'Token 錯誤或已失效,請重新發行並貼到設定' : r.code === 400 ? '訊息格式被 LINE 拒絕' : r.code === 403 ? '沒有權限' : r.code === 0 ? '' : '';
  return `代碼 ${r.code}${hint ? '(' + hint + ')' : ''}:${r.msg}`;
}

// 薪資單發放通知卡片(員工自己的語言,附中文)
function slipCard_(lg, y, mo, alt) {
  const T = {
    zh: { t: '本月薪資單已發放', s: `${y}年${+mo}月 薪資單`, b: '查看我的薪資單', th: '謝謝你，辛苦了！\n很開心與你一起共事！' },
    id: { t: 'Slip gaji sudah terbit', s: `Slip gaji ${mo}/${y}`, b: 'Lihat slip gaji', th: 'Terima kasih atas kerja kerasmu!\nSenang sekali bisa bekerja bersamamu!' },
    vi: { t: 'Phiếu lương đã phát hành', s: `Phiếu lương tháng ${mo}/${y}`, b: 'Xem phiếu lương', th: 'Cảm ơn bạn, bạn đã vất vả rồi!\nRất vui được làm việc cùng bạn!' },
  }[lg] || null;
  const L = T || { t: '本月薪資單已發放', s: `${y}年${+mo}月 薪資單`, b: '查看我的薪資單', th: '謝謝你，辛苦了！\n很開心與你一起共事！' };
  const body = [
    { type: 'box', layout: 'horizontal', contents: [
      { type: 'text', text: '💰', size: '3xl', flex: 0, gravity: 'center' },
      { type: 'box', layout: 'vertical', paddingStart: '12px', contents: [
        { type: 'text', text: L.t, weight: 'bold', size: 'lg', wrap: true },
        { type: 'text', text: L.s, size: 'sm', color: '#888888', wrap: true },
        { type: 'text', text: L.th, size: 'sm', color: '#e8762c', weight: 'bold', wrap: true, margin: 'md' }] }] }];
  // 外籍員工的卡片不放中文
  return { type: 'flex', altText: alt, contents: { type: 'bubble',
    header: { type: 'box', layout: 'vertical', backgroundColor: '#e8762c', paddingAll: '12px', contents: [{ type: 'text', text: lg === 'zh' ? '佳麗果物股份有限公司' : 'Beautifruits', color: '#ffffff', weight: 'bold', size: 'sm' }] },
    body: { type: 'box', layout: 'vertical', contents: body },
    footer: { type: 'box', layout: 'vertical', contents: [{ type: 'button', style: 'primary', color: '#e8762c', height: 'sm', action: { type: 'uri', label: L.b, uri: 'https://liff.line.me/2013148281-QM52BPrH?tab=salary' } }] } } };
}


/* ---------- 申請通知卡片:加班=藍、請假=綠、補卡=紫 ---------- */
const KIND_COLOR = { ot: '#2f6fd6', leave: '#2e9d5b', fix: '#8e44ad' };
const KIND_ICON = { ot: '⏰', leave: '🌴', fix: '📝' };
const LIFF_URL = 'https://liff.line.me/2013148281-QM52BPrH';
function kvRows_(rows) {
  return rows.map(([k, v]) => ({ type: 'box', layout: 'baseline', spacing: 'md', margin: 'sm', contents: [
    { type: 'text', text: k, size: 'sm', color: '#999999', flex: 3, wrap: true },
    { type: 'text', text: String(v), size: 'sm', color: '#333333', flex: 7, wrap: true }] }));
}
// 給主管:有新的申請要審核
function reviewCard_(kind, title, emp, rows, no) {
  const color = KIND_COLOR[kind];
  return { type: 'flex', altText: `【${title}】${emp.name}`, contents: { type: 'bubble',
    header: { type: 'box', layout: 'vertical', backgroundColor: color, paddingAll: '14px', contents: [
      { type: 'text', text: `${KIND_ICON[kind]} ${title}`, color: '#ffffff', weight: 'bold', size: 'lg' },
      { type: 'text', text: `單號 ${no}`, color: '#ffffffcc', size: 'xs' }] },
    body: { type: 'box', layout: 'vertical', contents: [
      { type: 'text', text: `${emp.name}${emp.id ? '  ' + emp.id : ''}`, weight: 'bold', size: 'xl' },
      { type: 'separator', margin: 'md' }].concat(kvRows_(rows)) },
    footer: { type: 'box', layout: 'vertical', contents: [
      { type: 'button', style: 'primary', color, height: 'sm', action: { type: 'uri', label: '前往審核', uri: LIFF_URL + '?tab=review' } }] } } };
}
// 給員工:申請結果(員工自己的語言)
function resultCard_(f, state, by, note, lg) {
  const T = {
    zh: { ot: '加班申請', leave: '請假申請', fix: '補卡申請', 核准: '已核准', 退回: '已退回', 初審通過: '初審通過，等待最後核准', by: '審核', note: '備註', date: '日期', btn: '查看我的申請' },
    id: { ot: 'Pengajuan lembur', leave: 'Pengajuan cuti', fix: 'Koreksi absen', 核准: 'Disetujui', 退回: 'Ditolak', 初審通過: 'Lolos tahap 1, menunggu persetujuan akhir', by: 'Oleh', note: 'Catatan', date: 'Tanggal', btn: 'Lihat pengajuan saya' },
    vi: { ot: 'Đơn tăng ca', leave: 'Đơn xin nghỉ', fix: 'Bổ sung chấm công', 核准: 'Đã duyệt', 退回: 'Bị từ chối', 初審通過: 'Đã duyệt bước 1, chờ duyệt cuối', by: 'Người duyệt', note: 'Ghi chú', date: 'Ngày', btn: 'Xem đơn của tôi' },
  }[lg] || null;
  const L = T || { ot: '加班申請', leave: '請假申請', fix: '補卡申請', 核准: '已核准', 退回: '已退回', 初審通過: '初審通過，等待最後核准', by: '審核', note: '備註', date: '日期', btn: '查看我的申請' };
  const color = KIND_COLOR[f.kind], stColor = state === '核准' ? '#2e9d5b' : state === '退回' ? '#d64545' : '#c98a00';
  const date = f.kind === 'ot' ? `${f.date} ${f.start}~${f.end}` : f.kind === 'fix' ? `${f.date} ${f.time}` : f.from + (f.to !== f.from ? '~' + f.to : '');
  const rows = [[L.date, date], [L.by, by]].concat(note ? [[L.note, note]] : []);
  return { type: 'flex', altText: `${L[f.kind]}:${L[state]}`, contents: { type: 'bubble',
    header: { type: 'box', layout: 'vertical', backgroundColor: color, paddingAll: '14px', contents: [
      { type: 'text', text: `${KIND_ICON[f.kind]} ${L[f.kind]}`, color: '#ffffff', weight: 'bold', size: 'lg' },
      { type: 'text', text: f.no, color: '#ffffffcc', size: 'xs' }] },
    body: { type: 'box', layout: 'vertical', contents: [
      { type: 'text', text: L[state], weight: 'bold', size: 'xl', color: stColor, wrap: true },
      { type: 'separator', margin: 'md' }].concat(kvRows_(rows)) },
    footer: { type: 'box', layout: 'vertical', contents: [
      { type: 'button', style: 'secondary', height: 'sm', action: { type: 'uri', label: L.btn, uri: LIFF_URL + '?tab=mine' } }] } } };
}
