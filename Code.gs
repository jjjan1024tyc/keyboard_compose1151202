/**
 * 組合鍵練功房 — 成績上傳（Google Apps Script）
 *
 * 使用方式：
 * 1. 在 Google 試算表選「擴充功能 → Apps Script」，建立綁定在這份試算表的專案。
 * 2. 把這個檔案的內容貼到 Code.gs；新增 HTML 檔，命名為「index」，貼上 index.html 的內容。
 * 3. 「部署 → 新增部署作業 → 網頁應用程式」
 *    執行身分：我
 *    存取權：「（學校網域）中的所有人」
 * 4. 把部署後的網址給學生。學生用學校帳號開啟，成績會寫進這份試算表的「成績」工作表。
 *
 * 學習單滿分 100 分（index.html 的 scores() 用同樣的規則，修改時兩邊要一起改）：
 *   第 1 關 認識     22 分：每個組合鍵按對過 1 次得 2 分（11 × 2）
 *   第 2 關 練習     22 分：每個組合鍵「一次就按對」得 2 分（11 × 2）
 *   第 3 關 情境任務 35 分：每完成 1 個任務得 5 分（7 × 5）
 *   第 4 關 挑戰     21 分：過關 11 分；最佳秒數未達 25 秒再加 10 分、未達 30 秒 8 分、
 *                           未達 35 秒 5 分、未達 40 秒 2 分，40 秒以上 0 分
 *
 * 每位學生一列，以帳號辨識，只保留最佳成績：
 *   已會的組合鍵、完成的任務取聯集（只增不減），挑戰秒數取最快的，完成輪數取比較多的。
 * ※ 如果試算表裡已經有舊版的「成績」工作表，請先刪除，讓程式重建標題列。
 */

const SHEET_NAME = '成績';
const HEADER = ['上傳時間', '帳號', '總分',
  '第1關 認識(22)', '第2關 練習(22)', '第3關 情境任務(35)', '第4關 挑戰(21)',
  '挑戰最佳秒數', '完成的任務', '認識：按對過的組合鍵', '練習：一次按對的組合鍵', '認識完成輪數', '練習完成輪數'];
const COL = { bestTime: 7, tasks: 8, learnOk: 9, drillOk: 10, learnRounds: 11, drillRounds: 12 };   // 從 0 起算
const SHORTCUT_COUNT = 11;
const TASK_COUNT = 7;

/* 組合鍵 id 和試算表上顯示的名稱（和 index.html 的 SC 一致） */
const SC_NAMES = {
  undo: '復原', cut: '剪下', copy: '複製', paste: '貼上', all: '全選', shot: '截圖',
  ime: '中英切換', width: '全形／半形', save: '儲存', find: '搜尋', alttab: '切換視窗',
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('組合鍵練功房')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 取得學生的帳號（同網域的使用者才取得到） */
function getUserEmail() {
  return Session.getActiveUser().getEmail();
}

/** 讀取這位學生之前的成績，讓換電腦也能接著練。沒有紀錄時回傳 null */
function getMyRecord() {
  const email = Session.getActiveUser().getEmail();
  if (!email) return null;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) return null;
  const rowNum = findRow_(sheet, email);
  return rowNum === -1 ? null : readRow_(sheet, rowNum);
}

/**
 * 儲存成績，回傳合併後的紀錄。
 * data = { bestTime, tasks: [任務編號], learnOk: [組合鍵 id], drillOk: [組合鍵 id], learnRounds, drillRounds }
 */
function saveProgress(data) {
  const email = Session.getActiveUser().getEmail();   // 帳號以伺服器取得的為準
  if (!email) throw new Error('未取得學校帳號');

  const lock = LockService.getScriptLock();
  lock.waitLock(30000);   // 多人同時上傳時最多排隊 30 秒；逾時網頁會隨機等一下再重試
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADER);
      sheet.setFrozenRows(1);
    }

    const rowNum = findRow_(sheet, email);
    const old = rowNum === -1
      ? { bestTime: 0, tasks: [], learnOk: [], drillOk: [], learnRounds: 0, drillRounds: 0 }
      : readRow_(sheet, rowNum);

    // 挑戰：秒數越少越好（0 = 還沒有紀錄）
    let bestTime = old.bestTime;
    const newTime = Number(data.bestTime) || 0;
    if (newTime > 0 && (bestTime === 0 || newTime < bestTime)) bestTime = newTime;

    const rec = {
      bestTime: bestTime,
      tasks: union_(old.tasks, (data.tasks || []).map(Number).filter(function (t) { return t > 0; }))
        .sort(function (a, b) { return a - b; }),
      learnOk: union_(old.learnOk, (data.learnOk || []).filter(function (id) { return SC_NAMES[id]; })),
      drillOk: union_(old.drillOk, (data.drillOk || []).filter(function (id) { return SC_NAMES[id]; })),
      learnRounds: Math.max(old.learnRounds, Number(data.learnRounds) || 0),
      drillRounds: Math.max(old.drillRounds, Number(data.drillRounds) || 0),
    };
    const s = scoresOf_(rec);

    // 清單用「、」分隔，避免試算表把 1,2,3 當成數字
    const row = [new Date(), email, s.total, s.learn, s.drill, s.task, s.ch,
      rec.bestTime || '', rec.tasks.join('、'), names_(rec.learnOk), names_(rec.drillOk),
      rec.learnRounds, rec.drillRounds];
    if (rowNum === -1) sheet.appendRow(row);
    else sheet.getRange(rowNum, 1, 1, row.length).setValues([row]);

    return rec;
  } finally {
    lock.releaseLock();
  }
}

/** 依學習單規則計算各關分數 */
function scoresOf_(rec) {
  const t = rec.bestTime;
  const bonus = !t ? 0 : t < 25 ? 10 : t < 30 ? 8 : t < 35 ? 5 : t < 40 ? 2 : 0;
  const s = {
    learn: Math.min(22, rec.learnOk.length * 2),
    drill: Math.min(22, rec.drillOk.length * 2),
    task: Math.min(35, rec.tasks.filter(function (n) { return n >= 1 && n <= TASK_COUNT; }).length * 5),
    ch: t ? 11 + bonus : 0,
  };
  s.total = s.learn + s.drill + s.task + s.ch;
  return s;
}

/** 找出帳號所在的列號，找不到回傳 -1 */
function findRow_(sheet, email) {
  const last = sheet.getLastRow();
  if (last < 2) return -1;
  const emails = sheet.getRange(2, 2, last - 1, 1).getValues().map(function (r) { return r[0]; });
  const idx = emails.indexOf(email);
  return idx === -1 ? -1 : idx + 2;
}

function readRow_(sheet, rowNum) {
  const v = sheet.getRange(rowNum, 1, 1, HEADER.length).getValues()[0];
  return {
    bestTime: Number(v[COL.bestTime]) || 0,
    tasks: split_(v[COL.tasks]).map(Number).filter(function (t) { return t > 0; }),
    learnOk: ids_(v[COL.learnOk]),
    drillOk: ids_(v[COL.drillOk]),
    learnRounds: Number(v[COL.learnRounds]) || 0,
    drillRounds: Number(v[COL.drillRounds]) || 0,
  };
}

function split_(v) {
  return String(v || '').split(/[、,\s]+/).filter(function (x) { return x !== ''; });
}
function union_(a, b) {
  const out = a.slice();
  b.forEach(function (x) { if (out.indexOf(x) === -1) out.push(x); });
  return out;
}
/** 組合鍵 id → 名稱（依 SC_NAMES 的順序，老師看得懂） */
function names_(ids) {
  return Object.keys(SC_NAMES).filter(function (id) { return ids.indexOf(id) !== -1; })
    .map(function (id) { return SC_NAMES[id]; }).join('、');
}
/** 名稱 → 組合鍵 id */
function ids_(v) {
  const byName = {};
  Object.keys(SC_NAMES).forEach(function (id) { byName[SC_NAMES[id]] = id; });
  return split_(v).map(function (n) { return byName[n]; }).filter(Boolean);
}
