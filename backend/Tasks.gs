/**
 * 把 Google Tasks 抄進這張試算表的「Google Tasks」表(唯讀,不會改你的任務)
 *
 * 為什麼要這段:Claude 讀得到試算表、讀得到行事曆,但讀不到 Google Tasks。
 * 這段在你自己的 Apps Script 裡用你的身分讀任務,抄到表上,Claude 再從表上讀,
 * 每天的工作日誌才知道哪些完成了、哪些還沒。
 *
 * 裝法(只要做一次):
 *   1. 在 Apps Script 編輯器左邊「檔案 ＋」→ 指令碼,命名 Tasks,把這整份貼上
 *   2. 左邊「服務 ＋」→ 找「Google Tasks API」→ 新增(識別碼維持 Tasks)
 *   3. 上方函式選單選 installTasksTrigger → 執行 → 照畫面授權
 *      之後每 30 分鐘自動跑一次;想馬上看結果就執行 syncTasks
 *
 * 任務在另一個 Google 帳號?(例如工作用的帳號)
 *   用那個帳號自己開一個 Apps Script 專案(script.google.com → 新專案),照上面 1~3 步做,
 *   再把下面 SHEET_ID 填成這張試算表網址裡 /d/ 和 /edit 中間那串,
 *   並把試算表共用給那個帳號(可編輯)。這樣讀的是那個帳號的任務,寫到同一張表。
 *
 * 這張表每次整張重畫,在上面手改的東西會被蓋掉。
 * Code.gs 的 writeSheets 只動自己畫過的表,不會碰到這張。
 */
const TASKS_SHEET = 'Google Tasks';
const SHEET_ID = '';     // 留空 = 寫進這段程式所在的試算表
const TASKS_DAYS = 60;   // 抄最近 60 天內有動過的任務(含已完成);未完成的不管多舊都抄

function syncTasks() {
  const tz = 'Asia/Taipei';
  const since = new Date(Date.now() - TASKS_DAYS * 864e5).toISOString();
  const rows = [];
  let pageL;
  do {
    const lists = Tasks.Tasklists.list({ maxResults: 100, pageToken: pageL });
    (lists.items || []).forEach(l => {
      // 未完成:全部抄;已完成:只抄最近 TASKS_DAYS 天內完成或改過的
      [{ showCompleted: false }, { showCompleted: true, showHidden: true, updatedMin: since }].forEach(q => {
        let pageT;
        do {
          const r = Tasks.Tasks.list(l.id, Object.assign({ maxResults: 100, pageToken: pageT }, q));
          (r.items || []).forEach(t => {
            if (!t.title && !t.notes) return;                         // 空白任務
            const done = t.status === 'completed';
            if (q.showCompleted && !done) return;                     // 第二輪只要已完成的,未完成的第一輪抄過了
            rows.push([
              l.title,
              t.title || '',
              done ? '已完成' : '未完成',
              t.due ? t.due.slice(0, 10) : '',                        // 到期只有日期,API 給的是 UTC 午夜
              t.completed ? Utilities.formatDate(new Date(t.completed), tz, 'yyyy-MM-dd HH:mm') : '',
              t.notes || '',
              t.updated ? Utilities.formatDate(new Date(t.updated), tz, 'yyyy-MM-dd HH:mm') : '',
              t.parent ? '子任務' : '',
              t.id
            ]);
          });
          pageT = r.nextPageToken;
        } while (pageT);
      });
    });
    pageL = lists.nextPageToken;
  } while (pageL);

  // 未完成的在上面(到期日早的先),已完成的照完成時間新到舊
  rows.sort((a, b) => a[2] !== b[2] ? (a[2] === '未完成' ? -1 : 1)
    : a[2] === '未完成' ? (a[3] || '9999').localeCompare(b[3] || '9999') : b[4].localeCompare(a[4]));

  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
  const ws = ss.getSheetByName(TASKS_SHEET) || ss.insertSheet(TASKS_SHEET);
  const head = ['清單', '任務', '狀態', '到期日', '完成時間', '備註', '最後更新', '層級', 'id'];
  const grid = [head].concat(rows).map(r => r.map(v => typeof v === 'string' && /^[=+]/.test(v) ? "'" + v : v));
  if (ws.getFilter()) ws.getFilter().remove();
  ws.clear();
  const rg = ws.getRange(1, 1, grid.length, head.length);
  rg.setNumberFormat('@');                                            // 全部當文字,日期不要被自動轉型
  rg.setValues(grid);
  ws.getRange(1, 1, 1, head.length).setBackground('#16211F').setFontColor('#FFFFFF').setFontWeight('bold');
  ws.setFrozenRows(1);
  if (grid.length > 1) rg.createFilter();
  ws.getRange(1, head.length + 2).setValue('更新於 ' + Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm'));
}

/* 執行一次就好:之後每 30 分鐘自動抄一次。重複執行不會疊出好幾個 */
function installTasksTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'syncTasks').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncTasks').timeBased().everyMinutes(30).create();
  syncTasks();
}
