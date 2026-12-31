/**
 * 雲端檔案指令:Claude 把「要改名 / 要搬的檔案」寫進「_雲端指令」表,這段用你的身分照做
 *
 * 為什麼要這段:Claude 連雲端硬碟的權限只改得動它自己建的檔案,你從手機傳的影片、照片
 * 它只能看、不能改名或整理。這段在你自己的 Apps Script 裡跑,改得動你的檔案。
 *
 * 裝法(只要做一次,不用重新部署):
 *   1. Apps Script 編輯器左邊「檔案 ＋」→ 指令碼,命名 Drive,把這整份貼上,按儲存
 *   2. 上方函式選單選 installDriveTrigger → 執行 → 照畫面授權(會問雲端硬碟的權限)
 *      之後每 30 分鐘自動跑一次;想馬上處理就執行 runDriveOps
 *
 * 只做這幾件事,而且只碰「工作管理」資料夾裡面的檔案:
 *   改名   值 = 新檔名
 *   搬移   值 = 目標資料夾的 id(也要在工作管理裡面)
 *   說明   值 = 檔案的說明文字
 * 沒有刪除。做過的那列會寫上結果,不會重做。
 */
const OPS_SHEET = '_雲端指令';
const OPS_HEAD = ['id', '動作', '檔案id', '值', '原因', '狀態', '結果', '處理時間'];
const OPS_ROOT_NAME = '工作管理';   // 只動這個名字的資料夾底下的東西

function runDriveOps() {
  const ss = SpreadsheetApp.getActive();
  const ws = opsSheet_(ss);
  const n = ws.getLastRow() - 1;
  if (n < 1) return;
  const rows = ws.getRange(2, 1, n, OPS_HEAD.length).getValues();
  const tz = 'Asia/Taipei';
  rows.forEach((r, i) => {
    const [id, op, fileId, val, , status] = r;
    if (!id || status) return;                 // 空白列、做過的不再做
    let state = '完成', msg = '';
    try {
      const f = DriveApp.getFileById(String(fileId).trim());
      if (!underRoot_(f)) throw new Error('不在「' + OPS_ROOT_NAME + '」資料夾裡,不動');
      const v = String(val);
      if (op === '改名') {
        if (!v.trim()) throw new Error('新檔名是空的');
        msg = f.getName() + ' → ' + v.trim();
        f.setName(v.trim());
      } else if (op === '搬移') {
        const to = DriveApp.getFolderById(v.trim());
        if (!underRoot_(to) && to.getName() !== OPS_ROOT_NAME) throw new Error('目標資料夾不在「' + OPS_ROOT_NAME + '」裡');
        msg = '搬到 ' + to.getName();
        f.moveTo(to);
      } else if (op === '說明') {
        f.setDescription(v);
        msg = '說明已更新';
      } else {
        throw new Error('不認得的動作:' + op);
      }
    } catch (err) {
      state = '失敗';
      msg = String(err && err.message || err);
    }
    ws.getRange(i + 2, 6, 1, 3).setValues([[state, msg, Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm')]]);
  });
}

/* 往上找父資料夾,碰到「工作管理」才算數。最多找 10 層 */
function underRoot_(item) {
  let level = [item];
  for (let d = 0; d < 10 && level.length; d++) {
    const next = [];
    level.forEach(x => { const it = x.getParents(); while (it.hasNext()) next.push(it.next()); });
    if (next.some(p => p.getName() === OPS_ROOT_NAME)) return true;
    level = next;
  }
  return false;
}

function opsSheet_(ss) {
  let ws = ss.getSheetByName(OPS_SHEET);
  if (!ws) {
    ws = ss.insertSheet(OPS_SHEET);
    ws.getRange(1, 1, 1, OPS_HEAD.length).setValues([OPS_HEAD])
      .setBackground('#16211F').setFontColor('#FFFFFF').setFontWeight('bold');
    ws.setFrozenRows(1);
    ws.getRange('A:H').setNumberFormat('@');
  }
  return ws;
}

/* 執行一次就好:建好「_雲端指令」表、每 30 分鐘自動跑。重複執行不會疊出好幾個 */
function installDriveTrigger() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'runDriveOps').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('runDriveOps').timeBased().everyMinutes(30).create();
  runDriveOps();
}
