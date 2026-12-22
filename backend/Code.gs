/**
 * 工作管理助手 — Google 試算表同步後端(Apps Script)
 *
 * 裝法:在雲端硬碟新增一張 Google 試算表 → 擴充功能 → Apps Script → 把這整份貼上
 *       → 改下面的 PASSWORD → 部署 → 新增部署作業 → 網頁應用程式
 *       (執行身分:我;誰可以存取:所有人)→ 把網址貼到 app 的「⋯ → 雲端同步」。
 *
 * 手機是主資料,這張表是同步副本(離線優先)。每次同步手機會把「全部」送上來:
 *   - 原始資料寫進隱藏的「_資料」表,一筆一列、照 id 覆蓋,刪掉的留墓碑
 *   - 人看的表(總覽、待辦、治工具、保養…)整張重畫,內容跟 app 匯出的 Excel 一樣
 * 送全部而不是只送改過的,是為了讓這張表永遠等於手機,不會因為哪次漏送就對不起來。
 *
 * 這份程式放在公開的 GitHub 上,所以密碼不寫在這裡——你貼進自己的 Apps Script 之後再改,
 * 改過的那份只在你自己的雲端硬碟裡。
 */
const PASSWORD = '請改成你自己的密碼';

const RAW = '_資料';
const STYLE = {   // 跟 app 匯出 Excel 的底色一致
  h:   { bg: '#16211F', fg: '#FFFFFF', b: true },
  bad: { bg: '#F8D7D3', fg: '#9C1C1C', b: true },
  dbad:{ bg: '#F8D7D3', fg: '#9C1C1C', b: true },
  warn:{ bg: '#FBEFD2' },
  ok:  { bg: '#DCEFE5' },
  info:{ bg: '#DCE6F4' },
  mute:{ fg: '#7A8580' },
  b:   { b: true },
  title:{ b: true },
  w:   {}, d: {}, '': {}
};

function doPost(e) {
  let body = {};
  const done = r => {
    /* 把這次的結果記下來,手機用 doGet 的 nonce 來問。
       有些手機讀不到 POST 的回應(被瀏覽器擋掉),但資料其實已經寫進來了;
       手機改成「先送、再問有沒有收到」,問的那條路不受影響。 */
    if (body.nonce) PropertiesService.getScriptProperties().setProperty('LAST', JSON.stringify(Object.assign({ nonce: body.nonce, at: Date.now() }, r)));
    return out(r);
  };
  try {
    body = JSON.parse(e.postData.contents);
    if (PASSWORD === '請改成你自己的密碼') return done({ ok: false, error: '後端還沒改密碼:打開 Apps Script,把 PASSWORD 改掉再重新部署' });
    if (body.password !== PASSWORD) return done({ ok: false, error: '密碼不對' });
    if (body.ping) return done({ ok: true, rows: rawCount() });
    // 先記一筆「收到了,正在寫」:手機問的時候就知道要繼續等,不會以為沒送到又重送一次
    if (body.nonce) PropertiesService.getScriptProperties().setProperty('LAST', JSON.stringify({ nonce: body.nonce, at: Date.now(), pending: true }));
    const lock = LockService.getScriptLock();
    lock.waitLock(150000);   // 兩次同步撞在一起時排隊,不要互相蓋。等久一點:上一次可能還在畫表
    try {
      const n = upsertRaw(body.items || []);
      if (Array.isArray(body.sheets)) writeSheets(body.sheets);
      if (body.dash) saveDash(body.dash);   // 手機算好的控制台,電腦上看的就是這一份
      return done({ ok: true, rows: n });
    } finally { lock.releaseLock(); }
  } catch (err) {
    return done({ ok: false, error: String(err && err.message || err) });
  }
}
/* 瀏覽器直接打開網址 → 回一行 JSON,確認後端在線上。
   手機帶 ?nonce=…&cb=… 來問「剛剛那次收到了沒」→ 用 JSONP 回(script 標籤不受 CORS 限制)。
   nonce 那條不回任何資料內容,只有那次同步的結果,所以不用密碼。
   控制台(op=today / op=dash)會回行事曆和工作資料,一定要密碼。 */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const res = { ok: true, hello: '工作管理助手後端在線上', v: 5 };
  if (p.nonce) {
    const last = JSON.parse(PropertiesService.getScriptProperties().getProperty('LAST') || 'null');
    res.last = last && last.nonce === p.nonce ? last : null;
  }
  // 收件匣:別人(Claude)幫忙記的,手機開著時來拿,只補不蓋
  if (p.op === 'inbox') {
    if (PASSWORD === '請改成你自己的密碼' || p.pw !== PASSWORD) { res.ok = false; res.error = '密碼不對'; }
    else { try { res.inbox = readInbox(); } catch (err) { res.inboxErr = String(err && err.message || err); } }
  }
  if (p.op === 'today' || p.op === 'dash') {
    if (PASSWORD === '請改成你自己的密碼' || p.pw !== PASSWORD) { res.ok = false; res.error = '密碼不對'; }
    else {
      try { if (p.op === 'dash') res.dash = readDash(); } catch (err) { res.dashErr = String(err && err.message || err); }
      // 電腦版要看每一台機台的全部資料,所以連原始資料一起給(只讀;沒刪掉的才給)
      try { if (p.op === 'dash') res.items = readItems(); } catch (err) { res.itemsErr = String(err && err.message || err); }
      try { res.links = readLinks(); } catch (err) { res.linksErr = String(err && err.message || err); }
      res.today = todayInfo();
    }
  }
  if (p.cb && /^[A-Za-z_$][\w$]{0,60}$/.test(p.cb))
    return ContentService.createTextOutput(p.cb + '(' + JSON.stringify(res) + ');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return out(res);
}
/* ===== 控制台 =====
   手機每次同步時把算好的控制台一起送上來,存在隱藏的「_控制台」表(一格放不下就切成好幾格)。
   電腦上沒有手機的資料,打開控制台時就來拿這一份 */
const DASH = '_控制台';
function saveDash(d) {
  const ss = SpreadsheetApp.getActive();
  let ws = ss.getSheetByName(DASH);
  if (!ws) { ws = ss.insertSheet(DASH); ws.hideSheet(); }
  const s = JSON.stringify(d), parts = [];
  for (let i = 0; i < s.length; i += 40000) parts.push([s.slice(i, i + 40000)]);
  ws.clear();
  ws.getRange(1, 1, parts.length, 1).setNumberFormat('@').setValues(parts);
}
function readDash() {
  const ws = SpreadsheetApp.getActive().getSheetByName(DASH);
  if (!ws || ws.getLastRow() < 1) return null;
  return JSON.parse(ws.getRange(1, 1, ws.getLastRow(), 1).getValues().map(r => r[0]).join(''));
}
function readItems() {
  const ws = SpreadsheetApp.getActive().getSheetByName(RAW);
  if (!ws || ws.getLastRow() < 2) return [];
  const out = [];
  for (const r of ws.getRange(2, 6, ws.getLastRow() - 1, 2).getValues()) {
    if (r[0] == 1 || !r[1]) continue;
    try { const o = JSON.parse(r[1]); if (!o.deleted) out.push(o); } catch (e) {}
  }
  return out;
}
/* ===== 收件匣 =====
   手機的資料只有手機能寫(IndexedDB 是主資料)。要讓 Claude、或你在電腦上幫忙記一筆,
   就寫進「收件匣」這張表,一列一筆;手機開著的時候自己來拿,沒有的 id 才加進去(只補不蓋)。
   加進手機之後跟平常一樣同步回「_資料」,這裡最後一欄就會變成「已進 app」。
   沒填 id 的列(你自己手打的)由這裡補一個,之後就認這個 id,不會重複加。 */
const INBOX = '收件匣';
const INBOX_HEAD = ['加入時間', '類型', '類別', '站別', '機台', '日期', '內容', '大項', '細項', '編號', '狀態', '種類', 'ECD', 'id', '進 app 了沒'];
function inboxSheet() {
  const ss = SpreadsheetApp.getActive();
  let ws = ss.getSheetByName(INBOX);
  if (!ws) {
    ws = ss.insertSheet(INBOX);
    ws.getRange(1, 1, 1, INBOX_HEAD.length).setValues([INBOX_HEAD]).setFontWeight('bold');
    ws.setFrozenRows(1);
  }
  return ws;
}
function readInbox() {
  const ws = inboxSheet(), last = ws.getLastRow();
  if (last < 2) return [];
  const raw = SpreadsheetApp.getActive().getSheetByName(RAW);
  const have = new Set(raw && raw.getLastRow() > 1 ? raw.getRange(2, 1, raw.getLastRow() - 1, 1).getValues().map(r => String(r[0])) : []);
  const rg = ws.getRange(2, 1, last - 1, INBOX_HEAD.length), v = rg.getValues();
  const ms = x => x instanceof Date ? x.getTime() : (x && !isNaN(Date.parse(String(x).replace(/\//g, '-'))) ? Date.parse(String(x).replace(/\//g, '-')) : null);
  const out = [];
  let changed = false;
  v.forEach((r, i) => {
    const text = String(r[6] || '').trim();
    if (!text) return;
    if (!r[13]) { r[13] = 'ibx-' + Date.now().toString(36) + '-' + i + Math.random().toString(36).slice(2, 6); changed = true; }
    if (!r[0]) { r[0] = new Date(); changed = true; }
    const id = String(r[13]), inApp = have.has(id);
    if (inApp && r[14] !== '已進 app') { r[14] = '已進 app'; changed = true; }
    if (inApp) return;
    out.push({ id, family: String(r[1] || '待辦').trim(), cat: String(r[2] || '').trim(), sta: String(r[3] || '').trim(),
      mac: String(r[4] || '').trim(), at: ms(r[5]), text, major: String(r[7] || '').trim(),
      minors: String(r[8] || '').split(/[,、,]/).map(x => x.trim()).filter(Boolean), code: String(r[9] || '').trim(),
      event: String(r[10] || '').trim(), kind: String(r[11] || '').trim(), ecd: ms(r[12]), created: ms(r[0]) || Date.now() });
  });
  if (changed) rg.setValues(v);
  return out;
}

/* 「連結」表是使用者自己維護的(雲端硬碟資料夾、文件、常用網站)。
   網址只存在他的試算表裡,不進程式碼——儲存庫是公開的。
   欄位:分組、名稱、網址、站別、機台、說明。站別機台有填的,會掛在那台機台那一列 */
const LINKS = '連結';
function readLinks() {
  const ws = SpreadsheetApp.getActive().getSheetByName(LINKS);
  if (!ws || ws.getLastRow() < 2) return [];
  return ws.getRange(2, 1, ws.getLastRow() - 1, 6).getDisplayValues()
    .filter(r => r[1] && /^https?:\/\//.test(r[2]))
    .map(r => ({ group: r[0] || '其他', name: r[1], url: r[2], sta: r[3], mac: r[4], note: r[5] }));
}
/* 今明兩天的行事曆,加上 Google Tasks 裡今明到期、已逾期、今天完成的(Tasks.gs 抄進來的那張表)。
   哪一部分壞了就只少那一部分,不要整個控制台開不起來。
   第一次部署這一版時 Google 會多問一次「存取日曆」的授權,那是給這裡用的 */
function todayInfo() {
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const t0 = Utilities.parseDate(todayStr + ' 00:00', tz, 'yyyy-MM-dd HH:mm');
  const t2 = new Date(t0.getTime() + 2 * 864e5);
  const tomorrowStr = Utilities.formatDate(new Date(t0.getTime() + 36 * 36e5), tz, 'yyyy-MM-dd');
  const r = { today: todayStr, tomorrow: tomorrowStr, events: [], tasks: null, errs: [] };
  try {
    r.events = CalendarApp.getDefaultCalendar().getEvents(t0, t2).slice(0, 30).map(ev => ({
      title: ev.getTitle(), start: ev.getStartTime().getTime(), end: ev.getEndTime().getTime(), allDay: ev.isAllDayEvent() }));
  } catch (err) { r.errs.push('行事曆:' + (err && err.message || err)); }
  try {
    const ws = ss.getSheetByName('Google Tasks');
    if (ws && ws.getLastRow() > 1) {
      const v = ws.getRange(1, 1, ws.getLastRow(), 9).getDisplayValues();
      const h = v[0], col = n => h.indexOf(n);
      const L = col('清單'), T = col('任務'), S = col('狀態'), D = col('到期日'), C = col('完成時間');
      // 使用者的 Tasks 裡有上千筆從 2023 年就沒打勾的,全列出來控制台就廢了。
      // 只列一週內逾期到明天到期的(新的在上),更早的只給一個數字
      const weekAgo = Utilities.formatDate(new Date(t0.getTime() - 7 * 864e5 + 12 * 36e5), tz, 'yyyy-MM-dd');
      const rows = v.slice(1).filter(x => x[T]);
      const open = rows.filter(x => x[S] === '未完成' && x[D] && x[D] <= tomorrowStr);
      r.tasks = open.filter(x => x[D] >= weekAgo).sort((a, b) => a[D] < b[D] ? 1 : a[D] > b[D] ? -1 : 0)
        .concat(rows.filter(x => x[S] === '已完成' && String(x[C]).slice(0, 10) === todayStr))
        .slice(0, 40).map(x => ({ list: x[L], title: x[T], status: x[S], due: x[D] }));
      r.tasksOld = open.filter(x => x[D] < weekAgo).length;
    }
  } catch (err) { r.errs.push('Google Tasks:' + (err && err.message || err)); }
  return r;
}

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function rawSheet() {
  const ss = SpreadsheetApp.getActive();
  let ws = ss.getSheetByName(RAW);
  if (!ws) {
    ws = ss.insertSheet(RAW);
    ws.getRange(1, 1, 1, 7).setValues([['id', 'family', 'cat', 'updated', 'edited', 'deleted', 'json']]);
    ws.setFrozenRows(1);
    ws.hideSheet();
  }
  return ws;
}
function rawCount() { return Math.max(0, rawSheet().getLastRow() - 1); }

/* 照 id 覆蓋。id 是手機產生的(時間戳 + 亂數),不用列號——列號會變 */
function upsertRaw(items) {
  const ws = rawSheet();
  const last = ws.getLastRow();
  const ids = last > 1 ? ws.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
  const at = new Map(ids.map((id, i) => [id, i]));
  const rows = ids.length ? ws.getRange(2, 1, ids.length, 7).getValues() : [];
  for (const it of items) {
    if (!it || !it.id) continue;
    const row = [it.id, it.family || '', it.cat || '', it.updated || '', it.edited || '', it.deleted ? 1 : 0, JSON.stringify(it)];
    if (at.has(it.id)) rows[at.get(it.id)] = row;
    else { at.set(it.id, rows.length); rows.push(row); }
  }
  if (rows.length) ws.getRange(2, 1, rows.length, 7).setValues(rows);
  return rows.length;
}

/* 人看的表:整張重畫。只動自己畫過的表,你自己另外開的表不會被碰 */
function writeSheets(sheets) {
  const ss = SpreadsheetApp.getActive();
  const props = PropertiesService.getDocumentProperties();
  const before = JSON.parse(props.getProperty('SHEETS') || '[]');
  const hashes = JSON.parse(props.getProperty('HASH') || '{}'), now = {};
  const names = [];
  sheets.forEach((sh, idx) => {
    const name = String(sh.name).slice(0, 90);
    names.push(name);
    /* 內容沒變的表不重畫。整本重畫很慢(每張都要清掉、填值、上色),
       慢到手機等不到回應、又送一次,兩次搶同一把鎖就變成「鎖定逾時」。
       通常一次只改一兩筆,真的要重畫的也只有那一兩張 */
    const h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(sh), Utilities.Charset.UTF_8));
    now[name] = h;
    let ws = ss.getSheetByName(name);
    const fresh = !ws;
    if (!ws) ws = ss.insertSheet(name);
    if (ws.getIndex() !== idx + 1) { ss.setActiveSheet(ws); ss.moveActiveSheet(idx + 1); }
    if (!fresh && hashes[name] === h) return;
    const ncol = Math.max(1, sh.cols.length);
    const grid = (sh.noHeader ? [] : [sh.cols.map(c => ({ v: c.h, s: 'h' }))]).concat(sh.rows);
    const vals = [], bg = [], fg = [], wt = [], fmt = [], wrap = [];
    grid.forEach(r => {
      const v = [], b = [], f = [], w = [], m = [], wr = [];
      for (let c = 0; c < ncol; c++) {
        const cell = r[c], o = cell == null ? { v: '' } : (typeof cell === 'object' ? cell : { v: cell });
        const st = STYLE[o.s || ''] || {};
        let val = o.date && o.v ? new Date(o.v) : (o.v == null ? '' : o.v);
        if (typeof val === 'string' && /^[=+]/.test(val)) val = "'" + val;   // 「=」開頭的備註不要被當成公式
        v.push(val);
        b.push(st.bg || null); f.push(st.fg || '#16211F'); w.push(st.b ? 'bold' : 'normal');
        // 文字欄設成「純文字」,不然 B-13 這種編號會被當成日期或算式;數字和日期照它本來的樣子
        m.push(o.date ? 'yyyy/mm/dd' : typeof val === 'number' ? (Number.isInteger(val) ? '0' : '0.0##') : '@');
        wr.push(o.s === 'w');
      }
      vals.push(v); bg.push(b); fg.push(f); wt.push(w); fmt.push(m); wr.length && wrap.push(wr);
    });
    if (ws.getFilter()) ws.getFilter().remove();
    ws.clear();
    if (ws.getMaxColumns() < ncol) ws.insertColumnsAfter(ws.getMaxColumns(), ncol - ws.getMaxColumns());
    if (grid.length) {
      const rg = ws.getRange(1, 1, grid.length, ncol);
      // 格式要在填值之前設,文字才不會先被自動轉型
      rg.setNumberFormats(fmt);
      rg.setValues(vals);
      rg.setBackgrounds(bg); rg.setFontColors(fg); rg.setFontWeights(wt);
      rg.setWraps(wrap); rg.setVerticalAlignment('top');
      if (!sh.noHeader) { ws.setFrozenRows(1); if (grid.length > 1) rg.createFilter(); }
      else ws.setFrozenRows(0);
    }
    sh.cols.forEach((c, i) => ws.setColumnWidth(i + 1, Math.round((c.w || 12) * 8)));
  });
  // 以前畫過、這次沒有的表(例如類別被刪了)才拿掉
  before.filter(n => names.indexOf(n) < 0).forEach(n => { const ws = ss.getSheetByName(n); if (ws) ss.deleteSheet(ws); });
  props.setProperty('SHEETS', JSON.stringify(names));
  props.setProperty('HASH', JSON.stringify(now));
}
