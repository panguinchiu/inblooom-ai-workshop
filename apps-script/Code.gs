/**
 * 印花樂 AI 工作坊｜學員作品牆收件後端（Google Apps Script）
 * 綁定在一份 Google 試算表上。部署方式見 apps-script/README.md。
 * 試算表欄位：時間 | 姓名 | 組別 | 作品名稱 | 網址 | 簡介 | 顯示
 * 想下架某筆作品：把該列「顯示」欄改成 N 即可。
 */
const SHEET_NAME = '作品';
const HEADERS = ['時間', '姓名', '組別', '作品名稱', '網址', '簡介', '顯示'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  const items = rows
    .filter(r => String(r[6]).toUpperCase() !== 'N' && r[4])
    .map(r => ({
      time: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      name: r[1], team: r[2], title: r[3], url: r[4], note: r[5]
    }))
    .reverse();
  return json_({ ok: true, items: items });
}

function doPost(e) {
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: '資料格式錯誤' }); }
  if (data.website) return json_({ ok: true }); // 防機器人欄位

  const name = clean_(data.name, 40);
  const team = clean_(data.team, 40);
  const title = clean_(data.title, 80);
  const url = clean_(data.url, 500);
  const note = clean_(data.note, 300);

  if (!name || !title || !url) return json_({ ok: false, error: '姓名、作品名稱、網址為必填' });
  if (!/^https?:\/\/[^\s]+\.[^\s]+/i.test(url)) return json_({ ok: false, error: '網址需以 http:// 或 https:// 開頭' });

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = sheet_();
    // 同一網址重複送出時，更新原本那一列而不是新增
    const urls = sh.getRange(2, 5, Math.max(sh.getLastRow() - 1, 1), 1).getValues().map(r => r[0]);
    const idx = urls.indexOf(url);
    const row = [new Date(), name, team, title, url, note, 'Y'];
    // 前置單引號避免 =、+ 開頭被試算表當成公式
    const safe = row.map(v => (typeof v === 'string' && /^[=+\-@]/.test(v)) ? "'" + v : v);
    if (idx >= 0 && sh.getLastRow() > 1) {
      sh.getRange(idx + 2, 1, 1, HEADERS.length).setValues([safe]);
    } else {
      sh.appendRow(safe);
    }
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}
