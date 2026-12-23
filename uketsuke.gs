// 手洗いチェックの受け口（グーグルのスプレッドシートに付ける）
// タブレットから届いた記録を「記録」シートに1行ずつ足し、管理画面に渡す。

const SHEET = '記録';
const HEAD = ['受けた時刻', '日付', '時刻', '手洗い場', '名前', '確認', '結果', '秒', 'できた手順', '足りない手順'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
  }
  if (sh.getLastColumn() < HEAD.length) {
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]);
  }
  sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#e6f4fa');
  return sh;
}

// 名簿（製造部の「人」の表と同じ並び。人が増えた・辞めたときはここを直す）
const NAMES = '名前';
function namesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(NAMES);
  if (!sh) {
    sh = ss.insertSheet(NAMES);
    sh.appendRow(['名前', '班', '使う言葉', '使う']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#e6f4fa');
    sh.setColumnWidth(1, 160);
  }
  return sh;
}

// 要確認の動画（だれか分からない人・洗い不足のままの人）
const CHECK = '要確認';
const CHECK_HEAD = ['受けた時刻', '日付', '時刻', '手洗い場', '名前', '理由', '結果', '動画', '顔の写真', '確認した人・メモ', '動画の番号', '写真の番号'];
const FOLDER = '手洗いチェック_要確認の動画';

function checkSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CHECK);
  if (!sh) {
    sh = ss.insertSheet(CHECK);
    sh.appendRow(CHECK_HEAD);
    sh.setFrozenRows(1);
    sh.setColumnWidths(1, 10, 130);
    sh.hideColumns(11, 2);
    sh.setColumnWidth(6, 220);
  }
  sh.getRange(1, 1, 1, CHECK_HEAD.length).setFontWeight('bold').setBackground('#fde6df');
  return sh;
}

function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER);
}

function saveVideo_(r) {
  const base = [r.d, String(r.at || '').replace(':', '時') + '分', r.place || '', r.name || ''].join('_');
  const ext = /mp4/.test(r.mime || '') ? 'mp4' : 'webm';
  const dir = folder_();
  const vf = r.data ? dir.createFile(Utilities.newBlob(Utilities.base64Decode(r.data), r.mime || 'video/webm', base + '.' + ext)) : null;
  const pf = r.photo ? dir.createFile(Utilities.newBlob(Utilities.base64Decode(r.photo), 'image/jpeg', base + '_顔.jpg')) : null;
  const link = (f, t) => f ? '=HYPERLINK("' + f.getUrl() + '","' + t + '")' : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    checkSheet_().appendRow([
      new Date(), "'" + r.d, "'" + r.at, r.place || '', r.name || '', r.reason || '', r.result || '',
      link(vf, '動画を見る'), link(pf, '写真を見る'), '', vf ? vf.getId() : '', pf ? pf.getId() : ''
    ]);
  } finally {
    lock.releaseLock();
  }
}


// 顔の情報（写真ではなく、顔の特徴を表す数字）。1台で登録すれば全部のタブレットへ配る
const FACES = '顔';
function facesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(FACES);
  if (!sh) {
    sh = ss.insertSheet(FACES);
    sh.appendRow(['名前', '更新（数字）', '顔の数字']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#e6f4fa');
    sh.hideColumns(3);
  }
  return sh;
}
function saveFace_(r) {
  const name = String(r.name || '').trim();
  if (!name) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = facesSheet_();
    const v = sh.getDataRange().getValues();
    let row = 0;
    for (let i = 1; i < v.length; i++) if (String(v[i][0]).trim() === name) { row = i + 1; break; }
    const t = Number(r.t) || Date.now();
    if (row && Number(v[row - 1][1]) > t) return; // こちらの方が新しい
    const val = [name, t, JSON.stringify(r.list || [])];
    if (row) sh.getRange(row, 1, 1, 3).setValues([val]); else sh.appendRow(val);
  } finally {
    lock.releaseLock();
  }
}
function getFaces_() {
  const use = {};
  namesSheet_().getDataRange().getValues().slice(1).forEach(x => { if (String(x[0]).trim()) use[String(x[0]).trim()] = x[3] !== false; });
  const out = {};
  facesSheet_().getDataRange().getValues().slice(1).forEach(x => {
    const n = String(x[0]).trim();
    if (!n) return;
    // 名簿で「使う」を外した人（辞めた人）は配らない
    if (use[n] === false) { out[n] = { t: Number(x[1]) || 0, list: [] }; return; }
    let list = [];
    try { list = JSON.parse(x[2] || '[]'); } catch (e) {}
    out[n] = { t: Number(x[1]) || 0, list };
  });
  return out;
}

// タブレットから記録を受け取る
function doPost(e) {
  const r = JSON.parse(e.postData.contents);
  if (r.kind === 'video') { saveVideo_(r); return ContentService.createTextOutput('ok'); }
  if (r.kind === 'face') { saveFace_(r); return ContentService.createTextOutput('ok'); }
  const result = r.result || (r.ok ? '合格' : '中止');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_().appendRow([
      new Date(), "'" + r.d, "'" + r.at, r.place || '', r.name, r.via || '名前',
      result, r.sec == null ? '' : r.sec, r.done == null ? '' : "'" + r.done + '/' + r.all, r.miss || ''
    ]);
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}

// 管理画面に記録を渡す（?d=2026-12-08 でその日、?from=2026-12-01&to=2026-12-08 で期間）
function doGet(e) {
  const p = (e && e.parameter) || {};
  // 名簿（?kind=names）。「名前」の表の、使うにチェックが入っている人
  if (p.kind === 'names') {
    const v = namesSheet_().getDataRange().getValues().slice(1);
    const names = v.filter(x => String(x[0]).trim() && x[3] !== false).map(x => ({ n: String(x[0]).trim(), g: String(x[1] || ''), lang: String(x[2] || '') }));
    return ContentService.createTextOutput(JSON.stringify({ names })).setMimeType(ContentService.MimeType.JSON);
  }
  // 顔の情報（?kind=faces）
  if (p.kind === 'faces') {
    return ContentService.createTextOutput(JSON.stringify({ faces: getFaces_() })).setMimeType(ContentService.MimeType.JSON);
  }
  // 要確認の一覧（?kind=check&from=&to=）
  if (p.kind === 'check') {
    const from = p.from || p.d || '', to = p.to || p.d || '';
    const v = checkSheet_().getDataRange().getValues().slice(1);
    const rows = v.map(x => ({ d: String(x[1]), at: String(x[2]), place: x[3], name: x[4], reason: x[5], result: x[6], memo: x[9], id: String(x[10] || ''), pid: String(x[11] || '') }))
      .filter(r => (!from || r.d >= from) && (!to || r.d <= to));
    return ContentService.createTextOutput(JSON.stringify({ rows })).setMimeType(ContentService.MimeType.JSON);
  }
  // 動画そのもの（?kind=video&id=）。ドライブのファイルは公開せず、ここを通して管理画面で見る
  if (p.kind === 'video' && p.id) {
    const f = DriveApp.getFileById(p.id);
    if (f.getParents().next().getName() !== FOLDER) return ContentService.createTextOutput('{}');
    const b = f.getBlob();
    return ContentService.createTextOutput(JSON.stringify({ mime: b.getContentType(), data: Utilities.base64Encode(b.getBytes()) })).setMimeType(ContentService.MimeType.JSON);
  }
  const from = p.from || p.d || '';
  const to = p.to || p.d || '';
  const v = sheet_().getDataRange().getValues().slice(1);
  const rows = v
    .map(x => ({ d: String(x[1]), at: String(x[2]), place: x[3], name: x[4], via: x[5], result: String(x[6]), ok: x[6] === '合格', sec: x[7], steps: String(x[8]), miss: String(x[9] || '') }))
    .filter(r => (!from || r.d >= from) && (!to || r.d <= to));
  return ContentService.createTextOutput(JSON.stringify({ rows })).setMimeType(ContentService.MimeType.JSON);
}

// 最初に一度だけ動かす（ドライブに動画の置き場と「要確認」シートを作る）
function 準備() {
  checkSheet_();
  facesSheet_();
  folder_();
}
