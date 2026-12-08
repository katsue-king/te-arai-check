// 手洗いチェックの受け口（グーグルのスプレッドシートに付ける）
// タブレットから届いた記録を「記録」シートに1行ずつ足し、管理画面に渡す。

const SHEET = '記録';
const HEAD = ['受けた時刻', '日付', '時刻', '手洗い場', '名前', '確認', '結果', '秒', 'できた手順'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#e6f4fa');
  }
  return sh;
}

// タブレットから記録を受け取る
function doPost(e) {
  const r = JSON.parse(e.postData.contents);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_().appendRow([
      new Date(), "'" + r.d, "'" + r.at, r.place || '', r.name, r.via || '名前',
      r.ok ? '合格' : '中止', r.sec, "'" + r.done + '/' + r.all
    ]);
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput('ok');
}

// 管理画面に、指定した日の記録を渡す（?d=2026-12-08）
function doGet(e) {
  const d = (e && e.parameter && e.parameter.d) || '';
  const v = sheet_().getDataRange().getValues().slice(1);
  const rows = v
    .filter(x => !d || String(x[1]) === d)
    .map(x => ({ d: String(x[1]), at: String(x[2]), place: x[3], name: x[4], via: x[5], ok: x[6] === '合格', sec: x[7], steps: String(x[8]) }));
  return ContentService.createTextOutput(JSON.stringify({ rows })).setMimeType(ContentService.MimeType.JSON);
}
