// Agreenくんゲーム 回答記録用（Googleスプレッドシートの「拡張機能 → Apps Script」に貼り付け）
// 下の KEY を、管理画面で使うパスワードに変えてください（半角英数字がおすすめ）
const KEY = 'ここを好きなパスワードに変える';

const HEAD = ['時刻', 'プレイヤー', '種類', '問題番号', '問題', '正誤', '選んだ答え', '正解', '日数', '都道府県', 'クレジット', '体力'];

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName('log') || ss.insertSheet('log');
  if (sh.getLastRow() === 0) sh.appendRow(HEAD);
  return sh;
}

// ゲームから回答が送られてくる
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  const okText = d.ok === true ? '正解' : d.ok === false ? '不正解' : '';
  sheet_().appendRow([new Date(), d.p, d.t, d.qi === undefined ? '' : d.qi, d.q || '', okText, d.a || '', d.c || '', d.day, d.pref, d.cr, d.hp]);
  return ContentService.createTextOutput('ok');
}

// 管理画面がデータを読みにくる（パスワードが合うときだけ返す）
function doGet(e) {
  const out = (o) => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  if (!e.parameter || e.parameter.key !== KEY) return out({ error: 'key' });
  const v = sheet_().getDataRange().getValues();
  return out({ rows: v.slice(1).map(r => [r[0] instanceof Date ? r[0].toISOString() : r[0]].concat(r.slice(1))) });
}
