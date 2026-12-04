// Agreenくんゲーム 回答記録用（Googleスプレッドシートの「拡張機能 → Apps Script」に貼り付け）
// 1) KEY を、管理画面で使うパスワードに変えてください（半角英数字がおすすめ）
const KEY = 'ここを好きなパスワードに変える';
// 2) このスクリプトをスプレッドシートの「拡張機能 → Apps Script」から作った場合は、空のままでOK。
//    別に作った場合は、記録したいスプレッドシートのURLの /d/ と /edit の間の文字列を入れてください。
const SHEET_ID = '';

const HEAD = ['時刻', 'プレイヤー', '種類', '問題番号', '問題', '正誤', '選んだ答え', '正解', '日数', '都道府県', 'クレジット', '体力'];

function sheet_() {
  const ss = SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive();
  if (!ss) throw new Error('スプレッドシートが見つかりません。SHEET_ID を入れてください。');
  const sh = ss.getSheetByName('log') || ss.insertSheet('log');
  if (sh.getLastRow() === 0) sh.appendRow(HEAD);
  return sh;
}

// ゲームから回答が送られてくる
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    const okText = d.ok === true ? '正解' : d.ok === false ? '不正解' : '';
    sheet_().appendRow([new Date(), d.p, d.t, d.qi === undefined ? '' : d.qi, d.q || '', okText, d.a || '', d.c || '', d.day, d.pref, d.cr, d.hp]);
    return ContentService.createTextOutput('ok');
  } catch (err) {
    return ContentService.createTextOutput('error: ' + err);
  }
}

// 管理画面がデータを読みにくる（パスワードが合うときだけ返す）
function doGet(e) {
  const p = (e && e.parameter) || {};
  let body;
  if (p.key !== KEY) {
    body = { error: 'key' };
  } else {
    try {
      const v = sheet_().getDataRange().getValues();
      body = { rows: v.slice(1).map(r => [r[0] instanceof Date ? r[0].toISOString() : r[0]].concat(r.slice(1))) };
    } catch (err) {
      body = { error: 'script', message: String(err) };
    }
  }
  const json = JSON.stringify(body);
  if (p.callback && /^[A-Za-z0-9_]+$/.test(p.callback)) {
    return ContentService.createTextOutput(p.callback + '(' + json + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
