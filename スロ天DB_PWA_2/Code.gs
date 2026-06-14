// スロ天DB - Google Apps Script サーバー側コード
// スプレッドシートに紐づく Apps Script プロジェクトとして配置し、
// 「ウェブアプリ」としてデプロイしてください。

const SHEET_NAME = 'records';

// ウェブアプリのエントリーポイント：index.html を表示
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setTitle('スロ天DB');
}

// records シートを取得（無ければ作成）
function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['id', 'json']);
  }
  return sh;
}

// 全レコードを新しい順で返す
function getRecords() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const rows = sh.getRange(2, 1, last - 1, 2).getValues();
  return rows.map(r => JSON.parse(r[1])).reverse();
}

// レコードを1件保存し、更新後の全レコードを返す
function saveRecord(rec) {
  const sh = getSheet_();
  sh.appendRow([rec.id, JSON.stringify(rec)]);
  return getRecords();
}

// 指定 id のレコードを削除し、更新後の全レコードを返す
function deleteRecord(id) {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last >= 2) {
    const ids = sh.getRange(2, 1, last - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]) === String(id)) sh.deleteRow(i + 2);
    }
  }
  return getRecords();
}

// 全レコードを削除し、空の配列を返す
function deleteAll() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last >= 2) sh.deleteRows(2, last - 1);
  return getRecords();
}
