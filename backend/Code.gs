/**
 * 積立コンマ 目標達成ゲーム バックエンド
 * Googleスプレッドシート + Apps Script Webアプリ（JSON API）
 *
 * 使い方（セットアップ手順の詳細は README.md）:
 *  1. Googleスプレッドシートを新規作成する
 *  2. 拡張機能 > Apps Script を開き、このコードを貼り付けて保存
 *  3. デプロイ > 新しいデプロイ > ウェブアプリ
 *     - 次のユーザーとして実行: 自分
 *     - アクセスできるユーザー: 全員
 *  4. 発行されたURL（.../exec）をアプリの設定タブに入れる
 *
 * シートは初回アクセス時に自動作成されます（手作業でのシート作成は不要）。
 * 注意: URLを知っている人は誰でも読み書きできます。URLはメンバー内だけで共有してください。
 */

var COLLECTIONS = {
  goals:     ['id', 'person', 'type', 'period', 'title', 'kuchisu', 'status', 'note'],
  penalties: ['id', 'person', 'type', 'period', 'dice', 'content', 'status', 'due', 'doneDate'],
  master:    ['id', 'type', 'dice', 'person', 'count', 'content'],
  events:    ['id', 'date', 'kind', 'title', 'note'],
  body:      ['id', 'person', 'date', 'weight', 'fatMass', 'muscleMass'],
  topics:    ['id', 'kind', 'title', 'detail', 'status', 'date'],
  fines:     ['id', 'person', 'date', 'reason', 'amount', 'paid']
};

function getSheet_(name) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(COLLECTIONS[name]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readAll_() {
  var out = {};
  Object.keys(COLLECTIONS).forEach(function (name) {
    var sheet = getSheet_(name);
    var values = sheet.getDataRange().getValues();
    var headers = COLLECTIONS[name];
    var rows = [];
    for (var i = 1; i < values.length; i++) {
      var rec = {};
      var empty = true;
      headers.forEach(function (h, j) {
        var v = values[i][j];
        if (v instanceof Date) {
          v = Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
        }
        if (v !== '' && v !== null && v !== undefined) empty = false;
        rec[h] = v;
      });
      if (!empty && rec.id) rows.push(rec);
    }
    out[name] = rows;
  });
  return out;
}

function upsert_(collection, record) {
  var headers = COLLECTIONS[collection];
  if (!headers) throw new Error('unknown collection: ' + collection);
  var sheet = getSheet_(collection);
  var values = sheet.getDataRange().getValues();
  var row = headers.map(function (h) {
    var v = record[h];
    return (v === undefined || v === null) ? '' : v;
  });
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(record.id)) {
      sheet.getRange(i + 1, 1, 1, headers.length).setValues([row]);
      return;
    }
  }
  sheet.appendRow(row);
}

function remove_(collection, id) {
  if (!COLLECTIONS[collection]) throw new Error('unknown collection: ' + collection);
  var sheet = getSheet_(collection);
  var values = sheet.getDataRange().getValues();
  for (var i = values.length - 1; i >= 1; i--) {
    if (String(values[i][0]) === String(id)) sheet.deleteRow(i + 1);
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    return json_({ ok: true, data: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var body = JSON.parse(e.postData.contents);
    if (body.action === 'upsert') {
      upsert_(body.collection, body.record);
    } else if (body.action === 'delete') {
      remove_(body.collection, body.id);
    } else {
      throw new Error('unknown action: ' + body.action);
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
