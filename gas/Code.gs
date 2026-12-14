/**
 * マイファーム体重管理 — データ保存用 API（Google Apps Script）
 *
 * 画面（GitHub Pages）から呼ばれて、スプレッドシートに体重を読み書きします。
 * 使い方は README.md の「Apps Script 側の準備」を見てください。
 */

// 保存先スプレッドシートの ID。
// 空のままなら、このスクリプトが紐づいているスプレッドシートを使います。
// （スプレッドシートの URL の /d/ と /edit の間の文字列）
const SHEET_ID = '';

const RECORD_SHEET = '体重記録';
const SETTING_SHEET = '設定';

/** 最初に一度だけ実行：合言葉を作ってシートを用意します。合言葉は「実行ログ」に出ます。 */
function setup() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('API_KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    props.setProperty('API_KEY', key);
  }
  sheet_(RECORD_SHEET, ['日時', '体重(kg)', 'メモ']);
  sheet_(SETTING_SHEET, ['項目', '値']);
  Logger.log('合言葉: ' + key);
}

function doGet(e) {
  try {
    checkKey_(e.parameter.key);
    return json_(Object.assign({ ok: true }, load_()));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const p = JSON.parse(e.postData.contents || '{}');
    checkKey_(p.key);
    lock.waitLock(10000);

    if (p.action === 'add') {
      const w = Number(p.weight);
      if (!(w > 0 && w < 500)) throw new Error('体重の値が正しくありません');
      sheet_(RECORD_SHEET, ['日時', '体重(kg)', 'メモ'])
        .appendRow([new Date(), w, String(p.memo || '').slice(0, 200)]);
    } else if (p.action === 'setGoal') {
      const g = Number(p.goal);
      if (!(g > 0 && g < 500)) throw new Error('目標体重の値が正しくありません');
      setSetting_('goal', g);
    } else if (p.action === 'deleteLast') {
      const s = sheet_(RECORD_SHEET, ['日時', '体重(kg)', 'メモ']);
      if (s.getLastRow() > 1) s.deleteRow(s.getLastRow());
    } else {
      throw new Error('不明な操作です');
    }
    return json_(Object.assign({ ok: true }, load_()));
  } catch (err) {
    return json_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

// ---- ここから下は内部処理 ----

function book_() {
  return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name, header) {
  const b = book_();
  let s = b.getSheetByName(name);
  if (!s) {
    s = b.insertSheet(name);
    s.appendRow(header);
    s.setFrozenRows(1);
  }
  return s;
}

function checkKey_(key) {
  const want = PropertiesService.getScriptProperties().getProperty('API_KEY');
  if (!want) throw new Error('Apps Script で setup を実行してください');
  if (key !== want) throw new Error('合言葉が違います');
}

function load_() {
  const recSheet = sheet_(RECORD_SHEET, ['日時', '体重(kg)', 'メモ']);
  const rows = recSheet.getDataRange().getValues().slice(1);
  const records = rows
    .filter(function (r) { return r[1] !== '' && !isNaN(Number(r[1])); })
    .map(function (r) {
      return {
        date: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
        weight: Number(r[1]),
        memo: String(r[2] || ''),
      };
    });

  const settings = {};
  sheet_(SETTING_SHEET, ['項目', '値']).getDataRange().getValues().slice(1)
    .forEach(function (r) { if (r[0]) settings[r[0]] = r[1]; });

  return {
    records: records,
    goal: settings.goal !== undefined && settings.goal !== '' ? Number(settings.goal) : null,
  };
}

function setSetting_(k, v) {
  const s = sheet_(SETTING_SHEET, ['項目', '値']);
  const vals = s.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (vals[i][0] === k) { s.getRange(i + 1, 2).setValue(v); return; }
  }
  s.appendRow([k, v]);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
