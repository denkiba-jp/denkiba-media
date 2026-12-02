/**
 * 作業日報アプリ — 記録の保存先（Google スプレッドシート）
 *
 * 使い方は nippo/SETUP.md を参照。
 * 1. スプレッドシートの「拡張機能 > Apps Script」にこのファイルを貼り付ける
 * 2. 関数「setup」を1回実行する（シートとアクセスコードが作られる）
 * 3. 「デプロイ > 新しいデプロイ > ウェブアプリ」で、アクセスできるユーザーを「全員」にして公開する
 */

const SHEET_REC = '記録';
const SHEET_SET = '設定';
const SHEET_SITE = '現場';
const SHEET_EMP = '社員';
const COLS = ['id', 'employee', 'date', 'month', 'kind', 'shift', 'site', 'task', 'start', 'end', 'early', 'overtime', 'note', 'updatedAt'];
const HEAD = ['ID', '社員名', '日付', '月', '区分', '勤務', '現場名', '作業内容', '開始', '終了', '早出', '残業', '備考', '更新日時'];

/** 初回に1回だけ実行する */
function setup() {
  const ss = SpreadsheetApp.getActive();
  const rec = ensureSheet_(ss, SHEET_REC, HEAD);
  rec.getRange(1, 1, rec.getMaxRows(), COLS.length).setNumberFormat('@'); // 「08:00」などが時刻に化けないように文字列で保存
  rec.setFrozenRows(1);
  rec.hideColumns(1); // ID 列は見えなくてよい
  ensureSheet_(ss, SHEET_SITE, ['現場名']).getRange('A:A').setNumberFormat('@');
  ensureSheet_(ss, SHEET_EMP, ['氏名']).getRange('A:A').setNumberFormat('@');
  let s = ss.getSheetByName(SHEET_SET);
  if (!s) {
    s = ss.insertSheet(SHEET_SET);
    s.getRange('A1:B2').setValues([['アクセスコード', ''], ['PDF右上の文字', 'APURO 21期']]);
    s.getRange('A4').setValue('※アクセスコードを変えると、全員がアプリでコードを入れ直すことになります。');
    s.getRange('B1:B2').setNumberFormat('@');
    s.setColumnWidth(1, 160); s.setColumnWidth(2, 220);
  }
  if (!String(s.getRange('B1').getValue()).trim()) {
    s.getRange('B1').setValue(Math.random().toString(36).slice(2, 8));
  }
  const def = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  SpreadsheetApp.getUi().alert('準備ができました。\n\nアクセスコード: ' + s.getRange('B1').getValue() + '\n\n（「設定」シートでいつでも変更できます）');
}

function ensureSheet_(ss, name, header) {
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, header.length).setValues([header]).setFontWeight('bold'); }
  return sh;
}

function doGet() {
  return ContentService.createTextOutput('作業日報の保存先は動いています。');
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, code: 'bad_request', error: '送信内容を読めませんでした' }); }
  try {
    const ss = SpreadsheetApp.getActive();
    const set = ss.getSheetByName(SHEET_SET);
    const code = String(set.getRange('B1').getValue()).trim();
    if (!code || String(body.code || '').trim() !== code) return out_({ ok: false, code: 'bad_code', error: 'アクセスコードが違います' });
    const label = String(set.getRange('B2').getValue());
    switch (body.action) {
      case 'login': return out_({ ok: true, label: label });
      case 'month': return out_(Object.assign({ ok: true, label: label }, monthData_(ss, String(body.month || ''))));
      case 'save': return withLock_(() => out_(save_(ss, body.rec || {})));
      case 'delete': return withLock_(() => out_(delete_(ss, String(body.id || ''))));
      case 'removeSite': return withLock_(() => out_(removeFromList_(ss, SHEET_SITE, String(body.site || ''))));
      case 'setLabel': set.getRange('B2').setValue(String(body.label || '').slice(0, 40)); return out_({ ok: true });
      default: return out_({ ok: false, code: 'bad_request', error: '不明な操作です' });
    }
  } catch (err) {
    return out_({ ok: false, code: 'server', error: 'サーバーでエラーが起きました: ' + err.message });
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function listOf_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues().map(r => r[0]).filter(String);
}

function monthData_(ss, month) {
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('月の指定が正しくありません');
  const sh = ss.getSheetByName(SHEET_REC);
  const rows = [];
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, COLS.length).getDisplayValues().forEach(v => {
      if (v[3] !== month) return;
      const o = {}; COLS.forEach((c, i) => o[c] = v[i]); rows.push(o);
    });
  }
  return { rows: rows, sites: listOf_(ss, SHEET_SITE), employees: listOf_(ss, SHEET_EMP) };
}

function clean_(v, max) { return String(v == null ? '' : v).slice(0, max); }

function save_(ss, r) {
  const rec = {
    id: clean_(r.id, 60) || Utilities.getUuid(),
    employee: clean_(r.employee, 40).trim(),
    date: clean_(r.date, 10),
    kind: ['work', 'holiday', 'paid_leave'].indexOf(r.kind) >= 0 ? r.kind : 'work',
    shift: r.shift === 'night' ? 'night' : (r.kind === 'work' ? 'day' : ''),
    site: clean_(r.site, 120).trim(), task: clean_(r.task, 1000).trim(),
    start: clean_(r.start, 5), end: clean_(r.end, 5),
    early: clean_(r.early, 30), overtime: clean_(r.overtime, 30), note: clean_(r.note, 200),
    updatedAt: new Date().toISOString()
  };
  if (!rec.employee) throw new Error('社員名がありません');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(rec.date)) throw new Error('日付が正しくありません');
  rec.month = rec.date.slice(0, 7);
  const sh = ss.getSheetByName(SHEET_REC);
  const values = [COLS.map(c => rec[c])];
  const row = findRow_(sh, rec.id);
  if (row) sh.getRange(row, 1, 1, COLS.length).setValues(values);
  else sh.getRange(sh.getLastRow() + 1, 1, 1, COLS.length).setNumberFormat('@').setValues(values);
  if (rec.kind === 'work' && rec.site) addToList_(ss, SHEET_SITE, rec.site);
  addToList_(ss, SHEET_EMP, rec.employee);
  return { ok: true, id: rec.id };
}

function findRow_(sh, id) {
  if (!id || sh.getLastRow() < 2) return 0;
  const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return 0;
}

function delete_(ss, id) {
  const sh = ss.getSheetByName(SHEET_REC);
  const row = findRow_(sh, id);
  if (row) sh.deleteRow(row);
  return { ok: true };
}

function addToList_(ss, name, value) {
  if (listOf_(ss, name).indexOf(value) >= 0) return;
  const sh = ss.getSheetByName(name);
  sh.getRange(sh.getLastRow() + 1, 1).setNumberFormat('@').setValue(value);
}

function removeFromList_(ss, name, value) {
  const sh = ss.getSheetByName(name);
  if (sh.getLastRow() < 2) return { ok: true };
  const raw = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues();
  for (let i = raw.length - 1; i >= 0; i--) if (raw[i][0] === value) sh.deleteRow(i + 2);
  return { ok: true };
}
