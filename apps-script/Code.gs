/** @OnlyCurrentDoc */
/**
 * 家計簿：スプレッドシート側のプログラム（Google Apps Script）
 *
 * スマホの家計簿アプリ（GitHub Pages）と、このスプレッドシート「家計簿 2027 貯金シミュレーション」の間で
 * データをやり取りします。使い方は README の「最初の設定」を見てください。
 *
 * ・1 行目の @OnlyCurrentDoc で、触れるのを「このスプレッドシートだけ」に限っています
 * ・アプリが書き込むのは「支出ログ」「カード請求」「収入」「残高」の 4 シートだけです
 * ・行は消しません。削除はその行の「削除」にチェックを入れます
 * ・このファイルに合言葉や個人の情報は入っていません。合言葉は setup を実行したときに作られ、
 *   このスクリプトのプロパティにだけ保存されます
 */
var VERSION = 1;
var RECENT_MAX = 40; /* アプリに返す「最近の入力」の件数 */

/* アプリの項目名 → シートの見出し。見出しで列を探すので、列の順番が変わっても動きます */
var SHEETS = {
  expense: { name: '支出ログ', cols: { id: 'ID', date: '日付', amount: '金額', cat: '分類', payer: '払う人', method: '支払い方法', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  card: { name: 'カード請求', cols: { id: 'ID', date: '引き落とし日', amount: '請求額', card: 'カード名', payer: '払う人', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  income: { name: '収入', cols: { id: 'ID', date: '日付', amount: '金額', kind: '種類', payer: '受け取る人', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  balance: { name: '残高', cols: { id: 'ID', date: '日付', amount: '実際の残高', payer: '人', memo: 'メモ', created: '登録日時', deleted: '削除' } }
};
/* アプリから直してよい項目（ID・登録日時は直さない） */
var EDITABLE = ['date', 'amount', 'cat', 'card', 'kind', 'payer', 'method', 'memo', 'deleted'];

/** 最初に 1 回だけ実行する：合言葉を作って実行ログに表示する */
function setup() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(function (k) {
    var sh = ss.getSheetByName(SHEETS[k].name);
    if (!sh) throw new Error('シート「' + SHEETS[k].name + '」がありません');
    colMap_(sh, SHEETS[k]);
  });
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('KEY');
  if (!key) { key = Utilities.getUuid().replace(/-/g, ''); props.setProperty('KEY', key); }
  console.log('合言葉：' + key);
}

/** 合言葉をもう一度表示する */
function showKey() { console.log('合言葉：' + PropertiesService.getScriptProperties().getProperty('KEY')); }

/** 合言葉を作り直す（漏れたかもしれないとき）。アプリで新しい合言葉を入れ直す */
function changeKey() {
  var key = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('KEY', key);
  console.log('新しい合言葉：' + key);
}

function doGet() { return ContentService.createTextOutput('家計簿アプリの窓口です。'); }

function doPost(e) {
  var res;
  try {
    var req = JSON.parse(e.postData.contents);
    var key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key) res = { ok: false, error: 'setup' };
    else if (req.key !== key) res = { ok: false, error: 'key' };
    else res = sync_(req.ops || []);
  } catch (err) {
    res = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/* 届いた操作（追加・修正・削除）を順に反映し、最新の状態を返す */
function sync_(ops) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var done = [];
  try {
    ops.forEach(function (op) {
      try { done.push({ qid: op.qid, ok: apply_(op) }); }
      catch (err) { done.push({ qid: op.qid, ok: false, error: String(err && err.message || err) }); }
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  var out = read_();
  out.ok = true; out.version = VERSION; out.done = done;
  return out;
}

function apply_(op) {
  var def = SHEETS[op.sheet];
  if (!def) throw new Error('sheet');
  var id = String(op.id || (op.item && op.item.id) || '');
  if (!/^[\w-]{4,64}$/.test(id)) throw new Error('id');
  var sh = SpreadsheetApp.getActive().getSheetByName(def.name), map = colMap_(sh, def);
  var row = findRow_(sh, map, id);
  if (op.op === 'add') {
    if (row) return true; /* 同じ ID はもう入っている（二重登録を防ぐ） */
    var it = op.item || {};
    var r = lastRow_(sh, map) + 1, width = sh.getLastColumn();
    var vals = sh.getRange(r, 1, 1, width).getValues()[0];
    Object.keys(def.cols).forEach(function (f) {
      var c = map[f];
      if (f === 'id') vals[c] = id;
      else if (f === 'created') vals[c] = new Date();
      else if (f === 'deleted') vals[c] = false;
      else vals[c] = value_(f, it[f]);
    });
    /* 数式の列（月の自動計算など）には書かない */
    var writable = Object.keys(def.cols).map(function (f) { return map[f]; });
    writable.forEach(function (c) { sh.getRange(r, c + 1).setValue(vals[c]); });
    return true;
  }
  if (!row) throw new Error('notfound');
  if (op.op === 'update' || op.op === 'delete') {
    var fields = op.op === 'delete' ? { deleted: op.deleted !== false } : (op.fields || {});
    Object.keys(fields).forEach(function (f) {
      if (EDITABLE.indexOf(f) < 0 || map[f] === undefined) return;
      sh.getRange(row, map[f] + 1).setValue(f === 'deleted' ? !!fields[f] : value_(f, fields[f]));
    });
    return true;
  }
  throw new Error('op');
}

/* 値をシート用に直す：日付は日付、金額は数値、ほかは文字 */
function value_(f, v) {
  if (v === undefined || v === null) return '';
  if (f === 'date') {
    var m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) throw new Error('date');
    return new Date(+m[1], +m[2] - 1, +m[3]);
  }
  if (f === 'amount') {
    var n = Math.round(Number(v));
    if (!isFinite(n) || n < 0 || n > 99999999) throw new Error('amount');
    return n;
  }
  return String(v).slice(0, 200);
}

/* 見出しの行から「項目名 → 列番号（0 始まり）」を作る */
function colMap_(sh, def) {
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  var map = {};
  Object.keys(def.cols).forEach(function (f) {
    var i = head.indexOf(def.cols[f]);
    if (i < 0) throw new Error('「' + def.name + '」シートに見出し「' + def.cols[f] + '」がありません');
    map[f] = i;
  });
  return map;
}

/* ID の列で最後に値がある行（チェックボックスや数式の列に左右されない） */
function lastRow_(sh, map) {
  var n = sh.getLastRow();
  if (n < 2) return 1;
  var ids = sh.getRange(2, map.id + 1, n - 1, 1).getValues();
  for (var i = ids.length - 1; i >= 0; i--) if (ids[i][0] !== '') return i + 2;
  return 1;
}

function findRow_(sh, map, id) {
  var n = lastRow_(sh, map);
  if (n < 2) return 0;
  var ids = sh.getRange(2, map.id + 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

/* ===== 読み込み：ホーム画面・月ごと・固定費・最近の入力 ===== */
function read_() {
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
  var day = function (d) { return d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d || ''); };
  var num = function (v) { return typeof v === 'number' ? v : (v === '' || v === null ? null : Number(v)); };

  var sm = ss.getSheetByName('月次サマリー');
  var top = sm.getRange('B1:C6').getValues();
  var summary = {
    estimate: num(top[0][0]), lastBalance: num(top[1][0]), lastBalanceDate: day(top[1][1]),
    incomeAfter: num(top[2][0]), spendAfter: num(top[3][0]), month: String(top[4][0]), fixedTotal: num(top[5][0])
  };
  var months = sm.getRange('A9:G45').getValues().filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { m: String(r[0]), plan: num(r[1]), card: num(r[2]), spend: num(r[3]), total: num(r[4]), diff: num(r[5]), bal: num(r[6]) };
  });

  var fx = ss.getSheetByName('固定費');
  var fixed = fx.getRange('A8:G40').getValues().filter(function (r) { return r[0] !== '' && r[1] !== ''; }).map(function (r) {
    return { name: String(r[0]), amount: num(r[1]), payer: String(r[2]), start: String(r[3]), end: String(r[4]), method: String(r[5]), memo: String(r[6]) };
  });

  var cm = ss.getSheetByName('分類マスタ');
  var cats = cm.getRange(2, 1, Math.max(1, cm.getLastRow() - 1), 4).getValues()
    .filter(function (r) { return r[0] !== '' && r[3] !== false; })
    .sort(function (a, b) { return (num(a[1]) || 999) - (num(b[1]) || 999); })
    .map(function (r) { return { name: String(r[0]), budget: num(r[2]) }; });

  var recent = [];
  Object.keys(SHEETS).forEach(function (k) {
    var def = SHEETS[k], sh = ss.getSheetByName(def.name), map = colMap_(sh, def), n = lastRow_(sh, map);
    if (n < 2) return;
    var start = Math.max(2, n - RECENT_MAX + 1);
    sh.getRange(start, 1, n - start + 1, sh.getLastColumn()).getValues().forEach(function (r) {
      if (r[map.id] === '' || r[map.deleted] === true) return;
      var it = { sheet: k };
      Object.keys(def.cols).forEach(function (f) {
        var v = r[map[f]];
        it[f] = f === 'date' ? day(v) : f === 'created' ? (v instanceof Date ? v.getTime() : 0) : f === 'amount' ? num(v) : v;
      });
      it.id = String(it.id);
      recent.push(it);
    });
  });
  recent.sort(function (a, b) { return b.created - a.created; });
  return { summary: summary, months: months, fixed: fixed, cats: cats, recent: recent.slice(0, RECENT_MAX) };
}
