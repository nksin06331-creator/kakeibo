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
 * ・合言葉は「本人」用と「彼女」（パートナー）用の 2 つ。入力はどちらの携帯でも見られます。
 *   どちらの合言葉で来たかで「払う人」を決め、直せるのは自分の入力だけです。
 *   彼女の合言葉では、シミュの数字（貯金の推計・予定・固定費）は返しません
 * ・このファイルに合言葉や個人の情報は入っていません。合言葉は setup を実行したときに作られ、
 *   このスクリプトのプロパティにだけ保存されます
 */
var VERSION = 3;
var RECENT_MAX = 40; /* アプリに返す「最近の入力」の件数 */

/* アプリの項目名 → シートの見出し。見出しで列を探すので、列の順番が変わっても動きます */
var SHEETS = {
  expense: { name: '支出ログ', cols: { id: 'ID', date: '日付', amount: '金額', cat: '分類', payer: '払う人', method: '支払い方法', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  card: { name: 'カード請求', cols: { id: 'ID', date: '引き落とし日', amount: '請求額', card: 'カード名', payer: '払う人', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  income: { name: '収入', cols: { id: 'ID', date: '日付', amount: '金額', kind: '種類', payer: '受け取る人', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  balance: { name: '残高', cols: { id: 'ID', date: '日付', amount: '実際の残高', payer: '人', memo: 'メモ', created: '登録日時', deleted: '削除' } }
};
/* アプリから直してよい項目（ID・登録日時は直さない） */
var ME = '本人', PARTNER = '彼女'; /* シートの「払う人」の値と同じ */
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

/** パートナー用の合言葉を作り直す（携帯をなくしたとき・つなぎをやめるとき）。前の合言葉では入れなくなる */
function changePartnerKey() {
  PropertiesService.getScriptProperties().setProperty('KEY_PARTNER', Utilities.getUuid().replace(/-/g, ''));
  console.log('パートナー用の合言葉を作り直しました。アプリの設定で QR コードを出し直してください');
}

/* パートナー用の合言葉。まだなければ作る（アプリの設定で「パートナーの携帯をつなぐ」を押したとき） */
function partnerKey_() {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var props = PropertiesService.getScriptProperties(), key = props.getProperty('KEY_PARTNER');
    if (!key) { key = Utilities.getUuid().replace(/-/g, ''); props.setProperty('KEY_PARTNER', key); }
    return key;
  } finally { lock.releaseLock(); }
}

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
    var props = PropertiesService.getScriptProperties(), key = props.getProperty('KEY'), key2 = props.getProperty('KEY_PARTNER');
    var who = !key || !req.key ? '' : req.key === key ? ME : key2 && req.key === key2 ? PARTNER : '';
    if (!key) res = { ok: false, error: 'setup' };
    else if (!who) res = { ok: false, error: 'key' };
    else if (req.action === 'partnerKey') res = who === ME ? { ok: true, version: VERSION, partnerKey: partnerKey_() } : { ok: false, error: 'key' };
    else res = sync_(req.ops || [], who);
  } catch (err) {
    res = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(res)).setMimeType(ContentService.MimeType.JSON);
}

/* 届いた操作（追加・修正・削除）を順に反映し、最新の状態を返す */
function sync_(ops, who) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var done = [];
  try {
    ops.forEach(function (op) {
      try { done.push({ qid: op.qid, ok: apply_(op, who) }); }
      catch (err) { done.push({ qid: op.qid, ok: false, error: String(err && err.message || err) }); }
    });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  var out = who === PARTNER ? readPartner_() : readMine_();
  out.ok = true; out.who = who; out.version = VERSION; out.done = done;
  return out;
}

function apply_(op, who) {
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
      else if (f === 'payer') vals[c] = who; /* 誰の分かは合言葉で決める */
      else vals[c] = value_(f, it[f]);
    });
    /* 数式の列（月の自動計算など）には書かない */
    var writable = Object.keys(def.cols).map(function (f) { return map[f]; });
    writable.forEach(function (c) { sh.getRange(r, c + 1).setValue(vals[c]); });
    return true;
  }
  if (!row || owner_(sh.getRange(row, map.payer + 1).getValue()) !== who) throw new Error('notfound'); /* ほかの人の行は直せない */
  if (op.op === 'update' || op.op === 'delete') {
    var fields = op.op === 'delete' ? { deleted: op.deleted !== false } : (op.fields || {});
    Object.keys(fields).forEach(function (f) {
      if (f === 'payer' || EDITABLE.indexOf(f) < 0 || map[f] === undefined) return;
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

/* 払う人が空の行は本人の分とみなす */
function owner_(v) { return String(v) === PARTNER ? PARTNER : ME; }
function num_(v) { return typeof v === 'number' ? v : (v === '' || v === null ? null : Number(v)); }
function day_(d, tz) { return d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : String(d || ''); }

/* ===== 読み込み（本人）：ホーム画面・月ごと・固定費・最近の入力 ===== */
function readMine_() {
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), num = num_;
  var sm = ss.getSheetByName('月次サマリー');
  var top = sm.getRange('B1:C6').getValues();
  var summary = {
    estimate: num(top[0][0]), lastBalance: num(top[1][0]), lastBalanceDate: day_(top[1][1], tz),
    incomeAfter: num(top[2][0]), spendAfter: num(top[3][0]), month: String(top[4][0]), fixedTotal: num(top[5][0])
  };
  var months = sm.getRange('A9:G45').getValues().filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { m: String(r[0]), plan: num(r[1]), card: num(r[2]), spend: num(r[3]), total: num(r[4]), diff: num(r[5]), bal: num(r[6]) };
  });
  var fixed = ss.getSheetByName('固定費').getRange('A8:G40').getValues().filter(function (r) { return r[0] !== '' && r[1] !== ''; }).map(function (r) {
    return { name: String(r[0]), amount: num(r[1]), payer: String(r[2]), start: String(r[3]), end: String(r[4]), method: String(r[5]), memo: String(r[6]) };
  });
  var rows = rows_(ss, tz);
  return { summary: summary, months: months, fixed: fixed, cats: cats_(ss), names: names_(ss), recent: recent_(rows), both: both_(rows, months.map(function (m) { return m.m; }), summary.month) };
}

/* ===== 読み込み（パートナー）：ふたりの入力と、ふたりの支出の合計。シミュの数字は入れない ===== */
function readPartner_() {
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), rows = rows_(ss, tz);
  var month = Utilities.formatDate(new Date(), tz, 'yyyy/MM');
  var labels = ss.getSheetByName('月次サマリー').getRange('A9:A45').getValues().map(function (r) { return String(r[0]); }).filter(String);
  return { summary: { month: month }, months: [], fixed: [], cats: cats_(ss), names: names_(ss), recent: recent_(rows), both: both_(rows, labels, month) };
}

/* ふたりの支出（カード請求＋支出ログ）：月ごとに人別の合計と、今月の内訳 */
function both_(rows, labels, month) {
  var by = {}, parts = {};
  rows.forEach(function (it) {
    if (it.sheet !== 'expense' && it.sheet !== 'card') return;
    var m = it.date.slice(0, 7).replace('-', '/'), b = by[m] = by[m] || { me: 0, partner: 0 };
    b[it.payer === PARTNER ? 'partner' : 'me'] += it.amount || 0;
    if (m === month) { var n = it.sheet === 'card' ? 'カード請求' : String(it.cat || 'その他'); var c = parts[n] = parts[n] || { me: 0, partner: 0 }; c[it.payer === PARTNER ? 'partner' : 'me'] += it.amount || 0; }
  });
  return {
    months: labels.map(function (m) { var b = by[m] || { me: 0, partner: 0 }; return { m: m, me: b.me, partner: b.partner }; }),
    parts: Object.keys(parts).map(function (n) { return { name: n, me: parts[n].me, partner: parts[n].partner }; })
  };
}

/* アプリでの表示名。「アプリ連携メモ」シートの「本人の表示名」「彼女の表示名」の右のセルを読む（なければ空） */
function names_(ss) {
  var sh = ss.getSheetByName('アプリ連携メモ'), out = { me: '', partner: '' };
  if (!sh) return out;
  sh.getRange('A1:B40').getValues().forEach(function (r) {
    if (r[0] === ME + 'の表示名') out.me = String(r[1]).slice(0, 12);
    if (r[0] === PARTNER + 'の表示名') out.partner = String(r[1]).slice(0, 12);
  });
  return out;
}

function cats_(ss) {
  var cm = ss.getSheetByName('分類マスタ');
  return cm.getRange(2, 1, Math.max(1, cm.getLastRow() - 1), 4).getValues()
    .filter(function (r) { return r[0] !== '' && r[3] !== false; })
    .sort(function (a, b) { return (num_(a[1]) || 999) - (num_(b[1]) || 999); })
    .map(function (r) { return { name: String(r[0]), budget: num_(r[2]) }; });
}

/* 削除していない入力を、ふたり分すべて返す */
function rows_(ss, tz) {
  var out = [];
  Object.keys(SHEETS).forEach(function (k) {
    var def = SHEETS[k], sh = ss.getSheetByName(def.name), map = colMap_(sh, def), n = lastRow_(sh, map);
    if (n < 2) return;
    sh.getRange(2, 1, n - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      if (r[map.id] === '' || r[map.deleted] === true) return;
      var it = { sheet: k };
      Object.keys(def.cols).forEach(function (f) {
        var v = r[map[f]];
        it[f] = f === 'date' ? day_(v, tz) : f === 'created' ? (v instanceof Date ? v.getTime() : 0) : f === 'amount' ? num_(v) : v;
      });
      it.id = String(it.id); it.payer = owner_(it.payer);
      out.push(it);
    });
  });
  return out;
}

/* 最近の入力。片方の入力が多くても、もう片方が押し出されないように、人ごとに件数を区切る */
function recent_(rows) {
  var byNew = function (a, b) { return b.created - a.created; }, sorted = rows.slice().sort(byNew);
  return [ME, PARTNER].reduce(function (out, who) {
    return out.concat(sorted.filter(function (it) { return it.payer === who; }).slice(0, RECENT_MAX));
  }, []).sort(byNew);
}
