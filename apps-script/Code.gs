/** @OnlyCurrentDoc */
/**
 * 家計簿：スプレッドシート側のプログラム（Google Apps Script）
 *
 * スマホの家計簿アプリ（GitHub Pages）と、このスプレッドシート「家計簿 2027 貯金シミュレーション」の間で
 * データをやり取りします。使い方は README の「最初の設定」を見てください。
 *
 * ・1 行目の @OnlyCurrentDoc で、触れるのを「このスプレッドシートだけ」に限っています
 * ・アプリが書き込むのは「支出ログ」「カード請求」「収入」「残高」「投資の評価額」「家具・家電・日用品」「貯金の目標」の 7 シートです。
 *   「投資の評価額」「家具・家電・日用品」「貯金の目標」のシートと「カード請求」の「うちNISA」の列は、初めて入れたときに自動で作ります
 * ・「固定費」シートは、アプリの設定から足したり変えたりしたときに、一覧の表（A〜G 列）だけを書き換えます。
 *   自動計算の H・I 列には書きません。行を見分けるための ID を J 列に付けます
 * ・「本人」「彼女」シートは、アプリの設定から見込みを変えたときに、給料・賞与・生活費などの行の、選んだ月のセルだけを書き換えます
 * ・「年間イベント」シートは、アプリの「大きな予定」から足したり変えたりしたときに、一覧の表（A〜G 列）だけを書き換えます。
 *   行を見分けるための ID を H 列に付けます
 * ・「前提」シートは、アプリの「大きな予定」から変えたときに、引っ越しと車の項目の値（B 列）だけを書き換えます。自動計算のセルには書きません
 * ・「アプリ連携メモ」シートは、アプリの設定からカードの締め日と引き落とし日を変えたときに、その行の値（B 列）だけを書き換えます
 * ・ほかのシミュレーションのシート（まとめなど）は読むだけで、書き換えません
 * ・入力の行は消しません。削除はその行の「削除」にチェックを入れます
 * ・合言葉は「本人」用と「彼女」（パートナー）用の 2 つ。入力はどちらの携帯でも見られます。
 *   どちらの携帯からも、ふたりのどちらの分でも入れたり直したりできます。「払う人」が届かなければ、合言葉の持ち主の分にします。
 *   彼女の携帯に本人の貯金の推計・予定・固定費も出すかは、「アプリ連携メモ」シートの「彼女の携帯にも全部出す」（はい／いいえ）で決めます
 * ・このファイルに合言葉や個人の情報は入っていません。合言葉は setup を実行したときに作られ、
 *   このスクリプトのプロパティにだけ保存されます
 */
var VERSION = 13;
var RECENT_MAX = 40; /* アプリに返す「最近の入力」の件数 */

/* アプリの項目名 → シートの見出し。見出しで列を探すので、列の順番が変わっても動きます */
var SHEETS = {
  expense: { name: '支出ログ', cols: { id: 'ID', date: '日付', amount: '金額', cat: '分類', payer: '払う人', method: '支払い方法', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  card: { name: 'カード請求', cols: { id: 'ID', date: '引き落とし日', amount: '請求額', card: 'カード名', payer: '払う人', memo: 'メモ', created: '登録日時', deleted: '削除', nisa: 'うちNISA' }, optional: ['nisa'] },
  income: { name: '収入', cols: { id: 'ID', date: '日付', amount: '金額', kind: '種類', payer: '受け取る人', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  balance: { name: '残高', cols: { id: 'ID', date: '日付', amount: '実際の残高', payer: '人', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  /* 「残高」に混ぜると「月次サマリー」の貯金の推計が狂うので、別のシートにする */
  asset: { name: '投資の評価額', auto: true, cols: { id: 'ID', date: '日付', amount: '評価額', kind: '種類', payer: '人', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  /* 買ったものの記録だけ。同じ買い物がカード請求や支出にも入るので、貯金や支出の計算には使わない（readAll_ で分ける） */
  buy: { name: '家具・家電・日用品', auto: true, cols: { id: 'ID', date: '買った日', name: '買ったもの', amount: '金額', kind: '分類', payer: '払った人', memo: 'メモ', created: '登録日時', deleted: '削除' } },
  /* 目標そのものだけ。いまの額や届くかどうかは、アプリが見込みと比べて出す */
  goal: { name: '貯金の目標', auto: true, cols: { id: 'ID', name: '目標の名前', amount: '目標の額', due: 'いつまで', kind: 'だれの', basis: '数えるもの', created: '登録日時', deleted: '削除' } }
};
var TEXT = ['name', 'due']; /* 日付や数字に変わらないように、文字で入れる項目 */
/* アプリから直してよい項目（ID・登録日時は直さない） */
var ME = '本人', PARTNER = '彼女'; /* シートの「払う人」の値と同じ */
var EDITABLE = ['date', 'name', 'amount', 'cat', 'card', 'kind', 'payer', 'method', 'memo', 'deleted', 'nisa', 'due', 'basis'];

/** 最初に 1 回だけ実行する：合言葉を作って実行ログに表示する */
function setup() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(SHEETS).forEach(function (k) {
    var sh = ss.getSheetByName(SHEETS[k].name);
    if (!sh && SHEETS[k].auto) return; /* 初めて入れたときに作る */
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
  if (op.sheet === 'fixed') return applyFixed_(op.item || {}, who);
  if (op.sheet === 'plan') return applyPlan_(op.item || {}, who);
  if (op.sheet === 'event') return applyEvent_(op.item || {}, who);
  if (op.sheet === 'big') return applyBig_(op.item || {}, who);
  if (op.sheet === 'cardDay') return applyCardDay_(op.item || {}, who);
  var def = SHEETS[op.sheet];
  if (!def) throw new Error('sheet');
  var id = String(op.id || (op.item && op.item.id) || '');
  if (!/^[\w-]{4,64}$/.test(id)) throw new Error('id');
  var sh = sheet_(def), map = colMap_(sh, def), sent = op.item || op.fields || {};
  (def.optional || []).forEach(function (f) { if (sent[f] && map[f] === undefined) map[f] = addCol_(sh, def.cols[f]); });
  var row = findRow_(sh, map, id);
  if (op.op === 'add') {
    if (row) return true; /* 同じ ID はもう入っている（二重登録を防ぐ） */
    var it = op.item || {};
    var r = lastRow_(sh, map) + 1, width = sh.getLastColumn();
    var vals = sh.getRange(r, 1, 1, width).getValues()[0];
    var fields_ = Object.keys(def.cols).filter(function (f) { return map[f] !== undefined; });
    fields_.forEach(function (f) {
      var c = map[f];
      if (f === 'id') vals[c] = id;
      else if (f === 'created') vals[c] = new Date();
      else if (f === 'deleted') vals[c] = false;
      else if (f === 'payer') vals[c] = it.payer ? owner_(it.payer) : who; /* 選んだ人の分。なければ合言葉の持ち主 */
      else vals[c] = value_(f, it[f]);
    });
    /* 数式の列（月の自動計算など）には書かない */
    var writable = fields_.map(function (f) { return map[f]; });
    TEXT.forEach(function (f) { if (map[f] !== undefined) sh.getRange(r, map[f] + 1).setNumberFormat('@'); });
    writable.forEach(function (c) { sh.getRange(r, c + 1).setValue(vals[c]); });
    return true;
  }
  if (!row) throw new Error('notfound');
  if (op.op === 'update' || op.op === 'delete') {
    var fields = op.op === 'delete' ? { deleted: op.deleted !== false } : (op.fields || {});
    Object.keys(fields).forEach(function (f) {
      if (EDITABLE.indexOf(f) < 0 || map[f] === undefined) return;
      sh.getRange(row, map[f] + 1).setValue(f === 'deleted' ? !!fields[f] : f === 'payer' ? owner_(fields[f]) : value_(f, fields[f]));
    });
    return true;
  }
  throw new Error('op');
}

/* ===== 固定費：アプリの設定から足す・変える・消す =====
   ・シミュの数式は A8:I40 を見ているので、行は増やさず、消すときも行ごとではなく中身を空にする
   ・途中で金額が変わるときは、アプリが「前の行を終わらせる」と「新しい行を足す」を 1 回で送る。過去の月の計算は変わらない
   ・何度届いても結果が同じになるように、変えた後の中身を丸ごと受け取る */
var FIXED = { name: '固定費', top: 8, rows: 33, fields: ['name', 'amount', 'payer', 'start', 'end', 'method', 'memo'], idCol: 10 };

/* 表を読む。ID がまだない行は「row-行番号」とみなす */
function fixedRows_(sh) {
  return sh.getRange(FIXED.top, 1, FIXED.rows, FIXED.idCol).getValues().map(function (r, i) {
    var row = FIXED.top + i, o = { row: row, id: String(r[FIXED.idCol - 1] || (r[0] === '' ? '' : 'row-' + row)), from: num_(r[7]), to: num_(r[8]) };
    FIXED.fields.forEach(function (f, c) { o[f] = f === 'amount' ? num_(r[c]) : String(r[c]); });
    return o;
  });
}

function applyFixed_(req, who) {
  if (who !== ME) throw new Error('固定費は本人の端末から変えてください');
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(FIXED.name), rows = fixedRows_(sh);
  var labels = ss.getSheetByName('まとめ').getRange('B7:AL7').getValues()[0].map(String);
  var head = sh.getRange(FIXED.top - 1, FIXED.idCol), title = String(head.getValue());
  if (title !== '' && title !== 'ID') throw new Error('「固定費」の J 列が空いていません');
  /* 書き始める前に全部たしかめる（片方だけ書いて止まらないように） */
  var puts = (req.puts || []).map(function (p) { return fixedItem_(p, labels); }), dels = (req.dels || []).map(String);
  var byId = {}; rows.forEach(function (x) { if (x.id) byId[x.id] = x; });
  var free = rows.filter(function (x) { return x.name === '' && x.amount === null && !x.id; });
  dels.forEach(function (id) { if (byId[id]) { free.push(byId[id]); } });
  puts.forEach(function (p) {
    p.at = byId[p.id] || free.shift();
    if (!p.at) throw new Error('固定費の表がいっぱいです（' + FIXED.rows + '行まで）');
  });
  if (title === '') {
    head.setValue('ID');
    rows.forEach(function (x) { if (x.id) sh.getRange(x.row, FIXED.idCol).setValue(x.id); });
  }
  dels.forEach(function (id) {
    var x = byId[id]; if (!x) return;
    sh.getRange(x.row, 1, 1, FIXED.fields.length).clearContent();
    sh.getRange(x.row, FIXED.idCol).clearContent();
    FIXED.fields.forEach(function (f) { x[f] = f === 'amount' ? null : ''; }); x.id = '';
  });
  puts.forEach(function (p) {
    FIXED.fields.forEach(function (f, c) {
      if (p.at[f] === p[f]) return;
      var cell = sh.getRange(p.at.row, c + 1);
      if (f !== 'amount') cell.setNumberFormat('@'); /* 「2027/01」が日付に変わらないように文字で入れる */
      if (f === 'end' && p[f] === labels[0]) { /* いちばん最初の月は選択肢にないので、入れられるようにする */
        var rule = cell.getDataValidation();
        if (rule) cell.setDataValidation(rule.copy().setAllowInvalid(true).build());
      }
      cell.setValue(p[f]);
    });
    if (p.at.id !== p.id) sh.getRange(p.at.row, FIXED.idCol).setValue(p.id);
  });
  return true;
}

/* 1 件の中身をたしかめて、シートに書く形にする */
function fixedItem_(p, labels) {
  var text = function (v, n) { return String(v == null ? '' : v).replace(/^[\s=+]+/, '').slice(0, n); };
  var o = { id: String(p.id || ''), name: text(p.name, 40), amount: value_('amount', p.amount), payer: String(p.payer), start: String(p.start), end: String(p.end), method: String(p.method), memo: text(p.memo, 200) };
  if (!/^[\w-]{4,64}$/.test(o.id)) throw new Error('id');
  if (!o.name || p.amount === '' || p.amount == null) throw new Error('固定費の名前か金額がありません');
  if ([ME, PARTNER, '2人で割る'].indexOf(o.payer) < 0) throw new Error('固定費の払う人');
  if (['クレカ', '口座引き落とし', 'カード・現金', 'その他'].indexOf(o.method) < 0) throw new Error('固定費の支払い方法');
  var s = labels.indexOf(o.start), e = labels.indexOf(o.end);
  if (s < 1 && ['今から', '引っ越しの翌月'].indexOf(o.start) < 0) throw new Error('固定費の始まる月');
  if (e < 0 && o.end !== 'ずっと') throw new Error('固定費の終わる月');
  if (e >= 0 && s > e) throw new Error('固定費の終わる月が、始まる月より前です');
  return o;
}

/* ===== カードの締め日と引き落とし日：「アプリ連携メモ」に、人ごとに 1 行の文字で持つ =====
   例：「10日締め・翌月5日払い」。31 日は月末とみなす（短い月はその月の最後の日） */
var CARD_LAG = ['同じ月', '翌月', '翌々月'], CARD_LABEL = 'のカードの締め日と引き落とし日';

function cardDay_(text) {
  var m = String(text).replace(/\s/g, '').replace(/末日?(?=締め|払い)/g, '31日').match(/^(\d{1,2})日締め・(同じ月|翌月|翌々月)の?(\d{1,2})日払い$/);
  if (!m) return null;
  var o = { close: +m[1], lag: CARD_LAG.indexOf(m[2]), pay: +m[3] };
  return o.close >= 1 && o.close <= 31 && o.pay >= 1 && o.pay <= 31 && (o.lag > 0 || o.pay > o.close) ? o : null;
}

function applyCardDay_(req, who) {
  if (who !== ME) throw new Error('カードの引き落とし日は本人の端末から変えてください');
  if (req.who !== ME && req.who !== PARTNER) throw new Error('カードの引き落とし日の人');
  var text = '';
  if (req.days) {
    text = req.days.close + '日締め・' + CARD_LAG[req.days.lag] + req.days.pay + '日払い';
    if (!cardDay_(text)) throw new Error('カードの締め日か引き落とし日');
  }
  var sh = SpreadsheetApp.getActive().getSheetByName('アプリ連携メモ');
  if (!sh) throw new Error('シート「アプリ連携メモ」がありません');
  var names = sh.getRange('A1:A40').getValues().map(function (r) { return String(r[0]); }), row = names.indexOf(req.who + CARD_LABEL) + 1;
  if (!row) { /* 行がなければ、いちばん下に足す（memo_ が読むのは 40 行目まで） */
    for (row = 40; row > 0 && names[row - 1] === ''; row--);
    if (++row > 40) throw new Error('「アプリ連携メモ」に空いている行がありません');
    sh.getRange(row, 1).setValue(req.who + CARD_LABEL);
  }
  sh.getRange(row, 2).setNumberFormat('@').setValue(text);
  return true;
}

/* ===== 見込み：給料・賞与・生活費などを、選んだ月だけ書き換える =====
   ・「本人」「彼女」シートの月のセルに、数式の代わりに金額を入れる。ほかの月や、合計の数式には触らない
   ・元の数式は、最初に書き換えるときにスクリプトのプロパティに控え、v が null の月はその数式に戻す
   ・賞与は振込額でやり取りする。シートの行は労金預金・財形も足した額なので、ここで足し引きする */
var PLAN = {
  salary: { rows: { '本人': '給与の手取り', '彼女': '給与の手取り（産休・育休中は給付金）' }, sign: 1 },
  bonus: { rows: { '本人': '賞与（7月・12月、貯金に増える額）', '彼女': '賞与（7月・12月）' }, sign: 1 },
  living: { rows: { '本人': 'クレカ・生活費（固定費以外）', '彼女': 'クレカ・生活費（固定費以外）' }, sign: -1 },
  cash: { rows: { '本人': 'その他の支出', '彼女': 'その他の支出' }, sign: -1 },
  once: { rows: { '本人': '臨時の娯楽・出費（金額を入力）', '彼女': '臨時の娯楽・出費（金額を入力）' }, sign: 1 }
};

/* 見込みの行の場所。月の見出しは「項目」の行にある */
function planRow_(ss, who, item) {
  var sh = ss.getSheetByName(who), names = sh.getRange(1, 1, 40, 1).getValues().map(function (r) { return String(r[0]); });
  var row = names.indexOf(PLAN[item].rows[who]) + 1, head = names.indexOf('項目') + 1;
  if (!row || !head) throw new Error('「' + who + '」に「' + PLAN[item].rows[who] + '」がありません');
  return { sh: sh, row: row, months: sh.getRange(head, 2, 1, sh.getLastColumn() - 1).getValues()[0].map(String) };
}

/* 月ごとの見込み。f は、シートの数式で計算している月（false は金額を直接入れた月） */
function plan_(ss) {
  var pre = pre_(ss), out = [];
  [ME, PARTNER].forEach(function (who) {
    Object.keys(PLAN).forEach(function (item) {
      var at = planRow_(ss, who, item), rng = at.sh.getRange(at.row, 2, 1, at.months.length), v = rng.getValues()[0], f = rng.getFormulas()[0], kept = item === 'bonus' ? kept_(pre, who) : 0;
      out.push({ who: who, item: item, cells: at.months.map(function (m, i) { var n = PLAN[item].sign * (num_(v[i]) || 0); return { m: m, v: Math.round(n - Math.min(kept, n)), f: f[i] !== '' }; }).filter(function (c) { return /^\d{4}\/\d{2}$/.test(c.m); }) });
    });
  });
  return out;
}

function applyPlan_(req, who) {
  if (who !== ME) throw new Error('見込みは本人の端末から変えてください');
  var item = String(req.item), p = String(req.who);
  if (!Object.prototype.hasOwnProperty.call(PLAN, item) || (p !== ME && p !== PARTNER)) throw new Error('見込みの項目');
  var ss = SpreadsheetApp.getActive(), at = planRow_(ss, p, item), kept = item === 'bonus' ? kept_(pre_(ss), p) : 0;
  var rng = at.sh.getRange(at.row, 2, 1, at.months.length), now = rng.getFormulas()[0], props = PropertiesService.getScriptProperties(), key = 'PLAN_' + (p === ME ? 'me' : 'partner') + '_' + item, base = props.getProperty(key);
  /* 書き始める前に全部たしかめる */
  var cells = (req.cells || []).map(function (c) {
    var i = at.months.indexOf(String(c.m));
    if (i < 0) throw new Error('見込みの月');
    if (c.v === '' || c.v === undefined) throw new Error('見込みの金額');
    return { i: i, v: c.v === null ? null : value_('amount', c.v) };
  });
  if (!base) {
    var k = -1; now.forEach(function (x, i) { if (k < 0 && x !== '') k = i; });
    if (k >= 0) { base = at.sh.getRange(at.row, 2 + k).getFormulaR1C1(); props.setProperty(key, base); }
  }
  if (!base && cells.some(function (c) { return c.v === null; })) throw new Error('元の計算式が分かりません');
  cells.forEach(function (c) {
    var cell = at.sh.getRange(at.row, 2 + c.i);
    if (c.v === null) { if (now[c.i] === '') cell.setFormulaR1C1(base); }
    else cell.setValue(PLAN[item].sign * (c.v ? c.v + kept : 0));
  });
  return true;
}

/* ===== 年間イベント：アプリの「大きな予定」から足す・変える・消す =====
   ・シミュの数式は 6〜30 行目を見ているので、行は増やさず、消すときも行ごとではなく中身を空にする
   ・固定費と同じく、変えた後の中身を丸ごと受け取る（何度届いても結果が同じになる） */
var EVENT = { name: '年間イベント', top: 6, rows: 25, fields: ['name', 'amount', 'payer', 'month', 'repeat', 'year', 'memo'], idCol: 8 };

function eventRows_(sh) {
  return sh.getRange(EVENT.top, 1, EVENT.rows, EVENT.idCol).getValues().map(function (r, i) {
    var row = EVENT.top + i, o = { row: row, id: String(r[EVENT.idCol - 1] || (r[0] === '' ? '' : 'ev-' + row)) };
    EVENT.fields.forEach(function (f, c) { o[f] = f === 'amount' || f === 'month' || f === 'year' ? num_(r[c]) : String(r[c]); });
    return o;
  });
}

function eventItem_(p) {
  var text = function (v, n) { return String(v == null ? '' : v).replace(/^[\s=+]+/, '').slice(0, n); };
  var o = { id: String(p.id || ''), name: text(p.name, 40), amount: value_('amount', p.amount), payer: String(p.payer), month: Number(p.month), repeat: String(p.repeat), year: Number(p.year), memo: text(p.memo, 200) };
  if (!/^[\w-]{4,64}$/.test(o.id)) throw new Error('id');
  if (!o.name || p.amount === '' || p.amount == null) throw new Error('行事の名前か金額がありません');
  if ([ME, PARTNER, '2人で割る'].indexOf(o.payer) < 0) throw new Error('行事の払う人');
  if (['毎年', '1回だけ'].indexOf(o.repeat) < 0) throw new Error('行事のくり返し');
  if (!(o.month >= 1 && o.month <= 12 && o.month % 1 === 0) || !(o.year >= 2020 && o.year <= 2100 && o.year % 1 === 0)) throw new Error('行事の月');
  return o;
}

function applyEvent_(req, who) {
  if (who !== ME) throw new Error('大きな予定は本人の端末から変えてください');
  var sh = SpreadsheetApp.getActive().getSheetByName(EVENT.name), rows = eventRows_(sh);
  var head = sh.getRange(EVENT.top - 1, EVENT.idCol), title = String(head.getValue());
  if (title !== '' && title !== 'ID') throw new Error('「年間イベント」の H 列が空いていません');
  var puts = (req.puts || []).map(eventItem_), dels = (req.dels || []).map(String), byId = {};
  rows.forEach(function (x) { if (x.id) byId[x.id] = x; });
  var free = rows.filter(function (x) { return x.name === '' && x.amount === null && !x.id; });
  dels.forEach(function (id) { if (byId[id]) free.push(byId[id]); });
  puts.forEach(function (p) {
    p.at = byId[p.id] || free.shift();
    if (!p.at) throw new Error('年間イベントの表がいっぱいです（' + EVENT.rows + '行まで）');
  });
  if (title === '') {
    head.setValue('ID');
    rows.forEach(function (x) { if (x.id) sh.getRange(x.row, EVENT.idCol).setValue(x.id); });
  }
  dels.forEach(function (id) {
    var x = byId[id]; if (!x) return;
    sh.getRange(x.row, 1, 1, EVENT.fields.length).clearContent();
    sh.getRange(x.row, EVENT.idCol).clearContent();
    EVENT.fields.forEach(function (f) { x[f] = f === 'amount' || f === 'month' || f === 'year' ? null : ''; }); x.id = '';
  });
  puts.forEach(function (p) {
    EVENT.fields.forEach(function (f, c) {
      if (p.at[f] === p[f]) return;
      var cell = sh.getRange(p.at.row, c + 1);
      if (f === 'name' || f === 'memo') cell.setNumberFormat('@');
      cell.setValue(p[f]);
    });
    if (p.at.id !== p.id) sh.getRange(p.at.row, EVENT.idCol).setValue(p.id);
  });
  return true;
}

/* ===== 引っ越しと車：「前提」シートの B 列を、アプリの「大きな予定」から変える =====
   ・A 列の項目名で行を探す。（自動）のセルや数式のセルには書かない
   ・pick は、そのセルの選択肢（入力規則）にあるものだけを受け付ける */
var BIG = {
  moveMonth: { re: /^引っ越す月$/, type: 'pick' },
  moveCost: { re: /^初期費用$/, type: 'yen' },
  moveGoods: { re: /^家電・家具・日用品（初期費用）$/, type: 'yen' },
  share: { re: /^本人の負担割合/, type: 'rate', max: 1 },
  carWay: { re: /^車の買い方$/, type: 'pick' },
  carMonth: { re: /車を買う月$/, type: 'pick' },
  carPrice: { re: /^車の購入額/, type: 'yen' },
  carDown: { re: /^ローンの頭金/, type: 'yen' },
  carKeep: { re: /車を買うときに手元に残す貯金$/, type: 'yen' },
  carRate: { re: /^ローンの金利/, type: 'rate', max: 0.2 },
  carYears: { re: /^ローンの返済年数$/, type: 'years' },
  oldPrice: { re: /の売却額$/, type: 'yen' },
  oldIn: { re: /の売却額を新しい車の頭金に入れる？$/, type: 'pick' },
  oldMonth: { re: /を売る月$/, type: 'pick' }
};
/* シミュが計算した車の内訳（読むだけ） */
var CAR_AUTO = { trade: /^（自動）車の頭金に回す/, downAll: /^（自動）.*貯金から入れる頭金/, loanAll: /^（自動）ローンの借入額（全部/, payAll: /^（自動）ローンの月々の返済（全部/, loanSet: /^（自動）ローンの借入額（「ローンで買う/, paySet: /^ローンの月々の返済/ };

function bigRows_(ss) {
  var sh = ss.getSheetByName('前提'), names = sh.getRange('A1:A100').getValues().map(function (r) { return String(r[0]); });
  return { sh: sh, find: function (re, auto) {
    for (var i = 0; i < names.length; i++) if (re.test(names[i]) && (auto || names[i].charAt(0) !== '（')) return i + 1;
    throw new Error('「前提」に引っ越し・車の項目がありません');
  } };
}
/* 選択欄の選択肢。金額や月以外の値（買わない など）もシートのとおりに返す */
function choices_(cell) {
  var rule = cell.getDataValidation(); if (!rule) return [];
  var c = rule.getCriteriaValues()[0], list = c && c.getValues ? c.getValues().map(function (r) { return r[0]; }) : Array.isArray(c) ? c : [];
  return list.map(String).filter(function (v) { return v !== ''; });
}
function big_(ss) {
  var at = bigRows_(ss), out = { car: {} };
  Object.keys(BIG).forEach(function (k) {
    var cell = at.sh.getRange(at.find(BIG[k].re), 2), pick = BIG[k].type === 'pick', v = cell.getValue();
    out[k] = { v: pick ? String(v) : num_(v) };
    if (pick) out[k].opts = choices_(cell);
  });
  Object.keys(CAR_AUTO).forEach(function (k) { out.car[k] = Math.round(num_(at.sh.getRange(at.find(CAR_AUTO[k], true), 2).getValue()) || 0); });
  return out;
}
function applyBig_(req, who) {
  if (who !== ME) throw new Error('大きな予定は本人の端末から変えてください');
  var at = bigRows_(SpreadsheetApp.getActive()), vals = req.vals || {};
  /* 書き始める前に全部たしかめる */
  var puts = Object.keys(vals).map(function (k) {
    if (!Object.prototype.hasOwnProperty.call(BIG, k)) throw new Error('大きな予定の項目');
    var def = BIG[k], cell = at.sh.getRange(at.find(def.re), 2), v = vals[k];
    if (cell.getFormula() !== '') throw new Error('「前提」の数式のセルには書けません');
    if (def.type === 'pick') { v = String(v); if (choices_(cell).indexOf(v) < 0) throw new Error('大きな予定の選択肢'); }
    else if (v === '' || v == null) throw new Error('大きな予定の金額');
    else if (def.type === 'yen') v = value_('amount', v);
    else {
      v = Number(v);
      /* シミュの表は 3 年分で、返済が終わる月を見ていないので、3 年より短い返済は受け付けない */
      if (!isFinite(v) || (def.type === 'years' ? v % 1 !== 0 || v < 3 || v > 10 : v < 0 || v > def.max)) throw new Error('大きな予定の割合か年数');
    }
    return { cell: cell, v: v, pick: def.type === 'pick' };
  });
  puts.forEach(function (p) { if (p.pick) p.cell.setNumberFormat('@'); p.cell.setValue(p.v); });
  return true;
}
/* 引っ越し・行事・車の、月ごとの出入り（シミュの行をそのまま。出ていくお金は負の数） */
function flows_(ss, labels) {
  var pick = function (name, defs) {
    var sh = ss.getSheetByName(name), v = sh.getRange(1, 1, 40, sh.getLastColumn()).getValues(), head = [], out = {};
    v.forEach(function (r) { if (r[0] === '項目' && !head.length) head = r.map(String); });
    Object.keys(defs).forEach(function (k) {
      var row = v.filter(function (r) { return defs[k].test(String(r[0])); })[0];
      if (!row) throw new Error('「' + name + '」に大きな予定の行がありません');
      out[k] = labels.map(function (m) { var c = head.indexOf(m); return c > 0 ? Math.round(num_(row[c]) || 0) : 0; });
    });
    return out;
  };
  return { me: pick(ME, { move: /^引っ越しの一時費用/, event: /^年間イベント/, sell: /の売却（/ }), partner: pick(PARTNER, { move: /^引っ越しの一時費用/, event: /^年間イベント/, car: /^車の購入/ }) };
}

/* ===== 1年のふり返り：月・人・分類ごとの合計（最近の入力より前の分も入る） ===== */
function stats_(rows) {
  var by = {}, out = [];
  rows.forEach(function (it) {
    if (['expense', 'card', 'income'].indexOf(it.sheet) < 0 || !it.date) return;
    var m = it.date.slice(0, 7).replace('-', '/'), n = String((it.sheet === 'expense' ? it.cat : it.sheet === 'card' ? it.card : it.kind) || ''), k = [m, it.payer, it.sheet, n].join('|');
    if (!by[k]) out.push(by[k] = { m: m, who: it.payer, sheet: it.sheet, name: n, amount: 0, n: 0 });
    by[k].amount += it.amount || 0; by[k].n++;
  });
  return out;
}

/* 値をシート用に直す：日付は日付、金額は数値、ほかは文字 */
function value_(f, v) {
  if (v === undefined || v === null) return '';
  if (f === 'date') {
    var m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if (!m) throw new Error('date');
    return new Date(+m[1], +m[2] - 1, +m[3]);
  }
  if (f === 'amount' || f === 'nisa') {
    var n = Math.round(Number(v));
    if (!isFinite(n) || n < 0 || n > 99999999) throw new Error('amount');
    return n;
  }
  if (f === 'due' && !/^\d{4}\/\d{2}$/.test(String(v))) throw new Error('目標の月');
  if (f === 'name') return String(v).replace(/^[\s=+]+/, '').slice(0, 40);
  return String(v).slice(0, 200);
}

/* 見出しの行から「項目名 → 列番号（0 始まり）」を作る */
function colMap_(sh, def) {
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String);
  var map = {};
  Object.keys(def.cols).forEach(function (f) {
    var i = head.indexOf(def.cols[f]);
    if (i < 0 && (def.optional || []).indexOf(f) >= 0) return; /* まだない列。使うときに作る */
    if (i < 0) throw new Error('「' + def.name + '」シートに見出し「' + def.cols[f] + '」がありません');
    map[f] = i;
  });
  return map;
}

/* 入力のシート。auto のシート（投資の評価額、家具・家電・日用品、貯金の目標）は、なければ作る */
function sheet_(def) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(def.name);
  if (sh || !def.auto) return sh;
  sh = ss.insertSheet(def.name, ss.getSheets().length);
  var head = Object.keys(def.cols).map(function (f) { return def.cols[f]; });
  sh.getRange(1, 1, 1, head.length).setValues([head]);
  sh.setFrozenRows(1);
  return sh;
}

/* いちばん右に見出しを足して、その列番号（0 始まり）を返す */
function addCol_(sh, title) {
  var c = sh.getLastColumn() + 1;
  if (c > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns());
  sh.getRange(1, c).setValue(title);
  return c - 1;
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

/* ===== 読み込み：ふたりの入力・支出の合計と、人ごとの貯金の推計・予定・固定費 ===== */
function readMine_() {
  var o = readAll_(), me = o.persons.me;
  o.summary = me.summary; o.months = me.months; o.fixed = me.fixed;
  try { o.plan = plan_(SpreadsheetApp.getActive()); } catch (err) { console.warn('見込みを読めません：' + err); }
  return o;
}

/* パートナーの携帯には、シートで「はい」になっていなければ、本人のシミュの数字と、それが分かるふたりの合計を入れない */
function readPartner_() {
  var o = readAll_(), share = o.share;
  o.summary = { month: o.persons.me.summary.month }; o.months = []; o.fixed = [];
  if (!share) {
    delete o.persons.me; delete o.joint; delete o.jointSync; delete o.buyBudget; delete o.big; delete o.events; delete o.flows;
    o.goals = o.goals.filter(function (g) { return g.kind === PARTNER; });
    o.stats = o.stats.filter(function (x) { return x.sheet !== 'income' || x.who === PARTNER; });
    o.recent = o.recent.filter(function (it) { return it.sheet !== 'asset' || it.payer === PARTNER; });
    o.recent.forEach(function (it) { if (it.payer !== PARTNER) delete it.nisa; });
  }
  return o;
}

function readAll_() {
  var ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone(), every = rows_(ss, tz), memo = memo_(ss);
  var only = function (k) { return every.filter(function (it) { return it.sheet === k; }); }, buys = only('buy'), goals = only('goal'), rows = every.filter(function (it) { return it.sheet !== 'buy' && it.sheet !== 'goal'; });
  var fx = fixedRows_(ss.getSheetByName(FIXED.name)).filter(function (f) { return f.name !== '' && f.amount !== null; });
  var fixedOf = function (who) { return fx.filter(function (f) { return f.payer === who || f.payer === '2人で割る'; }); };
  var me = mine_(ss, tz), labels = me.months.map(function (m) { return m.m; }), both = both_(rows, labels, me.summary.month);
  var partner = partner_(ss, rows, labels, me.summary.month);
  me.fixed = fixedOf(ME); partner.fixed = fixedOf(PARTNER);
  /* ふたりの予定の月末残高は、出産・育児の分も入っている「まとめ」の「2人の合計」を使う */
  var tot = simRows_(ss, 'まとめ', labels), joint = labels.map(function (m, i) { return tot('2人の合計', i); });
  /* 実績とシミュの同期。シートの項目名が変わるなどで計算できないときは、同期なしで今まで通り動かす */
  var jointSync = null, fixedShare = null;
  try {
    var pre = pre_(ss);
    fixedShare = pre('本人の負担割合（初期費用・家電家具・食費など）');
    me.sync = syncSim_(simRows_(ss, ME, labels), rows, fx, pre, labels, me.summary.month, ME, memo.monthly[ME] || 0, memo.cardDays.me);
    /* 貯金の推計にも、入れた賞与の月の労金預金を足す（最後の残高のあとの分だけ） */
    me.sync.forEach(function (x) {
      if (!x.rokin || !rows.some(function (it) { return it.sheet === 'income' && it.kind === '賞与' && it.payer === ME && it.date.slice(0, 7).replace('-', '/') === x.m && it.date > me.summary.lastBalanceDate; })) return;
      me.summary.estimate += x.rokin; me.summary.incomeAfter += x.rokin;
    });
    partner.sync = syncSim_(simRows_(ss, PARTNER, labels), rows, fx, pre, labels, me.summary.month, PARTNER, memo.monthly[PARTNER] || 0, memo.cardDays.partner);
    jointSync = labels.map(function (m, i) { return me.sync[i].end + partner.sync[i].end + (tot('出産・育児の累計', i) || 0); });
  } catch (err) { console.warn('同期の計算ができません：' + err); delete me.sync; delete partner.sync; jointSync = null; }
  /* 家具・家電・日用品の予算は、シミュの引っ越しの見込みをそのまま使う */
  var budget = null;
  try { budget = pre_(ss)('家電・家具・日用品（初期費用）'); } catch (err) { console.warn('予算を読めません：' + err); }
  /* 大きな予定（引っ越し・車・行事）。シートの項目名が変わるなどで読めないときは、この画面だけ出さない */
  var big = null, events = null, flows = null;
  try {
    flows = flows_(ss, labels); events = eventRows_(ss.getSheetByName(EVENT.name)).filter(function (e) { return e.name !== '' && e.amount !== null; });
    big = big_(ss);
  } catch (err) { console.warn('大きな予定を読めません：' + err); big = events = flows = null; }
  return { big: big, events: events, flows: flows, goals: goals, stats: stats_(rows), buys: buys, buyBudget: budget, persons: { me: me, partner: partner }, joint: joint, jointSync: jointSync, fixedShare: fixedShare, share: memo.share, cats: cats_(ss), names: memo.names, cardDays: memo.cardDays, recent: recent_(rows), both: both };
}

/* 本人：「月次サマリー」シートの計算をそのまま使う */
function mine_(ss, tz) {
  var sm = ss.getSheetByName('月次サマリー'), num = num_;
  var top = sm.getRange('B1:C6').getValues();
  return {
    summary: {
      estimate: num(top[0][0]), lastBalance: num(top[1][0]), lastBalanceDate: day_(top[1][1], tz),
      incomeAfter: num(top[2][0]), spendAfter: num(top[3][0]), month: String(top[4][0]), fixedTotal: num(top[5][0])
    },
    months: sm.getRange('A9:G45').getValues().filter(function (r) { return r[0] !== ''; }).map(function (r) {
      return { m: String(r[0]), plan: num(r[1]), card: num(r[2]), spend: num(r[3]), total: num(r[4]), diff: num(r[5]), bal: num(r[6]) };
    })
  };
}

/* パートナー：「月次サマリー」と同じ計算を、入力と「彼女」シートからする */
function partner_(ss, rows, labels, month) {
  var mine = rows.filter(function (it) { return it.payer === PARTNER; });
  var last = mine.filter(function (it) { return it.sheet === 'balance'; }).sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : b.created - a.created; })[0];
  var inc = 0, out = 0, by = {};
  mine.forEach(function (it) {
    if (it.sheet === 'balance' || it.sheet === 'asset') return;
    var after = !last || it.date > last.date, a = it.amount || 0;
    if (it.sheet === 'income') { if (after) inc += a; return; }
    if (after) out += a;
    var m = it.date.slice(0, 7).replace('-', '/'), b = by[m] = by[m] || { card: 0, spend: 0 };
    b[it.sheet === 'card' ? 'card' : 'spend'] += a;
  });
  var sim = simRows_(ss, '彼女', labels);
  var months = labels.map(function (m, i) {
    var b = by[m] || { card: 0, spend: 0 }, total = b.card + b.spend;
    var plan = sim('クレカ・生活費（固定費以外）', i) === null ? null : -(sim('クレカ・生活費（固定費以外）', i) + sim('その他の支出', i) + sim('毎月の娯楽費', i)) + sim('臨時の娯楽・出費（金額を入力）', i);
    return { m: m, plan: plan, card: b.card, spend: b.spend, total: total, diff: total && plan !== null ? plan - total : null, bal: sim('彼女の月末残高', i) };
  });
  return {
    summary: { estimate: (last ? last.amount : 0) + inc - out, lastBalance: last ? last.amount : null, lastBalanceDate: last ? last.date : '', incomeAfter: inc, spendAfter: out, month: month, fixedTotal: num_(ss.getSheetByName('固定費').getRange('B4').getValue()) },
    months: months
  };
}

/* ===== 同期：実績がある区分は実績、ない区分はシミュの見込みで、月末残高を計算し直す =====
   ・口座：前の月末＋入金−出金。「残高」に実際の残高があれば、そこを新しいスタートにする
   ・労金預金：賞与から引かれるが、口座（ろうきん）に入るので口座のお金に数える。「賞与」には振込額だけを入れるので、労金預金は「前提」シートの額を足す
   ・天引き：口座の外に積み立てる分（財形など）。「残高」には入っていない前提。「投資の評価額」に「財形など」があれば、その月末をその額に合わせる。
     給与から毎月引かれる積立は「アプリ連携メモ」の「本人の毎月の天引き積立」の額を足す（手取りはもう引かれたあとなので、口座からは引かない）
   ・NISA：積立を足していく。「投資の評価額」に NISA があれば、その月末をその額に合わせる
   ・個別株：最後に入れた評価額のまま横ばいで置く（値上がりは見込まない）。NISA と同じく、すぐ使えるお金には数えない
   ・月末残高（end）＝口座＋天引き。実績も毎月の天引き積立もなければ、シミュの月末残高と同じになる */
var CUT_DAY = 15; /* この日までに入れた残高は給料や引き落としの前、あとなら済んだあととみなす。カードだけは、引き落とし日が分かればその日で分ける */

/* 「前提」シートを、A 列の項目名で引く */
function pre_(ss) {
  var by = {};
  ss.getSheetByName('前提').getRange('A1:B100').getValues().forEach(function (r) { if (r[0] !== '' && by[r[0]] === undefined) by[r[0]] = r[1]; });
  return function (name) { if (by[name] === undefined) throw new Error('「前提」に「' + name + '」がありません'); return num_(by[name]) || 0; };
}

/* 賞与の振込額のほかに貯金に増える分（労金預金＋財形） */
function kept_(pre, who) { return who === ME ? Math.max(0, pre('冬賞与で貯金に増える額（自動）') - pre('冬賞与：口座への振込額（自動）')) : 0; }

function syncSim_(sim, rows, fx, pre, labels, month, who, monthly, cardDay) {
  var mine = who === ME, share = pre('本人の負担割合（初期費用・家電家具・食費など）');
  var need = function (item, i) { var v = sim(item, i); if (v === null || isNaN(v)) throw new Error('「' + who + '」に「' + item + '」がありません'); return v; };
  var kept = kept_(pre, who);
  var outside = mine ? pre('冬賞与：ろうきん財形') : 0;
  var endRow = who + 'の月末残高';
  /* その月の固定費のうち、cond に合う分 */
  var fixed = function (i, cond) {
    return fx.reduce(function (a, f) {
      var part = f.payer === who ? 1 : f.payer === '2人で割る' ? (mine ? share : 1 - share) : 0;
      return part && f.from <= i + 1 && f.to >= i + 1 && cond(f) ? a + (f.amount || 0) * part : a;
    }, 0);
  };
  var isNisa = function (f) { return /NISA/i.test(f.name); }, byCard = function (f) { return !isNisa(f) && /クレカ|カード/.test(f.method); };
  var own = rows.filter(function (it) { return it.payer === who && it.date; });
  var latest = function (sheet, m, kind) {
    return own.filter(function (it) { return it.sheet === sheet && (!kind || it.kind === kind) && it.date.slice(0, 7).replace('-', '/') === m; })
      .sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : b.created - a.created; })[0];
  };
  var bank = need(endRow, 0) - need('月の増減', 0), saved = 0, simSaved = 0, nisa = mine ? pre('本人：今のNISAの評価額') : 0, stock = 0;

  return labels.map(function (m, i) {
    var its = own.filter(function (it) { return it.date.slice(0, 7).replace('-', '/') === m; });
    var pick = function (test) { return its.filter(test); };
    var kind = function (ks) { return pick(function (it) { return it.sheet === 'income' && ks.indexOf(it.kind || 'その他') >= 0; }); };
    var salary = need(mine ? '給与の手取り' : '給与の手取り（産休・育休中は給付金）', i) + (mine ? need('11月分給与・還付（未入金なら）', i) : 0);
    var bonus = need(mine ? '賞与（7月・12月、貯金に増える額）' : '賞与（7月・12月）', i), keep = Math.min(kept, bonus), hold = Math.min(outside, keep), rokin = keep - hold;
    var extra = mine ? 0 : need('臨時の収入（金額を入力）', i);
    var card = need('クレカ・生活費（固定費以外）', i);
    var cash = need('その他の支出', i) + need('毎月の娯楽費', i) - need('臨時の娯楽・出費（金額を入力）', i);
    var fixAll = need('固定費（固定費シートから）', i), nisaPlan = fixed(i, isNisa), fixCard = fixed(i, byCard);
    /* 引っ越し・年間イベント・車など、アプリで入れない分。残りとして出すので、合計はシミュと必ず合う */
    var other = need('月の増減', i) - (salary + bonus + extra + card + cash + fixAll);
    var bills = pick(function (it) { return it.sheet === 'card'; });
    var nisaIn = bills.reduce(function (a, it) { return a + (it.nisa || 0); }, 0);
    /* カードは、引き落とし日の前の日までに入れた残高なら、まだ引かれていないとみなす。NISA の積立も、カード払いなら同じ日 */
    var cardCut = cardDay ? Math.min(cardDay.pay, new Date(+m.slice(0, 4), +m.slice(5), 0).getDate()) - 1 : CUT_DAY;
    var nisaByCard = nisaPlan > 0 && fixed(i, function (f) { return isNisa(f) && !/クレカ|カード/.test(f.method); }) === 0;
    /* カードの請求額には、カード払いの固定費と「うちNISA」が入っている。請求が入ったら見込みの側からは外す */
    var parts = [
      { name: '給料', plan: salary, its: kind(['給料']), sign: 1 },
      { name: '賞与', plan: bonus - keep, its: kind(['賞与']), sign: 1 },
      { name: '労金預金（賞与から）', plan: rokin, its: [], follow: kind(['賞与']), sign: 1 },
      { name: '臨時の収入', plan: extra, its: kind(['臨時収入', 'その他']), sign: 1 },
      { name: 'カード請求', plan: card - fixCard, its: bills, sign: -1, cut: cardCut },
      { name: '現金・臨時の出費', plan: cash, its: pick(function (it) { return it.sheet === 'expense'; }), sign: -1, grows: true },
      { name: 'NISAの積立', plan: nisaIn ? 0 : -nisaPlan, its: [], sign: -1, cut: nisaByCard ? cardCut : CUT_DAY },
      { name: 'そのほかの固定費', plan: fixAll + nisaPlan + fixCard, its: [], sign: -1 },
      { name: '引っ越し・行事・車など', plan: other, its: [], sign: 1 }
    ];
    /* from より後の出入り。from がなければ月の全部 */
    var flow = function (p, from) {
      var sum = function (a) { return a.reduce(function (n, it) { return n + p.sign * (it.amount || 0); }, 0); };
      var after = from ? p.its.filter(function (it) { return it.date > from; }) : p.its, past = from && +from.slice(8) > (p.cut === undefined ? CUT_DAY : p.cut);
      /* 今月とこの先の現金は、使った分が見込みを超えるまで見込みのまま（月の途中で残りを使わないことにしない） */
      if (p.grows && m >= month && !past) return Math.min(p.plan - (sum(p.its) - sum(after)), sum(after));
      /* 労金預金は賞与と同じ日に入る */
      if (from && p.follow && p.follow.length) return p.follow.some(function (it) { return it.date > from; }) ? p.plan : 0;
      return p.its.length ? sum(after) : past ? 0 : p.plan;
    };
    var total = function (from) { return parts.reduce(function (a, p) { return a + flow(p, from); }, 0); };
    var calc = bank + total(''), real = latest('balance', m), worth = latest('asset', m, 'NISA'), shares = latest('asset', m, '個別株'), zaikei = latest('asset', m, '財形など');
    bank = real ? real.amount + total(real.date) : calc;
    saved = zaikei ? zaikei.amount : saved + hold + monthly;
    simSaved += hold;
    nisa = worth ? worth.amount : nisa + (nisaIn || nisaPlan);
    if (shares) stock = shares.amount;
    return {
      m: m, end: Math.round(bank + saved), bank: Math.round(bank), saved: Math.round(saved), simSaved: Math.round(simSaved), rokin: Math.round(rokin), nisa: Math.round(nisa), stock: stock,
      gap: real ? Math.round(bank - calc) : null, realDate: real ? real.date : '', nisaReal: !!worth, nisaPlan: Math.round(nisaPlan),
      parts: m === month ? parts.map(function (p) { return { name: p.name, plan: Math.round(p.plan), value: Math.round(flow(p, '')), real: !!p.its.length }; }) : undefined,
      real: !!(real || worth || shares || zaikei || parts.some(function (p) { return p.its.length; }))
    };
  });
}

/* シミュのシートを、A 列の項目名と月の見出し（「2027/01」の形）で引く。見つからなければ null */
function simRows_(ss, name, labels) {
  var sh = ss.getSheetByName(name), v = sh.getRange(1, 1, 40, sh.getLastColumn()).getValues(), byName = {}, head = [];
  v.forEach(function (r) { if (r[0] === '項目' && !head.length) head = r.map(String); else if (r[0] !== '' && !byName[r[0]]) byName[r[0]] = r; });
  var col = labels.map(function (m) { return head.indexOf(m); });
  return function (item, i) { return byName[item] && col[i] > 0 ? num_(byName[item][col[i]]) : null; };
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

/* 「アプリ連携メモ」シートの設定：表示名と、パートナーの携帯にも全部出すか */
function memo_(ss) {
  var sh = ss.getSheetByName('アプリ連携メモ'), out = { names: { me: '', partner: '' }, share: false, monthly: {}, cardDays: { me: null, partner: null } };
  if (!sh) return out;
  sh.getRange('A1:B40').getValues().forEach(function (r) {
    if (r[0] === ME + 'の表示名') out.names.me = String(r[1]).slice(0, 12);
    if (r[0] === PARTNER + 'の表示名') out.names.partner = String(r[1]).slice(0, 12);
    [ME, PARTNER].forEach(function (w) { if (r[0] === w + 'の毎月の天引き積立') out.monthly[w] = Math.max(0, Number(r[1]) || 0); });
    if (r[0] === ME + CARD_LABEL) out.cardDays.me = cardDay_(r[1]);
    if (r[0] === PARTNER + CARD_LABEL) out.cardDays.partner = cardDay_(r[1]);
    if (r[0] === PARTNER + 'の携帯にも全部出す') out.share = String(r[1]).trim() === 'はい';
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
    var def = SHEETS[k], sh = ss.getSheetByName(def.name);
    if (!sh && def.auto) return;
    var map = colMap_(sh, def), n = lastRow_(sh, map);
    if (n < 2) return;
    sh.getRange(2, 1, n - 1, sh.getLastColumn()).getValues().forEach(function (r) {
      if (r[map.id] === '' || r[map.deleted] === true) return;
      var it = { sheet: k };
      Object.keys(def.cols).forEach(function (f) {
        if (map[f] === undefined) return;
        var v = r[map[f]];
        it[f] = f === 'date' ? day_(v, tz) : f === 'created' ? (v instanceof Date ? v.getTime() : 0) : f === 'amount' || f === 'nisa' ? num_(v) : v;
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
