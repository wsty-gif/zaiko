/**
 * 在庫確認アプリ（iPad）→ このスプレッドシートの「在庫管理」シートに在庫数を書き込む Apps Script
 *
 * 1. KEY を好きな合言葉（英数字）に書き換える
 * 2. デプロイ → 新しいデプロイ → 種類「ウェブアプリ」
 *    次のユーザーとして実行：自分 ／ アクセスできるユーザー：全員
 * 3. 表示されたウェブアプリの URL と合言葉を、アプリの「設定 → スプレッドシート」に入れる
 *
 * 「在庫管理」シートの1行目の見出し（商品名・在庫数・発注目安・単位・保管場所）を見て、
 * 商品名が同じ行の値だけを書き換えます。見出しに「購入必要」「確認日」「主な購入先」が無ければ足します
 * （「最終更新」より左に空いている列があればそこに、無ければ右端に）。
 * シートに無い商品は下に行を足します。ほかの列・ほかのシートには触れません。
 *
 * 事務所のパソコンで「在庫数」「単位」「発注目安」「保管場所」を直した場合、行を足した場合：
 * - アプリは ?action=read でシートを読み、直された値と足された商品を iPad に取り込みます。
 * - アプリは書き込むとき、項目ごとに「アプリが最後に見たシートの値」を送ります
 *   （base＝在庫数｜単位、baseM＝発注目安｜保管場所）。
 *   シートの値がそれと違う（アプリがまだ取り込んでいない変更がある）行は書き換えず、skipped で返します。
 */
const KEY = 'ここを合言葉に書き換える';
const SHEET_NAME = '在庫管理';
const SPREADSHEET_ID = '';   // スプレッドシートから開いた Apps Script なら空のままで OK

const COLS = ['商品名', '在庫数', '発注目安', '単位', '保管場所', '購入必要', '確認日', '主な購入先'];
const FIELDS = { '在庫数': 'stock', '発注目安': 'target', '単位': 'unit', '保管場所': 'loc', '購入必要': 'need', '確認日': 'date', '主な購入先': 'supplier' };

function doGet(e) {
  if (!keyOk_(e)) return json_({ ok: false, error: 'key' });
  if (e.parameter.action === 'read') return json_({ ok: true, items: read_() });
  return json_({ ok: true, app: 'sweets-zaiko', sheet: SHEET_NAME, read: true });
}

/** シートの「商品名・在庫数・単位」を、画面に表示されている文字のまま返す */
function read_() {
  const sh = book_().getSheetByName(SHEET_NAME);
  if (!sh) return [];
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];
  const header = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(function (h) { return String(h).trim(); });
  const cn = header.indexOf('商品名'), cs = header.indexOf('在庫数'), cu = header.indexOf('単位');
  const ct = header.indexOf('発注目安'), cl = header.indexOf('保管場所'), cp = header.indexOf('主な購入先');
  if (cn < 0 || cs < 0) return [];
  return sh.getRange(2, 1, lastRow - 1, lastCol).getDisplayValues()
    .filter(function (r) { return String(r[cn]).trim() !== ''; })
    .map(function (r) {
      const o = { name: String(r[cn]).trim(), stock: r[cs], unit: cu >= 0 ? r[cu] : '' };
      if (ct >= 0 && cl >= 0) { o.target = r[ct]; o.loc = r[cl]; }
      if (cp >= 0) o.supplier = r[cp];   // 事務所で足した行から商品を作るときに使う
      return o;
    });
}

/** 在庫数と単位を比べるための文字（全角→半角、カンマと空白を除く）。アプリ側と同じ決まり */
function norm_(v) {
  return String(v === null || v === undefined ? '' : v).normalize('NFKC').replace(/[,\s]/g, '');
}
function key_(stock, unit) { return norm_(stock) + '|' + norm_(unit); }

function doPost(e) {
  if (!keyOk_(e)) return json_({ ok: false, error: 'key' });
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'json' });
  }
  if (!data || data.app !== 'sweets-zaiko' || !Array.isArray(data.items)) return json_({ ok: false, error: 'format' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  let r = { skipped: [], written: {}, writtenM: {} };
  try {
    r = write_(data) || r;
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true, rows: data.items.length, skipped: r.skipped, written: r.written, writtenM: r.writtenM });
}

function keyOk_(e) {
  return KEY !== 'ここを合言葉に書き換える' && !!e && !!e.parameter && e.parameter.key === KEY;
}

function book_() {
  return SPREADSHEET_ID ? SpreadsheetApp.openById(SPREADSHEET_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

function safe_(v) {
  // 「=」などで始まる文字が数式として扱われないようにする
  return typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : (v === null || v === undefined ? '' : v);
}

function write_(d) {
  const book = book_();
  const sh = book.getSheetByName(SHEET_NAME) || book.insertSheet(SHEET_NAME);

  // 見出し（1行目）。足りない見出しは右に足す
  const width = Math.max(sh.getLastColumn(), 1);
  const header = sh.getRange(1, 1, 1, width).getValues()[0].map(function (h) { return String(h).trim(); });
  while (header.length && header[header.length - 1] === '') header.pop();
  COLS.forEach(function (h) {
    if (header.indexOf(h) >= 0) return;
    const stop = header.indexOf('最終更新') >= 0 ? header.indexOf('最終更新') : header.length;
    const lr = sh.getLastRow();
    let slot = -1;
    for (let i = 0; i < stop && slot < 0; i++) {
      if (header[i] !== '') continue;
      const vals = lr >= 2 ? sh.getRange(2, i + 1, lr - 1, 1).getValues() : [];
      if (vals.every(function (r) { return r[0] === '' || r[0] === null; })) slot = i;   // 見出しも中身も空の列
    }
    if (slot < 0) { header.push(h); slot = header.length - 1; } else header[slot] = h;
    sh.getRange(1, slot + 1).setValue(h);
  });
  const col = {};
  COLS.forEach(function (h) { col[h] = header.indexOf(h) + 1; });

  // 商品名の列から、行の位置を探す（前の名前でも探し、見つかったら今の名前に直す）
  const lastRow = sh.getLastRow();
  const names = lastRow >= 2 ? sh.getRange(2, col['商品名'], lastRow - 1, 1).getValues().map(function (r) { return String(r[0]).trim(); }) : [];
  while (names.length && names[names.length - 1] === '') names.pop();
  const rowOf = {}, merged = {}, cleared = [];
  let namesChanged = false;
  d.items.forEach(function (it) {
    let i = names.indexOf(it.name), j = -1;
    (it.aliases || []).some(function (a) { const x = names.indexOf(a); if (x >= 0) { j = x; return true; } return false; });
    if (j >= 0 && i >= 0 && j !== i) {   // 名前を変える前の行と、変えたあとに下に足された行の両方がある → 元の行を使い、足された行は空にする
      cleared.push(i); names[i] = ''; i = -1; merged[it.name] = true;
    }
    if (i < 0 && j >= 0) { names[j] = it.name; i = j; namesChanged = true; }
    if (i < 0) { names.push(it.name); i = names.length - 1; namesChanged = true; }
    rowOf[it.name] = i;
  });
  if (cleared.length) namesChanged = true;
  const n = names.length;
  if (!n) return null;
  if (namesChanged) sh.getRange(2, col['商品名'], n, 1).setValues(names.map(function (x) { return [x]; }));

  // 事務所で直されて、アプリがまだ取り込んでいない行は書き換えない（アプリが次に読み込んで取り込む）
  const curStock = sh.getRange(2, col['在庫数'], n, 1).getDisplayValues();
  const curUnit = sh.getRange(2, col['単位'], n, 1).getDisplayValues();
  const curTarget = sh.getRange(2, col['発注目安'], n, 1).getDisplayValues();
  const curLoc = sh.getRange(2, col['保管場所'], n, 1).getDisplayValues();
  d.items.forEach(sameUnit_);
  const skipped = [];
  const items = d.items.filter(function (it) {
    if (merged[it.name]) return true;
    const i = rowOf[it.name];
    const okS = typeof it.base !== 'string' || key_(curStock[i][0], curUnit[i][0]) === it.base;
    const okM = typeof it.baseM !== 'string' || key_(curTarget[i][0], curLoc[i][0]) === it.baseM;
    if (okS && okM) return true;
    skipped.push(it.name);
    return false;
  });

  // 列ごとにまとめて書く（ほかの列の数式などは触らない）
  Object.keys(FIELDS).forEach(function (h) {
    const range = sh.getRange(2, col[h], n, 1);
    const vals = range.getValues();
    cleared.forEach(function (i) { vals[i][0] = ''; });
    items.forEach(function (it) {
      if (!Object.prototype.hasOwnProperty.call(it, FIELDS[h])) return;   // 古い版のアプリが送らない列（主な購入先など）は書き換えない
      vals[rowOf[it.name]][0] = safe_(it[FIELDS[h]]);
    });
    range.setValues(vals);
  });
  // 購入が必要な行の「購入必要」をオレンジにする
  const needRange = sh.getRange(2, col['購入必要'], n, 1);
  const bg = needRange.getValues().map(function (r) { return [String(r[0]).indexOf('購入') === 0 ? '#fff0e3' : '#ffffff']; });
  needRange.setBackgrounds(bg);

  // 最終更新（見出しの右）
  let at = header.indexOf('最終更新') + 1;
  if (!at) { at = header.length + 2; sh.getRange(1, at).setValue('最終更新'); }
  sh.getRange(1, at + 1).setValue(d.sentAtText || '');

  // 書き込んだ行の「表示されている在庫数・単位」を返す（アプリは次の比較にこれを使う）
  const newStock = sh.getRange(2, col['在庫数'], n, 1).getDisplayValues();
  const newUnit = sh.getRange(2, col['単位'], n, 1).getDisplayValues();
  const newTarget = sh.getRange(2, col['発注目安'], n, 1).getDisplayValues();
  const newLoc = sh.getRange(2, col['保管場所'], n, 1).getDisplayValues();
  const written = {}, writtenM = {};
  items.forEach(function (it) {
    const i = rowOf[it.name];
    written[it.name] = key_(newStock[i][0], newUnit[i][0]);
    writtenM[it.name] = key_(newTarget[i][0], newLoc[i][0]);
  });
  return { skipped: skipped, written: written, writtenM: writtenM };
}

/** 発注目安の単位を在庫数の単位にそろえる（古い版のアプリが「単位の確認が必要」を送ってきたとき）。
 *  在庫数が1つの単位の数（「3」「6以上」）なら、発注目安を同じ単位にして、購入必要を計算し直す */
function sameUnit_(it) {
  const m = String(it.target === undefined || it.target === null ? '' : it.target).match(/^(\d+(?:\.\d+)?)(\D+)$/);
  const unit = String(it.unit || '');
  if (!m || !unit || m[2] === unit) return;
  const s = String(it.stock).match(/^(\d+(?:\.\d+)?)(以上)?$/);
  if (!s) return;   // 「4個＋1袋」のように単位が混ざるときはそのまま
  const target = Number(m[1]), stock = Number(s[1]);
  const need = Math.max(Math.round((target - stock) * 100) / 100, 0);
  it.target = m[1] + unit;
  if (it.need === '単位の確認が必要' || /^購入 /.test(String(it.need || ''))) it.need = need > 0 ? '購入 ' + need + unit : '';
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
