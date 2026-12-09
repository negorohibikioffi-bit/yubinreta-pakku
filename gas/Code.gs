/**
 * レターパック追跡 データ配信（読み取り専用）
 *
 * 使い方
 * 1. 対象スプレッドシートに「追跡番号」タブを作り、1行目に次の見出しを入れる
 *      決済月 | 物件名 | 号室 | 区分 | 宛先 | 発送日 | 追跡番号
 *    - 決済月 : 2026/12 や 2026.12 や 2026-12 のどれでも可（日付セルも可）
 *    - 号室   : 空欄可
 *    - 区分   : 建物管理 / 賃貸管理 / （今後増やす分もそのまま追加できる）
 *    - 宛先   : 「弊社 ➡ ○○」の ○○ 部分
 *    - 発送日 : 日付セル
 *    - 追跡番号 : 12桁（ハイフン・全角可）
 * 2. 拡張機能 → Apps Script に、このファイルを貼り付けて保存
 * 3. デプロイ → 新しいデプロイ → 種類「ウェブアプリ」
 *      実行ユーザー: 自分 / アクセスできるユーザー: 全員
 * 4. 発行された「ウェブアプリのURL」を、リポジトリの config.js の apiUrl に設定
 *
 * セキュリティ
 * - このスクリプトは「追跡番号」タブの上記7列だけを読む。お客様氏名・金融機関など他のタブ/列は一切読まない。
 * - 書き込み処理(doPost等)は持たない。URLにアクセスしても読み取りのみ。
 * - ウェブアプリのURLを知る人は誰でも読める点に注意（URLは公開しない）。
 */
var SHEET_NAME = '追跡番号';
var CATEGORY_ORDER = ['建物管理', '賃貸管理'];

function doGet() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  var payload = sheet
    ? buildPayload(sheet.getDataRange().getValues(), Session.getScriptTimeZone())
    : { error: 'sheet-not-found', categories: CATEGORY_ORDER, cases: [] };
  return ContentService.createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function pad(n) { return (n < 10 ? '0' : '') + n; }

function toDate(v) {            // -> 'YYYY-MM-DD' | ''
  if (v instanceof Date) return v.getFullYear() + '-' + pad(v.getMonth() + 1) + '-' + pad(v.getDate());
  var m = String(v).match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  return m ? m[1] + '-' + pad(+m[2]) + '-' + pad(+m[3]) : '';
}
function toMonth(v) {           // -> 'YYYY-MM' | ''
  if (v instanceof Date) return v.getFullYear() + '-' + pad(v.getMonth() + 1);
  var m = String(v).match(/(\d{4})\D+(\d{1,2})/);
  return m ? m[1] + '-' + pad(+m[2]) : '';
}
function toNumber(v) {          // 全角→半角し数字のみ。12桁でなければ ''
  var s = String(v).replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).replace(/\D/g, '');
  return s.length === 12 ? s : '';
}

/** values: getValues() の2次元配列（1行目=見出し）。副作用なし・テスト可能。 */
function buildPayload(values) {
  var head = values[0].map(function (h) { return String(h).trim(); });
  var col = {};
  ['決済月', '物件名', '号室', '区分', '宛先', '発送日', '追跡番号'].forEach(function (k) { col[k] = head.indexOf(k); });
  var cases = {}, order = [], cats = CATEGORY_ORDER.slice(), skipped = 0;

  values.slice(1).forEach(function (r) {
    if (r.every(function (c) { return c === '' || c === null; })) return;
    var month = toMonth(r[col['決済月']]), name = String(r[col['物件名']] || '').trim();
    var room = col['号室'] >= 0 ? String(r[col['号室']] || '').trim() : '';
    var cat = String(r[col['区分']] || '').trim(), num = toNumber(r[col['追跡番号']]);
    if (!month || !name || !cat || !num) { skipped++; return; }
    if (cats.indexOf(cat) < 0) cats.push(cat);
    var title = room ? name + ' ' + room : name, id = month + '|' + title;
    if (!cases[id]) { cases[id] = { id: id, name: title, settlement: month, entries: [] }; order.push(id); }
    cases[id].entries.push({
      category: cat, from: '弊社', to: String(r[col['宛先']] || '').trim(),
      date: toDate(r[col['発送日']]), number: num
    });
  });
  return { categories: cats, cases: order.map(function (k) { return cases[k]; }), skipped: skipped };
}
