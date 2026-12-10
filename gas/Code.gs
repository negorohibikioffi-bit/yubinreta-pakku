/**
 * レターパック追跡 データ配信（読み取り専用）
 *
 * 既存の月別シート（2026.1, 2026.2 … ）をそのまま読む。
 * 響さんが追加するのは「宛先」「追跡番号」の2列だけ。
 *
 * 【シートへの列の足し方】
 *   2行目の見出しに、区分名つきで次の列を足す（並ぶ位置はどこでもOK、見出しの文字で探す）。
 *       建物管理宛先 | 建物管理追跡番号 | 建物管理返送用宛先 | 建物管理返送追跡番号
 *       賃貸管理宛先 | 賃貸管理追跡番号 | 賃貸管理返送用宛先 | 賃貸管理返送追跡番号
 *   ※ 「建物管理」「賃貸管理」の部分は、既存の「建物管理変更書類」「賃貸管理変更書類」と同じ区分名にする。
 *     これで 受取日/タスクボール/発送日 と宛先・追跡番号が区分ごとにつながる。
 *   ※ 返送用は「○○返送用宛先」「○○返送追跡番号」（画面では「宛先 ➡ 返送用宛先」。返送用宛先が空なら弊社）。
 *   ※ 今後 書類の種類を増やすときも「○○宛先」「○○追跡番号」を足せば、画面に自動で出る。
 *   ※ 区分名なしの「宛先」「追跡番号」だけの場合は、その列が属するまとまり（例: レターパック）を1つの区分として扱う。
 *
 * 【読み取る列】（見出しの文字で探すので、列の位置が多少ずれてもOK）
 *   共通 : 決済日 / お客様氏名 / 物件名 / 号室 / 担当、同行
 *   各区分: 受取日 / タスクボール / 記入日or発送日 / 宛先 / 追跡番号
 *   → 金融機関・備考・権利証・データ保管先 などは読まない。
 *
 * 【デプロイ】
 *   拡張機能 → Apps Script に貼り付けて保存 → デプロイ → 新しいデプロイ → ウェブアプリ
 *   実行ユーザー: 自分 / アクセスできるユーザー: 全員 → 発行URLを config.js の apiUrl に設定
 *
 * 【注意】ウェブアプリのURLを知る人は誰でも読める。お客様氏名は既定で「姓＋様」に伏せる(下の設定)。
 */
var SHOW_FULL_CUSTOMER = false;   // true にすると氏名をフルで返す（公開範囲に注意）
var SHEET_NAME_RE = /^(\d{4})\.(\d{1,2})$/;   // 月別シート名: 2026.12

function doGet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheets = ss.getSheets()
    .filter(function (s) { return SHEET_NAME_RE.test(s.getName()); })
    .map(function (s) { return { name: s.getName(), values: s.getDataRange().getValues() }; });
  return json_(buildPayload(sheets, SHOW_FULL_CUSTOMER, readStatuses_(ss), readRegDates_(ss), readNotes_(ss)));
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ---------- 追跡番号を入れた日の記録 ----------
 * 月別シートの「…追跡番号」列に12桁の番号を入力 → onEdit が「番号登録日」タブに日付を自動で書く（A:追跡番号 / B:登録日 / C:日時）。
 * 同じ番号は最初の1回だけ記録（あとで書き換えても日付は変わらない）。アプリはこの日付から経過日数を数える。
 * 記録がない番号（導入前から入っていたもの）は、これまでどおり発送日から数える。
 * ※ 手で入力・貼り付けしたときに動く。動かない場合は、Apps Scriptの「トリガー」で onEdit（スプレッドシートから／編集時）を追加する。
 */
var REG_SHEET = '番号登録日';

function readRegDates_(ss) {
  var map = {}, sh = ss.getSheetByName(REG_SHEET);
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    var n = toNumber(r[0]), d = r[1];
    if (d instanceof Date) d = Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');
    if (n && /^\d{4}-\d{2}-\d{2}/.test(String(d))) map[n] = String(d).slice(0, 10);
  });
  return map;
}

function onEdit(e) {
  try {
    var rg = e && e.range; if (!rg) return;
    var sh = rg.getSheet(); if (!SHEET_NAME_RE.test(sh.getName())) return;
    var nr = rg.getNumRows(), nc = rg.getNumColumns(); if (nr * nc > 500) return;
    var hr = Math.min(6, sh.getLastRow());
    var heads = sh.getRange(1, rg.getColumn(), hr, nc).getValues(), vals = rg.getValues(), nums = [], i, j, k;
    for (j = 0; j < nc; j++) {
      var isTrack = false;
      for (k = 0; k < hr; k++) if (/追跡番号/.test(String(heads[k][j]))) isTrack = true;   // 見出しに「追跡番号」を含む列だけ
      if (!isTrack) continue;
      for (i = 0; i < nr; i++) { var n = toNumber(vals[i][j]); if (n && nums.indexOf(n) < 0) nums.push(n); }
    }
    if (!nums.length) return;
    var ss = sh.getParent(), lock = null;
    try { lock = LockService.getScriptLock(); lock.waitLock(5000); } catch (x) { lock = null; }
    try {
      var reg = ss.getSheetByName(REG_SHEET);
      if (!reg) { reg = ss.insertSheet(REG_SHEET); reg.getRange(1, 1, 1, 3).setValues([['追跡番号', '登録日', '日時']]); reg.getRange('A:C').setNumberFormat('@'); }
      var have = readRegDates_(ss), now = new Date();
      nums.forEach(function (n) {
        if (have[n]) return;
        reg.appendRow([n, Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy-MM-dd'), Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy-MM-dd HH:mm:ss')]);
      });
    } finally { if (lock) { try { lock.releaseLock(); } catch (y) {} } }
  } catch (err) { /* 記録の失敗で入力を邪魔しない */ }
}

/* 過去分の登録日の取り込み（1回だけ実行）
 * 追跡シール貼り用紙の写真で、番号の横に手書きされていた日付 = 追跡開始日。
 * Apps Script のエディタで関数 importRegDates を選んで「実行」。既にある番号は日付を上書きする（onEditが今日の日付で入れてしまったものの直し）。
 */
var SEED_REG_DATES = [
  ['437177247286', '2026-12-04'], ['437177247301', '2026-12-04'], ['437177247220', '2026-12-02'],
  ['437532057955', '2026-10-29'], ['437532057966', '2026-10-30'], ['437532057970', '2026-10-30'],
  ['437532057981', '2026-11-05'], ['437177247802', '2026-11-05'], ['437532057815', '2026-10-07'],
  ['437532057292', '2026-09-15'], ['239585033542', '2026-12-04'],
  ['239585032400', '2026-05-15'], ['239585032676', '2026-05-27'], ['239585032525', '2026-06-30']
];
function importRegDates() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), reg = ss.getSheetByName(REG_SHEET);
  if (!reg) { reg = ss.insertSheet(REG_SHEET); reg.getRange(1, 1, 1, 3).setValues([['追跡番号', '登録日', '日時']]); }
  reg.getRange('A:C').setNumberFormat('@');
  var rowOf = {}, last = reg.getLastRow();
  if (last >= 2) reg.getRange(2, 1, last - 1, 1).getValues().forEach(function (r, i) { rowOf[toNumber(r[0])] = i + 2; });
  var added = 0, updated = 0;
  SEED_REG_DATES.forEach(function (p) {
    var row = rowOf[p[0]], stamp = p[1] + ' 00:00:00';
    if (row) { reg.getRange(row, 2, 1, 2).setValues([[p[1], stamp]]); updated++; }
    else { reg.appendRow([p[0], p[1], stamp]); added++; }
  });
  Logger.log('追加 ' + added + ' 件 / 上書き ' + updated + ' 件');
}

/* ---------- 案件の完了状況（書き込み） ----------
 * 画面のプルダウンから変更 → doPost → 「状態」タブに保存（A:キー / B:状態 / C:更新日時）。
 * URLを知っている人は誰でも変更できる（パスコードなし）。
 * 悪用対策として、シートに実在する案件のキー以外は書き込まない。誤変更は「状態」タブの変更履歴から戻せる。
 * 状況は3段階それぞれに付けられる（キーの形）:
 *   案件         : 決済月|物件名 号室
 *   建物管理など : 決済月|物件名 号室|建物管理
 *   発送/返送用  : 決済月|物件名 号室|建物管理|send  /  …|return
 * 状態の値: complete=完全完了 / half=一つ完了 / todo=未完了 / customer=お客様保有 / trouble=異常事態 / 空=未設定
 */
var STATUS_SHEET = '状態';
var STATUSES = ['complete', 'half', 'todo', 'customer', 'trouble'];

function readStatuses_(ss) {
  var map = {}, sh = ss.getSheetByName(STATUS_SHEET);
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0] && STATUSES.indexOf(String(r[1])) >= 0) map[String(r[0])] = String(r[1]);
  });
  return map;
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents), key = String(req.key || ''), st = String(req.status || '');
    if (req.action === 'setStatus') {
      if (!key || (st && STATUSES.indexOf(st) < 0)) out = { ok: false, error: 'bad-request' };
      else if (!validKey_(key, validKeys_())) out = { ok: false, error: 'unknown-case' };   // 実在する案件のみ
      else { setStatus_(key, st); out = { ok: true }; }
    } else if (req.action === 'setNote') {
      var tx = String(req.text === undefined || req.text === null ? '' : req.text).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').slice(0, NOTE_MAX);
      if (!key || key.split('|').length !== 2) out = { ok: false, error: 'bad-request' };
      else if (!validKey_(key, validKeys_())) out = { ok: false, error: 'unknown-case' };
      else { setNote_(key, tx); out = { ok: true }; }
    } else if (req.action === 'login') {
      var lr = checkPass_(req.passcode);
      out = lr === 'ok' ? { ok: true } : { ok: false, error: lr };
    } else if (req.action === 'setStatusBatch') {
      var br = checkPass_(req.passcode);                       // 一括変更はパスコード必須（管理画面）
      if (br !== 'ok') out = { ok: false, error: br };
      else {
        var items = (req.items instanceof Array) ? req.items : [], valid = validKeys_(), pairs = [], bad = '';
        if (!items.length || items.length > 40) bad = 'bad-request';
        items.forEach(function (it) {
          var k = String((it && it.key) || ''), s2 = String((it && it.status) || '');
          if (bad) return;
          if (!k || (s2 && STATUSES.indexOf(s2) < 0) || k.split('|').length !== 4) bad = 'bad-request';
          else if (!validKey_(k, valid)) bad = 'unknown-case';
          else pairs.push([k, s2]);
        });
        if (bad) out = { ok: false, error: bad };
        else { setStatusMany_(pairs); out = { ok: true, n: pairs.length }; }
      }
    } else out = { ok: false, error: 'bad-action' };
  } catch (err) { out = { ok: false, error: 'exception' }; }
  return json_(out);
}

/* ---------- 管理画面のパスコード ----------
 * Apps Script の「プロジェクトの設定」→「スクリプト プロパティ」に ADMIN_PASSCODE を登録する（チャットやコードには書かない）。
 * 未登録の間は管理画面に入れない。10回続けて間違えると10分ロック。
 * パスコードで守られるのは「管理画面からの一括変更(setStatusBatch)」。各案件の画面のプルダウン(setStatus)は、これまでどおり誰でも変更できる。
 */
var ADMIN_FAIL_MAX = 10, ADMIN_LOCK_MS = 10 * 60 * 1000;
function safeEq_(a, b) {                       // 長さが違っても同じ手間で比べる
  var n = Math.max(a.length, b.length), d = a.length ^ b.length;
  for (var i = 0; i < n; i++) d |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return d === 0;
}
function checkPass_(p) {                       // 'ok' | 'bad' | 'locked' | 'not-configured'
  var props = PropertiesService.getScriptProperties(), want = props.getProperty('ADMIN_PASSCODE');
  if (!want) return 'not-configured';
  var now = Date.now(), until = Number(props.getProperty('ADMIN_LOCK_UNTIL')) || 0;
  if (until > now) return 'locked';
  if (safeEq_(String(p === undefined || p === null ? '' : p), String(want))) { props.deleteProperty('ADMIN_FAILS'); return 'ok'; }
  var f = (Number(props.getProperty('ADMIN_FAILS')) || 0) + 1;
  if (f >= ADMIN_FAIL_MAX) { props.setProperty('ADMIN_LOCK_UNTIL', String(now + ADMIN_LOCK_MS)); props.deleteProperty('ADMIN_FAILS'); return 'locked'; }
  props.setProperty('ADMIN_FAILS', String(f));
  return 'bad';
}

/* ---------- 備考（誰でも記入できる） ----------
 * 案件を開いた最初の画面の「備考」欄 → 「備考」タブに保存（A:キー / B:備考 / C:更新日時）。キーは 決済月|物件名 号室。
 * 実在する案件のキーだけ受け付ける。最大 NOTE_MAX 文字。誤記入・消去は「備考」タブの変更履歴から戻せる。
 */
var NOTE_SHEET = '備考', NOTE_MAX = 500;
function readNotes_(ss) {
  var map = {}, sh = ss.getSheetByName(NOTE_SHEET);
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { if (r[0]) map[String(r[0])] = String(r[1]); });
  return map;
}
function setNote_(key, tx) {
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(NOTE_SHEET);
    if (!sh) { sh = ss.insertSheet(NOTE_SHEET); sh.getRange(1, 1, 1, 3).setValues([['キー', '備考', '更新日時']]); sh.getRange('A:B').setNumberFormat('@'); }
    var n = sh.getLastRow(), row = 0;
    if (n >= 2) { var keys = sh.getRange(2, 1, n - 1, 1).getValues(); for (var i = 0; i < keys.length; i++) if (String(keys[i][0]) === key) { row = i + 2; break; } }
    if (!row) row = n + 1;
    sh.getRange(row, 1, 1, 2).setNumberFormat('@');      // 「=」などで始まる文字を数式にしない
    sh.getRange(row, 1, 1, 3).setValues([[key, tx, new Date()]]);
  } finally { lock.releaseLock(); }
}

function validKeys_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet(), map = {};
  var sheets = ss.getSheets().filter(function (s) { return SHEET_NAME_RE.test(s.getName()); })
    .map(function (s) { return { name: s.getName(), values: s.getDataRange().getValues() }; });
  buildPayload(sheets, false, {}).cases.forEach(function (c) { map[c.key] = c.entries.map(function (e) { return e.category; }); });
  return map;
}

/** 案件キー、またはそれに「|区分」「|区分|send/return」を足したキーだけを許可する */
function validKey_(key, valid) {
  var p = key.split('|');
  if (p.length < 2 || p.length > 4) return false;
  var cats = valid[p[0] + '|' + p[1]];
  if (!cats) return false;
  if (p.length === 2) return true;
  if (['建物管理', '賃貸管理'].indexOf(p[2]) < 0 && cats.indexOf(p[2]) < 0) return false;
  return p.length === 3 || p[3] === 'send' || p[3] === 'return';
}

function setStatus_(key, st) { setStatusMany_([[key, st]]); }
function setStatusMany_(pairs) {
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(STATUS_SHEET);
    if (!sh) { sh = ss.insertSheet(STATUS_SHEET); sh.getRange(1, 1, 1, 3).setValues([['キー', '状態', '更新日時']]); sh.getRange('A:A').setNumberFormat('@'); }
    var n = sh.getLastRow(), rowOf = {};
    if (n >= 2) sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r, i) { rowOf[String(r[0])] = i + 2; });
    var now = new Date();
    pairs.forEach(function (p) {
      var row = rowOf[p[0]];
      if (!row) { n++; row = n; rowOf[p[0]] = row; }
      sh.getRange(row, 1, 1, 3).setValues([[p[0], p[1], now]]);
    });
  } finally { lock.releaseLock(); }
}

/* ---------- 以下は副作用なしの変換処理（Nodeでもテスト可能） ---------- */
function pad(n) { return (n < 10 ? '0' : '') + n; }
function clean(v) { return String(v === null || v === undefined ? '' : v).replace(/[\s　]/g, ''); }
function text(v) { return String(v === null || v === undefined ? '' : v).trim(); }

function toDate(v, year) {      // -> 'YYYY-MM-DD' | ''
  if (v instanceof Date) return v.getFullYear() + '-' + pad(v.getMonth() + 1) + '-' + pad(v.getDate());
  var s = text(v), m = s.match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
  if (m) return m[1] + '-' + pad(+m[2]) + '-' + pad(+m[3]);
  m = s.match(/(\d{1,2})\D+(\d{1,2})/);              // 年なし「12/7」→ シートの年を補う
  return m && year ? year + '-' + pad(+m[1]) + '-' + pad(+m[2]) : '';
}
function toNumber(v) {          // 全角→半角し数字のみ。12桁でなければ ''
  var s = String(v === null || v === undefined ? '' : v)
    .replace(/[０-９]/g, function (c) { return String.fromCharCode(c.charCodeAt(0) - 0xFEE0); }).replace(/\D/g, '');
  return s.length === 12 ? s : '';
}
function maskName(v, full) {
  var s = text(v);
  return full || !s ? s : s.split(/[\s　]+/)[0] + ' 様';
}

function buildPayload(sheets, showFull, statusMap, regMap, noteMap) {
  var cases = [], cats = [], skipped = 0;
  sheets.forEach(function (sh) {
    var nm = sh.name.match(SHEET_NAME_RE), year = nm ? nm[1] : '', monthFromName = nm ? nm[1] + '-' + pad(+nm[2]) : '';
    var v = sh.values, hr = -1, r, c;
    for (r = 0; r < Math.min(v.length, 15) && hr < 0; r++)
      for (c = 0; c < v[r].length; c++) if (clean(v[r][c]) === '決済日') { hr = r; break; }
    if (hr < 0 || hr + 1 >= v.length) return;
    var top = v[hr], sub = v[hr + 1], width = top.length, col = {}, groups = [];

    for (c = 0; c < width; c++) {
      var t = clean(top[c]);
      if (!t) continue;
      if (t === '決済日') col.date = c;
      else if (t.indexOf('お客様') === 0) col.cust = c;
      else if (t === '物件名') col.name = c;
      else if (t === '号室') col.room = c;
      else if (t.indexOf('担当') === 0) col.staff = c;
      else if (t.indexOf('金融機関') === 0) col.bank = c;
      groups.push({ label: text(top[c]), start: c });
    }
    groups.forEach(function (g, i) { g.end = (i + 1 < groups.length ? groups[i + 1].start : width) - 1; });

    // 区分ごとの列を集める。
    //  (1) 「建物管理変更書類」等のまとまりから 受取日/タスクボール/記入日or発送日
    //  (2) 「宛先」「追跡番号」: 見出しが「建物管理宛先」「賃貸管理追跡番号」のように区分名つきならその区分へ。
    //      区分名なし（単に「宛先」「追跡番号」）なら、その列が属するまとまり（例: レターパック）の区分へ。
    var byCat = {}, order = [];
    function slot(cat) {
      if (!byCat[cat]) { byCat[cat] = { cat: cat }; order.push(cat); }
      return byCat[cat];
    }
    function catOf(label) { return label.replace(/[\s\u3000]/g, '').replace(/変更書類$|書類$/, '') || label; }
    groups.forEach(function (g) {
      var gc = catOf(g.label);
      for (var k = g.start; k <= g.end; k++) {
        var s2 = clean(sub[k]) || (k === g.start ? clean(top[k]) : ''), f;   // 見出しは上段・下段どちらに書いてあってもよい
        if (s2.indexOf('受取日') === 0) slot(gc).recv = k;
        else if (s2 === 'タスクボール') slot(gc).ball = k;
        else if (s2.indexOf('記入日') === 0 || s2.indexOf('発送日') === 0) slot(gc).sent = k;
        else {
          var rt = s2.match(/^(.*?)返送用?宛先$/);        // 例: 建物管理返送用宛先（返送の宛先。空なら弊社）
          if (rt) { slot(rt[1] ? rt[1] : gc).retTo = k; continue; }
          var rm = s2.match(/^(.*?)返送用?追跡番号$/);      // 例: 建物管理返送追跡番号 / 返送用追跡番号
          if (rm) { slot(rm[1] ? rm[1] : gc).ret = k; continue; }
          var m = s2.match(/^(.*?)(宛先|追跡番号)$/);
          if (!m) continue;
          f = slot(m[1] ? m[1] : gc);
          if (m[2] === '宛先') f.to = k; else f.num = k;
        }
      }
    });
    var cg = order.map(function (k) { return byCat[k]; }).filter(function (f) { return f.num !== undefined || f.ret !== undefined; });
    cg.forEach(function (f) { if (cats.indexOf(f.cat) < 0) cats.push(f.cat); });
    if (col.name === undefined || !cg.length) return;

    for (r = hr + 2; r < v.length; r++) {
      var row = v[r], name = text(row[col.name]);
      if (!name) continue;
      var room = col.room !== undefined ? text(row[col.room]) : '';
      var sd = col.date !== undefined ? toDate(row[col.date], year) : '';
      var entries = [];
      cg.forEach(function (f) {
        var num = toNumber(row[f.num]), to = f.to !== undefined ? text(row[f.to]) : '',
            sent = f.sent !== undefined ? toDate(row[f.sent], year) : '',
            recv = f.recv !== undefined ? toDate(row[f.recv], year) : '',
            ball = f.ball !== undefined ? text(row[f.ball]) : '';
        var rnum = f.ret !== undefined ? toNumber(row[f.ret]) : '',
            rto = f.retTo !== undefined ? text(row[f.retTo]) : '';
        // 宛先か追跡番号が入った区分だけ entries に入れる。物件名のある行は、まだ何も入っていなくても案件として返す（アプリで「未登録」と出す）
        if (num || to) entries.push({ category: f.cat, kind: 'send', from: '弊社', to: to, date: sent, received: recv, ball: ball, number: num, reg: (num && regMap && regMap[num]) || '' });
        if (rnum || rto) entries.push({ category: f.cat, kind: 'return', from: to, to: rto || '弊社', date: '', received: '', ball: '', number: rnum, reg: (rnum && regMap && regMap[rnum]) || '' });  // 返送用: 宛先 ➡ 返送用宛先(既定:弊社)
      });
      var cname = room ? name + ' ' + room : name;
      var settlement = sd ? sd.slice(0, 7) : monthFromName, key = settlement + '|' + cname;   // 状態タブのキー
      var subSt = {}, pre = key + '|';                     // 区分・発送/返送用ごとの状況
      if (statusMap) for (var sk in statusMap) if (sk.indexOf(pre) === 0) subSt[sk.slice(pre.length)] = statusMap[sk];
      cases.push({
        id: sh.name + '|' + (r + 1), key: key, status: (statusMap && statusMap[key]) || '', sub: subSt, name: cname,
        settlement: settlement, settleDate: sd,
        customer: col.cust !== undefined ? maskName(row[col.cust], showFull) : '',
        staff: col.staff !== undefined ? text(row[col.staff]) : '',
        bank: col.bank !== undefined ? text(row[col.bank]) : '', note: (noteMap && noteMap[key]) || '', entries: entries
      });
    }
  });
  return { categories: cats, cases: cases, skipped: skipped };
}
