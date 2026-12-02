/**
 * 複数シート一括結合ツール（Google Apps Script版）
 *
 * 使い方: スプレッドシートの「拡張機能 > Apps Script」にこのコードを貼り付けて保存 →
 *         スプレッドシートを再読み込みすると、上部に「【自社ツール】シート結合」メニューが出ます。
 * ・支店別・月別などバラバラのシートを、見出し名で突き合わせて1枚に集約します。
 * ・列の順番が違っても、列が足りなくても結合できます（足りない列は空欄）。
 * ・元のシートは変更せず、新しいシートに結果を出力します。
 */

var MENU_NAME = '【自社ツール】シート結合';
var OUTPUT_PREFIX = '結合結果_';
var SOURCE_COL = '取得元シート';
var HEADER_COLOR = '#1f4e78';
var SAMPLE_PREFIX = 'サンプル_';

// ---- メニュー ----
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu(MENU_NAME)
    .addItem('① 全シートを結合（別シートに出力）', 'mergeAllSheets')
    .addItem('② サンプルデータ生成（テスト用）', 'createSampleSheets')
    .addToUi();
}

// ---- 純粋関数（シート操作なし。単体テストしやすい） ----

/** 見出し・値の表記ゆれ対策: 全角→半角、前後と連続の空白を整理 */
function norm_(v) {
  if (v === null || v === undefined) return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return dateStr_(v);
  }
  return String(v).normalize('NFKC').replace(/\s+/g, ' ').trim();
}

/** 日付を yyyy-MM-dd に（スクリプトのタイムゾーンの暦日。toISOString はUTC換算で1日ずれるため使わない） */
function dateStr_(d) {
  var m = d.getMonth() + 1;
  var day = d.getDate();
  return d.getFullYear() + '-' + (m < 10 ? '0' + m : m) + '-' + (day < 10 ? '0' + day : day);
}

/**
 * 出力の各列を「文字列として書く列」かどうか判定する。
 * 数値だけ（空欄は可）の列は数値のまま、それ以外は文字列（電話番号の先頭0落ち・日付の自動変換を防ぐ）。
 * rows: データ行（見出しを除く）、width: 列数
 */
function textColumnFlags_(rows, width) {
  var flags = [];
  for (var c = 0; c < width; c++) {
    flags.push(!rows.every(function (r) { return r[c] === '' || typeof r[c] === 'number'; }));
  }
  return flags;
}

/**
 * tables: [{name: シート名, values: 2次元配列(1行目が見出し)}]
 * 戻り値: {header, rows, stats}
 *   header: [取得元シート, 列A, 列B, ...]（出現順の和集合）
 *   rows:   結合後の行（重複削除済み / removeDup=false なら全行）
 */
function mergeTables_(tables, removeDup) {
  var colOrder = [];
  var colIndex = {};
  var rows = [];
  var stats = { sheets: 0, total: 0, dup: 0, skippedSheets: [] };
  var seen = {};

  tables.forEach(function (t) {
    var v = t.values;
    if (!v || v.length < 2) { stats.skippedSheets.push(t.name); return; }
    var heads = v[0].map(norm_);
    if (heads.every(function (h) { return h === ''; })) { stats.skippedSheets.push(t.name); return; }
    stats.sheets++;
    heads.forEach(function (h) {
      if (h && !(h in colIndex)) { colIndex[h] = colOrder.length; colOrder.push(h); }
    });
    for (var r = 1; r < v.length; r++) {
      var rec = {};
      var empty = true;
      for (var c = 0; c < heads.length; c++) {
        if (!heads[c]) continue;
        var cell = v[r][c];
        if (norm_(cell) !== '') empty = false;
        rec[heads[c]] = cell;
      }
      if (empty) continue;
      stats.total++;
      if (removeDup) {
        var key = JSON.stringify(Object.keys(rec).sort().map(function (k) { return [k, norm_(rec[k])]; })
          .filter(function (kv) { return kv[1] !== ''; }));
        if (seen[key]) { stats.dup++; continue; }
        seen[key] = true;
      }
      rows.push({ source: t.name, rec: rec });
    }
  });

  var out = rows.map(function (o) {
    var line = [o.source];
    colOrder.forEach(function (h) { line.push(h in o.rec ? o.rec[h] : ''); });
    return line;
  });
  return { header: [SOURCE_COL].concat(colOrder), rows: out, stats: stats };
}

// ---- シート操作 ----

function mergeAllSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var tables = ss.getSheets()
    .filter(function (s) { return s.getName().indexOf(OUTPUT_PREFIX) !== 0; })
    .map(function (s) {
      return { name: s.getName(), values: s.getDataRange().getValues() };
    });

  var ans = ui.alert('結合の確認', '重複している行（全項目が同じ行）を削除しますか？\n「はい」＝削除する / 「いいえ」＝残す',
    ui.ButtonSet.YES_NO_CANCEL);
  if (ans === ui.Button.CANCEL || ans === ui.Button.CLOSE) return;
  var removeDup = (ans === ui.Button.YES);

  var res = mergeTables_(tables, removeDup);
  if (res.rows.length === 0) {
    ui.alert('結合できるデータがありません。各シートの1行目に見出し、2行目以降にデータを入れてください。');
    return;
  }

  var name = OUTPUT_PREFIX + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
  var out = ss.insertSheet(name);
  var width = res.header.length;
  var body = res.rows.map(function (row) {
    return row.map(function (c) { return Object.prototype.toString.call(c) === '[object Date]' ? norm_(c) : c; });
  });
  var flags = textColumnFlags_(body, width);
  flags.forEach(function (isText, c) {
    // 文字列の列だけ書式を「書式なしテキスト」にする（数値の列は数値のまま右寄せで出力）
    if (isText) out.getRange(1, c + 1, body.length + 1, 1).setNumberFormat('@');
  });
  out.getRange(1, 1, body.length + 1, width).setValues([res.header].concat(body));
  var all = [res.header].concat(body);
  out.getRange(1, 1, 1, res.header.length)
    .setBackground(HEADER_COLOR).setFontColor('#ffffff').setFontWeight('bold');
  out.setFrozenRows(1);
  out.getRange(1, 1, all.length, res.header.length).createFilter();
  out.autoResizeColumns(1, res.header.length);
  ss.setActiveSheet(out);

  var s = res.stats;
  var msg = '結合が完了しました。\n\n'
    + '対象シート数: ' + s.sheets + '\n'
    + '元の合計行数: ' + s.total + '\n'
    + '重複削除: ' + (removeDup ? s.dup + '行' : '（削除しない設定）') + '\n'
    + '結合後の行数: ' + res.rows.length + '\n'
    + '結合後の列数: ' + res.header.length + '（取得元シート列を含む）';
  if (s.skippedSheets.length) msg += '\n\n空のためスキップ: ' + s.skippedSheets.join(', ');
  ui.alert(msg);
}

// ---- サンプルデータ（すべて架空） ----
function createSampleSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var samples = {
    '売上_東京': [
      ['日付', '顧客名', '商品', '数量', '金額'],
      ['2026-11-02', '株式会社サンプル商事', 'Aプラン', 3, 30000],
      ['2026-11-05', '架空工業株式会社', 'Bプラン', 1, 12000],
      ['2026-11-09', 'テスト食品株式会社', 'Aプラン', 5, 50000],
      ['2026-11-12', '株式会社サンプル商事', 'Cプラン', 2, 44000]
    ],
    '売上_大阪': [
      [' 顧客名', '日付 ', '金額', '商品', '数量'],
      ['架空工業株式会社', '2026-11-05', 12000, 'Bプラン', 1],
      ['ダミー物産株式会社', '2026-11-03', 24000, 'Bプラン', 2],
      ['ダミー物産株式会社', '2026-11-15', 30000, 'Aプラン', 3],
      ['ﾃｽﾄ食品株式会社', '2026-11-09', 50000, 'Aプラン', 5]
    ],
    '売上_名古屋': [
      ['日付', '顧客名', '商品', '金額', '担当者'],
      ['2026-11-04', 'モック電機株式会社', 'Cプラン', 22000, '山田'],
      ['2026-11-18', 'テスト食品株式会社', 'Bプラン', 12000, '佐藤'],
      ['2026-11-25', 'モック電機株式会社', 'Aプラン', 10000, '山田'],
      ['', '', '', '', '']
    ]
  };
  Object.keys(samples).forEach(function (n) {
    var sheetName = SAMPLE_PREFIX + n;
    var old = ss.getSheetByName(sheetName);
    if (old) ss.deleteSheet(old);
    var sh = ss.insertSheet(sheetName);
    var data = samples[n];
    data[0].forEach(function (h, c) {
      // 日付列だけ文字列にして自動変換を防ぐ（数量・金額は数値のまま保存）
      if (String(h).trim() === '日付') sh.getRange(1, c + 1, data.length, 1).setNumberFormat('@');
    });
    sh.getRange(1, 1, data.length, data[0].length).setValues(data);
    sh.getRange(1, 1, 1, data[0].length).setFontWeight('bold');
  });
  SpreadsheetApp.getUi().alert('サンプル3シート（' + SAMPLE_PREFIX + '売上_東京 / 大阪 / 名古屋）を作成しました。\n'
    + 'メニュー「① 全シートを結合」を実行してください。\n'
    + '期待値: 元11行 / 重複削除2行 / 結合後9行 / 7列');
}
