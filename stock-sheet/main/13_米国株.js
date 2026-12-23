// ==== 米国株(米株の月次シート) ====
// 米国株の終値・前日比・売買代金を、日本株とは別の月次シート「US {月}/{西暦下2桁}」(例: US 12/26)に入れる。
//  ・行は米国の取引日(6〜36行目=1〜31日)。米国の休場日(土日・NYSE の休場日)は、日本株と同じく文字を入れずグレーで塗る
//  ・終値はドル、前日比は前の取引日の終値からの変化率、売買代金は 終値×出来高 を百万ドルにしたもの
//  ・前日比の基準は通常取引の終値(現地16:00、日本時間で冬は翌朝6:00・夏は翌朝5:00)。プレ・アフター・夜間取引は入れない
//  ・銘柄の一覧は「TP US」が元。銘柄の追加・削除・並び替えはテンプレートと米株の月次シートの全部に行う
//    (「新規銘柄を追加」「銘柄を削除」「銘柄を並び替え」の「米国株」タブから)
//  ・データは Yahoo のチャート API(日本株と同じ。ティッカーに .T を付けない)。NASDAQ Composite はコード IXIC(US_INDEX_SYMBOLS)
//  ・終値・売買代金は、日本株の DB と同じ形の US DB・US 代金(非表示)にも入れる。4行目のスパークラインとチャートはそこを読む
// 時間主導トリガー updateUsDailyClose を毎朝7時台に動かす(米国の大引けのあと)。
// 新しい月の最初の取引日の分を入れるときに、その月のシートをテンプレートから作る。
// 日本株のシート(JP 12/26)とは名前が違うので、日本株の処理(過去のシート連動など)には入らない。
// シートの並び: ほかのシート(プログラムなど)の右に、新しい月ほど左。同じ月は JP・US の順(placeMonthSheet_)。タブの色は TP US と同じ。

const US_TEMPLATE_SHEET_NAME = 'TP US';

const US_STOCK_START_COL = 3; // 米株はC列から3列単位(終値・前日比・売買代金)

const US_TIMEZONE = 'America/New_York';

const US_CLOSE_READY_MINUTES = 16 * 60 + 30; // 現地16:30を過ぎたら、その日の終値がそろっているとみなす

const US_LOOKBACK_DAYS = 14; // 毎日の更新で、さかのぼって空いているところを埋める日数

const US_FETCH_BATCH = 10;

const US_HISTORY_RANGE = '2y'; // 過去のシートを埋めるときに取る長さ(いちばん古い米株のシートまで届くように)

const US_DB_HISTORY_RANGE = '5y'; // US DB・US 代金を作るときに取る長さ(この中から直近 DB_BACKFILL_YEARS 年分を入れる)

/** US DB・US 代金に入れるいちばん古い日('yyyy-MM-dd')。日本株の DB と同じ DB_BACKFILL_YEARS 年前 */
function usDbFirstKey_() {
  const d = new Date();
  d.setFullYear(d.getFullYear() - DB_BACKFILL_YEARS);
  return usDbKeyOf_(d);
}

// 米国株のデータベース(日本株の DB と同じ形: A列=米国の取引日、1行目=ティッカー)。どちらも非表示で、DB のすぐ右に置く。
// スパークライン(4行目)とチャートは US DB・US 代金を読む
const US_DB_SHEET_NAME = 'US DB';        // 終値(ドル)

const US_VALUE_DB_SHEET_NAME = 'US 代金'; // 売買代金(百万ドル)

// 米国の指数。ティッカーの代わりに下のコードで追加する(入力は ^IXIC でもよい)。
// 終値・前日比を入れ、売買代金は空欄(指数の値×出来高は金額にならない)。並び替えではいつも左端に置く
const US_INDEX_SYMBOLS = { 'IXIC': '^IXIC' }; // NASDAQ Composite

function isUsIndexCode_(code) {
  return Object.prototype.hasOwnProperty.call(US_INDEX_SYMBOLS, String(code).toUpperCase());
}

const US_WEEKDAY_NAMES_ = ['日曜日', '月曜日', '火曜日', '水曜日', '木曜日', '金曜日', '土曜日'];

// ---- 米国の休場日(NYSE) ----

/** 'yyyy-MM-dd' */
function usDateKey_(y, m, d) {
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}

/** その年の NYSE の休場日(土日を除く) {'yyyy-MM-dd': 名前}。半日取引の日は休場日に入れない */
function usMarketHolidaysOf_(year) {
  const out = {};
  const dow = (m, d) => new Date(year, m - 1, d).getDay();
  const nthWeekday = (m, weekday, n) => { // その月の n 番目の weekday の日
    const first = dow(m, 1);
    return 1 + ((weekday - first + 7) % 7) + (n - 1) * 7;
  };
  const lastWeekday = (m, weekday) => {
    const last = new Date(year, m, 0).getDate();
    return last - ((dow(m, last) - weekday + 7) % 7);
  };
  const add = (m, d, name) => { out[usDateKey_(year, m, d)] = name; };
  // 決まった日付の祝日: 土曜なら前の金曜、日曜なら次の月曜に休む(元日が土曜のときだけは前の年の12/31も休まない)
  const fixed = (m, d, name, noFridayBefore) => {
    const w = dow(m, d);
    if (w === 6) { if (!noFridayBefore) { const f = new Date(year, m - 1, d - 1); add(f.getMonth() + 1, f.getDate(), name); } }
    else if (w === 0) { const mon = new Date(year, m - 1, d + 1); add(mon.getMonth() + 1, mon.getDate(), name); }
    else add(m, d, name);
  };
  fixed(1, 1, 'New Year\'s Day', true);
  add(1, nthWeekday(1, 1, 3), 'Martin Luther King, Jr. Day');
  add(2, nthWeekday(2, 1, 3), 'Washington\'s Birthday');
  const easter = usEasterSunday_(year);
  const goodFriday = new Date(easter.getFullYear(), easter.getMonth(), easter.getDate() - 2);
  add(goodFriday.getMonth() + 1, goodFriday.getDate(), 'Good Friday');
  add(5, lastWeekday(5, 1), 'Memorial Day');
  if (year >= 2022) fixed(6, 19, 'Juneteenth');
  fixed(7, 4, 'Independence Day');
  add(9, nthWeekday(9, 1, 1), 'Labor Day');
  add(11, nthWeekday(11, 4, 4), 'Thanksgiving Day');
  fixed(12, 25, 'Christmas Day');
  return out;
}

/** 復活祭の日曜日(グレゴリオ暦) */
function usEasterSunday_(year) {
  const a = year % 19, b = Math.floor(year / 100), c = year % 100, d = Math.floor(b / 4), e = b % 4;
  const f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3), h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4), k = c % 4, l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
  const month = Math.floor((h + l - 7 * m + 114) / 31), day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(year, month - 1, day);
}

const usHolidayCache_ = {};

/** 米国の休場日(土日・NYSE の休場日)なら true。date は年月日だけを見る */
function isUsMarketHoliday_(date) {
  const w = date.getDay();
  if (w === 0 || w === 6) return true;
  const y = date.getFullYear();
  if (!usHolidayCache_[y]) usHolidayCache_[y] = usMarketHolidaysOf_(y);
  return !!usHolidayCache_[y][usDateKey_(y, date.getMonth() + 1, date.getDate())];
}

/** 終値がそろっている最後の米国の取引日(現地時間の日付の Date) */
function usLastCompletedSession_(now) {
  const ymd = Utilities.formatDate(now, US_TIMEZONE, 'yyyy-MM-dd-HH-mm').split('-').map(Number);
  const d = new Date(ymd[0], ymd[1] - 1, ymd[2]);
  if (ymd[3] * 60 + ymd[4] < US_CLOSE_READY_MINUTES) d.setDate(d.getDate() - 1);
  while (isUsMarketHoliday_(d)) d.setDate(d.getDate() - 1);
  return d;
}

// ---- シート ----

function usMonthSheetName_(year, month) {
  return 'US ' + month + '/' + String(year).slice(-2);
}

/** 「US 12/26」→ {year, month}。米株の月次シートでなければ null */
function parseUsMonthSheetName_(name) {
  const m = String(name).match(/^US (\d{1,2})\/(\d{2})$/);
  return m ? { year: 2000 + parseInt(m[2], 10), month: parseInt(m[1], 10) } : null;
}

function listUsMonthSheets_(ss) {
  return ss.getSheets().filter(s => parseUsMonthSheetName_(s.getName()));
}

/** 銘柄の列 [{code, name, col}] */
function readUsStockBlocks_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < US_STOCK_START_COL) return [];
  const head = sheet.getRange(2, 1, 2, lastCol).getValues();
  const blocks = [];
  for (let col = US_STOCK_START_COL; col <= lastCol; col += STOCK_COL_WIDTH) {
    if (head[0][col - 1]) blocks.push({ code: String(head[0][col - 1]), name: String(head[1][col - 1] || ''), col: col });
  }
  return blocks;
}

/** TP US。無ければ TP JP のすぐ右に作る */
function getUsTemplateSheet_(ss) {
  let sheet = ss.getSheetByName(US_TEMPLATE_SHEET_NAME);
  if (sheet) return sheet;
  const jpTemplate = ss.getSheetByName(TEMPLATE_SHEET_NAME);
  sheet = ss.insertSheet(US_TEMPLATE_SHEET_NAME, jpTemplate ? jpTemplate.getIndex() : ss.getSheets().length);
  sheet.getRange(2, 1, 4, 2).setValues([['銘柄コード', ''], ['銘柄名', ''], ['', ''], ['日付', '曜日']]).setFontWeight('bold');
  sheet.getRange(1, 1).setValue('米国株(終値はドル、売買代金は百万ドル。行は米国の取引日)');
  sheet.setFrozenRows(5);
  sheet.setFrozenColumns(2);
  sheet.setColumnWidths(1, 2, 60);
  fitSheetToMargin_(sheet, US_SHEET_LAST_ROW, 2); // 作ったばかりのシート(1000行×26列)を、使う分+余白に縮める
  return sheet;
}

/** その月の米株シート。無ければテンプレートから作る(create が false なら作らずに null) */
function getUsMonthSheet_(ss, year, month, create) {
  const name = usMonthSheetName_(year, month);
  let sheet = ss.getSheetByName(name);
  if (sheet || !create) return sheet;
  const template = getUsTemplateSheet_(ss);
  sheet = template.copyTo(ss).setName(name);
  placeMonthSheet_(ss, sheet, template); // 同じ月の JP のすぐ右(JP が無ければ、その月の位置)
  const days = new Date(year, month, 0).getDate();
  const labels = [];
  for (let d = 1; d <= 31; d++) {
    labels.push(d <= days ? [d + '日', US_WEEKDAY_NAMES_[new Date(year, month - 1, d).getDay()]] : ['', '']);
  }
  sheet.getRange(CLOSE_FIRST_ROW, 1, 31, 2).setValues(labels);
  readUsStockBlocks_(sheet).forEach(b => usPaintHolidays_(sheet, b.col, year, month));
  return sheet;
}

/** 銘柄の列の、休場日の行をグレーで塗る(文字は入れない) */
function usPaintHolidays_(sheet, col, year, month) {
  const days = new Date(year, month, 0).getDate();
  const a1 = [];
  for (let d = 1; d <= days; d++) {
    if (!isUsMarketHoliday_(new Date(year, month - 1, d))) continue;
    const r = CLOSE_FIRST_ROW + d - 1;
    a1.push(columnToLetter(col) + r + ':' + columnToLetter(col + STOCK_COL_WIDTH - 1) + r);
  }
  if (a1.length > 0) sheet.getRangeList(a1).setBackground(HOLIDAY_COLOR);
}

/** 銘柄の列を右端に足す(見出し・書式・スパークライン)。足した列を返す */
function usAddStockBlock_(sheet, code, name) {
  const blocks = readUsStockBlocks_(sheet);
  const col = blocks.length > 0 ? blocks[blocks.length - 1].col + STOCK_COL_WIDTH : US_STOCK_START_COL;
  ensureSheetSize_(sheet, 0, col + STOCK_COL_WIDTH - 1); // 右に余白(5列)を残して足す
  sheet.getRange(2, col + 1, 1, 2).merge();
  sheet.getRange(3, col, 1, STOCK_COL_WIDTH).merge();
  sheet.getRange(4, col, 1, STOCK_COL_WIDTH).merge();
  const dbCol = usDbEnsureColumn_(getUsDbSheet_(getMainSpreadsheet(), US_DB_SHEET_NAME), code);
  sheet.getRange(2, col, 4, STOCK_COL_WIDTH).setValues([
    [code, '', ''],
    [name, '', ''],
    [usSparklineFormula_(columnToLetter(dbCol)), '', ''],
    ['終値', '前日比', '売買代金']
  ]);
  sheet.getRange(2, col, 4, STOCK_COL_WIDTH).setHorizontalAlignment('center');
  sheet.getRange(2, col, 2, 1).setFontWeight('bold');
  sheet.getRange(CLOSE_FIRST_ROW, col, 31, STOCK_COL_WIDTH).setNumberFormats(
    Array.from({ length: 31 }, () => ['#,##0.00', '0.00%', '#,##0']));
  sheet.setColumnWidths(col, STOCK_COL_WIDTH, 70);
  const ym = parseUsMonthSheetName_(sheet.getName());
  if (ym) usPaintHolidays_(sheet, col, ym.year, ym.month);
  usRebuildChangeColors_(sheet);
  return col;
}

/** 前日比の色(日本株の色の設定と同じ: 上がったら・下がったら・変わらず) */
function usRebuildChangeColors_(sheet) {
  const blocks = readUsStockBlocks_(sheet);
  const colors = getColorSettings();
  const ranges = blocks.map(b => sheet.getRange(CLOSE_FIRST_ROW, b.col + 1, 31, 1));
  if (ranges.length === 0) { sheet.setConditionalFormatRules([]); return; }
  const rule = () => SpreadsheetApp.newConditionalFormatRule();
  sheet.setConditionalFormatRules([
    rule().whenNumberGreaterThanOrEqualTo(0.0001).setFontColor(colors.changeUpColor).setRanges(ranges).build(),
    rule().whenNumberLessThanOrEqualTo(-0.0001).setFontColor(colors.changeDownColor).setRanges(ranges).build(),
    rule().whenNumberBetween(-0.0001, 0.0001).setFontColor(colors.changeFlatColor).setRanges(ranges).build()
  ]);
}

// ---- データの取得と書き込み ----

/** シートに入れるティッカー(大文字、BRK.B → BRK-B、^IXIC → IXIC) */
function usNormalizeTicker_(code) {
  return String(code).trim().toUpperCase().replace(/^\^/, '').replace(/\./g, '-');
}

/** Yahoo の記号(指数は US_INDEX_SYMBOLS の記号) */
function usYahooSymbolOf_(code) {
  const c = usNormalizeTicker_(code);
  return isUsIndexCode_(c) ? US_INDEX_SYMBOLS[c] : c;
}

function usChartUrl_(code, range) {
  return 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(usYahooSymbolOf_(code)) + '?range=' + range + '&interval=1d';
}

/** チャートの応答 → {meta, days: [{key: 'yyyy-MM-dd'(現地), close, volume}](古い順)}。読めなければ null */
function usParseChart_(response) {
  if (!response || response.getResponseCode() !== 200) return null;
  let json;
  try { json = JSON.parse(response.getContentText()); } catch (e) { return null; }
  const result = json.chart && json.chart.result && json.chart.result[0];
  if (!result || !result.timestamp) return null;
  const q = result.indicators.quote[0];
  const tz = (result.meta && result.meta.exchangeTimezoneName) || US_TIMEZONE;
  const days = [];
  result.timestamp.forEach((t, i) => {
    if (q.close[i] == null) return;
    days.push({ key: Utilities.formatDate(new Date(t * 1000), tz, 'yyyy-MM-dd'), close: q.close[i], volume: q.volume ? q.volume[i] : null });
  });
  return { meta: result.meta || {}, days: days };
}

/** 銘柄ごとの日足 {code: {key: {close, change, value}}}。前日比は前の取引日の終値から */
function usFetchDaily_(codes, range) {
  const out = {}, failed = [];
  for (let i = 0; i < codes.length; i += US_FETCH_BATCH) {
    const batch = codes.slice(i, i + US_FETCH_BATCH);
    const responses = UrlFetchApp.fetchAll(batch.map(c => ({ url: usChartUrl_(c, range), muteHttpExceptions: true })));
    batch.forEach((code, k) => {
      const chart = usParseChart_(responses[k]);
      // 長い期間(max など)で日足でない形(月足など)が返ってきたら、使わない
      if (!chart || (chart.meta.dataGranularity && chart.meta.dataGranularity !== '1d')) { failed.push(code); return; }
      const isIndex = isUsIndexCode_(code);
      const map = {};
      chart.days.forEach((day, j) => {
        const prev = j > 0 ? chart.days[j - 1].close : null;
        map[day.key] = {
          close: Math.round(day.close * 100) / 100,
          change: prev ? day.close / prev - 1 : '',
          value: !isIndex && day.volume != null ? Math.round(day.close * day.volume / 1e6) : ''
        };
      });
      out[code] = map;
    });
  }
  return { data: out, failed: failed };
}

/** 1枚の米株シートの、指定した日の空いているセルを埋める。埋めた銘柄×日の数を返す */
function usFillSheet_(sheet, data, dayFilter, onlyCode) {
  const ym = parseUsMonthSheetName_(sheet.getName());
  if (!ym) return 0;
  const blocks = readUsStockBlocks_(sheet).filter(b => !onlyCode || b.code === onlyCode);
  if (blocks.length === 0) return 0;
  const days = new Date(ym.year, ym.month, 0).getDate();
  const firstCol = blocks[0].col, lastCol = blocks[blocks.length - 1].col + STOCK_COL_WIDTH - 1;
  const range = sheet.getRange(CLOSE_FIRST_ROW, firstCol, days, lastCol - firstCol + 1);
  const values = range.getValues();
  let filled = 0;
  for (let d = 1; d <= days; d++) {
    const date = new Date(ym.year, ym.month - 1, d);
    if (isUsMarketHoliday_(date) || !dayFilter(date)) continue;
    const key = usDateKey_(ym.year, ym.month, d);
    blocks.forEach(b => {
      const row = values[d - 1], c = b.col - firstCol;
      if (row[c] !== '' && row[c] !== null) return;
      const v = data[b.code] && data[b.code][key];
      if (!v) return;
      row[c] = v.close;
      row[c + 1] = v.change;
      row[c + 2] = v.value;
      filled++;
    });
  }
  if (filled > 0) range.setValues(values);
  return filled;
}

/**
 * 日付入力用: 1枚の米株シートの、指定した日の値を取り直した値で上書きする(取れなかった銘柄×日はそのまま)。
 * 毎日の更新が使う usFillSheet_(空いているセルだけ埋める)とは別にしてある。上書きした銘柄×日の数を返す
 */
function usOverwriteSheet_(sheet, data, dayFilter) {
  const ym = parseUsMonthSheetName_(sheet.getName());
  if (!ym) return 0;
  const blocks = readUsStockBlocks_(sheet);
  if (blocks.length === 0) return 0;
  const days = new Date(ym.year, ym.month, 0).getDate();
  const firstCol = blocks[0].col, lastCol = blocks[blocks.length - 1].col + STOCK_COL_WIDTH - 1;
  const range = sheet.getRange(CLOSE_FIRST_ROW, firstCol, days, lastCol - firstCol + 1);
  const values = range.getValues();
  let written = 0;
  for (let d = 1; d <= days; d++) {
    const date = new Date(ym.year, ym.month - 1, d);
    if (isUsMarketHoliday_(date) || !dayFilter(date)) continue;
    const key = usDateKey_(ym.year, ym.month, d);
    blocks.forEach(b => {
      const v = data[b.code] && data[b.code][key];
      if (!v) return;
      const row = values[d - 1], c = b.col - firstCol;
      row[c] = v.close;
      row[c + 1] = v.change;
      row[c + 2] = v.value;
      written++;
    });
  }
  if (written > 0) range.setValues(values);
  return written;
}

// ---- データベース(US DB・US 代金) ----

/** US DB・US 代金。無ければ作る(US DB は DB の、US 代金は US DB のすぐ右。非表示) */
function getUsDbSheet_(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (sheet) return sheet;
  if (name === US_VALUE_DB_SHEET_NAME) getUsDbSheet_(ss, US_DB_SHEET_NAME); // 並びを決めるため、先に US DB を作る
  const anchor = ss.getSheetByName(name === US_DB_SHEET_NAME ? DB_SHEET_NAME : US_DB_SHEET_NAME);
  sheet = anchor ? ss.insertSheet(name, anchor.getIndex()) : ss.insertSheet(name);
  sheet.getRange(1, 1).setValue('日付');
  sheet.getRange('A:A').setNumberFormat('yyyy/MM/dd');
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  fitSheetToMargin_(sheet, 1, 1); // 作ったばかりのシート(1000行×26列)を、使う分+余白に縮める(書くときに足す)
  sheet.hideSheet();
  return sheet;
}

/** US DB・US 代金のティッカーの列。無ければ右端に足す(同じティッカーが2列あれば、いちばん左) */
function usDbEnsureColumn_(sheet, code) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const map = databaseColumnMap_(sheet.getRange(1, 1, 1, lastCol).getValues()[0]);
  if (map[code]) return map[code];
  ensureSheetSize_(sheet, 0, lastCol + 1);
  sheet.getRange(1, lastCol + 1).setValue(code);
  return lastCol + 1;
}

function usDbKeyOf_(date) {
  return Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy-MM-dd');
}

function usDateFromKey_(key) {
  const p = key.split('-').map(Number);
  return new Date(p[0], p[1] - 1, p[2]);
}

/**
 * usFetchDaily_ の data を US DB(終値)と US 代金(売買代金)に書く(同じ日・銘柄は上書き。onlyBlank なら空いているセルだけ)。
 * keyFilter('yyyy-MM-dd') が false の日は書かない(省略で全部)。書いた日の数を返す
 */
function usDbWrite_(ss, data, keyFilter, onlyBlank) {
  const written = usDbWriteField_(getUsDbSheet_(ss, US_DB_SHEET_NAME), data, 'close', keyFilter, onlyBlank);
  usDbWriteField_(getUsDbSheet_(ss, US_VALUE_DB_SHEET_NAME), data, 'value', keyFilter, onlyBlank);
  return written;
}

function usDbWriteField_(sheet, data, field, keyFilter, onlyBlank) {
  const put = (row, idx, v) => { if (!onlyBlank || row[idx] === '' || row[idx] === null) row[idx] = v; };
  const codes = Object.keys(data);
  const byKey = {}; // {日: {ティッカー: 値}}
  codes.forEach(code => Object.keys(data[code]).forEach(key => {
    if (keyFilter && !keyFilter(key)) return;
    (byKey[key] = byKey[key] || {})[code] = data[code][key][field];
  }));
  const keys = Object.keys(byKey).sort();
  if (keys.length === 0) return 0;

  const lastRow = sheet.getLastRow();
  let lastCol = Math.max(sheet.getLastColumn(), 1);
  const colMap = databaseColumnMap_(sheet.getRange(1, 1, 1, lastCol).getValues()[0]);
  const newCodes = codes.filter(c => !colMap[c]);
  if (newCodes.length > 0) {
    ensureSheetSize_(sheet, 0, lastCol + newCodes.length);
    sheet.getRange(1, lastCol + 1, 1, newCodes.length).setValues([newCodes]);
    newCodes.forEach((c, i) => { colMap[c] = lastCol + 1 + i; });
    lastCol += newCodes.length;
  }

  const existing = lastRow >= 2
    ? sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(r => (r[0] instanceof Date ? usDbKeyOf_(r[0]) : null))
    : [];
  const rowOf = {};
  let maxExisting = '';
  existing.forEach((k, i) => { if (k) { rowOf[k] = i + 2; if (k > maxExisting) maxExisting = k; } });
  const newKeys = keys.filter(k => !rowOf[k]);

  if (newKeys.length > 0 && newKeys[0] < maxExisting) {
    // 今ある日より前の日を足すとき(古い履歴のある銘柄を足したときなど)は、全体を読んで日付順に書き直す
    const all = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
    const rows = {};
    all.forEach((r, i) => { if (existing[i]) rows[existing[i]] = r; });
    newKeys.forEach(k => { const r = new Array(lastCol).fill(''); r[0] = usDateFromKey_(k); rows[k] = r; });
    keys.forEach(k => Object.keys(byKey[k]).forEach(code => { put(rows[k], colMap[code] - 1, byKey[k][code]); }));
    const sorted = Object.keys(rows).sort().map(k => rows[k]);
    ensureSheetSize_(sheet, sorted.length + 1, 0);
    sheet.getRange(2, 1, sorted.length, lastCol).setValues(sorted);
    if (lastRow - 1 > sorted.length) sheet.getRange(sorted.length + 2, 1, lastRow - 1 - sorted.length, lastCol).clearContent(); // 日付でない行のぶん
    return keys.length;
  }

  // 新しい日は下に足し、書く日の行の範囲だけを読み書きする
  if (newKeys.length > 0) {
    const next = Math.max(lastRow, 1) + 1;
    ensureSheetSize_(sheet, next + newKeys.length - 1, 0);
    sheet.getRange(next, 1, newKeys.length, 1).setValues(newKeys.map(k => [usDateFromKey_(k)]));
    newKeys.forEach((k, i) => { rowOf[k] = next + i; });
  }
  let minRow = Infinity, maxRow = 0;
  keys.forEach(k => { minRow = Math.min(minRow, rowOf[k]); maxRow = Math.max(maxRow, rowOf[k]); });
  const range = sheet.getRange(minRow, 1, maxRow - minRow + 1, lastCol);
  const values = range.getValues();
  keys.forEach(k => Object.keys(byKey[k]).forEach(code => { put(values[rowOf[k] - minRow], colMap[code] - 1, byKey[k][code]); }));
  range.setValues(values);
  return keys.length;
}

/** US DB・US 代金の1銘柄の履歴 [{date, value}](古い順。数値の日だけ) */
function usDbSeries_(ss, sheetName, code) {
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const col = databaseColumnMap_(sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0])[code];
  if (!col) return [];
  const n = sheet.getLastRow() - 1;
  const dates = sheet.getRange(2, 1, n, 1).getValues(), vals = sheet.getRange(2, col, n, 1).getValues();
  const points = [];
  dates.forEach((d, i) => { if (d[0] instanceof Date && typeof vals[i][0] === 'number') points.push({ date: d[0], value: vals[i][0] }); });
  points.sort((a, b) => a.date - b.date);
  return points;
}

/** 4行目のスパークライン(日本株と同じ: US DB の直近 CHART_DISPLAY_MONTHS か月、青の線) */
function usSparklineFormula_(dbColLetter) {
  const ref = "'" + US_DB_SHEET_NAME + "'!";
  return '=IFERROR(SPARKLINE(FILTER(' + ref + '$' + dbColLetter + '$2:$' + dbColLetter
    + ', ' + ref + '$A$2:$A>=EDATE(TODAY(),-' + CHART_DISPLAY_MONTHS + ')), '
    + '{"charttype","line";"color","#4285f4";"empty","ignore"}),"")';
}

/** 1枚の米株シート(テンプレートも)の4行目のスパークラインを、US DB を見る式にそろえる。書き直したセルの数を返す */
function usRebuildSparklines_(sheet, dbSheet) {
  const blocks = readUsStockBlocks_(sheet);
  if (blocks.length === 0) return 0;
  const formulas = new Array(blocks[blocks.length - 1].col - US_STOCK_START_COL + 1).fill('');
  blocks.forEach(b => { formulas[b.col - US_STOCK_START_COL] = usSparklineFormula_(columnToLetter(usDbEnsureColumn_(dbSheet, b.code))); });
  return writeSparklineRow_(sheet, US_STOCK_START_COL, formulas);
}

/**
 * 時間主導トリガー(毎朝7時台): 終値がそろった最後の米国の取引日までの、直近 US_LOOKBACK_DAYS 日の空いているところを埋める。
 * その月のシートが無ければテンプレートから作る(前の月のシートは、あるときだけ埋める)。
 */
function updateUsDailyClose() {
  const ss = getMainSpreadsheet();
  const template = ss.getSheetByName(US_TEMPLATE_SHEET_NAME);
  const codes = template ? readUsStockBlocks_(template).map(b => b.code) : [];
  if (codes.length === 0) return '米国株: 銘柄がありません(「新規銘柄を追加」の「米国株」タブから足してください)';

  const last = usLastCompletedSession_(new Date());
  const from = new Date(last.getFullYear(), last.getMonth(), last.getDate() - US_LOOKBACK_DAYS);
  getUsMonthSheet_(ss, last.getFullYear(), last.getMonth() + 1, true);
  const fetched = usFetchDaily_(codes, '1mo');
  const inWindow = date => date >= from && date <= last;
  let filled = 0;
  listUsMonthSheets_(ss).forEach(sheet => {
    const ym = parseUsMonthSheetName_(sheet.getName());
    const monthStart = new Date(ym.year, ym.month - 1, 1), monthEnd = new Date(ym.year, ym.month, 0);
    if (monthEnd < from || monthStart > last) return;
    filled += usFillSheet_(sheet, fetched.data, inWindow);
  });
  const lastKey = usDbKeyOf_(last);
  usDbWrite_(ss, fetched.data, key => key <= lastKey); // US DB・US 代金は、取れた日(1か月分)を上書きする
  let message = '米国株: ' + Utilities.formatDate(last, 'Asia/Tokyo', 'M/d') + '(米国)までの終値を' + filled + '件入れました';
  if (fetched.failed.length > 0) message += '(取得できなかった銘柄: ' + fetched.failed.join(', ') + ')';
  Logger.log(message);
  return message;
}

// ---- 過去のシート ----

/**
 * 「データ修正 → 米国株の過去のシートを作る」: 日本株の月次シート(JP)がある月のうち、米株のシートが無い月の分を
 * テンプレート(TP US)から作り(銘柄はテンプレートと同じ並び)、米株のシートの全部の空いているところを埋める。
 * 終値がそろった最後の米国の取引日より後の月(来月の JP シートなど)は作らない。何度実行しても、空いているところを埋めるだけ。
 */
function createUsPastSheets() {
  return withStockColumnLock_('米国株の過去のシートを作る', () => {
    const ss = getMainSpreadsheet();
    const template = ss.getSheetByName(US_TEMPLATE_SHEET_NAME);
    const codes = template ? readUsStockBlocks_(template).map(b => b.code) : [];
    if (codes.length === 0) return '米国株: 銘柄がありません(「新規銘柄を追加」の「米国株」タブから足してください)';
    const last = usLastCompletedSession_(new Date());
    const lastMonth = new Date(last.getFullYear(), last.getMonth(), 1);
    const months = ss.getSheets().map(s => parseYearMonthFromSheetName(s.getName()))
      .filter(ym => ym && new Date(ym.year, ym.month - 1, 1) <= lastMonth)
      .sort((a, b) => (b.year - a.year) || (b.month - a.month)); // 新しい月から作る(並びは placeMonthSheet_ が決める)
    const created = [];
    months.forEach(ym => {
      if (getUsMonthSheet_(ss, ym.year, ym.month, false)) return;
      getUsMonthSheet_(ss, ym.year, ym.month, true);
      created.push(usMonthSheetName_(ym.year, ym.month));
    });
    const fetched = usFetchDaily_(codes, US_HISTORY_RANGE);
    let filled = 0;
    listUsMonthSheets_(ss).forEach(sheet => { filled += usFillSheet_(sheet, fetched.data, date => date <= last); });
    const lastKey = usDbKeyOf_(last);
    usDbWrite_(ss, fetched.data, key => key <= lastKey);
    let message = '米国株: ' + (created.length > 0 ? created.join('・') + 'を作りました。' : '作るシートはありませんでした。')
      + '終値を' + filled + '件入れました';
    if (fetched.failed.length > 0) message += '(取得できなかった銘柄: ' + fetched.failed.join(', ') + ')';
    return message;
  });
}

/**
 * 「データ修正 → データベースを作り直す」の米国株: TP US の全銘柄の直近 DB_BACKFILL_YEARS 年(3年)の日足を取り直して US DB・US 代金に入れ
 * (同じ日・銘柄は上書き。onlyBlank なら空いているセルだけ)、TP US と米株のシートの全部のスパークラインを US DB を見る式にそろえる。何度実行してもよい
 */
function buildUsDatabase(onlyBlank) {
  return withStockColumnLock_('米国株のデータベースを作る', () => {
    const ss = getMainSpreadsheet();
    const template = ss.getSheetByName(US_TEMPLATE_SHEET_NAME);
    const codes = template ? readUsStockBlocks_(template).map(b => b.code) : [];
    if (codes.length === 0) return '米国株: 銘柄がありません(「新規銘柄を追加」の「米国株」タブから足してください)';
    const last = usLastCompletedSession_(new Date()), lastKey = usDbKeyOf_(last);
    const fetched = usFetchDaily_(codes, US_DB_HISTORY_RANGE), firstKey = usDbFirstKey_();
    usDbWrite_(ss, fetched.data, key => key >= firstKey && key <= lastKey, onlyBlank === true);
    const db = getUsDbSheet_(ss, US_DB_SHEET_NAME);
    const sheets = [template].concat(listUsMonthSheets_(ss));
    let cells = 0;
    sheets.forEach(sheet => { cells += usRebuildSparklines_(sheet, db); });
    const firstDate = db.getLastRow() >= 2 ? db.getRange(2, 1).getValue() : null;
    let message = '米国株: ' + Object.keys(fetched.data).length + '銘柄の終値・売買代金を US DB・US 代金に' + (onlyBlank === true ? '(空いているところだけ)' : '') + '入れました('
      + (firstDate instanceof Date ? Utilities.formatDate(firstDate, 'Asia/Tokyo', 'yyyy/M/d') + '〜、' : '') + (db.getLastRow() - 1) + '日分)。'
      + 'スパークラインを' + sheets.length + '枚のシートで確かめました(' + cells + 'セルを書き直し)';
    if (fetched.failed.length > 0) message += '(取得できなかった銘柄: ' + fetched.failed.join(', ') + ')';
    return message;
  });
}

/** 今日から from までさかのぼれる Yahoo の range */
function usRangeCovering_(from) {
  const days = (new Date() - from) / 86400000;
  const ranges = [[25, '1mo'], [85, '3mo'], [175, '6mo'], [360, '1y'], [725, '2y'], [1820, '5y'], [3640, '10y']];
  const hit = ranges.find(r => days <= r[0]);
  return hit ? hit[1] : 'max';
}

/**
 * 日付入力(DataUpdateDialog の「終値・市場別売買代金・信用残を更新」の「米国株」)から: 開始日〜終了日(米国の日付)の米株のシートの値を取り直して上書きし、
 * US DB・US 代金にも入れる。休場日は飛ばす。シートが無い月は作らずに知らせる。'yyyy-MM-dd' で受け取る
 */
function updateUsCloseForDateRange(startDateStr, endDateStr) {
  const start = parseDateStr_(startDateStr), end = parseDateStr_(endDateStr || startDateStr);
  if (end < start) throw new Error('終了日は開始日より後にしてください');
  const ss = getMainSpreadsheet();
  const template = ss.getSheetByName(US_TEMPLATE_SHEET_NAME);
  const codes = template ? readUsStockBlocks_(template).map(b => b.code) : [];
  if (codes.length === 0) return '米国株: 銘柄がありません(「新規銘柄を追加」の「米国株」タブから足してください)';
  const last = usLastCompletedSession_(new Date());
  const to = end > last ? last : end;
  const fmt = d => Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/M/d');
  if (to < start) return '米国株: ' + fmt(start) + ' の終値はまだそろっていません(終値がそろっている最後の日は ' + fmt(last) + ')';

  // 前日比のため、開始日の少し前から取る
  const fetched = usFetchDaily_(codes, usRangeCovering_(new Date(start.getFullYear(), start.getMonth(), start.getDate() - 10)));
  const inRange = date => date >= start && date <= to;
  let written = 0;
  const missing = [];
  for (let y = start.getFullYear(), m = start.getMonth() + 1; y * 12 + m <= to.getFullYear() * 12 + to.getMonth() + 1; m === 12 ? (y++, m = 1) : m++) {
    const sheet = getUsMonthSheet_(ss, y, m, false);
    if (!sheet) { missing.push(usMonthSheetName_(y, m)); continue; }
    written += usOverwriteSheet_(sheet, fetched.data, inRange);
  }
  const startKey = usDbKeyOf_(start), toKey = usDbKeyOf_(to);
  usDbWrite_(ss, fetched.data, key => key >= startKey && key <= toKey);
  let message = '米国株: ' + fmt(start) + (toKey !== startKey ? '〜' + fmt(to) : '') + '(米国)の終値を' + written + '件入れ直しました';
  if (missing.length > 0) message += '\nシートが無い月: ' + missing.join('・') + '(「データ修正 → 米国株の過去のシートを作る」で作れます)';
  if (to < end) message += '\n' + fmt(to) + ' より後は、まだ終値がそろっていません';
  if (fetched.failed.length > 0) message += '\n取得できなかった銘柄: ' + fetched.failed.join(', ');
  return message;
}

/**
 * データ更新の「終値・市場別売買代金・信用残を更新」で、米国株の月を指定したとき: その月の米株のシートを作って
 * (あれば上書きか、削除して作り直す)、終値がそろった最後の米国の取引日までを取り直して入れる(US DB・US 代金にも)。
 * action: 'overwrite' | 'recreate'。{message} を返す
 */
function updateUsMonthSheet_(year, month, action) {
  checkMonthSheetRange_(year, month);
  const ss = getMainSpreadsheet();
  const name = usMonthSheetName_(year, month);
  const messages = [];
  withStockColumnLock_('米国株の月次シートを作る', () => {
    let sheet = ss.getSheetByName(name);
    if (sheet && action === 'recreate') {
      ss.deleteSheet(sheet);
      sheet = null;
      messages.push(name + ' を削除しました');
    }
    if (!sheet) {
      getUsMonthSheet_(ss, year, month, true);
      messages.push(name + ' を作りました');
    }
  });
  const last = usLastCompletedSession_(new Date());
  const monthStart = new Date(year, month - 1, 1), monthEnd = new Date(year, month, 0);
  if (monthStart > last) {
    messages.push('この月は、まだ終値がそろった日がありません');
    return { message: messages.join('\n') };
  }
  const key = d => Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');
  messages.push(updateUsCloseForDateRange(key(monthStart), key(monthEnd < last ? monthEnd : last)));
  return { message: messages.join('\n') };
}

// ---- チャート ----

/** 米株のシートで、選んだ銘柄のチャート(ChartDialog)を開く(ボタンの showChartForActiveCell から) */
function showUsChartForSheet_(sheet) {
  const col = sheet.getActiveCell().getColumn();
  if (col < US_STOCK_START_COL) {
    SpreadsheetApp.getUi().alert('銘柄のデータ列を選択した状態でボタンを押してください。');
    return;
  }
  const baseCol = Math.floor((col - US_STOCK_START_COL) / STOCK_COL_WIDTH) * STOCK_COL_WIDTH + US_STOCK_START_COL;
  const head = sheet.getRange(2, baseCol, 2, 1).getValues(); // 2行目=ティッカー、3行目=銘柄名
  const code = String(head[0][0] || '');
  if (!code) {
    SpreadsheetApp.getUi().alert('選択した列にティッカーが見つかりません。');
    return;
  }
  renderChartDialog_('us', code, CHART_DISPLAY_MONTHS * 30, chartTitleText_(code, String(head[1][0] || '')));
}

/**
 * 米国株のチャートの bundle(bandsモード)。上段: 終値(ドル)・25日移動平均、下段: 売買代金(百万ドル)の棒(指数は無し)。
 * US DB・US 代金を読む
 */
function buildUsChartBundle_(code, periodDays) {
  const ss = getMainSpreadsheet();
  const isIndex = isUsIndexCode_(code);
  const closes = usDbSeries_(ss, US_DB_SHEET_NAME, code);
  if (closes.length === 0) throw new Error(code + ' の終値が US DB にありません(「データ修正 → 米国株のデータベースを作り直す」を実行してください)');
  const template = ss.getSheetByName(US_TEMPLATE_SHEET_NAME);
  const block = template ? readUsStockBlocks_(template).find(b => b.code === code) : null;
  const specs = [{ points: closes, prefix: 'close', rateDecimals: 2 }];
  const values = isIndex ? [] : usDbSeries_(ss, US_VALUE_DB_SHEET_NAME, code);
  const axes = [{ band: values.length > 0 ? [0.36, 0.98] : [0.03, 0.98], color: '#4285f4', position: 'left', format: '#,##0.##' }];
  const series = [{ axisIndex: 0, key: 'closeValue', maKey: 'closeMa', changeKey: 'closeChange', rateKey: 'closeRate',
    color: '#4285f4', maColor: '#ea4335', label: '終値', unit: isIndex ? '' : 'ドル' }];
  if (values.length > 0) {
    specs.push({ points: values, prefix: 'value', rateDecimals: 2 });
    axes.push({ band: [0.03, 0.30], color: '#5f6368', position: 'right', format: '#,##0', zeroBased: true });
    series.push({ axisIndex: 1, key: 'valueValue', type: 'bars', color: '#9aa0a6', label: '売買代金', unit: '百万ドル' });
  }
  return {
    mode: 'bands',
    titleText: chartTitleText_(code, block ? block.name : ''),
    note: isIndex ? '' : (values.length > 0 ? '' : '売買代金のデータがまだありません。'),
    rows: filterMergedRowsByPeriod_(mergeSeriesForBandsChart_(specs), periodDays),
    axes: axes,
    series: series
  };
}

// ---- メニュー ----

// 米国株の追加・削除は、日本株と同じ「新規銘柄を追加」(StockInputDialog)・「銘柄を削除」(DeleteStockDialog)の「米国株」タブから行う。

/** StockInputDialog・DeleteStockDialog(米国株のタブ)から: 登録済みの米国株 [{code, name}] */
function getUsStockList() {
  const template = getMainSpreadsheet().getSheetByName(US_TEMPLATE_SHEET_NAME);
  return template ? readUsStockBlocks_(template).map(b => ({ code: b.code, name: b.name })) : [];
}

/**
 * StockInputDialog(米国株のタブ)から: ティッカーを確かめて、TP US と米株の月次シートの全部に足し、
 * 今月(と前の月のシートがあればその月)の分を埋める。{code, name, message} を返す
 */
function addUsStockFromDialog(ticker) {
  const code = usNormalizeTicker_(ticker);
  if (!/^[A-Z][A-Z0-9-]{0,9}$/.test(code)) throw new Error('ティッカーの形が正しくありません: ' + ticker);
  const chart = usParseChart_(UrlFetchApp.fetch(usChartUrl_(code, '3mo'), { muteHttpExceptions: true }));
  if (!chart || chart.days.length === 0) throw new Error(code + ' のデータを取得できませんでした(ティッカーを確かめてください)');
  if (chart.meta.exchangeTimezoneName && chart.meta.exchangeTimezoneName !== US_TIMEZONE) {
    throw new Error(code + ' は米国の取引所の銘柄ではないようです(' + (chart.meta.fullExchangeName || chart.meta.exchangeName || '') + ')');
  }
  const name = chart.meta.shortName || chart.meta.longName || code;
  return withStockColumnLock_('米国株を追加', () => {
    const ss = getMainSpreadsheet();
    const template = getUsTemplateSheet_(ss);
    if (readUsStockBlocks_(template).some(b => b.code === code)) return { code: code, name: name, message: code + '(' + name + ')はもう入っています' };
    const last = usLastCompletedSession_(new Date()), lastKey = usDbKeyOf_(last);
    const fetched = usFetchDaily_([code], US_DB_HISTORY_RANGE); // US DB・US 代金(直近3年)に入れ、過去のシートも埋める
    const firstKey = usDbFirstKey_();
    usDbWrite_(ss, fetched.data, key => key >= firstKey && key <= lastKey); // スパークラインが US DB を見るので、列を先に作る
    usAddStockBlock_(template, code, name);
    if (isUsIndexCode_(code)) usReorderSheet_(template, []); // 指数は左端へ
    getUsMonthSheet_(ss, last.getFullYear(), last.getMonth() + 1, true); // 今月のシートが無ければ作る(テンプレートから作るので、足した銘柄も入る)
    let filled = 0;
    listUsMonthSheets_(ss).forEach(sheet => {
      if (!readUsStockBlocks_(sheet).some(b => b.code === code)) {
        usAddStockBlock_(sheet, code, name);
        if (isUsIndexCode_(code)) usReorderSheet_(sheet, []);
      }
      filled += usFillSheet_(sheet, fetched.data, date => date <= last, code);
    });
    return { code: code, name: name, message: code + '(' + name + ')を追加しました。終値を' + filled + '日分入れました' };
  });
}

/** DeleteStockDialog(米国株のタブ)の「削除する」から: 選んだ米国株を順に削除し、結果をまとめて返す */
function deleteUsStocksFromDialog(codes) {
  if (!codes || codes.length === 0) throw new Error('削除する銘柄が選ばれていません');
  return codes.map(code => deleteUsStock(String(code))).join('\n');
}

function deleteUsStock(ticker) {
  const code = usNormalizeTicker_(ticker);
  return withStockColumnLock_('米国株を削除', () => {
    const ss = getMainSpreadsheet();
    let count = 0;
    [ss.getSheetByName(US_TEMPLATE_SHEET_NAME)].concat(listUsMonthSheets_(ss)).forEach(sheet => {
      if (!sheet) return;
      const b = readUsStockBlocks_(sheet).find(x => x.code === code);
      if (!b) return;
      sheet.deleteColumns(b.col, STOCK_COL_WIDTH);
      usRebuildChangeColors_(sheet);
      count++;
    });
    return count > 0 ? code + 'を' + count + '枚のシートから削除しました' : code + 'は見つかりませんでした';
  });
}

/**
 * ReorderDialog(米国株のタブ)の「この順番で適用」から: TP US と米株の月次シートの全部の銘柄の列を、この順番に並べ替える。
 * 米株のシートは過去のシート連動の対象ではないので、全部のシートをここで並べ替える。
 */
function reorderUsStocks(orderedCodes) {
  const order = Array.from(new Set((orderedCodes || []).map(c => String(c))));
  if (order.length === 0) throw new Error('並べ替える銘柄がありません');
  return withStockColumnLock_('米国株の並び替え', () => {
    const ss = getMainSpreadsheet();
    const sheets = [ss.getSheetByName(US_TEMPLATE_SHEET_NAME)].concat(listUsMonthSheets_(ss)).filter(s => s);
    const changed = sheets.filter(sheet => usReorderSheet_(sheet, order)).map(sheet => sheet.getName());
    return changed.length > 0
      ? '米国株の並び替え完了: ' + changed.join('・') + 'を並べ替えました'
      : '米国株: 並び替えはありません(変更なし)';
  });
}

/**
 * 1枚の米株シートの銘柄の列(3列単位)を order の順に動かす。order に無い銘柄(ダイアログを開いたあとに足した銘柄など)は、
 * 今の順番のまま後ろに置く。列ごと動かすので、休場日のグレー・書式・スパークライン(自分の列を見る式)も一緒に動く。動かしたら true
 */
function usReorderSheet_(sheet, order) {
  const blocks = readUsStockBlocks_(sheet);
  blocks.forEach((b, i) => {
    if (b.col !== US_STOCK_START_COL + i * STOCK_COL_WIDTH) {
      throw new Error(sheet.getName() + ' の銘柄の列が3列ごとに並んでいません(' + columnToLetter(b.col) + '列の ' + b.code + ')');
    }
  });
  const now = blocks.map(b => b.code);
  const listed = order.filter(c => now.indexOf(c) !== -1);
  now.forEach(c => { if (listed.indexOf(c) === -1) listed.push(c); });
  const wanted = listed.filter(c => isUsIndexCode_(c)).concat(listed.filter(c => !isUsIndexCode_(c))); // 指数はいつも左端
  if (wanted.join('\n') === now.join('\n')) return false;
  // 左から順に、その位置に来る銘柄を動かす(動かすのはいつも左向き)
  wanted.forEach((code, i) => {
    const from = now.indexOf(code);
    if (from === i) return;
    const col = US_STOCK_START_COL + from * STOCK_COL_WIDTH;
    sheet.moveColumns(sheet.getRange(columnToLetter(col) + ':' + columnToLetter(col + STOCK_COL_WIDTH - 1)),
      US_STOCK_START_COL + i * STOCK_COL_WIDTH);
    now.splice(from, 1);
    now.splice(i, 0, code);
  });
  usRebuildChangeColors_(sheet); // 前日比の色のルールを、新しい列の並びで作り直す
  return true;
}
