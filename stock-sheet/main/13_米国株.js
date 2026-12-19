// ==== 米国株(米株の月次シート) ====
// 米国株の終値・前日比・売買代金を、日本株とは別の月次シート「US {月}/{西暦下2桁}」(例: US 12/26)に入れる。
//  ・行は米国の取引日(6〜36行目=1〜31日)。米国の休場日(土日・NYSE の休場日)は、日本株と同じく文字を入れずグレーで塗る
//  ・終値はドル、前日比は前の取引日の終値からの変化率、売買代金は 終値×出来高 を百万ドルにしたもの
//  ・前日比の基準は通常取引の終値(現地16:00、日本時間で冬は翌朝6:00・夏は翌朝5:00)。プレ・アフター・夜間取引は入れない
//  ・銘柄の一覧は「TP US」が元。銘柄の追加・削除・並び替えはテンプレートと米株の月次シートの全部に行う
//    (「新規銘柄を追加」「銘柄を削除」「銘柄を並び替え」の「米国株」タブから)
//  ・データは Yahoo のチャート API(日本株と同じ。ティッカーに .T を付けない)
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
  const need = col + STOCK_COL_WIDTH - 1;
  if (sheet.getMaxColumns() < need) sheet.insertColumnsAfter(sheet.getMaxColumns(), need - sheet.getMaxColumns());
  sheet.getRange(2, col + 1, 1, 2).merge();
  sheet.getRange(3, col, 1, STOCK_COL_WIDTH).merge();
  sheet.getRange(4, col, 1, STOCK_COL_WIDTH).merge();
  const L = columnToLetter(col);
  const closes = L + CLOSE_FIRST_ROW + ':' + L + (CLOSE_FIRST_ROW + 30);
  sheet.getRange(2, col, 4, STOCK_COL_WIDTH).setValues([
    [code, '', ''],
    [name, '', ''],
    ['=IFERROR(SPARKLINE(FILTER(' + closes + ',ISNUMBER(' + closes + '))),"")', '', ''],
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

/** Yahoo のティッカー(大文字、BRK.B → BRK-B) */
function usNormalizeTicker_(code) {
  return String(code).trim().toUpperCase().replace(/\./g, '-');
}

function usChartUrl_(code, range) {
  return 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(usNormalizeTicker_(code)) + '?range=' + range + '&interval=1d';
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
      if (!chart) { failed.push(code); return; }
      const map = {};
      chart.days.forEach((day, j) => {
        const prev = j > 0 ? chart.days[j - 1].close : null;
        map[day.key] = {
          close: Math.round(day.close * 100) / 100,
          change: prev ? day.close / prev - 1 : '',
          value: day.volume != null ? Math.round(day.close * day.volume / 1e6) : ''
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
    let message = '米国株: ' + (created.length > 0 ? created.join('・') + 'を作りました。' : '作るシートはありませんでした。')
      + '終値を' + filled + '件入れました';
    if (fetched.failed.length > 0) message += '(取得できなかった銘柄: ' + fetched.failed.join(', ') + ')';
    return message;
  });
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
    usAddStockBlock_(template, code, name);
    const last = usLastCompletedSession_(new Date());
    getUsMonthSheet_(ss, last.getFullYear(), last.getMonth() + 1, true); // 今月のシートが無ければ作る(テンプレートから作るので、足した銘柄も入る)
    const fetched = usFetchDaily_([code], US_HISTORY_RANGE); // 過去のシートも埋める
    let filled = 0;
    listUsMonthSheets_(ss).forEach(sheet => {
      if (!readUsStockBlocks_(sheet).some(b => b.code === code)) usAddStockBlock_(sheet, code, name);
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
  const wanted = order.filter(c => now.indexOf(c) !== -1);
  now.forEach(c => { if (wanted.indexOf(c) === -1) wanted.push(c); });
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

/** 「データ更新 → 米国株の終値を今すぐ更新」 */
function runUpdateUsDailyCloseFromMenu() {
  runLibFromMenu_(updateUsDailyClose, '米国株の終値を更新しました', '米国株の終値の更新に失敗しました');
}

/** 「データ修正 → 米国株の過去のシートを作る」 */
function runCreateUsPastSheetsFromMenu() {
  runLibFromMenu_(createUsPastSheets, '米国株の過去のシートを作りました', '米国株の過去のシートを作れませんでした');
}
