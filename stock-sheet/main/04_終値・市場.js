const MARKET_VALUE_UNIT_DIVISOR = 1000; // PDF上は百万円単位。これで割って10億円単位(百万円の桁をさらに3桁省略)にする

/**
 * 商況プリント２(後場)PDFのテキストから、取引代金概算(立会内)のプライム/スタンダード/グロースを取り出す。
 * 単位は百万円のまま(呼び出し側のfetchMarketTradingValuesForDateで10億円単位に変換する)。
 */
function parseMarketTradingValuesFromPdfText(text) {
  const idx = text.indexOf('取引代金概算');
  if (idx === -1) return null;
  const area = text.substring(idx, idx + 1500);

  function extract(label) {
    const re = new RegExp(label + '\\s*([\\d,]+)\\s*百万円');
    const m = area.match(re);
    return m ? parseInt(m[1].replace(/,/g, ''), 10) : null;
  }

  const prime = extract('内国株式・プライム市場');
  const standard = extract('内国株式・スタンダード市場');
  const growth = extract('内国株式・グロース市場');
  if (prime === null || standard === null || growth === null) return null;
  return { '1001': prime, '1002': standard, '1003': growth };
}

/**
 * 商況プリント２(後場)PDFのテキストから、取引高概算(立会内)のプライム/スタンダード/グロースを百万株単位で取り出す。
 * PDF上の単位は市場ごとに「万株」「株」「百株」と異なるため、単位を見て百万株に換算する。
 */
function parseMarketVolumesFromPdfText(text) {
  const idx = text.search(/取引高概算|売買高概算/);
  if (idx === -1) return null;
  const area = text.substring(idx, idx + 1500);
  const unitToShares = { '万株': 10000, '百株': 100, '株': 1 };

  function extract(label) {
    const re = new RegExp(label + '\\s*([\\d,]+)\\s*(万株|百株|株)');
    const m = area.match(re);
    if (!m) return null;
    const shares = parseInt(m[1].replace(/,/g, ''), 10) * unitToShares[m[2]];
    return Math.round(shares / 1000000);
  }

  return {
    '1001': extract('内国株式・プライム市場'),
    '1002': extract('内国株式・スタンダード市場'),
    '1003': extract('内国株式・グロース市場')
  };
}

/**
 * 「商況プリント２(後場)」PDFのURLを組み立てる(日付部分のみ変化し、添付ID部分は固定という前提)。
 * 直接アクセスが失敗した場合は、一覧ページ(volume-and-value/index.html)から該当日のリンクを探すフォールバックを行う。
 */
function marketValuePdfUrl_(dateStr) {
  const ymd = dateStr.replace(/-/g, '');
  return 'https://www.jpx.co.jp/markets/equities/volume-and-value/tvdivq000000derc-att/2_' + ymd + '.pdf';
}

/** 商況プリント２(後場)PDFのUrlFetchApp.fetchAll用リクエスト(終値の並列取得に相乗りさせる用) */
function marketValuePdfRequest_(dateStr) {
  return { url: marketValuePdfUrl_(dateStr), muteHttpExceptions: true };
}

/** 商況プリントPDFの応答からテキストを取り出す(売買代金・出来高が自前の解析で取れなければDrive変換で読み直す) */
function marketValuePdfText_(response) {
  return pdfResponseToText_(response, text => {
    const volumes = parseMarketVolumesFromPdfText(text);
    return !!parseMarketTradingValuesFromPdfText(text) && !!volumes && MARKET_VALUE_ITEMS.every(item => volumes[item.code] !== null);
  });
}

function findMarketValuePdfUrlFromIndex_(dateStr) {
  const ymd = dateStr.replace(/-/g, '');
  const response = UrlFetchApp.fetch('https://www.jpx.co.jp/markets/equities/volume-and-value/index.html', { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) return null;
  const html = response.getContentText();
  const re = new RegExp('href="((?:https://www\\.jpx\\.co\\.jp)?/markets/equities/volume-and-value/[^"]+2_' + ymd + '\\.pdf)"');
  const m = html.match(re);
  if (!m) return null;
  return m[1].startsWith('http') ? m[1] : 'https://www.jpx.co.jp' + m[1];
}

/**
 * 指定日のプライム/スタンダード/グロースの売買代金(10億円単位)と出来高(百万株)を
 * {コード: {value, volume}} で返す。
 * 休場日・未公開日はnullを返す(呼び出し側でスキップ・失敗扱いにする)。
 */
function fetchMarketTradingValuesForDate(dateStr, prefetchedResponse) {
  try {
    // prefetchedResponse: 終値の並列取得に相乗りして取得済みのPDFの応答(無ければここで取得する)
    let text = marketValuePdfText_(prefetchedResponse || UrlFetchApp.fetch(marketValuePdfUrl_(dateStr), { muteHttpExceptions: true }));
    if (!text) {
      const fallbackUrl = findMarketValuePdfUrlFromIndex_(dateStr);
      if (fallbackUrl) text = marketValuePdfText_(UrlFetchApp.fetch(fallbackUrl, { muteHttpExceptions: true }));
    }
    if (!text) return null;
    const millionYenValues = parseMarketTradingValuesFromPdfText(text);
    if (!millionYenValues) return null;
    const volumes = parseMarketVolumesFromPdfText(text) || {};

    const result = {};
    Object.keys(millionYenValues).forEach(code => {
      const v = millionYenValues[code];
      result[code] = {
        value: (v === null || v === undefined) ? null : Math.round(v / MARKET_VALUE_UNIT_DIVISOR),
        volume: (volumes[code] === undefined) ? null : volumes[code]
      };
    });
    return result;
  } catch (e) {
    Logger.log('市場別売買代金PDFの取得に失敗(' + dateStr + '): ' + e);
    return null;
  }
}

// ==== 株価取得 ====
function parseChartClose(text) {
  try {
    const json = JSON.parse(text);
    const result = json.chart && json.chart.result && json.chart.result[0];
    if (!result) return null;

    const meta = result.meta;
    const price = (meta && meta.regularMarketPrice !== undefined) ? meta.regularMarketPrice : result.indicators.quote[0].close.slice(-1)[0];
    if (price == null) return null;

    const prevClose = (meta && meta.chartPreviousClose !== undefined) ? meta.chartPreviousClose : null;
    const volume = (meta && meta.regularMarketVolume !== undefined) ? meta.regularMarketVolume : (result.indicators.quote[0].volume ? result.indicators.quote[0].volume.slice(-1)[0] : null);

    // 株式分割イベント(events=splitパラメータを付けているため、追加の通信なしで同じレスポンスに含まれる)
    const splits = [];
    if (result.events && result.events.splits) {
      Object.keys(result.events.splits).forEach(key => {
        const sp = result.events.splits[key];
        if (sp && sp.numerator && sp.denominator) {
          splits.push({
            dateStr: Utilities.formatDate(new Date(sp.date * 1000), 'Asia/Tokyo', 'yyyy-MM-dd'),
            factor: sp.numerator / sp.denominator // 例: 1→2の分割なら2。分割日より前の価格をこの値で割ると連続する
          });
        }
      });
    }

    return { price: price, prevClose: prevClose, volume: volume, splits: splits };
  } catch (e) {
    return null;
  }
}

function fetchClose(code) {
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const url = 'https://query1.finance.yahoo.com/v8/finance/chart/' + yahooSymbolOf_(code) + '?range=5d&events=split';
      const options = { method: 'get', muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } };
      const response = UrlFetchApp.fetch(url, options);
      if (response.getResponseCode() === 200) {
        const parsed = parseChartClose(response.getContentText());
        if (parsed) return parsed;
      }
      Utilities.sleep(1000);
    } catch (e) {
      Utilities.sleep(1000);
    }
  }
  return null;
}

/**
 * リクエストを10件ずつUrlFetchApp.fetchAllで並列取得し、応答の配列(失敗した分はnull)を返す。
 * extraに{request}を渡すと最初のバッチに相乗りさせ、その応答をextra.responseに入れる(待ち時間を重ねて短くするため)。
 */
function fetchAllInBatches_(requests, extra) {
  const BATCH = 10;
  const responses = [];
  for (let i = 0; i === 0 || i < requests.length; i += BATCH) {
    const batch = requests.slice(i, i + BATCH);
    const withExtra = (i === 0 && extra) ? batch.concat([extra.request]) : batch;
    let res = [];
    if (withExtra.length > 0) {
      try { res = UrlFetchApp.fetchAll(withExtra); } catch (e) { res = []; }
    }
    batch.forEach((_, k) => responses.push(res[k] || null));
    if (i === 0 && extra) extra.response = res[batch.length] || null;
    if (i + BATCH < requests.length) Utilities.sleep(300);
  }
  return responses;
}

/**
 * 複数銘柄の終値をまとめて並列取得する({コード: 結果 or null} を返す)。
 * 並列で失敗した銘柄だけ、時間に余裕があれば従来の逐次取得(リトライ付き)でやり直す。
 * extraはfetchAllInBatches_を参照(省略可)。
 */
function fetchClosesBulk(codes, startMs, extra) {
  const results = {};
  const responses = fetchAllInBatches_(codes.map(code => ({
    url: 'https://query1.finance.yahoo.com/v8/finance/chart/' + yahooSymbolOf_(code) + '?range=5d&events=split',
    method: 'get', muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' }
  })), extra);
  codes.forEach((code, k) => {
    const r = responses[k];
    results[code] = (r && r.getResponseCode() === 200) ? parseChartClose(r.getContentText()) : null;
  });
  codes.forEach(code => {
    if (!results[code] && (Date.now() - startMs) < RUN_TIME_LIMIT_MS) results[code] = fetchClose(code);
  });
  return results;
}

// ==== 株式分割の自動調整(DBのみ。当月シートの実際の取引価格は変更しない) ====
const SPLIT_PROCESSED_PROPERTY = 'PROCESSED_SPLITS'; // {コード: [処理済み分割日,...]} をJSONで保持
// 統合前(株式情報_DB側)で処理済みの分割の記録はこのプロジェクトに引き継がれないため、
// この日付より前の分割は「処理済み」とみなして、データベースを二重に調整しないようにする。
const SPLIT_ADJUST_FROM_DATE = '2026-10-11';

/**
 * 分割日より前のDB上の過去データを分割比率で割り、スパークラインが連続するように揃える。
 * 同じ分割は一度だけ処理される(処理済みはスクリプトプロパティに記録)。
 */
function applyStockSplitsIfNeeded(code, splits) {
  if (!splits || splits.length === 0) return;

  const props = PropertiesService.getScriptProperties();
  const store = JSON.parse(props.getProperty(SPLIT_PROCESSED_PROPERTY) || '{}');
  const done = new Set(store[code] || []);

  splits.forEach(sp => {
    if (done.has(sp.dateStr) || !sp.factor || sp.factor === 1) return;
    if (sp.dateStr < SPLIT_ADJUST_FROM_DATE) return; // 統合前に処理済みの分割(上の定数の説明を参照)

    const adjusted = adjustDatabaseForSplit(code, sp.dateStr, sp.factor);
    done.add(sp.dateStr);
    store[code] = Array.from(done);
    props.setProperty(SPLIT_PROCESSED_PROPERTY, JSON.stringify(store));

    Logger.log('株式分割を検知しました: コード' + code + ' / 分割日=' + sp.dateStr + ' / 比率=' + sp.factor
      + (adjusted ? ' → データベースの過去データを調整しました(当月シートの実際の取引価格は変更していません)' : ' → データベースに調整対象のデータがありませんでした'));
  });
}

/** 指定コードのDB列のうち、splitDateStrより前の日付の値を factor で割る */
function adjustDatabaseForSplit(code, splitDateStr, factor) {
  const dbSheet = getOrCreateDatabaseSheet();
  const lastCol = Math.max(dbSheet.getLastColumn(), 1);
  const headerRow = dbSheet.getRange(1, 1, 1, lastCol).getValues()[0];

  let col = -1;
  for (let c = 2; c <= lastCol; c++) {
    if (String(headerRow[c - 1]) === String(code)) { col = c; break; }
  }
  if (col === -1) return false;

  const lastRow = dbSheet.getLastRow();
  if (lastRow < 2) return false;

  const dates = dbSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const values = dbSheet.getRange(2, col, lastRow - 1, 1).getValues();

  let changed = false;
  for (let i = 0; i < dates.length; i++) {
    const d = dates[i][0];
    if (d instanceof Date && Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd') < splitDateStr && typeof values[i][0] === 'number') {
      values[i][0] = values[i][0] / factor;
      changed = true;
    }
  }
  if (changed) dbSheet.getRange(2, col, lastRow - 1, 1).setValues(values);
  return changed;
}

/**
 * 指定コードの指定期間の日次終値・出来高・株式分割情報を取得する。
 * 戻り値: { dateMap: {日付: {close, volume}}, splits: [{dateStr, factor}, ...] } または取得失敗時null。
 */
function fetchHistoricalCloses(code, startDate, endDate) {
  for (let attempt = 0; attempt < 2; attempt++) {
    if (attempt > 0) Utilities.sleep(1000);
    try {
      const period1 = Math.floor(startDate.getTime() / 1000);
      const period2 = Math.floor(endDate.getTime() / 1000) + 86400;
      const url = 'https://query1.finance.yahoo.com/v8/finance/chart/' + yahooSymbolOf_(code) + '?period1=' + period1 + '&period2=' + period2 + '&interval=1d&events=split';
      const response = UrlFetchApp.fetch(url, { method: 'get', muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
      if (response.getResponseCode() !== 200) continue;
      const json = JSON.parse(response.getContentText());
      const result = json.chart && json.chart.result && json.chart.result[0];
      if (!result) continue;
      const timestamps = result.timestamp, closes = result.indicators.quote[0].close, volumes = result.indicators.quote[0].volume;
      if (!timestamps || !closes) continue;
      const dateDataMap = {};
      for (let i = 0; i < timestamps.length; i++) {
        if (closes[i] != null) dateDataMap[Utilities.formatDate(new Date(timestamps[i] * 1000), 'Asia/Tokyo', 'yyyy-MM-dd')] = { close: closes[i], volume: volumes && volumes[i] != null ? volumes[i] : null };
      }

      const splits = [];
      if (result.events && result.events.splits) {
        Object.keys(result.events.splits).forEach(key => {
          const sp = result.events.splits[key];
          if (sp && sp.numerator && sp.denominator) {
            splits.push({ dateStr: Utilities.formatDate(new Date(sp.date * 1000), 'Asia/Tokyo', 'yyyy-MM-dd'), factor: sp.numerator / sp.denominator });
          }
        });
      }

      return { dateMap: dateDataMap, splits: splits };
    } catch (e) {}
  }
  return null;
}

// ==== 日次更新(トリガー本体) ====
function updateDailyClose() {
  const startMs = Date.now();
  const today = new Date();
  const sheet = getTargetSheet(today);

  if (!sheet) {
    Logger.log('今月に対応するシートが見つかりません。');
    return '今月に対応するシートが見つかりません';
  }

  const year = today.getFullYear();
  const month = today.getMonth() + 1;
  const day = today.getDate();
  const targetRow = CLOSE_FIRST_ROW + (day - 1);

  const lastCol = sheet.getLastColumn();
  const codeRow = sheet.getRange(2, 1, 1, lastCol).getValues()[0];

  const dow = today.getDay();
  const holiday = (dow === 0 || dow === 6) || isJpHolidayOrYearEnd_(today);
  const blockWidth = lastCol - 2;

  if (holiday) {
    // 休場日は文字を入れず、背景をグレーで塗るだけにする
    if (blockWidth > 0) {
      const blockColors = new Array(blockWidth).fill(null);
      MARKET_VALUE_ITEMS.forEach(item => {
        for (let k = 0; k < MARKET_VALUE_COL_WIDTH; k++) blockColors[item.col - 3 + k] = HOLIDAY_COLOR;
      });
      for (let col = STOCK_START_COL; col <= lastCol; col += STOCK_COL_WIDTH) {
        if (!codeRow[col - 1]) continue;
        for (let k = 0; k < STOCK_COL_WIDTH; k++) blockColors[col - 3 + k] = HOLIDAY_COLOR;
      }
      sheet.getRange(targetRow, 3, 1, blockWidth).setBackgrounds([blockColors]);
    }
    createNextMonthSheetIfNeeded(year, month, startMs); // 月末が近ければ来月シートを作成/再開(休場日でも実行)
    return '本日は休場日のため、グレーで塗りつぶしました';
  }

  const rowValues = sheet.getRange(targetRow, 1, 1, lastCol).getValues()[0];
  const priceMap = {};
  const todayStr = Utilities.formatDate(today, 'Asia/Tokyo', 'yyyy-MM-dd');

  // 通常銘柄の終値をまとめて並列取得
  const stockCols = [];
  for (let col = STOCK_START_COL; col <= lastCol; col += STOCK_COL_WIDTH) {
    const code = codeRow[col - 1];
    if (code) stockCols.push({ col: col, code: String(code) });
  }
  const normalCodes = stockCols.map(s => s.code);
  // 商況プリント２(後場)のPDFも終値の最初の並列取得に相乗りさせ、待ち時間を短くする
  const marketPdf = { request: marketValuePdfRequest_(todayStr) };
  const closes = fetchClosesBulk(normalCodes, startMs, marketPdf);
  // 前日比はYahoo APIのchartPreviousCloseではなく、DBに記録済みの前営業日の実終値から計算する
  // (chartPreviousCloseは銘柄によって実際の前営業日と一致しないことがあるため)
  // DBの見出し行・日付列は1回だけ読み、DB書き込み(writeClosesToDatabaseForDate)でも使い回す
  const dbSheet = getOrCreateDatabaseSheet();
  const dbIndex = readDatabaseIndex_(dbSheet);
  const prevCloseMap = getPreviousCloseMap(dbSheet, todayStr, dbIndex);

  const failedCodes = [];

  // プライム/スタンダード/グロースの売買代金(商況プリント２(後場)PDFより)
  const marketValues = fetchMarketTradingValuesForDate(todayStr, marketPdf.response);
  writeMarketValuesToRow_(rowValues, marketValues, prevCloseMap, priceMap, failedCodes);

  stockCols.forEach(s => {
    const col = s.col;
    const result = closes[s.code];
    if (!result) { failedCodes.push(s.code); return; }
    rowValues[col - 1] = result.price;
    const prevClose = prevCloseMap[s.code];
    // prevCloseが取れない場合も前日比セルは明示的に空欄にする(古い値が残って誤表示される事故を防ぐ)
    rowValues[col] = (typeof prevClose === 'number' && prevClose !== 0) ? (result.price / prevClose - 1) : '';
    if (result.volume !== null && !isIndexCode_(s.code)) { // 指数の売買代金は空欄
      rowValues[col + 1] = roundTradingValueToOkuUnit_(result.price, result.volume); // 売買代金(終値×出来高)を10億円単位で表示
    }
    priceMap[s.code] = result.price;
    if (result.splits && result.splits.length > 0) applyStockSplitsIfNeeded(s.code, result.splits);
  });

  sheet.getRange(targetRow, 1, 1, lastCol).setValues([rowValues]);

  try {
    writeClosesToDatabaseForDate(today, priceMap, dbIndex);
  } catch (e) {
    Logger.log('データベースへの一括書き込みに失敗しました: ' + e);
  }

  createNextMonthSheetIfNeeded(year, month, startMs); // 月末が近ければ来月シートを作成/再開

  const totalItems = stockCols.length + MARKET_VALUE_ITEMS.length;
  const message = '本日の終値取得処理が完了しました(' + Object.keys(priceMap).length + '/' + totalItems + '項目)'
    + (failedCodes.length > 0 ? '\n取得できなかった項目: ' + failedCodes.join(', ') : '');
  Logger.log(message);
  return message;
}

/**
 * 市場ブロック(プライム/スタンダード/グロース)の出来高・売買代金・前日比を1行分の配列に書き込む。
 * 前日比は売買代金の前営業日比(DBに記録済みの前営業日の売買代金と比べる)。
 */
function writeMarketValuesToRow_(rowValues, marketValues, prevCloseMap, priceMap, failedCodes) {
  MARKET_VALUE_ITEMS.forEach(item => {
    const mv = marketValues ? marketValues[item.code] : null;
    const value = mv ? mv.value : null;
    if (value === null || value === undefined) { failedCodes.push(item.code); return; }
    const base = item.col - 1;
    if (mv.volume !== null && mv.volume !== undefined) rowValues[base + MARKET_VOLUME_OFFSET] = mv.volume;
    rowValues[base + MARKET_VALUE_OFFSET] = value;
    const prevClose = prevCloseMap[item.code];
    // prevCloseが取れない場合も前日比セルは明示的に空欄にする(古い値が残って誤表示される事故を防ぐ)
    rowValues[base + MARKET_CHANGE_OFFSET] = (typeof prevClose === 'number' && prevClose !== 0) ? (value / prevClose - 1) : '';
    priceMap[item.code] = value;
  });
}

/** 時間主導トリガー(毎日17時台): 今日の終値・市場別売買代金を入れ直す(商況プリント２の公表後) */
function updateMarketTradingValues() {
  return updateCloseForSpecificDate(new Date());
}

/** 指定期間の日次チャート(終値・出来高・分割情報)を取得するYahoo APIのURLを組み立てる */
function fetchHistoricalChart(code, startDate, endDate) {
  const period1 = Math.floor(startDate.getTime() / 1000);
  const period2 = Math.floor(endDate.getTime() / 1000) + 86400;
  return 'https://query1.finance.yahoo.com/v8/finance/chart/' + yahooSymbolOf_(code) + '?period1=' + period1 + '&period2=' + period2 + '&interval=1d&events=split';
}

function parseHistoricalChart(text) {
  try {
    const json = JSON.parse(text);
    const result = json.chart && json.chart.result && json.chart.result[0];
    if (!result) return null;
    const timestamps = result.timestamp, closes = result.indicators.quote[0].close, volumes = result.indicators.quote[0].volume;
    if (!timestamps || !closes) return null;

    const dateMap = {};
    for (let i = 0; i < timestamps.length; i++) {
      if (closes[i] != null) dateMap[Utilities.formatDate(new Date(timestamps[i] * 1000), 'Asia/Tokyo', 'yyyy-MM-dd')] = { close: closes[i], volume: volumes && volumes[i] != null ? volumes[i] : null };
    }

    const splits = [];
    if (result.events && result.events.splits) {
      Object.keys(result.events.splits).forEach(key => {
        const sp = result.events.splits[key];
        if (sp && sp.numerator && sp.denominator) {
          splits.push({ dateStr: Utilities.formatDate(new Date(sp.date * 1000), 'Asia/Tokyo', 'yyyy-MM-dd'), factor: sp.numerator / sp.denominator });
        }
      });
    }
    return { dateMap: dateMap, splits: splits };
  } catch (e) {
    return null;
  }
}

/** 複数銘柄の日次チャートを並列取得する({コード: {dateMap, splits} or null})。extraはfetchAllInBatches_を参照(省略可) */
function fetchHistoricalChartsBulk(codes, startDate, endDate, startMs, extra) {
  const results = {};
  const responses = fetchAllInBatches_(codes.map(code => ({
    url: fetchHistoricalChart(code, startDate, endDate),
    method: 'get', muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' }
  })), extra);
  codes.forEach((code, k) => {
    const r = responses[k];
    results[code] = (r && r.getResponseCode() === 200) ? parseHistoricalChart(r.getContentText()) : null;
  });
  codes.forEach(code => {
    if (!results[code] && startMs && (Date.now() - startMs) < RUN_TIME_LIMIT_MS) {
      try {
        const response = UrlFetchApp.fetch(fetchHistoricalChart(code, startDate, endDate), { method: 'get', muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
        if (response.getResponseCode() === 200) results[code] = parseHistoricalChart(response.getContentText());
      } catch (e) {}
    }
  });
  return results;
}

/**
 * 指定した1日分の終値・前日比・売買代金(銘柄別は終値×出来高の概算、プライム/スタンダード/グロースは実際の売買代金)を
 * 当月シートとDBに書き込む(過去日付にも対応。商況プリントPDFは日付指定で取得できるため)。
 * opts(省略可。省略すると両方): { closes: 銘柄の終値・前日比・売買代金, market: 市場ブロック(市場別売買代金・出来高) }。
 * false にした方は取りに行かず、シートの値もそのまま(「データ更新」の終値・市場別売買代金・信用残のオン・オフ用)。
 */
function updateCloseForSpecificDate(targetDate, opts) {
  const doCloses = !opts || opts.closes !== false;
  const doMarket = !opts || opts.market !== false;
  const startMs = Date.now();
  const targetDateStr = Utilities.formatDate(targetDate, 'Asia/Tokyo', 'yyyy-MM-dd');
  const sheet = getTargetSheet(targetDate);

  if (!sheet) return targetDateStr + ': 対応するシートが見つかりません';

  const day = targetDate.getDate();
  const targetRow = CLOSE_FIRST_ROW + (day - 1);
  const lastCol = sheet.getLastColumn();
  const codeRow = sheet.getRange(2, 1, 1, lastCol).getValues()[0];

  const dow = targetDate.getDay();
  if ((dow === 0 || dow === 6) || isJpHolidayOrYearEnd_(targetDate)) {
    return targetDateStr + ': 休場日のためスキップしました';
  }

  const rowValues = sheet.getRange(targetRow, 1, 1, lastCol).getValues()[0];
  const priceMap = {};

  const stockCols = [];
  for (let col = STOCK_START_COL; col <= lastCol; col += STOCK_COL_WIDTH) {
    const code = codeRow[col - 1];
    if (code) stockCols.push({ col: col, code: String(code) });
  }
  const normalCodes = doCloses ? stockCols.map(s => s.code) : [];

  // 前後2日の余裕を持たせて取得し、ちょうどtargetDateStrのデータを使う(休場日や祝日のズレ対策)
  const fetchStart = new Date(targetDate); fetchStart.setDate(fetchStart.getDate() - 3);
  const fetchEnd = new Date(targetDate); fetchEnd.setDate(fetchEnd.getDate() + 1);
  // 商況プリント２(後場)のPDFも日次チャートの最初の並列取得に相乗りさせ、待ち時間を短くする
  const marketPdf = doMarket ? { request: marketValuePdfRequest_(targetDateStr) } : null;
  const charts = fetchHistoricalChartsBulk(normalCodes, fetchStart, fetchEnd, startMs, marketPdf || undefined);
  // DBの見出し行・日付列は1回だけ読み、DB書き込み(writeClosesToDatabaseForDate)でも使い回す
  const dbSheet = getOrCreateDatabaseSheet();
  const dbIndex = readDatabaseIndex_(dbSheet);
  const prevCloseMap = getPreviousCloseMap(dbSheet, targetDateStr, dbIndex);

  const failedCodes = [];

  if (doMarket) {
    const marketValues = fetchMarketTradingValuesForDate(targetDateStr, marketPdf.response);
    writeMarketValuesToRow_(rowValues, marketValues, prevCloseMap, priceMap, failedCodes);
  }

  (doCloses ? stockCols : []).forEach(s => {
    const col = s.col;
    const chart = charts[s.code];
    const dayData = chart && chart.dateMap[targetDateStr];
    if (!dayData) { failedCodes.push(s.code); return; }

    rowValues[col - 1] = dayData.close;
    const prevClose = prevCloseMap[s.code];
    // prevCloseが取れない場合も前日比セルは明示的に空欄にする(古い値が残って誤表示される事故を防ぐ)
    rowValues[col] = (typeof prevClose === 'number' && prevClose !== 0) ? (dayData.close / prevClose - 1) : '';
    if (dayData.volume !== null && !isIndexCode_(s.code)) { // 指数の売買代金は空欄
      const splitFactor = computeSplitCorrectionFactor_(targetDateStr, chart.splits);
      rowValues[col + 1] = roundTradingValueToOkuUnit_(dayData.close, dayData.volume, splitFactor);
    }
    priceMap[s.code] = dayData.close;
    if (chart.splits && chart.splits.length > 0) applyStockSplitsIfNeeded(s.code, chart.splits);
  });

  sheet.getRange(targetRow, 1, 1, lastCol).setValues([rowValues]);
  try { writeClosesToDatabaseForDate(targetDate, priceMap, dbIndex); } catch (e) { Logger.log(targetDateStr + ': データベース書き込みに失敗: ' + e); }

  const totalItems = (doCloses ? stockCols.length : 0) + (doMarket ? MARKET_VALUE_ITEMS.length : 0);
  let message = targetDateStr + ': ' + Object.keys(priceMap).length + '/' + totalItems + '項目を更新しました';
  if (failedCodes.length > 0) message += ' / 取得できなかった項目: ' + failedCodes.join(', ');
  return message;
}

// ==== データ更新「終値・市場別売買代金・信用残を更新」(DataUpdateDialog) ====

const MONTH_SHEET_OLDEST_INDEX_ = 2025 * 12 + 7;          // 月を指定して作れる、いちばん古い月(2025年7月。週ごとの信用残が取れる範囲)
const CURRENT_LAYOUT_FIRST_INDEX_ = 2026 * 12 + 10;       // 今のレイアウトになった月(2026年10月)。それより前は昔のレイアウト

function monthIndexOf_(year, month) {
  return year * 12 + month;
}

/** 月を指定して作れる月か(2025年7月〜来月)。外れていればエラー */
function checkMonthSheetRange_(year, month) {
  const now = new Date();
  const next = monthIndexOf_(now.getFullYear(), now.getMonth() + 1) + 1;
  const idx = monthIndexOf_(year, month);
  if (!(idx >= MONTH_SHEET_OLDEST_INDEX_ && idx <= next)) throw new Error('作れる月は 2025年7月〜来月です');
}

/**
 * DataUpdateDialog の「終値・市場別売買代金・信用残を更新」から(01_メニュー の runDataDialogItem 経由)。
 * p: { stockMarket: 'jp'|'us', mode: 'range'|'month', start, end('yyyy-MM-dd'), year, month,
 *      action: 'overwrite'(昔のレイアウトは空いているところを埋める)|'recreate'(月を指定して、シートがあるとき), closes, marketValues, margin(オン・オフ), from(続き) }
 * 戻り値: { message, next(時間切れで残ったとき、続きの日('yyyy-MM-dd'。昔のレイアウトの月は 'continue')。ダイアログが from に入れて続きを呼ぶ) }
 */
function runCloseUpdateFromDialog_(p) {
  if (p.stockMarket === 'us') {
    if (p.mode === 'month') return updateUsMonthSheet_(Number(p.year), Number(p.month), p.action);
    if (!p.start) throw new Error('日付を入力してください');
    return { message: updateUsCloseForDateRange(p.start, p.end || p.start) };
  }
  const opts = { closes: !!p.closes, market: !!p.marketValues, margin: !!p.margin };
  if (p.mode === 'month') return updateJpMonthSheet_(Number(p.year), Number(p.month), p.action, opts, p.from);
  if (!opts.closes && !opts.market && !opts.margin) throw new Error('入れるもの(終値・前日比/市場別売買代金/信用残)を1つ以上オンにしてください');
  if (!p.start) throw new Error('日付を入力してください');
  return updateJpDaysForRange_(parseDateStr_(p.from || p.start), parseDateStr_(p.end || p.start), opts, Date.now());
}

/**
 * 日本株: start〜end の1日ずつ、オンにしたもの(終値・前日比/市場別売買代金/信用残)を取り直して上書きする。
 * 時間切れが近づいたら止めて、続きの日を next で返す。今日より後の日と、昔のレイアウトのシートの日は飛ばす。
 */
function updateJpDaysForRange_(start, end, opts, startMs) {
  if (start > end) throw new Error('終了日は開始日より後にしてください');
  const fmt = d => Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const messages = [];
  let marginTooOld = false, oldLayoutSkipped = false;
  for (let d = new Date(start); d <= end; d.setDate(d.getDate() + 1)) {
    if (d > today) { messages.push(fmt(d) + ' より後は、まだデータがありません'); break; }
    if (Date.now() - startMs > RUN_TIME_LIMIT_MS) return { message: messages.join('\n'), next: fmt(d) };
    const date = new Date(d);
    const sheet = getTargetSheet(date);
    if (sheet && isOldLayoutSheet_(sheet)) { oldLayoutSkipped = true; continue; } // 昔のレイアウトは列の位置が違うので書かない
    if (opts.closes || opts.market) messages.push(updateCloseForSpecificDate(date, { closes: opts.closes, market: opts.market }));
    if (opts.margin) {
      if (date < MARGIN_DATA_START_DATE) marginTooOld = true;
      else messages.push('信用残 ' + updateMarginForSpecificDate(date).message);
    }
  }
  if (oldLayoutSkipped) messages.push('昔のレイアウトのシート(2026/9 より前)の日は飛ばしました(「データ修正 → 過去のシートを当月に合わせる」で埋まります)');
  if (marginTooOld) messages.push('信用残: 2026/10/2 より前は、日ごとのデータがありません');
  const message = messages.join('\n');
  Logger.log(message);
  return { message: message };
}

/**
 * 日本株(昔のレイアウトの月): シートが無ければ見本(TP JP 旧)から作り、あれば「空いているところを埋める」(action が recreate 以外)か
 * 「削除して作り直す」。そのシート1枚だけを、当月の銘柄・並び順に合わせて終値・週ごとの信用残を埋める(11 の runSingleSheetFill_)。
 * 市場ブロックは入れない。from があれば続き(作り直さない)。オン・オフは使わない
 */
function updateOldLayoutMonthSheet_(year, month, action, from, startMs) {
  const name = jpMonthSheetName_(year, month);
  const messages = [];
  if (!from) {
    const ss = getMainSpreadsheet();
    const existing = ss.getSheetByName(name);
    let pending;
    if (existing && action !== 'recreate') {
      pending = oldLayoutEmptyStockCodes_(existing);
      messages.push(name + ' の空いているところを埋めます');
    } else {
      const created = withStockColumnLock_('昔のレイアウトの月次シートを作る', () => {
        if (existing) ss.deleteSheet(existing);
        return createOldLayoutMonthSheet_(ss, year, month);
      });
      pending = created.codes;
      messages.push(name + (existing ? ' を削除して作り直しました' : ' を作りました') + '(昔のレイアウト)');
    }
    startSingleSheetFill_(name, pending);
  }
  const r = runSingleSheetFill_(name, startMs);
  if (r.message) messages.push(r.message);
  return { message: messages.join('\n'), next: r.next ? 'continue' : undefined };
}

/**
 * 日本株: 月を指定して、その月の月次シートを作って(あれば上書きか、削除して作り直す)今日までを埋める。
 * 2026年10月より前は昔のレイアウトなので updateOldLayoutMonthSheet_ で作る・埋める。
 * from: 時間切れのあとの続き('yyyy-MM-dd')。続きのときは、シートは作り直さない
 */
function updateJpMonthSheet_(year, month, action, opts, from) {
  const startMs = Date.now();
  checkMonthSheetRange_(year, month);
  const name = jpMonthSheetName_(year, month);
  const isOld = monthIndexOf_(year, month) < CURRENT_LAYOUT_FIRST_INDEX_;
  const messages = [];
  if (isOld) return updateOldLayoutMonthSheet_(year, month, action, from, startMs);
  if (!from) {
    const ss = getMainSpreadsheet();
    const existing = ss.getSheetByName(name);
    if (existing && action !== 'recreate' && !opts.closes && !opts.market && !opts.margin) {
      throw new Error('入れるもの(終値・前日比/市場別売買代金/信用残)を1つ以上オンにしてください');
    }
    if (existing && action === 'recreate') {
      withStockColumnLock_('月次シートを作り直す', () => ss.deleteSheet(existing));
      messages.push(name + ' を削除しました');
    }
    messages.push(createMonthSheet_(year, month, startMs));
  }
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const monthEnd = new Date(year, month, 0);
  const fillFrom = from ? parseDateStr_(from) : new Date(year, month - 1, 1);
  const fillTo = monthEnd < today ? monthEnd : today;
  if (fillTo < fillFrom) {
    messages.push('先の月なので、入れる値はまだありません');
    return { message: messages.join('\n') };
  }
  if (!opts.closes && !opts.market && !opts.margin) return { message: messages.join('\n') };
  const r = updateJpDaysForRange_(fillFrom, fillTo, opts, startMs);
  if (r.message) messages.push(r.message);
  return { message: messages.join('\n'), next: r.next };
}

/**
 * 来月シートの作成・休日マーク入力を行う。中断しても安全に再開できる作り:
 * ・シートが既にあれば作り直さず、未入力の日だけ続きから埋める
 * ・実行時間の上限(RUN_TIME_LIMIT_MS)が近づいたら、その日までの状態を残して安全に抜ける
 * 月末に限らず毎日の更新の最後に呼ばれる想定(完成していれば一瞬で終わるため無駄にならない)。
 */
function createNextMonthSheetIfNeeded(currentYear, currentMonth, startMs) {
  // 月末が近づく(残り6日以内)までは何もしない
  if (getDaysInMonth(currentYear, currentMonth) - new Date().getDate() > 5) return;

  let nextYear = currentYear;
  let nextMonth = currentMonth + 1;
  if (nextMonth > 12) { nextMonth = 1; nextYear += 1; }
  Logger.log(createMonthSheet_(nextYear, nextMonth, startMs));
}

/**
 * 指定した年月の月次シート(例: JP 11/26)をテンプレートから作り、日付・曜日を入れて休場日をグレーで塗る。結果のメッセージを返す。
 * 中断しても安全に再開できる作り(シートが既にあれば作り直さず、未入力の日だけ続きから埋める)。
 */
function createMonthSheet_(nextYear, nextMonth, startMs) {
  const newSheetName = jpMonthSheetName_(nextYear, nextMonth);

  const ss = getMainSpreadsheet();
  let newSheet = ss.getSheetByName(newSheetName);
  const daysInMonth = getDaysInMonth(nextYear, nextMonth);

  if (!newSheet) {
    const template = ss.getSheetByName(TEMPLATE_SHEET_NAME);
    if (!template) return '「' + TEMPLATE_SHEET_NAME + '」シートが見つからないため、' + newSheetName + ' シートを作成できませんでした';
    newSheet = template.copyTo(ss);
    newSheet.setName(newSheetName);
    // 並び: ほかのシート(プログラムなど)の右に、新しい月ほど左。同じ月は JP・US の順。タブの色は TP JP と同じ
    placeMonthSheet_(ss, newSheet, template);
    newSheet.setFrozenRows(5);
  }

  const dayLabels = newSheet.getRange(CLOSE_FIRST_ROW, 1, daysInMonth, 1).getValues();
  if (dayLabels[daysInMonth - 1][0] !== '') return newSheetName + ' シートは作成済みです'; // 最終日まで入力済み=作成完了済み

  if (startMs && (Date.now() - startMs) > RUN_TIME_LIMIT_MS) {
    return newSheetName + ' シートの作成は時間切れのためできませんでした。もう一度実行するか、翌日以降の更新で続きが作成されます。';
  }

  const lastCol = newSheet.getLastColumn();
  const codeRow = newSheet.getRange(2, 1, 1, lastCol).getValues()[0];
  const maxRows = newSheet.getMaxRows();
  // 休場日を塗る列範囲(市場ブロック+登録済み銘柄)。隣り合うブロックは1つの範囲にまとめる
  const colSpans = [];
  const addColSpan = (col, width) => {
    const last = colSpans[colSpans.length - 1];
    if (last && last.col + last.width === col) last.width += width;
    else colSpans.push({ col: col, width: width });
  };
  MARKET_VALUE_ITEMS.forEach(item => addColSpan(item.col, MARKET_VALUE_COL_WIDTH));
  for (let col = STOCK_START_COL; col <= lastCol; col += STOCK_COL_WIDTH) {
    if (codeRow[col - 1]) addColSpan(col, STOCK_COL_WIDTH);
  }

  // A列(日付)・B列(曜日)は全日分をまとめて書く(処理済みの日も同じ値になるだけ)。
  // 休場日の塗りつぶしは未処理の日だけに行い、連続する休場日(土日など)は1つの行範囲にまとめる。
  const dayLabelCol = [], weekdayCol = [], holidayRuns = [];
  for (let d = 1; d <= daysInMonth; d++) {
    const date = new Date(nextYear, nextMonth - 1, d);
    const dow = date.getDay();
    dayLabelCol.push([d + '日']);
    weekdayCol.push([MARGIN_WEEKDAY_NAMES_[dow]]);
    if (dayLabels[d - 1][0] !== '') continue; // 前回までに処理済みの日(再開時)
    if ((dow === 0 || dow === 6) || isJpHolidayOrYearEnd_(date)) {
      const last = holidayRuns[holidayRuns.length - 1];
      if (last && last.end === d - 1) last.end = d;
      else holidayRuns.push({ start: d, end: d });
    }
  }

  // 終値の日次行(6行目〜)と信用残の日次行(39行目〜)の両方に入れる。
  // 終値側のA列(完成判定に使う)は最後に書くので、途中で止まっても次回やり直せる。
  const blocks = [MARGIN_FIRST_ROW, CLOSE_FIRST_ROW]
    .map(firstRow => ({ firstRow: firstRow, rows: Math.min(daysInMonth, maxRows - firstRow + 1) }))
    .filter(b => b.rows > 0);

  blocks.forEach(b => newSheet.getRange(b.firstRow, 2, b.rows, 1).setValues(weekdayCol.slice(0, b.rows)));

  const a1List = [];
  blocks.forEach(b => {
    holidayRuns.forEach(run => {
      if (run.start > b.rows) return;
      const top = b.firstRow + run.start - 1;
      const bottom = b.firstRow + Math.min(run.end, b.rows) - 1;
      colSpans.forEach(s => a1List.push(columnToLetter(s.col) + top + ':' + columnToLetter(s.col + s.width - 1) + bottom));
    });
  });
  if (a1List.length > 0) newSheet.getRangeList(a1List).setBackground(HOLIDAY_COLOR); // 文字(休)は入れず、塗りつぶしだけ

  // 市場ブロックのスパークラインはその月の分だけを表示する。テンプレートには月が無く数式が入っていないので、ここで入れる
  setMarketValueSparklines_(newSheet, nextYear, nextMonth);

  blocks.forEach(b => newSheet.getRange(b.firstRow, 1, b.rows, 1).setValues(dayLabelCol.slice(0, b.rows)));
  return newSheetName + ' シートの作成が完了しました';
}
