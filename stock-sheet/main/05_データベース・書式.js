// ==== データベース書き込み ====
const BACKFILL_PROGRESS_KEY = 'DB_BACKFILL_DONE_CODES';

function getOrCreateDatabaseSheet() {
  const ss = getMainSpreadsheet();
  let dbSheet = ss.getSheetByName(DB_SHEET_NAME);
  if (!dbSheet) {
    dbSheet = ss.insertSheet(DB_SHEET_NAME);
    dbSheet.getRange(1, 1).setValue('日付');
    dbSheet.setFrozenRows(1);
    dbSheet.setFrozenColumns(1);
    fitSheetToMargin_(dbSheet, 1, 1); // 作ったばかりのシート(1000行×26列)を、使う分+余白に縮める
    PropertiesService.getScriptProperties().deleteProperty(BACKFILL_PROGRESS_KEY);
  }
  return dbSheet;
}

function getOrCreateDatabaseColumn(dbSheet, code) {
  const lastCol = Math.max(dbSheet.getLastColumn(), 1);
  const headerRow = dbSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  for (let col = 2; col <= lastCol; col++) {
    if (String(headerRow[col - 1]) === String(code)) return col;
  }
  ensureSheetSize_(dbSheet, 0, lastCol + 1);
  dbSheet.getRange(1, lastCol + 1).setValue(code);
  return lastCol + 1;
}

/**
 * DB の見出し(1行目)から {コード: 列}。同じコードの列が2つ以上あれば、いちばん左の列を使う
 * (getOrCreateDatabaseColumn と同じ。読む関数と書く関数で列がずれないように、DB の列はすべてこの決まりで探す)
 */
function databaseColumnMap_(headerRow) {
  const map = {};
  for (let c = 2; c <= headerRow.length; c++) {
    const h = headerRow[c - 1];
    if (h !== '' && h !== null && map[String(h)] === undefined) map[String(h)] = c;
  }
  return map;
}

/** map(databaseColumnMap_)からコードの列。無ければ DB の右端に列を足し、map にも入れる */
function databaseColumnFromMap_(dbSheet, map, code) {
  const key = String(code);
  if (!map[key]) map[key] = getOrCreateDatabaseColumn(dbSheet, key);
  return map[key];
}

/**
 * 4行目のスパークラインを書く(C2: 変わったセルだけ)。formulas は startCol から右の数式(空文字はセルを空にする)。
 * 今の数式と同じセルは書かない(書くとスパークラインが全部計算し直しになり、銘柄が多いと何十秒もかかるため)。
 * 書いたセルの数を返す
 */
function writeSparklineRow_(sheet, startCol, formulas) {
  if (formulas.length === 0) return 0;
  const range = sheet.getRange(4, startCol, 1, formulas.length);
  const curFormulas = range.getFormulas()[0], curValues = range.getValues()[0];
  // シートは、引用符の要らないシート名の引用符を外して保存する('DB'!$B$2 → DB!$B$2)ので、そろえてから比べる
  const norm = f => String(f).replace(/'([A-Za-z0-9_]+)'!/g, '$1!');
  const differs = formulas.map((f, i) => norm(f) !== norm(curFormulas[i]) || (f === '' && curFormulas[i] === '' && curValues[i] !== ''));
  const first = differs.indexOf(true);
  if (first === -1) return 0;
  const last = differs.lastIndexOf(true);
  sheet.getRange(4, startCol + first, 1, last - first + 1).setFormulas([formulas.slice(first, last + 1)]);
  return differs.filter(x => x).length;
}

/**
 * DBシートの見出し行と日付列を1回で読み込む(1回の更新の中で、前日比の計算とDB書き込みに使い回す)。
 * dateKeys[i] は (i+2)行目の日付を'yyyy-MM-dd'にしたもの(日付でない行はnull)。
 */
function readDatabaseIndex_(dbSheet) {
  const lastRow = dbSheet.getLastRow();
  const lastCol = Math.max(dbSheet.getLastColumn(), 1);
  const headerRow = dbSheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const dateKeys = lastRow >= 2
    ? dbSheet.getRange(2, 1, lastRow - 1, 1).getValues().map(r => (r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Tokyo', 'yyyy-MM-dd') : null))
    : [];
  return { lastRow: lastRow, lastCol: lastCol, headerRow: headerRow, dateKeys: dateKeys };
}

/**
 * DBシートの中から、beforeDateStr(例 '2026-10-01')より前で最も新しい日付の行を探し、
 * {コード: 終値} のマップを返す(前日比の計算に使う「前営業日の実終値」)。
 * 再実行などで当日分が既にDBに書き込まれていた場合は、その行を飛ばして1つ前の行を使う。
 * dbIndexはreadDatabaseIndex_の結果(省略時はその場で読み込む)。
 */
function getPreviousCloseMap(dbSheet, beforeDateStr, dbIndex) {
  const idx = dbIndex || readDatabaseIndex_(dbSheet);
  if (idx.lastRow < 2) return {};

  // 対象日より前で一番新しい日付の行を探す
  // (過去日付を後から追加するとDBの並びが日付順でなくなることがあるため、行の位置ではなく日付で判定する)
  let bestRow = -1, bestKey = '';
  idx.dateKeys.forEach((key, i) => {
    if (key && key < beforeDateStr && key > bestKey) { bestKey = key; bestRow = i + 2; }
  });
  if (bestRow === -1) return {};
  const rowVals = dbSheet.getRange(bestRow, 1, 1, idx.lastCol).getValues()[0];
  const map = {}, colMap = databaseColumnMap_(idx.headerRow);
  Object.keys(colMap).forEach(code => {
    const v = rowVals[colMap[code] - 1];
    if (typeof v === 'number') map[code] = v;
  });
  return map;
}

/** dbIndexはreadDatabaseIndex_の結果(省略時はその場で読み込む)。読み込み後にDBの行・列が増えていないこと */
function writeClosesToDatabaseForDate(date, priceMap, dbIndex) {
  const codes = Object.keys(priceMap);
  if (codes.length === 0) return;

  const dbSheet = getOrCreateDatabaseSheet();
  const idx = dbIndex || readDatabaseIndex_(dbSheet);
  const dateStr = Utilities.formatDate(date, 'Asia/Tokyo', 'yyyy-MM-dd');

  let lastCol = idx.lastCol;
  const colMap = databaseColumnMap_(idx.headerRow);

  const newCodes = codes.filter(c => !colMap[c]);
  if (newCodes.length > 0) {
    ensureSheetSize_(dbSheet, 0, lastCol + newCodes.length);
    dbSheet.getRange(1, lastCol + 1, 1, newCodes.length).setValues([newCodes]);
    newCodes.forEach((c, i) => { colMap[c] = lastCol + 1 + i; });
    lastCol += newCodes.length;
  }

  const found = idx.dateKeys.indexOf(dateStr);
  let targetRow, rowValues;
  if (found !== -1) {
    targetRow = 2 + found;
    rowValues = dbSheet.getRange(targetRow, 1, 1, lastCol).getValues()[0];
  } else {
    // 新しい日付の行は空なので、読み込まずに日付だけ入れた行を作る
    targetRow = Math.max(idx.lastRow, 1) + 1;
    ensureSheetSize_(dbSheet, targetRow, 0);
    rowValues = new Array(lastCol).fill('');
    rowValues[0] = date;
  }
  codes.forEach(code => { rowValues[colMap[code] - 1] = priceMap[code]; });
  dbSheet.getRange(targetRow, 1, 1, lastCol).setValues([rowValues]);
}

function sortDatabaseByDate(dbSheet) {
  const lastRow = dbSheet.getLastRow(), lastCol = dbSheet.getLastColumn();
  if (lastRow < 3 || lastCol < 1) return;

  const range = dbSheet.getRange(2, 1, lastRow - 1, lastCol);
  const data = range.getValues();
  data.sort((a, b) => {
    const ta = a[0] instanceof Date ? a[0].getTime() : -Infinity;
    const tb = b[0] instanceof Date ? b[0].getTime() : -Infinity;
    return ta - tb;
  });
  range.setValues(data);
}

function writeClosesToDatabaseBulk(code, dataMap) {
  const dbSheet = getOrCreateDatabaseSheet();
  const col = getOrCreateDatabaseColumn(dbSheet, code);
  const lastRow = dbSheet.getLastRow();
  const existingDates = lastRow >= 2 ? dbSheet.getRange(2, 1, lastRow - 1, 1).getValues() : [];

  const dateToRowMap = {};
  existingDates.forEach((row, idx) => {
    if (row[0] instanceof Date) dateToRowMap[Utilities.formatDate(row[0], 'Asia/Tokyo', 'yyyy-MM-dd')] = 2 + idx;
  });

  const sortedDateStrs = Object.keys(dataMap).sort();
  let nextNewRow = lastRow + 1;
  const newDateRows = [];

  sortedDateStrs.forEach(dateStr => {
    let row = dateToRowMap[dateStr];
    if (!row) {
      row = nextNewRow++;
      newDateRows.push({ row: row, date: new Date(dateStr) });
      dateToRowMap[dateStr] = row;
    }
  });

  if (newDateRows.length > 0) {
    ensureSheetSize_(dbSheet, newDateRows[newDateRows.length - 1].row, 0);
    dbSheet.getRange(newDateRows[0].row, 1, newDateRows.length, 1).setValues(newDateRows.map(r => [r.date]));
    sortDatabaseByDate(dbSheet);
  }

  const dbLastRowAfterSort = dbSheet.getLastRow();
  const refreshedDates = dbSheet.getRange(2, 1, dbLastRowAfterSort - 1, 1).getValues();
  const refreshedDateToRow = {};
  refreshedDates.forEach((row, idx) => {
    if (row[0] instanceof Date) refreshedDateToRow[Utilities.formatDate(row[0], 'Asia/Tokyo', 'yyyy-MM-dd')] = 2 + idx;
  });

  const rows = sortedDateStrs.map(ds => refreshedDateToRow[ds]).filter(r => r);
  if (rows.length === 0) return;
  const minRow = Math.min(...rows), maxRow = Math.max(...rows);
  const range = dbSheet.getRange(minRow, col, maxRow - minRow + 1, 1);
  const values = range.getValues();
  sortedDateStrs.forEach(ds => {
    const r = refreshedDateToRow[ds];
    if (r) values[r - minRow][0] = dataMap[ds].close;
  });
  range.setValues(values);
}

/** prefetched: 取得済みの日次チャート(DB_BACKFILL_YEARS年分。省略時はここで取得する) */
function backfillDatabaseForCode(code, prefetched) {
  const today = new Date();
  const startDate = new Date(today);
  startDate.setFullYear(startDate.getFullYear() - DB_BACKFILL_YEARS);

  const result = prefetched || fetchHistoricalCloses(code, startDate, today);
  const dataMap = result && result.dateMap;
  if (!dataMap || Object.keys(dataMap).length === 0) return false;
  writeClosesToDatabaseBulk(code, dataMap);
  return true;
}

function buildSparklineFormula(dbColLetter) {
  const dbRef = "'" + DB_SHEET_NAME + "'";
  return '=SPARKLINE(FILTER(' + dbRef + '!$' + dbColLetter + '$2:$' + dbColLetter
    + ', ' + dbRef + '!$A$2:$A>=EDATE(TODAY(),-' + CHART_DISPLAY_MONTHS + ')), '
    + '{"charttype","line";"color","#4285f4";"empty","ignore"})';
}

/**
 * 市場別売買代金(プライム/スタンダード/グロース)用: DBの指定列を、シート自身の月(当月1日〜月末)の範囲だけに絞って参照するスパークライン数式。
 * SPARKLINE は点が2つ以上ないと #N/A になる(月の最初の営業日は1日分しかない)ので、数値が2つそろうまでは空欄にする。
 */
function buildMarketValueSparklineFormula(dbColLetter, year, month) {
  const dbRef = "'" + DB_SHEET_NAME + "'";
  const filter = 'FILTER(' + dbRef + '!$' + dbColLetter + '$2:$' + dbColLetter
    + ', ' + dbRef + '!$A$2:$A>=DATE(' + year + ',' + month + ',1), ' + dbRef + '!$A$2:$A<EDATE(DATE(' + year + ',' + month + ',1),1))';
  return '=LET(d, ' + filter + ', IF(IFERROR(COUNT(d), 0) < 2, "", '
    + 'SPARKLINE(d, {"charttype","line";"color","#34a853";"empty","ignore"})))';
}

/** 月次シートの市場ブロック(プライム/スタンダード/グロース)の4行目に、その月のスパークラインを入れる */
function setMarketValueSparklines_(sheet, year, month) {
  const dbSheet = getOrCreateDatabaseSheet();
  MARKET_VALUE_ITEMS.forEach(item => {
    const dbCol = getOrCreateDatabaseColumn(dbSheet, item.code);
    sheet.getRange(4, item.col).setFormula(buildMarketValueSparklineFormula(columnToLetter(dbCol), year, month));
  });
}

/**
 * 全銘柄の4行目にスパークライン数式を再設定する(並び替え後の作り直し用)。
 * プライム/スタンダード/グロース(C〜K列)のスパークラインも合わせて再設定する。
 */
function reapplySparklineFormulas(sheet) {
  if (!sheet) return 'シートが見つかりません';
  if (!isCurrentLayoutSheet_(sheet)) return sheet.getName() + ': 昔のレイアウトのためスキップ'; // 列の位置が違う(昔のレイアウトは 11_過去シート連動 の関数で扱う)
  const lastCol = sheet.getLastColumn();
  if (lastCol < 3) return sheet.getName() + ': スキップ';

  const codeRow = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
  const dbSheet = getOrCreateDatabaseSheet();

  const dbLastCol = Math.max(dbSheet.getLastColumn(), 1);
  const dbHeaderRow = dbSheet.getRange(1, 1, 1, dbLastCol).getValues()[0];
  const dbColMap = databaseColumnMap_(dbHeaderRow);

  const formulas = new Array(lastCol).fill('');
  let count = 0;

  const parsedMonth = parseYearMonthFromSheetName(sheet.getName());
  if (parsedMonth) {
    MARKET_VALUE_ITEMS.forEach(item => {
      const dbCol = databaseColumnFromMap_(dbSheet, dbColMap, item.code);
      formulas[item.col - 1] = buildMarketValueSparklineFormula(columnToLetter(dbCol), parsedMonth.year, parsedMonth.month);
    });
  }

  for (let col = STOCK_START_COL; col <= lastCol; col += STOCK_COL_WIDTH) {
    const code = codeRow[col - 1];
    if (!code) continue;
    const dbCol = databaseColumnFromMap_(dbSheet, dbColMap, code);
    formulas[col - 1] = buildSparklineFormula(columnToLetter(dbCol));
    count++;
  }

  const written = writeSparklineRow_(sheet, 1, formulas);
  return sheet.getName() + ': ' + count + '銘柄のスパークラインを確認(' + written + 'セルを書き直し)';
}

// ==== 書式保守 ====
function reapplyFormatFromTemplateToSheet(sheet, templateSheet) {
  const rawLastCol = sheet.getLastColumn(), codeRow = sheet.getRange(2, 1, 1, rawLastCol).getValues()[0];
  const maxRows = sheet.getMaxRows();
  // 書式コピー元: テンプレートの各ブロックの1日目の行(終値: 6行目 / 信用残: 39行目)。
  // 休場日の行(グレーで塗った行。以前のシートは「休」の文字が入った行)は背景を残すため対象外にし、
  // それ以外の日の行にだけ1行分の書式を貼る。
  function applyRows(firstRow, col, width, srcRange) {
    if (firstRow + 30 > maxRows) return;
    const range = sheet.getRange(firstRow, col, 31, 1);
    const vals = range.getValues();
    const bgs = range.getBackgrounds();
    const isHolidayRow = r => vals[r][0] === HOLIDAY_LABEL || String(bgs[r][0]).toLowerCase() === HOLIDAY_COLOR.toLowerCase();
    let bs = -1;
    for (let r = 0; r <= vals.length; r++) {
      if (r < vals.length && !isHolidayRow(r)) { if (bs === -1) bs = r; }
      else if (bs !== -1) { srcRange.copyTo(sheet.getRange(firstRow + bs, col, r - bs, width), { formatOnly: true }); bs = -1; }
    }
  }

  const blocks = MARKET_VALUE_ITEMS.map(item => ({ col: item.col, width: MARKET_VALUE_COL_WIDTH, srcCol: item.col }));
  for (let col = STOCK_START_COL; col <= rawLastCol; col += STOCK_COL_WIDTH) {
    if (codeRow[col - 1]) blocks.push({ col: col, width: STOCK_COL_WIDTH, srcCol: STOCK_START_COL });
  }
  blocks.forEach(b => {
    applyRows(CLOSE_FIRST_ROW, b.col, b.width, templateSheet.getRange(CLOSE_FIRST_ROW, b.srcCol, 1, b.width));
    applyRows(MARGIN_FIRST_ROW, b.col, b.width, templateSheet.getRange(MARGIN_FIRST_ROW, b.srcCol, 1, b.width));
  });
}

/**
 * 「データ修正 → 使っていない行・列を消す」: ファイルの全部のシートを「使っている最後の行・列 + 余白(5行・5列)」にそろえる。
 * 値・式・ボタン(図形)・画像・グラフのある行・列は消さない。日本株の月次シートと TP JP は70行目(信用残の下の見出し)まで、
 * 米株の月次シートと TP US は36行目(31日)までは空でも残す。何度実行してもよい
 */
function trimAllSheetsToMargin() {
  return withStockColumnLock_('使っていない行・列を消す', () => {
    const ss = getMainSpreadsheet();
    const cellsOf = () => ss.getSheets().reduce((n, s) => n + s.getMaxRows() * s.getMaxColumns(), 0);
    const before = cellsOf();
    const changed = [], skipped = [];
    ss.getSheets().forEach(sheet => {
      const name = sheet.getName();
      const minRow = (name === TEMPLATE_SHEET_NAME || parseYearMonthFromSheetName(name)) ? JP_SHEET_LAST_ROW
        : (name === US_TEMPLATE_SHEET_NAME || parseUsMonthSheetName_(name)) ? US_SHEET_LAST_ROW : 1;
      try {
        const size = sheet.getMaxRows() + '行×' + sheet.getMaxColumns() + '列';
        if (fitSheetToMargin_(sheet, minRow, 1) !== 0) changed.push(name + ' ' + size + '→' + sheet.getMaxRows() + '行×' + sheet.getMaxColumns() + '列');
      } catch (e) {
        skipped.push(name + '(' + e.message + ')');
      }
    });
    const man = n => (Math.round(n / 1000) / 10).toLocaleString() + '万';
    let message = 'セルの数: 約' + man(before) + ' → 約' + man(cellsOf()) + '\n'
      + (changed.length > 0 ? '大きさを変えたシート: ' + changed.join('、') : '大きさを変えるシートはありませんでした');
    if (skipped.length > 0) message += '\n変えられなかったシート: ' + skipped.join('、');
    return message;
  });
}

function reapplyAllFormatsFromTemplate() {
  const ss = getMainSpreadsheet(), template = ss.getSheetByName(TEMPLATE_SHEET_NAME), currentSheet = getTargetSheet(new Date());
  if (!template) return 'テンプレートシートが見つかりません';
  if (currentSheet) reapplyFormatFromTemplateToSheet(currentSheet, template);
  return 'テンプレートの基準行(6行目・39行目)の書式を、当月シートの市場ブロック・全銘柄に再適用しました';
}