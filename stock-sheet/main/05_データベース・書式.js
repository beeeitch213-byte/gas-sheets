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
// ==== データベースを作り直す(データ修正。バックグラウンド) ====
// 選んだデータベース(日本株の終値 DB・米国株の US DB/US 代金・信用残の信用残 DB)を取り直して上書きする(onlyBlank なら空いているところだけ埋める)。
// 信用残 DB は、週ごとの分(銘柄ごとに Yahoo!ファイナンス)のあと、毎日の分(2026/10/2〜。ドライブの保存データ)を入れる。
// 時間主導トリガー(1回きり)で進め(1回は RUN_TIME_LIMIT_MS まで。続きは1分後)、進み具合は DB_REBUILD_STATE_KEY に置いて
// DbRebuildDialog が読む。実際に動いた時間の合計(待ちは数えない)が DB_REBUILD_MAX_ACTIVE_MS になったら止め、
// もう一度実行すると続きから進む。過去のシートを当月に合わせる処理が動いているあいだは、終わるまで待つ(どちらも Yahoo に行くため)。

const DB_REBUILD_STATE_KEY = 'DB_REBUILD_STATE';

const DB_REBUILD_HANDLER = 'runDatabaseRebuild'; // トリガーから呼ぶ関数(末尾 _ の関数はトリガーから呼べない)

const DB_REBUILD_MAX_ACTIVE_MS = 60 * 60 * 1000; // 実際に動いた時間の合計の上限(1日のトリガーの枠(90分)を使い切らないように)

const DB_REBUILD_MAX_TRIES = 6; // 1銘柄を取りに行く回数の上限(実行をまたいで数える)

const DB_REBUILD_NO_TABLE_TRIES = 2; // 信用残の表が無い銘柄は、この回数であきらめる(空の列を入れて、過去のシートでも取りに行かない)

const DB_REBUILD_TARGETS_ = [ // 処理する順
  { key: 'closes', label: '日本株の終値(DB)' },
  { key: 'us', label: '米国株(US DB・US 代金)' },
  { key: 'margin', label: '信用残(信用残 DB)' }
];

/** 項目の種類(毎日の信用残 marginDays は margin のうち) */
const dbRebuildKindOf_ = item => item.k === 'marginDays' ? 'margin' : item.k;

function readDbRebuildState_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(DB_REBUILD_STATE_KEY) || 'null'); } catch (e) { return null; }
}

function writeDbRebuildState_(state) {
  PropertiesService.getScriptProperties().setProperty(DB_REBUILD_STATE_KEY, JSON.stringify(state));
}

function deleteDbRebuildTriggers_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === DB_REBUILD_HANDLER).forEach(t => ScriptApp.deleteTrigger(t));
}

function scheduleDbRebuild_(delayMs) {
  deleteDbRebuildTriggers_();
  ScriptApp.newTrigger(DB_REBUILD_HANDLER).timeBased().after(delayMs).create();
}

/** 前回、時間の上限で止まったときの残り {closes: 件数, us: 件数, margin: 件数}。続きが無ければ null */
function dbRebuildResumeInfo_() {
  const s = readDbRebuildState_();
  if (!s || s.running || s.stopped !== 'limit' || !s.queue || s.queue.length === 0) return null;
  const left = {};
  s.queue.forEach(i => { const k = dbRebuildKindOf_(i); left[k] = (left[k] || 0) + 1; });
  return left;
}

/** 作り直す項目の一覧 [{k, code}] */
function dbRebuildItemsFor_(kind, codes) {
  if (kind === 'us') return [{ k: 'us' }];
  if (kind === 'closes') return codes.map(c => ({ k: kind, code: c }));
  // 信用残: 銘柄ごとの週ごとの分(指数(日経平均)は信用残が無い)のあとに、毎日の分(全部の銘柄をまとめて)
  return codes.filter(c => !isIndexCode_(c)).map(c => ({ k: kind, code: c })).concat([{ k: 'marginDays' }]);
}

/**
 * DataFixDialog の「データベースを作り直す」から: 選んだデータベースの作り直しを始め、進み具合のダイアログを開く。
 * p: {closes, us, margin(どれも true/false), fill(true なら空いているところだけ埋める)}。前回が時間の上限で止まっていて、同じものを選んだら、その続きから進む
 */
function startDatabaseRebuildFromDialog_(p) {
  const kinds = DB_REBUILD_TARGETS_.map(t => t.key).filter(k => p && p[k]);
  if (kinds.length === 0) throw new Error('作り直すものを1つ以上オンにしてください');
  const prev = readDbRebuildState_();
  if (prev && prev.running) {
    showDbRebuildDialog_();
    return { message: 'データベースの作り直しは実行中です。進み具合のダイアログを開きました', handoff: true };
  }
  const current = getTargetSheet(new Date());
  const codes = current ? readStockBlocks_(current).map(b => b.code) : [];
  if ((p.closes || p.margin) && codes.length === 0) throw new Error('当月シートの銘柄が見つかりません');
  const resumable = prev && prev.stopped === 'limit' ? (prev.queue || []) : [];
  const queue = [], resumed = [];
  kinds.forEach(kind => {
    const left = resumable.filter(i => dbRebuildKindOf_(i) === kind);
    if (left.length > 0) resumed.push(kind);
    (left.length > 0 ? left : dbRebuildItemsFor_(kind, codes)).forEach(i => queue.push(i));
  });
  const state = {
    running: true, kinds: kinds, queue: queue, total: queue.length, done: 0, current: '', waiting: false,
    activeMs: 0, stopped: '', resumed: resumed, tries: (prev && resumed.length > 0 && prev.tries) || {},
    counts: {}, notes: [], errors: [], marginFirstKey: kinds.indexOf('margin') !== -1 ? marginDbFirstKey_() : '',
    onlyBlank: !!p.fill, marginDayFrom: (prev && resumed.indexOf('margin') !== -1 && prev.marginDayFrom) || '',
    startedAt: Date.now(), finishedAt: null
  };
  writeDbRebuildState_(state);
  scheduleDbRebuild_(1000);
  showDbRebuildDialog_();
  const labels = DB_REBUILD_TARGETS_.filter(t => kinds.indexOf(t.key) !== -1).map(t => t.label);
  return { message: labels.join('・') + (p.fill ? ' の空いているところを埋め始めました' : ' の作り直しを始めました') + (resumed.length > 0 ? '(前回の続きから)' : ''), handoff: true };
}

function showDbRebuildDialog_() {
  SpreadsheetApp.getUi().showModelessDialog(
    HtmlService.createHtmlOutputFromFile('DbRebuildDialog').setWidth(380).setHeight(170), 'データベースの作り直し');
}

/** DbRebuildDialog から呼ぶ: 進み具合 */
function getDatabaseRebuildStatus() {
  const s = readDbRebuildState_();
  if (!s) return { running: false, total: 0, done: 0, current: '', waiting: false, activeMin: 0, stopped: '', summary: [], errors: [] };
  return {
    running: s.running, total: s.total, done: s.done, current: s.current, waiting: !!s.waiting,
    activeMin: Math.floor((s.activeMs || 0) / 60000), maxMin: DB_REBUILD_MAX_ACTIVE_MS / 60000,
    stopped: s.stopped, left: (s.queue || []).length, onlyBlank: !!s.onlyBlank, summary: dbRebuildSummary_(s), errors: s.errors || []
  };
}

/** 結果の文(種類ごとに入れた件数と、米国株の結果) */
function dbRebuildSummary_(s) {
  const lines = [], c = s.counts || {}, verb = s.onlyBlank ? '埋めました' : '入れ直しました';
  if (c.closes) lines.push('日本株の終値(DB): ' + c.closes + '銘柄を' + verb);
  if (c.margin) lines.push('信用残 DB(週ごと): ' + c.margin + '銘柄を' + verb);
  if (c.marginDays) lines.push('信用残 DB(毎日): ' + c.marginDays + '日分を' + verb);
  return lines.concat(s.notes || []);
}

/** 時間主導トリガー(1回きり)から呼ばれる本体 */
function runDatabaseRebuild() {
  const runStart = Date.now();
  scheduleDbRebuild_(PAST_SYNC_WATCHDOG_DELAY_MS); // 保険の予約(6分の上限で強制終了されても続きが動く)
  const lock = LockService.getUserLock(); // この処理どうしの重なりだけを防ぐ(過去のシートの処理はスクリプトのロックを使う)
  if (!lock.tryLock(10 * 1000)) { scheduleDbRebuild_(PAST_SYNC_RETRY_DELAY_MS); return; }
  try {
    const state = readDbRebuildState_();
    if (!state || !state.running) { deleteDbRebuildTriggers_(); return; }
    const past = readPastSyncState_();
    if (past && past.running) { // 過去のシートの処理が終わるまで待つ(待つ時間は数えない)
      state.waiting = true;
      writeDbRebuildState_(state);
      scheduleDbRebuild_(PAST_SYNC_RETRY_DELAY_MS);
      return;
    }
    state.waiting = false;
    const base = state.activeMs || 0;
    const run = newPastSyncRun_();
    while (state.queue.length > 0) {
      const elapsed = Date.now() - runStart;
      if (elapsed > RUN_TIME_LIMIT_MS) break;
      if (base + elapsed >= DB_REBUILD_MAX_ACTIVE_MS) { state.stopped = 'limit'; break; }
      const item = state.queue[0];
      const target = DB_REBUILD_TARGETS_.find(t => t.key === dbRebuildKindOf_(item));
      state.current = target.label + (item.code ? ' ' + item.code : (item.k === 'marginDays' ? ' 毎日の分' + (state.marginDayFrom ? '(' + state.marginDayFrom + '〜)' : '') : ''));
      const deadline = runStart + Math.min(RUN_TIME_LIMIT_MS, DB_REBUILD_MAX_ACTIVE_MS - base);
      const r = rebuildDbItem_(item, state, run, deadline);
      if (r === 'more') { // 毎日の分の途中で時間切れ。続きは次の実行で(項目は先頭のまま)
        state.activeMs = base + (Date.now() - runStart);
        if (base + (Date.now() - runStart) >= DB_REBUILD_MAX_ACTIVE_MS) state.stopped = 'limit';
        writeDbRebuildState_(state);
        break;
      }
      state.queue.shift();
      if (r === 'done') state.done++;
      else state.queue.push(item); // 取り直す(後ろに回す)
      state.activeMs = base + (Date.now() - runStart);
      writeDbRebuildState_(state);
      if (r === 'stop') break; // Yahoo!ファイナンスが続けて断ってきたので、この実行はやめる(1分後に続き)
    }
    state.activeMs = base + (Date.now() - runStart);
    if (state.queue.length > 0 && state.stopped !== 'limit') {
      writeDbRebuildState_(state);
      scheduleDbRebuild_(PAST_SYNC_RETRY_DELAY_MS);
      return;
    }
    state.running = false;
    state.current = '';
    state.finishedAt = Date.now();
    writeDbRebuildState_(state);
    deleteDbRebuildTriggers_();
  } catch (e) {
    const state = readDbRebuildState_();
    if (state) { state.errors.push('エラー: ' + e.message); writeDbRebuildState_(state); }
    scheduleDbRebuild_(PAST_SYNC_RETRY_DELAY_MS);
  } finally {
    lock.releaseLock();
  }
}

/** 取り直しの回数を数え、上限ならエラーに書いて 'done'(あきらめる)、まだなら 'retry' */
function dbRebuildRetryOrGiveUp_(item, state, reason, limit) {
  const key = item.k + ':' + (item.code || '');
  state.tries[key] = (state.tries[key] || 0) + 1;
  if (state.tries[key] < (limit || DB_REBUILD_MAX_TRIES)) return 'retry';
  state.errors.push((item.code ? item.code + ': ' : '') + reason);
  return 'done';
}

/**
 * DB の1銘柄の列: 3年分の行のうち、最初の終値より後に空いている日があるか(onlyBlank のとき、取りに行くかを決める)。
 * 戻り値: { needs, blankKeys({日: true}。列が無ければ null = 全部) }。run.dbIndex に DB の見出し・日付をためる
 */
function dbClosesBlankInfo_(code, run) {
  const dbSheet = getOrCreateDatabaseSheet();
  if (!run.dbIndex) run.dbIndex = readDatabaseIndex_(dbSheet);
  const idx = run.dbIndex, col = databaseColumnMap_(idx.headerRow)[String(code)];
  if (!col || idx.lastRow < 2) return { needs: true, blankKeys: null };
  const vals = dbSheet.getRange(2, col, idx.lastRow - 1, 1).getValues();
  const start = new Date();
  start.setFullYear(start.getFullYear() - DB_BACKFILL_YEARS);
  const startKey = Utilities.formatDate(start, 'Asia/Tokyo', 'yyyy-MM-dd');
  const order = idx.dateKeys.map((k, i) => i).filter(i => idx.dateKeys[i]).sort((a, b) => (idx.dateKeys[a] < idx.dateKeys[b] ? -1 : 1));
  const blankKeys = {};
  let seen = false, needs = false;
  order.forEach(i => {
    const v = vals[i][0], key = idx.dateKeys[i];
    if (typeof v === 'number') { seen = true; return; }
    if (v === '' || v === null) {
      blankKeys[key] = true;
      if (seen && key >= startKey) needs = true;
    }
  });
  return { needs: needs, blankKeys: blankKeys, keys: idx.dateKeys };
}

/** 1件を作り直す。'done'(済んだ・あきらめた)/ 'retry'(あとで取り直す)/ 'stop'(取り直す。この実行はやめる)/ 'more'(毎日の分の途中。次の実行で続き) */
function rebuildDbItem_(item, state, run, deadlineMs) {
  const count = () => { state.counts[item.k] = (state.counts[item.k] || 0) + 1; };
  try {
    if (item.k === 'closes') {
      let info = null;
      if (state.onlyBlank) {
        info = dbClosesBlankInfo_(item.code, run);
        if (!info.needs && info.blankKeys) return 'done'; // 空いている日が無い(取りに行かない)
      }
      const today = new Date(), start = new Date(today);
      start.setFullYear(start.getFullYear() - DB_BACKFILL_YEARS);
      const fetched = fetchHistoricalCloses(item.code, start, today); // 取るのはロックの外で
      if (!fetched) return dbRebuildRetryOrGiveUp_(item, state, '日本株の終値を取得できませんでした');
      if (info && info.blankKeys) { // 空いている日と、DB に行の無い日だけ書く
        const have = {};
        info.keys.forEach(k => { if (k) have[k] = true; });
        const map = {};
        Object.keys(fetched.dateMap).forEach(k => { if (!have[k] || info.blankKeys[k]) map[k] = fetched.dateMap[k]; });
        fetched.dateMap = map;
      }
      const ok = Object.keys(fetched.dateMap).length > 0
        && withStockColumnLock_('DB を作り直す', () => backfillDatabaseForCode(item.code, fetched)); // 3年分を上書き(それより古い行はそのまま)
      run.dbIndex = null; // 行が増えたかもしれないので読み直す
      if (ok) count();
      return 'done';
    }
    if (item.k === 'us') {
      state.notes.push(buildUsDatabase(!!state.onlyBlank));
      return 'done';
    }
    if (item.k === 'marginDays') { // 毎日の信用残(ドライブの保存データから)
      const current = getTargetSheet(new Date());
      const codes = current ? readStockBlocks_(current).map(b => b.code) : [];
      const r = fillMarginDbDaily_(codes, { onlyBlank: !!state.onlyBlank, fromKey: state.marginDayFrom || '', deadlineMs: deadlineMs });
      state.counts.marginDays = (state.counts.marginDays || 0) + r.days;
      if (r.status === 'timeup') { state.marginDayFrom = r.nextKey; return 'more'; }
      state.marginDayFrom = '';
      return 'done';
    }
    // 週ごとの信用残
    if (state.onlyBlank) {
      if (run.marginDb === undefined) run.marginDb = readMarginDb_() || false;
      if (!marginDbWeeklyNeedsFill_(run.marginDb, item.code)) return 'done'; // 空いている週が無い(取りに行かない)
    }
    const data = fetchWeeklyMarginHistory_(item.code, state.marginFirstKey);
    const partial = weeklyMarginPartial_;
    Utilities.sleep(WEEKLY_MARGIN_FETCH_INTERVAL_MS);
    if (data && !partial) {
      run.weeklyStreak = 0;
      writeMarginDb_({ [item.code]: data }, !!state.onlyBlank);
      run.marginDb = undefined;
      count();
      return 'done';
    }
    const err = data ? { kind: 'transient', detail: '2ページ目から先が取れない' } : (weeklyMarginLastError_ || { kind: 'transient', detail: '不明' });
    console.log('信用残 DB ' + item.code + ': 取れませんでした(' + err.detail + ')');
    if (err.kind === 'noTable') {
      const r = dbRebuildRetryOrGiveUp_(item, state, '信用残の表がありません(信用取引の無い銘柄など)', DB_REBUILD_NO_TABLE_TRIES);
      if (r === 'done') writeMarginDb_({ [item.code]: {} }, true); // 印を付けた列を入れておき、過去のシートでも取りに行かない(入っている値はそのまま)
      return r;
    }
    const r = dbRebuildRetryOrGiveUp_(item, state, '週の信用残を取得できませんでした(' + err.detail + ')');
    run.weeklyStreak++;
    return (r === 'retry' && run.weeklyStreak >= WEEKLY_MARGIN_MAX_FAIL_STREAK) ? 'stop' : r;
  } catch (e) {
    return dbRebuildRetryOrGiveUp_(item, state, e.message);
  }
}
