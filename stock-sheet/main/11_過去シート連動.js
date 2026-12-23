// ==== 過去の月次シートを当月に合わせる(バックグラウンド処理) ====
// 当月シートの銘柄(と並び順)に、ほかの月次シート(過去の月・作成済みの次月)を合わせる。
//  ・当月に無い銘柄の列は削除する(その月のデータも消える)。同じ銘柄の列が2つ以上あれば1つにする
//  ・当月にあって無い銘柄は列を足し、終値・前日比・売買代金(Yahoo)と信用残(ドライブの日次データ)を埋める
//  ・終値・前日比が抜けている銘柄(以前の実行で取れなかったなど)も、空いているセルだけ埋め直す
//  ・昔のレイアウトのシートは、週ごとの信用残の空いているセルも埋める(Yahoo!ファイナンスの信用残時系列から)
//  ・当月と同じ順番に並べる
// 銘柄の追加・削除・並び替えのあと(当月・テンプレートの処理が終わったら)と、「データ修正」メニューから始める。
// 処理は時間主導トリガー(1回きり)で進め、時間切れ(RUN_TIME_LIMIT_MS)になったら続きを予約し直す。
// 進み具合はスクリプトプロパティ(PAST_SYNC_STATE_KEY)に置き、小さなダイアログ(PastSyncDialog)が読んで表示する。
// 処理中に別の追加・削除・並び替えがあれば、最初からやり直す(generation が変わったら、古い実行は途中でやめる)。

const PAST_SYNC_STATE_KEY = 'PAST_SHEET_SYNC_STATE';

const PAST_SYNC_HANDLER = 'runPastSheetSync'; // 時間主導トリガーから呼ぶ関数の名前(末尾 _ の関数はトリガーから呼べない)

const PAST_SYNC_FIRST_DELAY_MS = 1000;     // 始めるときの予約(実際には1分ほど後に動く)

const PAST_SYNC_RETRY_DELAY_MS = 60 * 1000; // 時間切れ・ほかの実行中のときの、次の予約までの時間

// 実行の始めに入れておく「保険」の予約。GAS の6分の上限で実行が強制終了されても、続きがこの時間後に動く
// (正常に終われば、終わりに予約し直すか消す)
const PAST_SYNC_WATCHDOG_DELAY_MS = 8 * 60 * 1000;

const PAST_SYNC_STEP_MARGIN_MS = 60 * 1000; // 時間のかかる手順の前に残しておく時間(これより残りが少なければ、次の実行に回す)

function readPastSyncState_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(PAST_SYNC_STATE_KEY) || 'null'); } catch (e) { return null; }
}

function writePastSyncState_(state) {
  PropertiesService.getScriptProperties().setProperty(PAST_SYNC_STATE_KEY, JSON.stringify(state));
}

/**
 * syncSheetToCurrentLayout_ の進み具合を保存する。データ更新で作った1枚だけの処理(state.singleSheet)は専用の場所に保存し、
 * バックグラウンドの処理は savePastSyncStateIfCurrent_(やり直しになっていたら false)
 */
function saveSyncStateFor_(state) {
  if (state.singleSheet) { writeSingleSheetFillState_(state); return true; }
  return savePastSyncStateIfCurrent_(state);
}

/** 実行中の処理が進み具合を保存する。別の操作で最初からやり直しになっていたら(generation が違えば)保存せず false */
function savePastSyncStateIfCurrent_(state) {
  const saved = readPastSyncState_();
  if (!saved || saved.generation !== state.generation) return false;
  writePastSyncState_(state);
  return true;
}

/**
 * 今のレイアウト(市場ブロックが3列×3でC・F・I列から、銘柄はL列から、信用残は毎日)なら true。
 * 2026/9 以前の月次シートは昔のレイアウト(市場ブロックが2列×3でC・E・G列から、銘柄はI列から、信用残は週ごと)で、
 * 列の位置を前提にする処理(過去のシートを合わせる・スパークラインの再設定・条件付き書式の作り直し)はしない。
 */
function isCurrentLayoutSheet_(sheet) {
  return sheetLayoutOf_(sheet) === 'current';
}

/** 昔のレイアウト(市場ブロックの銘柄コードが C・E・G 列)なら true */
function isOldLayoutSheet_(sheet) {
  return sheetLayoutOf_(sheet) === 'old';
}

/** シートのレイアウト: 'current' / 'old' / ''(どちらでもない)。1回の実行の中では、シートごとに1回だけ調べる */
const sheetLayoutCache_ = {};
function sheetLayoutOf_(sheet) {
  const key = sheet.getSheetId ? sheet.getSheetId() : sheet.getName();
  if (sheetLayoutCache_[key] !== undefined) return sheetLayoutCache_[key];
  const row = sheet.getRange(2, 1, 1, STOCK_START_COL).getValues()[0];
  const has = items => items.every(item => String(row[item.col - 1]) === String(item.code));
  const layout = has(MARKET_VALUE_ITEMS) ? 'current' : (has(OLD_LAYOUT_MARKET_ITEMS) ? 'old' : '');
  sheetLayoutCache_[key] = layout;
  return layout;
}

/** 銘柄の始まりの列(今のレイアウトはL列、昔のレイアウトはI列) */
function stockStartColOf_(sheet) {
  return isOldLayoutSheet_(sheet) ? OLD_LAYOUT_STOCK_START_COL : STOCK_START_COL;
}

/** 当月シート以外の月次シート(今のレイアウトと昔のレイアウト。新しい月から順) */
function listOtherMonthSheets_(ss, currentSheet) {
  return ss.getSheets()
    .map(s => ({ sheet: s, ym: parseYearMonthFromSheetName(s.getName()) }))
    .filter(x => x.ym && (!currentSheet || x.sheet.getName() !== currentSheet.getName()) && sheetLayoutOf_(x.sheet) !== '')
    .sort((a, b) => (b.ym.year * 12 + b.ym.month) - (a.ym.year * 12 + a.ym.month))
    .map(x => x.sheet);
}

/** シートの銘柄 [{code, name, industry, col}](並び順) */
function readStockBlocks_(sheet) {
  const lastCol = sheet.getLastColumn();
  const startCol = stockStartColOf_(sheet); // 昔のレイアウトはI列から
  if (lastCol < startCol) return [];
  const head = sheet.getRange(2, 1, 2, lastCol).getValues(); // 2行目=コード・業種、3行目=銘柄名
  const blocks = [];
  for (let col = startCol; col <= lastCol; col += STOCK_COL_WIDTH) {
    const code = head[0][col - 1];
    if (code) blocks.push({ code: String(code), name: String(head[1][col - 1] || ''), industry: String(head[0][col] || ''), col: col });
  }
  return blocks;
}

function deletePastSyncTriggers_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === PAST_SYNC_HANDLER)
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function schedulePastSheetSync_(delayMs) {
  deletePastSyncTriggers_();
  ScriptApp.newTrigger(PAST_SYNC_HANDLER).timeBased().after(delayMs).create();
}

/**
 * 過去の月次シートを当月に合わせる処理を(最初から)始める。処理中なら、最初からやり直す。
 * currentMessage: 当月の処理の結果(ダイアログの1行目に出す)。対象のシートが無ければ null を返す。
 */
function startPastSheetSync_(currentMessage) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const names = listOtherMonthSheets_(ss, getTargetSheet(new Date())).map(s => s.getName());
  if (names.length === 0) return null;
  // 処理中にやり直すとき(銘柄を続けて追加したときなど)は、前の処理で「列を足したが中身をまだ埋めていない」銘柄と、
  // 「条件付き書式・スパークラインを直す予定」のシートを引き継ぐ(引き継がないと、足した列の信用残が埋まらないまま残る)
  const prev = readPastSyncState_();
  const carry = prev && prev.running;
  const state = {
    generation: Date.now(),
    queue: names,
    total: names.length,
    done: 0,
    current: '',
    pendingFill: carry ? (prev.pendingFill || []) : [], // 列を足したが中身をまだ埋め終わっていない銘柄 [{sheet, code}]
    needFinish: carry ? (prev.needFinish || {}) : {},   // 列を足した・消したので、条件付き書式とスパークラインを直す予定のシート {シート名: true}
    marginDbDaily: carry ? (prev.marginDbDaily || []) : [], // 信用残 DB の毎日の分を埋める銘柄(足した銘柄。最後にまとめて)
    marginDbDailyFrom: carry ? (prev.marginDbDailyFrom || '') : '',
    running: true,
    currentMessage: currentMessage || '',
    errors: [],
    finishedAt: null
  };
  writePastSyncState_(state);
  schedulePastSheetSync_(PAST_SYNC_FIRST_DELAY_MS);
  return state;
}

/** 当月の処理のあとに呼ぶ: 過去分の処理を始め、進み具合を出す小さなダイアログを開く(開いていたダイアログは閉じる) */
function startPastSheetSyncWithDialog_(currentMessage) {
  const state = startPastSheetSync_(currentMessage);
  if (state) showPastSyncDialog_();
  return state;
}

function showPastSyncDialog_() {
  SpreadsheetApp.getUi().showModelessDialog(
    HtmlService.createHtmlOutputFromFile('PastSyncDialog').setWidth(340).setHeight(110), '過去のシート');
}

/** PastSyncDialog から呼ぶ: 進み具合 */
function getPastSheetSyncStatus() {
  const s = readPastSyncState_();
  if (!s) return { running: false, total: 0, done: 0, current: '', currentMessage: '', errors: [] };
  return { running: s.running, total: s.total, done: s.done, current: s.current, currentMessage: s.currentMessage, errors: s.errors || [] };
}

/** 時間主導トリガー(1回きり)から呼ばれる本体。時間切れになったら続きを予約し直す */
function runPastSheetSync() {
  const startMs = Date.now();
  schedulePastSheetSync_(PAST_SYNC_WATCHDOG_DELAY_MS); // 今の予約を消して保険の予約を入れる
  const lock = LockService.getScriptLock(); // この処理どうしの重なりだけを防ぐ(銘柄の列のロックは使わない。当月の操作を待たせないため)
  if (!lock.tryLock(10 * 1000)) { schedulePastSheetSync_(PAST_SYNC_RETRY_DELAY_MS); return; }
  try {
    let state = readPastSyncState_();
    if (!state || !state.running) { deletePastSyncTriggers_(); return; }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const currentSheet = getTargetSheet(new Date());
    if (!currentSheet) { state.running = false; state.errors.push('当月シートが見つかりません'); savePastSyncStateIfCurrent_(state); return; }
    const order = readStockBlocks_(currentSheet);
    const historyCache = {};
    const run = newPastSyncRun_();

    while (state.queue.length > 0 || requeueWeeklyRetry_(state, run)) {
      if (Date.now() - startMs > RUN_TIME_LIMIT_MS) break;
      const name = state.queue[0];
      state.current = name;
      if (!savePastSyncStateIfCurrent_(state)) return; // 別の追加・削除・並び替えで、最初からやり直しになった(新しい実行が予約済み)
      const sheet = ss.getSheetByName(name);
      let finished = true;
      if (sheet) {
        try {
          finished = syncSheetToCurrentLayout_(sheet, order, state, startMs, historyCache, run);
        } catch (e) {
          state.errors.push(name + ': ' + e.message);
          if (!savePastSyncStateIfCurrent_(state)) return;
        }
      }
      if (!finished) break; // 時間切れ(または、やり直しになった)。このシートは次の実行で続きから
      state.queue.shift();
      state.done++;
      if (!savePastSyncStateIfCurrent_(state)) return;
    }

    // 全部のシートが済んだら、足した銘柄の信用残 DB の毎日の分を、ドライブの保存データから埋める
    const weeklyLeft = !state.weeklyMarginOff && Object.keys(state.weeklyRetry || {}).length > 0;
    if (state.queue.length === 0 && !weeklyLeft && (state.marginDbDaily || []).length > 0 && Date.now() - startMs < RUN_TIME_LIMIT_MS) {
      state.current = '信用残 DB(毎日の分)';
      if (!savePastSyncStateIfCurrent_(state)) return;
      try {
        const r = fillMarginDbDaily_(state.marginDbDaily, { onlyBlank: true, fromKey: state.marginDbDailyFrom || '', deadlineMs: startMs + RUN_TIME_LIMIT_MS });
        if (r.status === 'timeup') state.marginDbDailyFrom = r.nextKey;
        else { state.marginDbDaily = []; state.marginDbDailyFrom = ''; }
      } catch (e) {
        state.errors.push('信用残 DB(毎日の分): ' + e.message);
        state.marginDbDaily = [];
      }
    }

    countWeeklyZeroRun_(state, run);
    if (state.queue.length > 0 || requeueWeeklyRetry_(state, null) || (state.marginDbDaily || []).length > 0) {
      if (!savePastSyncStateIfCurrent_(state)) return;
      schedulePastSheetSync_(PAST_SYNC_RETRY_DELAY_MS); // 週の信用残を後回しにしたシートも、1分後の実行で取り直す(新しい実行のほうが取れやすい)
    } else {
      state.running = false;
      state.current = '';
      state.finishedAt = Date.now();
      if (savePastSyncStateIfCurrent_(state)) deletePastSyncTriggers_(); // 保険の予約も消す
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * 1枚のシートを当月の銘柄・並び順に合わせる。時間切れで途中までなら false(次の実行で続きから。何度実行しても同じ結果になる)。
 * order: 当月シートの銘柄 [{code, name, industry}](並び順)
 * run: この実行の中だけの情報(週の信用残の取得の続けての失敗など。newPastSyncRun_)
 */
function syncSheetToCurrentLayout_(sheet, order, state, startMs, historyCache, run) {
  const layout = sheetLayoutOf_(sheet);
  if (!layout) return true; // どちらのレイアウトでもないシートは触らない
  const sheetName = sheet.getName();
  const wanted = order.map(o => o.code);
  const timeUp = () => Date.now() - startMs > RUN_TIME_LIMIT_MS;

  const elapsed = () => Date.now() - startMs;
  // 時間のかかる手順の前は、1分の余裕を見て止める(GAS の6分の上限で強制終了されると、保険の予約まで8分待つことになるため)
  const nearTimeUp = () => elapsed() > RUN_TIME_LIMIT_MS - PAST_SYNC_STEP_MARGIN_MS;
  state.needFinish = state.needFinish || {};
  const markChanged = () => {
    if (state.needFinish[sheetName]) return true;
    state.needFinish[sheetName] = true;
    return saveSyncStateFor_(state);
  };
  const t0 = elapsed();

  // 1. 当月に無い銘柄の列と、同じ銘柄が2つ以上ある列(終値が多く入っている方を残す)を削除する
  const extra = readStockBlocks_(sheet).filter(b => wanted.indexOf(b.code) === -1);
  if (extra.length > 0 && !markChanged()) return false;
  extra.forEach(b => deleteStockColumnFromSheet(sheet, b.code));
  if (deleteDuplicateStockBlocks_(sheet) > 0 && !markChanged()) return false;

  // 2. 足りない銘柄の列を右端に足す(中身は 3. で埋める)
  const have = readStockBlocks_(sheet).map(b => b.code);
  // 先に「埋める予定」を保存してから列を足す(足した直後に強制終了されても、次の実行で埋められるように)。
  // 条件付き書式は1銘柄ごとには作り直さず、5. で1回だけまとめる(ルールが多いシートでは1回に何十秒もかかるため)
  for (const o of order.filter(o => have.indexOf(o.code) === -1)) {
    if (timeUp()) return false;
    if (!state.pendingFill.some(p => p.sheet === sheetName && p.code === o.code)) state.pendingFill.push({ sheet: sheetName, code: o.code });
    // 足した銘柄は、信用残 DB の毎日の分も最後に埋める(バックグラウンドの処理だけ。データ更新の1枚だけの処理では埋めない)
    if (!state.singleSheet && !isIndexCode_(o.code)) {
      state.marginDbDaily = state.marginDbDaily || [];
      if (state.marginDbDaily.indexOf(o.code) === -1) state.marginDbDaily.push(o.code);
    }
    state.needFinish[sheetName] = true;
    if (!saveSyncStateFor_(state)) return false; // やり直しになった
    const col = addStockColumnToSheet(sheet, o.code, o.name, o.industry, { skipConditionalFormats: true });
    if (col) {
      fillHolidayMarksForNewStock(sheet, col);
      // 昔のレイアウトの信用残(38行目〜)は週ごとなので、毎日の休場日の位置で塗ったグレーを消す
      if (layout === 'old') sheet.getRange(MARGIN_FIRST_ROW, col, 31, STOCK_COL_WIDTH).setBackground(null);
    }
  }

  const t1 = elapsed();

  // 3. 足した銘柄と、終値が抜けている銘柄の終値・前日比・売買代金と信用残を埋める
  // (以前の実行で終値を取れなかった銘柄も、ここで埋め直す。埋められるのは空いているセルだけ)
  const targets = state.pendingFill.filter(p => p.sheet === sheetName).map(p => p.code);
  findStocksMissingCloses_(sheet).forEach(code => { if (targets.indexOf(code) === -1) targets.push(code); });
  for (const code of targets) {
    if (timeUp()) return false;
    const block = readStockBlocks_(sheet).find(b => b.code === code);
    if (block) {
      const history = getHistoryForPastSync_(code, historyCache, state);
      if (history === null) return false; // 取得に失敗した。少し待ってから、次の実行で取り直す
      if (history) fillMissingClosesForCode(code, history, block.col, sheet);
      // 昔のレイアウトの信用残は週ごとなので埋めない(ドライブの日次データも、その頃の分は無い)
      if (layout === 'current') {
        const marginMessage = fillMissingMarginForCode(code, block.col, sheet, startMs);
        if (String(marginMessage).indexOf('途中まで') !== -1) return false;
      }
    }
    state.pendingFill = state.pendingFill.filter(x => !(x.sheet === sheetName && x.code === code));
    if (!saveSyncStateFor_(state)) return false; // やり直しになった
  }

  const t2 = elapsed();

  // 3b. 昔のレイアウトの、週ごとの信用残(38行目〜)の抜けを埋める
  // 取れない銘柄があれば後回しにして(state.weeklyRetry)、並び替えなどの続きとほかのシートを進め、最後に取り直す
  let weeklyDeferred = false;
  if (layout === 'old') {
    if (nearTimeUp()) return false;
    try {
      const r = fillOldLayoutWeeklyMargin_(sheet, state, startMs, run);
      if (r === 'timeup') return false; // 時間切れ(次の実行で続きから)
      weeklyDeferred = r === 'deferred';
      state.weeklyRetry = state.weeklyRetry || {};
      if (weeklyDeferred) state.weeklyRetry[sheetName] = true;
      else delete state.weeklyRetry[sheetName];
    } catch (e) {
      state.errors.push(sheetName + ': 週の信用残を埋められませんでした(' + e.message + ')');
    }
  }

  const t3 = elapsed();

  // 4. 当月と同じ順番に並べる(並び替えと同じ方法: 列の位置はそのままで中身を入れ替える)
  if (nearTimeUp()) return false;
  const result = getReorderPayloadForSheet(sheet, wanted);
  let reordered = false;
  if (result && result.payloads) {
    Sheets.Spreadsheets.Values.batchUpdate({ valueInputOption: 'USER_ENTERED', data: result.payloads }, SpreadsheetApp.getActiveSpreadsheet().getId());
    reordered = true;
  }
  const t4 = elapsed();
  let t5 = t4;

  // 5. 列を足した・消した・並べ替えたシートだけ、スパークラインと前日比・信用倍率の条件付き書式を直す
  // (何も変わっていないシートで毎回作り直すと、1枚に数十秒かかることがあるため)
  if (reordered || state.needFinish[sheetName]) {
    if (nearTimeUp()) {
      state.needFinish[sheetName] = true; // 並べ替えだけ済んだ。次の実行でスパークラインと書式を直す
      saveSyncStateFor_(state);
      return false;
    }
    if (layout === 'old') setOldLayoutSparklines_(sheet); // 足した列のスパークラインも、昔のレイアウトの形にそろえる
    else reapplySparklineFormulas(sheet);
    t5 = elapsed();
    if (layout === 'old') rebuildOldLayoutColorRules_(sheet);
    else rebuildStockColorRules_(sheet, true); // まとまっていれば何もしない
    delete state.needFinish[sheetName];
  }
  console.log('過去のシート連動 ' + sheetName + ': 列の追加・削除 ' + (t1 - t0) + 'ms / 終値・信用残 ' + (t2 - t1) + 'ms / 週の信用残 ' + (t3 - t2) +
    'ms / 並べ替え ' + (t4 - t3) + 'ms / スパークライン ' + (t5 - t4) + 'ms / 書式 ' + (elapsed() - t5) + 'ms' + (weeklyDeferred ? '(週の信用残は後回し)' : ''));
  return true;
}

const PAST_SYNC_FETCH_MAX_FAILURES = 3; // 1銘柄の終値の取得に、続けてこの回数失敗したらあきらめる

/**
 * 同じ銘柄の列が2つ以上あれば、終値が多く入っている方(同じなら左側)を残して、ほかを削除する。削除した数を返す。
 * (並び替えは銘柄コードで列の中身を入れ替えるため、同じ銘柄が2つあると、片方の中身で上書きされてしまう)
 */
function deleteDuplicateStockBlocks_(sheet) {
  const byCode = {};
  readStockBlocks_(sheet).forEach(b => (byCode[b.code] = byCode[b.code] || []).push(b));
  const dropCols = [];
  Object.keys(byCode).forEach(code => {
    const list = byCode[code];
    if (list.length < 2) return;
    const counts = list.map(b => sheet.getRange(6, b.col, 31, 1).getValues().filter(r => typeof r[0] === 'number').length);
    let keep = 0;
    counts.forEach((n, i) => { if (n > counts[keep]) keep = i; });
    list.forEach((b, i) => { if (i !== keep) dropCols.push(b.col); });
  });
  dropCols.sort((a, b) => b - a).forEach(col => sheet.deleteColumns(col, STOCK_COL_WIDTH)); // 右から消して、左の列の位置をずらさない
  if (dropCols.length > 0) normalizeBufferColumns(sheet);
  return dropCols.length;
}

/** DB の銘柄ごとの、終値が入っている最初の日 {コード: 'yyyy-MM-dd'}。1回の実行の中では1回だけ読む */
let pastSyncFirstCloseKeys_ = null;
function firstCloseKeysFromDatabase_() {
  if (pastSyncFirstCloseKeys_) return pastSyncFirstCloseKeys_;
  const out = {};
  const dbSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DB_SHEET_NAME);
  if (dbSheet && dbSheet.getLastRow() >= 2 && dbSheet.getLastColumn() >= 2) {
    const data = dbSheet.getRange(1, 1, dbSheet.getLastRow(), dbSheet.getLastColumn()).getValues();
    const rowKeys = data.map((r, i) => (i > 0 && r[0] instanceof Date) ? Utilities.formatDate(r[0], 'Asia/Tokyo', 'yyyy-MM-dd') : null);
    const map = databaseColumnMap_(data[0]);
    Object.keys(map).forEach(code => {
      const c = map[code] - 1;
      let first = '';
      for (let r = 1; r < data.length; r++) {
        if (rowKeys[r] && typeof data[r][c] === 'number' && (!first || rowKeys[r] < first)) first = rowKeys[r];
      }
      if (first) out[code] = first;
    });
  }
  return (pastSyncFirstCloseKeys_ = out);
}

/**
 * 終値が抜けている銘柄のコードを返す。今日より前の営業日で、終値(か前日比)のセルが空のものがある銘柄。
 * どの銘柄にも終値が入っていない日(シート全体で取れなかった日)は見ない(全銘柄を取りに行かないように)。
 * 上場前の日(DB に終値が入っている最初の日より前)と上場した日(前日比が無い)は抜けとして数えない(C4。取りに行っても埋まらないため)。
 */
function findStocksMissingCloses_(sheet) {
  const ym = parseYearMonthFromSheetName(sheet.getName());
  if (!ym) return [];
  const blocks = readStockBlocks_(sheet);
  if (blocks.length === 0) return [];
  const days = getDaysInMonth(ym.year, ym.month);
  const todayStart = new Date();
  todayStart.setHours(0, 0, 0, 0);
  const values = sheet.getRange(6, 1, days, sheet.getLastColumn()).getValues();
  const rows = [];
  for (let d = 1; d <= days; d++) {
    const date = new Date(ym.year, ym.month - 1, d);
    if (date >= todayStart) break;
    if (isJpMarketHoliday_(date)) continue;
    if (blocks.some(b => typeof values[d - 1][b.col - 1] === 'number')) rows.push(d - 1);
  }
  // 終値が空いている日か、終値はあるのに前日比が空いている日(以前の埋め方で、月の最初の営業日の前日比が抜けていた)がある銘柄
  const firstKeys = firstCloseKeysFromDatabase_();
  const keyOf = r => ym.year + '-' + ('0' + ym.month).slice(-2) + '-' + ('0' + (r + 1)).slice(-2);
  return blocks.filter(b => {
    const first = firstKeys[b.code]; // DB に無い銘柄は今までどおり全部の日を見る
    return rows.some(r => {
      if (first && keyOf(r) < first) return false;                // 上場前
      if (values[r][b.col - 1] === '') return true;               // 終値が空
      return typeof values[r][b.col - 1] === 'number' && values[r][b.col] === '' && !(first && keyOf(r) === first); // 前日比が空(上場した日は除く)
    });
  }).map(b => b.code);
}

/**
 * 過去のシートを埋めるための日次チャート(3年分)。1回の実行の中では1銘柄1回だけ取りに行く。
 * 戻り値: 取れたらチャート / 取れず、あとで取り直すなら null / 何度も取れずにあきらめたら false
 */
function getHistoryForPastSync_(code, historyCache, state) {
  if (historyCache[code] !== undefined) return historyCache[code];
  state.fetchFailures = state.fetchFailures || {};
  if ((state.fetchFailures[code] || 0) >= PAST_SYNC_FETCH_MAX_FAILURES) return (historyCache[code] = false);
  const today = new Date(), start = new Date(today);
  start.setFullYear(start.getFullYear() - DB_BACKFILL_YEARS);
  const history = fetchHistoricalCloses(code, start, today);
  if (history) {
    delete state.fetchFailures[code];
    return (historyCache[code] = history);
  }
  state.fetchFailures[code] = (state.fetchFailures[code] || 0) + 1;
  if (state.fetchFailures[code] < PAST_SYNC_FETCH_MAX_FAILURES) return null;
  state.errors.push(code + ': 終値を取得できませんでした(埋められなかった日があります)');
  return (historyCache[code] = false);
}

// ==== 昔のレイアウトの信用残(週ごと)を埋める ====
// 2026/9 以前は JPX の信用残が週1回(金曜時点、第2営業日に公表)だったため、昔のレイアウトのシートは
// 38行目=見出し、39行目〜=1週1行(A列=その週の日付)。その月に公表された週を並べる(例: 9月26年は 8/28〜9/25 の5週)。
// JPX にはもう当時のファイルが無いので、Yahoo!ファイナンスの「信用残時系列」(1ページ20週)から取る。
// 単位は今のレイアウトと同じ千株(整数)、信用倍率は買残÷売残(小数第2位まで、売残が0なら「---」)。空いているセルだけ埋める。

const WEEKLY_MARGIN_URL_PREFIX = 'https://finance.yahoo.co.jp/quote/';

const WEEKLY_MARGIN_MAX_PAGES = 10; // 1ページ20週。信用残 DB の3年分(約160週)が8ページほど

const WEEKLY_MARGIN_CACHE_PREFIX = 'WEEKLY_MARGIN_'; // 取得結果を6時間キャッシュする(ほかのシートでも使い回すため)

// Yahoo!ファイナンスは、時間によって 500 を返すことが多い(2026/12 のテスト: 間隔を1〜4秒に変えても変わらず、
// ほぼ全部断られる時間・半々の時間・ほぼ全部取れる時間が数分ごとに入れかわる)。そこで、
//  ・1ページごとに、2秒あけて2回まで取り直す(半々の時間なら、これでほとんど取れる)
//  ・3銘柄続けて取れなければ、その実行では週の信用残をやめて(後回し)、ほかの手順・ほかのシートを進める
//  ・後回しにしたシートは、最後に1分後の実行で取り直す。5回の実行で続けて1つも取れなければあきらめる
const WEEKLY_MARGIN_FETCH_ATTEMPTS = 3; // 1ページを取りに行く回数(最初の1回+取り直し2回)

const WEEKLY_MARGIN_RETRY_WAIT_MS = 2000; // 取り直す前に待つ時間

const WEEKLY_MARGIN_MAX_FAIL_STREAK = 3; // 続けてこの数の銘柄が取れなければ、その実行では週の信用残をやめる

const WEEKLY_MARGIN_MAX_ZERO_RUNS = 5; // 続けてこの回数の実行で1つも取れなければ、週の信用残をあきらめる

const WEEKLY_MARGIN_MAX_STOCK_RETRIES = 6; // 1銘柄が(ほかは取れるのに)この回数続けて取れなければ、その銘柄はあきらめる(ずっと取り直し続けないように)

const WEEKLY_MARGIN_FETCH_INTERVAL_MS = 1000; // 1銘柄取るごとに待つ時間

const OLD_LAYOUT_MARGIN_MAX_WEEKS = 6; // 1か月に入る週の数の上限(39〜44行目)

/** その週の最後の営業日(金曜。休場なら前の営業日) */
function weeklyMarginWeekEnd_(friday) {
  const d = new Date(friday);
  for (let i = 0; i < 5 && isJpMarketHoliday_(d); i++) d.setDate(d.getDate() - 1);
  return d;
}

/** その日より後の、n番目の営業日 */
function nthBusinessDayAfter_(date, n) {
  const d = new Date(date);
  let count = 0;
  while (count < n) {
    d.setDate(d.getDate() + 1);
    if (!isJpMarketHoliday_(d)) count++;
  }
  return d;
}

/** その月(year, month)に公表された週の日付(週の最後の営業日)。古い順 */
function oldLayoutMarginWeeksOf_(year, month) {
  const weeks = [];
  const d = new Date(year, month - 1, 1);
  d.setDate(d.getDate() - 14);
  while (d.getDay() !== 5) d.setDate(d.getDate() + 1); // 金曜まで進める
  for (; d <= new Date(year, month, 0); d.setDate(d.getDate() + 7)) {
    const weekEnd = weeklyMarginWeekEnd_(d);
    const published = nthBusinessDayAfter_(weekEnd, 2);
    if (published.getFullYear() === year && published.getMonth() === month - 1) weeks.push(weekEnd);
  }
  return weeks;
}

/**
 * 昔のレイアウトのシートの週の行を返す [{row, key: 'yyyy-MM-dd'}]。A列に日付が無ければ、公表日から決めて書き込む。
 * あわせて見出し(38行目)を銘柄の列にそろえる(2026/7 以前のシートは見出しがC列から始まっていて、銘柄と2つずれていた)。
 */
function ensureOldLayoutMarginWeeks_(sheet, blocks) {
  const ym = parseYearMonthFromSheetName(sheet.getName());
  if (!ym) return [];
  const range = sheet.getRange(MARGIN_FIRST_ROW, 1, OLD_LAYOUT_MARGIN_MAX_WEEKS, 1);
  let dates = range.getValues().map(r => r[0]).filter(v => v instanceof Date);
  if (dates.length === 0) {
    dates = oldLayoutMarginWeeksOf_(ym.year, ym.month);
    if (dates.length === 0) return [];
    sheet.getRange(MARGIN_FIRST_ROW, 1, dates.length, 1).setValues(dates.map(d => [d])).setNumberFormat('m"月"d"日"');
  }

  if (blocks.length > 0) {
    const lastCol = blocks[blocks.length - 1].col + STOCK_COL_WIDTH - 1;
    const head = sheet.getRange(MARGIN_HEADER_ROW, 3, 1, lastCol - 2).getValues()[0]; // C列から
    const want = head.map((v, i) => (i + 3 < OLD_LAYOUT_STOCK_START_COL) ? '' : ['売残', '買残', '信倍率'][(i + 3 - OLD_LAYOUT_STOCK_START_COL) % STOCK_COL_WIDTH]);
    if (head.some((v, i) => v !== want[i])) sheet.getRange(MARGIN_HEADER_ROW, 3, 1, want.length).setValues([want]);
  }
  return dates.map((d, i) => ({ row: MARGIN_FIRST_ROW + i, key: Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd') }));
}

/** 最後に fetchWeeklyMarginHistory_ が取れなかったわけ {kind: 'transient'(500 など。時間をおけば取れる)/ 'noTable'(ページに表が無い), detail} */
let weeklyMarginLastError_ = null;

/** 最後の fetchWeeklyMarginHistory_ が、2ページ目から先を取れずに途中までを返したら true(信用残 DB には入れない) */
let weeklyMarginPartial_ = false;

/**
 * Yahoo!ファイナンスの信用残時系列を取る。{'yyyy-MM-dd': [売残, 買残](株)}。oldestKey の週まで(ページをめくって)取る。
 * 取れなければ null(わけは weeklyMarginLastError_)。信用取引の無い銘柄・上場前は {} になる。
 */
function fetchWeeklyMarginHistory_(code, oldestKey) {
  weeklyMarginLastError_ = null;
  weeklyMarginPartial_ = false;
  if (isIndexCode_(code)) return {}; // 指数(日経平均)は信用残が無い
  const result = {};
  for (let page = 1; page <= WEEKLY_MARGIN_MAX_PAGES; page++) {
    const url = WEEKLY_MARGIN_URL_PREFIX + encodeURIComponent(code) + '.T/history?styl=margin&page=' + page;
    let html = null, detail = '';
    for (let attempt = 0; attempt < WEEKLY_MARGIN_FETCH_ATTEMPTS && html === null; attempt++) {
      if (attempt > 0) Utilities.sleep(WEEKLY_MARGIN_RETRY_WAIT_MS);
      try {
        const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
        if (res.getResponseCode() === 200) html = res.getContentText('UTF-8');
        else detail = 'HTTP ' + res.getResponseCode();
      } catch (e) {
        detail = '例外(' + e.message + ')';
      }
    }
    if (html === null) {
      if (page > 1) { weeklyMarginPartial_ = true; return result; } // 2ページ目からは、取れたところまで使う
      weeklyMarginLastError_ = { kind: 'transient', detail: detail + '×' + WEEKLY_MARGIN_FETCH_ATTEMPTS + '回' };
      return null;
    }
    if (page === 1 && html.indexOf('信用倍率') === -1) { // ページの作りが変わった・信用残の表が無い銘柄
      weeklyMarginLastError_ = { kind: 'noTable', detail: '表なし' };
      return null;
    }

    let oldest = null, rows = 0;
    (html.match(/<tr[^>]*>[\s\S]*?<\/tr>/g) || []).forEach(tr => {
      const cells = (tr.match(/<t[hd][^>]*>[\s\S]*?<\/t[hd]>/g) || []).map(c => c.replace(/<[^>]+>/g, '').trim());
      const m = cells.length >= 3 && cells[0].match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);
      if (!m) return;
      const key = m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
      const sell = Number(cells[1].replace(/,/g, '')), buy = Number(cells[2].replace(/,/g, ''));
      rows++;
      if (!oldest || key < oldest) oldest = key;
      if (cells[1] !== '' && cells[2] !== '' && isFinite(sell) && isFinite(buy)) result[key] = [sell, buy];
    });
    if (rows === 0 || (oldest && oldest <= oldestKey)) break;
    Utilities.sleep(300);
  }
  return result;
}

/**
 * 週の信用残をどこまでさかのぼって取るか(昔のレイアウトの残りのシートのうち、いちばん古い週)。
 * 1銘柄1回の取得で全部のシートに使えるように、最初のシートからいちばん古い週まで取る。
 */
function pastSyncWeeklyOldestKey_(state) {
  if (state.weeklyOldestKey) return state.weeklyOldestKey;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let oldest = '';
  state.queue.forEach(name => {
    const sh = ss.getSheetByName(name), ym = parseYearMonthFromSheetName(name);
    if (!sh || !ym || !isOldLayoutSheet_(sh)) return;
    const first = oldLayoutMarginWeeksOf_(ym.year, ym.month)[0];
    const key = first ? Utilities.formatDate(first, 'Asia/Tokyo', 'yyyy-MM-dd') : '';
    if (key && (!oldest || key < oldest)) oldest = key;
  });
  return (state.weeklyOldestKey = oldest);
}

/** この実行の中だけの情報(状態には保存しない) */
function newPastSyncRun_() {
  return {
    weeklyStreak: 0,      // 週の信用残が、続けて取れなかった銘柄の数
    weeklyOk: 0,          // この実行で取れた銘柄の数
    weeklyStopped: false, // この実行では週の信用残をやめた
    lastWeeklyError: ''   // 最後に取れなかったわけ(ログ・メッセージ用)
  };
}

/**
 * 週の信用残(キャッシュがあれば使う)。{status, data}
 *  'ok': 取れた / 'noTable': ページに表が無い(銘柄ごとに数える) / 'retry': 時間をおけば取れそう(後回し) / 'off': あきらめた・この実行ではやめた
 */
function getWeeklyMarginForPastSync_(code, oldestKey, state, run) {
  if (state.weeklyMarginOff) return { status: 'off' };
  const fromDb = weeklyMarginFromDb_(code, oldestKey, run); // 信用残 DB にあれば、Yahoo に行かない
  if (fromDb) return { status: 'ok', data: fromDb };
  const cache = CacheService.getScriptCache(), cacheKey = WEEKLY_MARGIN_CACHE_PREFIX + code;
  try {
    const cached = JSON.parse(cache.get(cacheKey) || 'null');
    if (cached && cached.oldest <= oldestKey) return { status: 'ok', data: cached.data };
  } catch (e) {}
  if (run.weeklyStopped) return { status: 'off' }; // この実行ではもう取りに行かない(キャッシュにある分は使う)
  // 信用残 DB にも入れるので、DB の最初の週までさかのぼって取る(1銘柄1回で済むように)
  const dbFirstKey = marginDbFirstKey_();
  const data = fetchWeeklyMarginHistory_(code, dbFirstKey < oldestKey ? dbFirstKey : oldestKey);
  const partial = weeklyMarginPartial_;
  Utilities.sleep(WEEKLY_MARGIN_FETCH_INTERVAL_MS);
  if (data) {
    run.weeklyStreak = 0;
    run.weeklyOk++;
    if (!partial) saveWeeklyMarginToDb_(code, data, run);
    try { cache.put(cacheKey, JSON.stringify({ oldest: oldestKey, data: data }), 21600); } catch (e) {}
    return { status: 'ok', data: data };
  }
  const err = weeklyMarginLastError_ || { kind: 'transient', detail: '不明' };
  run.lastWeeklyError = err.detail;
  console.log('週の信用残 ' + code + ': 取れませんでした(' + err.detail + ')'); // C8: 返事の番号などを残す
  if (err.kind === 'noTable') return { status: 'noTable' };
  run.weeklyStreak++;
  if (run.weeklyStreak >= WEEKLY_MARGIN_MAX_FAIL_STREAK) {
    run.weeklyStopped = true;
    console.log('週の信用残: ' + run.weeklyStreak + '銘柄続けて取れなかったので、この実行では後回しにします');
  }
  return { status: 'retry' };
}

/**
 * 実行の終わりに呼ぶ: 週の信用残をこの実行でやめた(後回しにした)のに1つも取れなかった実行を数え、
 * WEEKLY_MARGIN_MAX_ZERO_RUNS 回続いたらあきらめる。1つでも取れたら数え直す
 */
function countWeeklyZeroRun_(state, run) {
  if (run.weeklyOk > 0) { state.weeklyZeroRuns = 0; return; }
  if (!run.weeklyStopped || state.weeklyMarginOff) return;
  state.weeklyZeroRuns = (state.weeklyZeroRuns || 0) + 1;
  if (state.weeklyZeroRuns < WEEKLY_MARGIN_MAX_ZERO_RUNS) return;
  state.weeklyMarginOff = true;
  state.weeklyRetry = {};
  state.errors.push('Yahoo!ファイナンスから週の信用残を取得できませんでした(最後の返事: ' + run.lastWeeklyError + '。昔のレイアウトの信用残は、次に過去のシートを合わせるときに取り直します)');
}

/**
 * キューが空になったとき: 週の信用残を後回しにしたシート(state.weeklyRetry)をキューに戻す。戻したら true。
 * run を渡したとき(実行の途中)は、この実行で週の信用残をやめていなければ戻す(続けて同じ実行で取り直す)。
 * run が null のとき(実行の終わり)は、次の実行のために戻す
 */
function requeueWeeklyRetry_(state, run) {
  const names = Object.keys(state.weeklyRetry || {});
  if (names.length === 0 || state.weeklyMarginOff || state.queue.length > 0) return false;
  if (run && run.weeklyStopped) return false;
  state.queue = names;
  state.weeklyRetry = {};
  state.total += names.length;
  return true;
}

/**
 * 週の信用残を埋める銘柄(空いているセルがある銘柄)。指数(日経平均)は信用残が無いので除く。
 * どの銘柄にもデータが無い週(取り先に無い週。例: 2026/5/8)は見ない(毎回全銘柄を取りに行かないように)。
 * ただし、まだどの週も埋まっていないシートは全部の週を見る
 */
function oldLayoutWeeklyNeeds_(blocks, weeks, values) {
  const blank = v => v === '' || v === null;
  const stocks = blocks.filter(b => !isIndexCode_(b.code));
  const hasAny = weeks.map((w, i) => stocks.some(b => !blank(values[i][b.col - 1])));
  const rowsToCheck = weeks.map((w, i) => i).filter(i => hasAny[i] || !hasAny.some(x => x));
  return stocks.filter(b => rowsToCheck.some(i => blank(values[i][b.col - 1]) || blank(values[i][b.col])));
}

/**
 * 昔のレイアウトのシートの、週の信用残の空いているセルを埋める。
 * 戻り値: 'done'(最後まで終わった)/ 'timeup'(時間切れ。次の実行で続きから)/ 'deferred'(取れなかった銘柄があり、後回しにした)。
 * ページに表が無い銘柄は、3回続いたらその銘柄はあきらめる。
 */
function fillOldLayoutWeeklyMargin_(sheet, state, startMs, run) {
  const blocks = readStockBlocks_(sheet);
  const weeks = ensureOldLayoutMarginWeeks_(sheet, blocks);
  if (weeks.length === 0 || blocks.length === 0) return 'done';
  const lastCol = blocks[blocks.length - 1].col + STOCK_COL_WIDTH - 1;
  const values = sheet.getRange(MARGIN_FIRST_ROW, 1, weeks.length, lastCol).getValues();
  const blank = v => v === '' || v === null;
  const needs = oldLayoutWeeklyNeeds_(blocks, weeks, values);
  const wider = pastSyncWeeklyOldestKey_(state);
  const oldestKey = (wider && wider < weeks[0].key) ? wider : weeks[0].key;
  state.weeklyFailures = state.weeklyFailures || {};

  const data = [];
  const flush = () => {
    if (data.length === 0) return;
    Sheets.Spreadsheets.Values.batchUpdate({ valueInputOption: 'RAW', data: data.splice(0) }, SpreadsheetApp.getActiveSpreadsheet().getId());
  };
  let deferred = false;
  for (const b of needs) {
    if (Date.now() - startMs > RUN_TIME_LIMIT_MS) { flush(); return 'timeup'; }
    if ((state.weeklyFailures[b.code] || 0) >= PAST_SYNC_FETCH_MAX_FAILURES) continue;
    const got = getWeeklyMarginForPastSync_(b.code, oldestKey, state, run);
    if (got.status === 'off') {
      if (state.weeklyMarginOff) break; // あきらめた
      deferred = true; // この実行ではやめた。この銘柄は後回し(キャッシュにある銘柄は埋めるので、次の銘柄へ)
      continue;
    }
    if (got.status === 'retry') { // この銘柄は後回し(次の銘柄へ)
      state.weeklyRetries = state.weeklyRetries || {};
      state.weeklyRetries[b.code] = (state.weeklyRetries[b.code] || 0) + 1;
      if (state.weeklyRetries[b.code] >= WEEKLY_MARGIN_MAX_STOCK_RETRIES) {
        state.weeklyFailures[b.code] = PAST_SYNC_FETCH_MAX_FAILURES; // この処理の中ではもう取りに行かない
        state.errors.push(b.code + ': 週の信用残を取得できませんでした(' + run.lastWeeklyError + ')');
      } else {
        deferred = true;
      }
      continue;
    }
    if (got.status === 'noTable') {
      state.weeklyFailures[b.code] = (state.weeklyFailures[b.code] || 0) + 1;
      if (state.weeklyFailures[b.code] >= PAST_SYNC_FETCH_MAX_FAILURES) state.errors.push(b.code + ': 週の信用残を取得できませんでした(信用残の表がありません)');
      else deferred = true;
      continue;
    }
    const history = got.data;
    delete state.weeklyFailures[b.code];
    if (state.weeklyRetries) delete state.weeklyRetries[b.code];
    let changed = false;
    const rows = weeks.map((w, i) => {
      const cur = values[i].slice(b.col - 1, b.col + 2);
      const pair = history[w.key];
      if (!pair || !(blank(cur[0]) || blank(cur[1]))) return cur;
      changed = true;
      return [marginUnitValue_(pair[0], false), marginUnitValue_(pair[1], false), pair[0] > 0 ? Math.round(pair[1] / pair[0] * 100) / 100 : '---'];
    });
    if (changed) {
      const a1 = "'" + sheet.getName() + "'!" + columnToLetter(b.col) + weeks[0].row + ':' + columnToLetter(b.col + 2) + weeks[weeks.length - 1].row;
      data.push({ range: a1, values: rows });
      if (data.length >= 20) flush();
    }
  }
  flush();
  if (needs.length > 0) {
    // 数値の表示形式(千株は整数、信用倍率は小数第2位まで)を銘柄の列にそろえる
    const width = lastCol - OLD_LAYOUT_STOCK_START_COL + 1;
    const formatRow = Array.from({ length: width }, (_, i) => (i % STOCK_COL_WIDTH === 2) ? '#,##0.00' : '#,##0');
    sheet.getRange(MARGIN_FIRST_ROW, OLD_LAYOUT_STOCK_START_COL, weeks.length, width).setNumberFormats(weeks.map(() => formatRow));
  }
  return deferred ? 'deferred' : 'done';
}

// ==== 昔のレイアウトの月次シートの修理(1回だけ使う) ====
// 2026/11/4 に、昔のレイアウトのシートを今のレイアウトとして扱ってしまい、次のように崩れたのを直す。
//  ・9・8・7月26年: L列に、I列と同じ銘柄(285A)の写しの列が増えた(I列からの銘柄をL列からと読み違え、足りないと判断したため)
//  ・9・8・7月26年: 前日比・信用倍率の条件付き書式が、今のレイアウトの列に付いた
//  ・4〜9月26年: 4行目のスパークラインが今のレイアウトの位置に入り、市場ブロック(E・G列)と1銘柄目(I列)がずれた
//  ・9・8・7月26年で足した銘柄: 信用残の欄(昔は週ごと)に、毎日の休場日の位置でグレーが塗られた
// 何度実行しても同じ結果になる。

const OLD_LAYOUT_MARKET_ITEMS = [ // 昔のレイアウトの市場ブロック(2列: 売買代金・前日比)
  { code: '1001', col: 3 }, { code: '1002', col: 5 }, { code: '1003', col: 7 }
];

const OLD_LAYOUT_STOCK_START_COL = 9; // 昔のレイアウトの銘柄はI列から(3列単位は同じ)

/** 昔のレイアウトの銘柄 [{code, col}](並び順) */
function readOldLayoutStockBlocks_(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < OLD_LAYOUT_STOCK_START_COL) return [];
  const codeRow = sheet.getRange(2, 1, 1, lastCol).getValues()[0];
  const blocks = [];
  for (let col = OLD_LAYOUT_STOCK_START_COL; col <= lastCol; col += STOCK_COL_WIDTH) {
    if (codeRow[col - 1]) blocks.push({ code: String(codeRow[col - 1]), col: col });
  }
  return blocks;
}

/** 前日比・信用倍率の色のルールらしいもの(数値の条件で、範囲がすべて日次の行か信用残の行の1列の中) */
function isStockColorLikeRule_(rule) {
  const cond = rule.getBooleanCondition();
  if (!cond) return false;
  const T = SpreadsheetApp.BooleanCriteria;
  const types = [T.NUMBER_GREATER_THAN_OR_EQUAL_TO, T.NUMBER_LESS_THAN_OR_EQUAL_TO, T.NUMBER_BETWEEN, T.NUMBER_LESS_THAN];
  if (types.indexOf(cond.getCriteriaType()) === -1) return false;
  return rule.getRanges().every(rg => rg.getColumn() === rg.getLastColumn() && (
    (rg.getRow() >= CLOSE_FIRST_ROW && rg.getLastRow() <= CLOSE_FIRST_ROW + 30) ||
    (rg.getRow() >= MARGIN_FIRST_ROW && rg.getLastRow() <= MARGIN_FIRST_ROW + 30)));
}

/**
 * 昔のレイアウトのシートの、前日比・信用倍率の色のルールを7ルールに作り直す(ほかのルールは残す)。入れ替えたルールの数を返す。
 * 前日比: 市場ブロック(D・F・H列)と各銘柄+1列 / 信用倍率: 各銘柄+2列(昔の信用残は週ごとで、銘柄だけ)
 */
function rebuildOldLayoutColorRules_(sheet) {
  const blocks = readOldLayoutStockBlocks_(sheet);
  const cols = {
    changeCols: OLD_LAYOUT_MARKET_ITEMS.map(m => m.col + 1).concat(blocks.map(b => b.col + 1)),
    ratioCols: blocks.map(b => b.col + 2)
  };
  const rules = sheet.getConditionalFormatRules();
  const others = rules.filter(r => !isStockColorLikeRule_(r));
  sheet.setConditionalFormatRules(buildStockColorRules_(sheet, cols).concat(others));
  return rules.length - others.length;
}

/**
 * 昔のレイアウトのシートの4行目のスパークラインを入れ直す(市場: C・E・G列はその月の分、銘柄: I列から)。入れた数を返す。
 * A・B列(「チャート」など)は触らず、C列から右を作り直す(ずれて入った数式は消す)。
 */
function setOldLayoutSparklines_(sheet) {
  const ym = parseYearMonthFromSheetName(sheet.getName());
  const blocks = readOldLayoutStockBlocks_(sheet);
  const dbSheet = getOrCreateDatabaseSheet();
  // DB の見出しは1回だけ読む(C1。銘柄ごとに読み直すと、それだけで何秒もかかる)
  const dbMap = databaseColumnMap_(dbSheet.getRange(1, 1, 1, Math.max(dbSheet.getLastColumn(), 1)).getValues()[0]);
  const dbCol = code => columnToLetter(databaseColumnFromMap_(dbSheet, dbMap, code));
  const lastCol = sheet.getLastColumn();
  const formulas = new Array(lastCol - 2).fill('');
  if (ym) {
    OLD_LAYOUT_MARKET_ITEMS.forEach(m => {
      formulas[m.col - 3] = buildMarketValueSparklineFormula(dbCol(m.code), ym.year, ym.month);
    });
  }
  blocks.forEach(b => { formulas[b.col - 3] = buildSparklineFormula(dbCol(b.code)); });
  writeSparklineRow_(sheet, 3, formulas); // 変わったセルだけ書く(C2)
  return blocks.length + (ym ? OLD_LAYOUT_MARKET_ITEMS.length : 0);
}

// ==== 昔のレイアウトの月次シートを作る・埋める(データ更新の「終値・市場別売買代金・信用残を更新」で月を指定したとき) ====
// 作った(または指定した)1枚だけを、データ更新のダイアログの中で仕上げる(バックグラウンドの処理は使わない)。
// 中身は syncSheetToCurrentLayout_(過去のシートを当月に合わせる1枚分)を使い回し、進み具合は SINGLE_SHEET_FILL_STATE_KEY に置く。

const OLD_LAYOUT_TEMPLATE_SHEET_NAME = 'TP JP 旧'; // 昔のレイアウトの見本(非表示。TP US のすぐ右)
const OLD_LAYOUT_TEMPLATE_SOURCE_NAME = 'JP 9/26'; // 見本が無いときに写すシート(いちばん新しい昔のレイアウト)

/** 昔のレイアウトの見本(TP JP 旧)。無ければ JP 9/26 を写して作る(日ごとの行・週ごとの信用残の値と休場日のグレーは消し、見出し・書式は残す) */
function getOldLayoutTemplateSheet_(ss) {
  let tp = ss.getSheetByName(OLD_LAYOUT_TEMPLATE_SHEET_NAME);
  if (tp) return tp;
  const src = ss.getSheetByName(OLD_LAYOUT_TEMPLATE_SOURCE_NAME);
  if (!src || !isOldLayoutSheet_(src)) throw new Error('昔のレイアウトの見本にする「' + OLD_LAYOUT_TEMPLATE_SOURCE_NAME + '」シートが見つかりません');
  tp = src.copyTo(ss).setName(OLD_LAYOUT_TEMPLATE_SHEET_NAME);
  const lastCol = tp.getLastColumn(), maxRows = tp.getMaxRows();
  tp.getRange(CLOSE_FIRST_ROW, 1, 31, lastCol).clearContent().setBackground(null);
  const marginRows = Math.min(31, maxRows - MARGIN_FIRST_ROW + 1);
  if (marginRows > 0) tp.getRange(MARGIN_FIRST_ROW, 1, marginRows, lastCol).clearContent().setBackground(null);
  const head = tp.getRange(1, 1, 2, 1).getValues();
  if (head[0][0] === '西暦') tp.getRange(1, 2).clearContent(); // JP 9/26 は B1 に年、B2 に月が入っている
  if (head[1][0] === '月') tp.getRange(2, 2).clearContent();
  const before = ss.getSheetByName(US_TEMPLATE_SHEET_NAME) || ss.getSheetByName(TEMPLATE_SHEET_NAME);
  try {
    if (before) { ss.setActiveSheet(tp); ss.moveActiveSheet(before.getIndex() + 1); }
  } catch (e) {} // 並べ替えられなくても、見本は使える
  tp.hideSheet();
  return tp;
}

/**
 * 昔のレイアウトの月次シート(例: JP 8/25)を見本(TP JP 旧)から作る。日付・曜日・休場日のグレー・週の日付・スパークラインを入れる。
 * 銘柄の並び・終値・週ごとの信用残は、このあとの runSingleSheetFill_ で埋める。{sheet, codes} を返す
 */
function createOldLayoutMonthSheet_(ss, year, month) {
  const tp = getOldLayoutTemplateSheet_(ss);
  const name = jpMonthSheetName_(year, month);
  const sheet = tp.copyTo(ss).setName(name);
  placeMonthSheet_(ss, sheet, tp); // 表に出して、決まった場所に置く
  const head = sheet.getRange(1, 1, 2, 1).getValues();
  if (head[0][0] === '西暦') sheet.getRange(1, 2).setValue(year);
  if (head[1][0] === '月') sheet.getRange(2, 2).setValue(month);

  // 日付(昔のレイアウトは A列が日付の値。表示は「1日」)・曜日と、休場日のグレー(市場ブロックと銘柄の列。連続する休場日はまとめる)
  const days = getDaysInMonth(year, month);
  const labels = [], runs = [];
  for (let d = 1; d <= days; d++) {
    const date = new Date(year, month - 1, d);
    labels.push([date, MARGIN_WEEKDAY_NAMES_[date.getDay()]]);
    if (!isJpMarketHoliday_(date)) continue;
    const last = runs[runs.length - 1];
    if (last && last.end === d - 1) last.end = d;
    else runs.push({ start: d, end: d });
  }
  sheet.getRange(CLOSE_FIRST_ROW, 1, days, 2).setValues(labels);
  const blocks = readOldLayoutStockBlocks_(sheet);
  const lastCol = blocks.length > 0 ? blocks[blocks.length - 1].col + STOCK_COL_WIDTH - 1 : OLD_LAYOUT_STOCK_START_COL - 1;
  const a1 = runs.map(r => 'C' + (CLOSE_FIRST_ROW + r.start - 1) + ':' + columnToLetter(lastCol) + (CLOSE_FIRST_ROW + r.end - 1));
  if (a1.length > 0) sheet.getRangeList(a1).setBackground(HOLIDAY_COLOR);

  ensureOldLayoutMarginWeeks_(sheet, readStockBlocks_(sheet)); // 週ごとの信用残の行の日付(その月に公表された週)
  setOldLayoutSparklines_(sheet); // 市場ブロックはその月の分
  return { sheet: sheet, codes: blocks.map(b => b.code) };
}

const SINGLE_SHEET_FILL_STATE_KEY = 'MONTH_SHEET_FILL_STATE'; // 1枚だけの処理の進み具合(バックグラウンドの PAST_SHEET_SYNC_STATE とは別)
const SINGLE_SHEET_WEEKLY_MAX_ROUNDS = 3;                    // 週の信用残が取れなかった銘柄を、続きの実行で取り直す回数
const SINGLE_SHEET_RETRY_WAIT_MS = 30 * 1000;                // 取り直す前に、前の実行から空ける時間(Yahoo!ファイナンスが続けて500を返すため)

function readSingleSheetFillState_() {
  try { return JSON.parse(PropertiesService.getScriptProperties().getProperty(SINGLE_SHEET_FILL_STATE_KEY) || 'null'); } catch (e) { return null; }
}

function writeSingleSheetFillState_(state) {
  PropertiesService.getScriptProperties().setProperty(SINGLE_SHEET_FILL_STATE_KEY, JSON.stringify(state));
}

/** 1枚だけの処理を新しく始める。pendingCodes: 全部の日の終値を埋める銘柄(作ったばかりのシートは全部の銘柄) */
function startSingleSheetFill_(name, pendingCodes) {
  writeSingleSheetFillState_({
    singleSheet: name, queue: [name], total: 1, done: 0,
    pendingFill: pendingCodes.map(code => ({ sheet: name, code: code })),
    needFinish: {}, errors: [], weeklyRounds: 0
  });
}

/** 終値が1日も入っていない銘柄(途中で止まったシートの続き用。一部だけ抜けている銘柄は findStocksMissingCloses_ が見つける) */
function oldLayoutEmptyStockCodes_(sheet) {
  const ym = parseYearMonthFromSheetName(sheet.getName());
  const blocks = readStockBlocks_(sheet);
  if (!ym || blocks.length === 0) return [];
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const days = getDaysInMonth(ym.year, ym.month);
  const values = sheet.getRange(CLOSE_FIRST_ROW, 1, days, blocks[blocks.length - 1].col).getValues();
  const rows = [];
  for (let d = 1; d <= days; d++) {
    const date = new Date(ym.year, ym.month - 1, d);
    if (date < today && !isJpMarketHoliday_(date)) rows.push(d - 1);
  }
  return blocks.filter(b => rows.length > 0 && rows.every(r => typeof values[r][b.col - 1] !== 'number')).map(b => b.code);
}

/**
 * 1枚(昔のレイアウトの月次シート)だけを当月の銘柄・並び順に合わせ、終値・前日比・売買代金と週ごとの信用残を埋める。
 * 1回の実行で終わらなければ { next: true }(ダイアログが続きを呼ぶ)。週の信用残が取れなかった銘柄は、
 * 時間を空けて SINGLE_SHEET_WEEKLY_MAX_ROUNDS 回まで取り直し、それでも取れなければ結果に出して終わる
 */
function runSingleSheetFill_(name, startMs) {
  const state = readSingleSheetFillState_();
  if (!state || state.singleSheet !== name) throw new Error(name + ' の続きの情報がありません。もう一度「空いているところを埋める」で実行してください');
  const sheet = getMainSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error(name + ' シートが見つかりません');
  const currentSheet = getTargetSheet(new Date());
  if (!currentSheet) throw new Error('当月シートが見つかりません');
  if (state.retryAfter && Date.now() < state.retryAfter) Utilities.sleep(Math.min(state.retryAfter - Date.now(), SINGLE_SHEET_RETRY_WAIT_MS));

  const run = newPastSyncRun_();
  const finished = syncSheetToCurrentLayout_(sheet, readStockBlocks_(currentSheet), state, startMs, {}, run);
  countWeeklyZeroRun_(state, run);
  if (!finished) {
    writeSingleSheetFillState_(state);
    return { next: true };
  }
  if (state.weeklyRetry && state.weeklyRetry[name] && !state.weeklyMarginOff && state.weeklyRounds < SINGLE_SHEET_WEEKLY_MAX_ROUNDS) {
    state.weeklyRounds++;
    delete state.weeklyRetry[name];
    state.retryAfter = Date.now() + SINGLE_SHEET_RETRY_WAIT_MS;
    writeSingleSheetFillState_(state);
    return { next: true, message: '週の信用残が取れなかった銘柄を、少し待って取り直します(' + state.weeklyRounds + '回目)' };
  }

  PropertiesService.getScriptProperties().deleteProperty(SINGLE_SHEET_FILL_STATE_KEY);
  const messages = [name + ' を当月の銘柄・並び順に合わせて、終値と週ごとの信用残を埋めました'];
  state.errors.filter(e => e.indexOf('週の信用残') === -1).forEach(e => messages.push(e)); // 終値が取れなかった銘柄など
  const blocks = readStockBlocks_(sheet);
  const weeks = ensureOldLayoutMarginWeeks_(sheet, blocks);
  if (weeks.length > 0 && blocks.length > 0) {
    const values = sheet.getRange(MARGIN_FIRST_ROW, 1, weeks.length, blocks[blocks.length - 1].col + STOCK_COL_WIDTH - 1).getValues();
    const missing = oldLayoutWeeklyNeeds_(blocks, weeks, values).map(b => b.code);
    if (missing.length > 0) messages.push('週の信用残が取れなかった銘柄: ' + missing.join('、') + '(あとで「空いているところを埋める」で取り直せます)');
  }
  return { message: messages.join('\n') };
}

// ==== 信用残のデータベース(信用残 DB) ====
// 1行目=銘柄コード、2行目=売残・買残(1銘柄2列)、3行目〜=1日(週)1行。A1=「日付」、A2=区切りの説明。単位は千株(株÷1000。丸めない)。非表示。
//  ・2026/9/25 まで(昔のレイアウトの最後の週まで)は週ごと(Yahoo!ファイナンスの信用残時系列。A列=その週の最後の営業日)。DB_BACKFILL_YEARS 年前の週から
//  ・2026/10/2 から(MARGIN_DATA_START_DATE)は毎日(JPX の日次信用残。ドライブの保存データから読む)。休場日の行は作らない。一覧に無い銘柄は「-」
// 昔のレイアウトのシートを埋めるときは週の行を読み、週ごとの分が無い銘柄だけ Yahoo から取って書き足す(買残の列の1行目に MARGIN_DB_WEEKLY_MARK)。
// 毎日の行は、毎日の自動更新(updateMarginData)が足す。「データ修正 → データベースを作り直す」(05)は、週ごと・毎日の両方を取り直す(空いているところだけも選べる)。

const MARGIN_DB_FIRST_ROW = 3;

const MARGIN_DB_WEEKLY_MARK = '週済'; // 週ごとの分を Yahoo から入れた銘柄(信用残の表が無く、空のままの銘柄も含む)

const MARGIN_DB_NUMBER_FORMAT = '#,##0.###';

const MARGIN_DB_DAY_BATCH = 10; // 毎日の分を何日ずつまとめて書くか

const marginDbKey_ = d => Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');

/** 週ごとの最後の週(昔のレイアウトの最後の月(2026/9)に公表された最後の週)。'yyyy-MM-dd' */
function marginDbLastKey_() {
  const i = CURRENT_LAYOUT_FIRST_INDEX_ - 1, year = Math.floor((i - 1) / 12), month = i - year * 12;
  const weeks = oldLayoutMarginWeeksOf_(year, month);
  return marginDbKey_(weeks[weeks.length - 1]);
}

/** A2 に書く区切りの説明(例: 9/25まで週ごと・10/2から毎日) */
function marginDbNote_() {
  const last = marginDbLastKey_().split('-'), s = MARGIN_DATA_START_DATE;
  return Number(last[1]) + '/' + Number(last[2]) + 'まで週ごと・' + (s.getMonth() + 1) + '/' + s.getDate() + 'から毎日';
}

/** 信用残 DB の最初の週。シートがあれば3行目、無ければ DB_BACKFILL_YEARS 年前の最初の週。1回の実行の中では1回だけ調べる */
let marginDbFirstKeyCache_ = null;
function marginDbFirstKey_() {
  if (marginDbFirstKeyCache_) return marginDbFirstKeyCache_;
  const sheet = getMainSpreadsheet().getSheetByName(MARGIN_DB_SHEET_NAME);
  const v = sheet && sheet.getLastRow() >= MARGIN_DB_FIRST_ROW ? sheet.getRange(MARGIN_DB_FIRST_ROW, 1).getValue() : null;
  if (v instanceof Date) return (marginDbFirstKeyCache_ = marginDbKey_(v));
  const weeks = marginDbDefaultWeeks_();
  return (marginDbFirstKeyCache_ = weeks.length > 0 ? marginDbKey_(weeks[0]) : marginDbLastKey_());
}

/** シートを作るときの週(DB_BACKFILL_YEARS 年前〜週ごとの最後の週)。古い順の Date */
function marginDbDefaultWeeks_() {
  const d = new Date();
  d.setHours(0, 0, 0, 0);
  d.setFullYear(d.getFullYear() - DB_BACKFILL_YEARS);
  while (d.getDay() !== 5) d.setDate(d.getDate() + 1);
  const lastKey = marginDbLastKey_(), weeks = [];
  for (; ; d.setDate(d.getDate() + 7)) {
    const end = weeklyMarginWeekEnd_(d);
    if (marginDbKey_(end) > lastKey) break;
    weeks.push(end);
  }
  return weeks;
}

/** 信用残 DB(無ければ作る。US 代金の右に置き、非表示にする。週の行だけ入れる) */
function getOrCreateMarginDbSheet_() {
  const ss = getMainSpreadsheet();
  let sheet = ss.getSheetByName(MARGIN_DB_SHEET_NAME);
  if (sheet) return sheet;
  const anchor = ss.getSheetByName(US_VALUE_DB_SHEET_NAME) || ss.getSheetByName(US_DB_SHEET_NAME) || ss.getSheetByName(DB_SHEET_NAME);
  sheet = anchor ? ss.insertSheet(MARGIN_DB_SHEET_NAME, anchor.getIndex()) : ss.insertSheet(MARGIN_DB_SHEET_NAME);
  const weeks = marginDbDefaultWeeks_();
  sheet.getRange(1, 1, 2, 1).setValues([['日付'], [marginDbNote_()]]);
  if (weeks.length > 0) sheet.getRange(MARGIN_DB_FIRST_ROW, 1, weeks.length, 1).setValues(weeks.map(w => [w])).setNumberFormat('yyyy/MM/dd');
  sheet.setFrozenRows(2);
  sheet.setFrozenColumns(1);
  fitSheetToMargin_(sheet, MARGIN_DB_FIRST_ROW + weeks.length - 1, 1); // 作ったばかりのシート(1000行×26列)を、使う分+余白に縮める
  sheet.hideSheet();
  marginDbFirstKeyCache_ = null;
  return sheet;
}

/**
 * 信用残 DB を読む。シートが無ければ null。
 * {sheet, keys(行の順の日付), weeklyCount(週ごとの行の数。先頭から), colOf({コード: 売残の列}), weeklyDone({コード: true}), values(3行目から、全部の列), lastCol}
 */
function readMarginDb_() {
  const sheet = getMainSpreadsheet().getSheetByName(MARGIN_DB_SHEET_NAME);
  if (!sheet) return null;
  const lastRow = sheet.getLastRow(), lastCol = Math.max(sheet.getLastColumn(), 1);
  const head = sheet.getRange(1, 1, 2, lastCol).getValues();
  const rows = lastRow - MARGIN_DB_FIRST_ROW + 1;
  const values = rows > 0 ? sheet.getRange(MARGIN_DB_FIRST_ROW, 1, rows, lastCol).getValues() : [];
  const keys = values.map(r => r[0] instanceof Date ? marginDbKey_(r[0]) : '');
  const lastWeekly = marginDbLastKey_();
  let weeklyCount = 0;
  while (weeklyCount < keys.length && keys[weeklyCount] && keys[weeklyCount] <= lastWeekly) weeklyCount++;
  const colOf = {}, weeklyDone = {};
  for (let c = 2; c <= lastCol; c++) {
    const code = head[0][c - 1];
    if (code === '' || code === null || head[1][c - 1] !== '売残' || colOf[String(code)] !== undefined) continue; // 同じコードが2つあれば左
    colOf[String(code)] = c;
    // 週ごとの分が入っている(印がある、または #136 で入れた週の値がある)
    let done = head[0][c] === MARGIN_DB_WEEKLY_MARK;
    for (let i = 0; i < weeklyCount && !done; i++) if (typeof values[i][c - 1] === 'number') done = true;
    if (done) weeklyDone[String(code)] = true;
  }
  return { sheet: sheet, keys: keys, weeklyCount: weeklyCount, colOf: colOf, weeklyDone: weeklyDone, values: values, lastCol: lastCol };
}

/**
 * 信用残 DB から、その銘柄の週の信用残 {'yyyy-MM-dd': [売残, 買残](株)}(fetchWeeklyMarginHistory_ と同じ形)。
 * 週ごとの分が無い、または oldestKey が DB の最初の週より前なら null(Yahoo から取る)。1回の実行の中では DB を1回だけ読む
 */
function weeklyMarginFromDb_(code, oldestKey, run) {
  if (run.marginDb === undefined) {
    try { run.marginDb = readMarginDb_() || false; } catch (e) { run.marginDb = false; }
  }
  const db = run.marginDb;
  const col = db && db.weeklyDone[String(code)] && db.colOf[String(code)];
  if (!col || !db.keys[0] || db.keys[0] > oldestKey) return null;
  const history = {};
  for (let i = 0; i < db.weeklyCount; i++) {
    const sell = db.values[i][col - 1], buy = db.values[i][col];
    if (typeof sell === 'number' && typeof buy === 'number') history[db.keys[i]] = [Math.round(sell * 1000), Math.round(buy * 1000)];
  }
  return history;
}

/** 銘柄の列が無ければ右端に足す(指数は足さない)。db.colOf・db.lastCol も直す */
function ensureMarginDbColumns_(sheet, db, codes) {
  const added = codes.filter(c => !isIndexCode_(c) && !db.colOf[String(c)]);
  if (added.length === 0) return;
  const lastCol = db.lastCol;
  ensureSheetSize_(sheet, 0, lastCol + added.length * 2);
  const head = [[], []];
  added.forEach((c, i) => {
    head[0].push(String(c), '');
    head[1].push('売残', '買残');
    db.colOf[String(c)] = lastCol + 1 + i * 2;
  });
  sheet.getRange(1, lastCol + 1, 2, added.length * 2).setValues(head);
  if (db.keys.length > 0) sheet.getRange(MARGIN_DB_FIRST_ROW, lastCol + 1, db.keys.length, added.length * 2).setNumberFormat(MARGIN_DB_NUMBER_FORMAT);
  db.values.forEach(r => { for (let k = 0; k < added.length * 2; k++) r.push(''); });
  db.lastCol = lastCol + added.length * 2;
}

const isMarginDbBlank_ = v => v === '' || v === null || v === undefined;

/**
 * 銘柄ごとの週の信用残(株。fetchWeeklyMarginHistory_ の形)を信用残 DB の週の行に書く。entries: {コード: history}。
 * onlyBlank なら空いているセルだけ。週の行に無い日付は入れない(シートの週と同じ決まりの日付だけ使う)。毎日の行は触らない。
 * 書いた銘柄には、週ごとの分を入れた印を付ける。銘柄の列を動かす処理と重ならないよう、銘柄の列のロックの中で書く
 */
function writeMarginDb_(entries, onlyBlank) {
  const codes = Object.keys(entries);
  if (codes.length === 0) return;
  withStockColumnLock_('信用残 DB に書く', () => {
    const sheet = getOrCreateMarginDbSheet_();
    const db = readMarginDb_();
    ensureMarginDbColumns_(sheet, db, codes);
    codes.forEach(c => {
      const col = db.colOf[String(c)];
      if (!col) return;
      const history = entries[c];
      if (db.weeklyCount > 0) {
        const rows = [];
        for (let i = 0; i < db.weeklyCount; i++) {
          const cur = [db.values[i][col - 1], db.values[i][col]], h = history[db.keys[i]];
          rows.push(onlyBlank && !isMarginDbBlank_(cur[0]) && !isMarginDbBlank_(cur[1]) ? cur : (h ? [h[0] / 1000, h[1] / 1000] : (onlyBlank ? cur : ['', ''])));
        }
        sheet.getRange(MARGIN_DB_FIRST_ROW, col, rows.length, 2).setValues(rows);
      }
      sheet.getRange(1, col + 1).setValue(MARGIN_DB_WEEKLY_MARK);
    });
  });
}

/**
 * 週ごとの分を取り直す要る銘柄か(onlyBlank のとき): 週ごとの分が無い、または最初の値より後に空いている週がある。
 * db は readMarginDb_ の結果(無ければ true)
 */
function marginDbWeeklyNeedsFill_(db, code) {
  const col = db && db.colOf[String(code)];
  if (!col || !db.weeklyDone[String(code)]) return true;
  let seen = false;
  for (let i = 0; i < db.weeklyCount; i++) {
    const v = db.values[i][col - 1];
    if (typeof v === 'number') seen = true;
    else if (seen && isMarginDbBlank_(v)) return true;
  }
  return false;
}

/**
 * 毎日の信用残を信用残 DB の毎日の行に書く(行が無ければ足す)。days: [{key, stocks: {コード: [売残, 買残](株)}}]。
 * codes: 列を足す銘柄(当月の銘柄。指数は除く)。DB にある全部の銘柄の列に書く(一覧に無い銘柄は「-」)。onlyBlank なら空いているセルだけ。
 * 銘柄の列のロックの中で書く
 */
function writeMarginDbDays_(days, codes, onlyBlank) {
  if (days.length === 0) return;
  withStockColumnLock_('信用残 DB に書く', () => {
    const sheet = getOrCreateMarginDbSheet_();
    const db = readMarginDb_();
    ensureMarginDbColumns_(sheet, db, codes || []);
    if (sheet.getRange(2, 1).getValue() !== marginDbNote_()) sheet.getRange(2, 1).setValue(marginDbNote_());
    const lastKey = db.keys.filter(k => k).slice(-1)[0] || '';
    const missing = days.filter(d => db.keys.indexOf(d.key) === -1).map(d => d.key).sort();
    if (missing.length > 0 && missing[0] < lastKey) {
      // 今ある日より前の日を足すとき(抜けていた日を埋めるとき)は、全部を日付順に並べ直して書く
      missing.forEach(k => { const r = new Array(db.lastCol).fill(''); r[0] = parseDateStr_(k); db.values.push(r); db.keys.push(k); });
      const order = db.keys.map((k, i) => i).sort((a, b) => (db.keys[a] < db.keys[b] ? -1 : db.keys[a] > db.keys[b] ? 1 : 0));
      db.values = order.map(i => db.values[i]);
      db.keys = order.map(i => db.keys[i]);
    } else if (missing.length > 0) {
      missing.forEach(k => { const r = new Array(db.lastCol).fill(''); r[0] = parseDateStr_(k); db.values.push(r); db.keys.push(k); });
    }
    ensureSheetSize_(sheet, MARGIN_DB_FIRST_ROW + db.keys.length - 1, db.lastCol);
    const codesInDb = Object.keys(db.colOf);
    let minIdx = Infinity, maxIdx = -1;
    days.forEach(d => {
      const i = db.keys.indexOf(d.key), row = db.values[i];
      codesInDb.forEach(code => {
        const col = db.colOf[code], pair = d.stocks[code];
        if (onlyBlank && !isMarginDbBlank_(row[col - 1]) && !isMarginDbBlank_(row[col])) return;
        row[col - 1] = pair ? pair[0] / 1000 : '-';
        row[col] = pair ? pair[1] / 1000 : '-';
      });
      minIdx = Math.min(minIdx, i);
      maxIdx = Math.max(maxIdx, i);
    });
    if (missing.length > 0 && missing[0] < lastKey) { minIdx = 0; maxIdx = db.keys.length - 1; } // 並べ直したので全部書く
    const rows = db.values.slice(minIdx, maxIdx + 1);
    const range = sheet.getRange(MARGIN_DB_FIRST_ROW + minIdx, 1, rows.length, db.lastCol);
    range.setValues(rows);
    sheet.getRange(MARGIN_DB_FIRST_ROW + minIdx, 1, rows.length, 1).setNumberFormat('yyyy/MM/dd');
    if (db.lastCol > 1) sheet.getRange(MARGIN_DB_FIRST_ROW + minIdx, 2, rows.length, db.lastCol - 1).setNumberFormat(MARGIN_DB_NUMBER_FORMAT);
  });
}

/**
 * 毎日の信用残を、ドライブの保存データ(株式情報_信用残データ)から信用残 DB に入れる。
 * opts: { fromKey(この日から。省略で MARGIN_DATA_START_DATE), onlyBlank(空いているセルがある日だけ・空いているセルだけ),
 *         onlyMissingRows(行が無い日だけ。毎日の自動更新用), deadlineMs(この時刻を過ぎたら止める) }
 * codes: 列を足す銘柄(当月の銘柄)。onlyBlank のときは、この銘柄の列で空いているセルを探す。
 * 戻り値: { status: 'done'|'timeup', nextKey(timeup のとき、続きの日), days(書いた日の数) }
 */
function fillMarginDbDaily_(codes, opts) {
  const o = opts || {};
  const deadline = o.deadlineMs || (Date.now() + RUN_TIME_LIMIT_MS);
  const today = new Date();
  today.setHours(0, 0, 0, 0);
  const db = readMarginDb_();
  const rowOf = {};
  if (db) db.keys.forEach((k, i) => { if (k) rowOf[k] = i; });
  const stockCodes = codes.filter(c => !isIndexCode_(c));
  const needs = key => {
    if (rowOf[key] === undefined) return true;
    if (o.onlyMissingRows) return false;
    if (!o.onlyBlank) return true;
    const row = db.values[rowOf[key]];
    return stockCodes.some(c => { const col = db.colOf[String(c)]; return !col || isMarginDbBlank_(row[col - 1]); });
  };
  const d = o.fromKey ? parseDateStr_(o.fromKey) : new Date(MARGIN_DATA_START_DATE);
  let batch = [], written = 0;
  const flush = () => { writeMarginDbDays_(batch, codes, o.onlyBlank); written += batch.length; batch = []; };
  for (; d < today; d.setDate(d.getDate() + 1)) {
    if (isJpMarketHoliday_(d)) continue;
    const key = marginDbKey_(d);
    if (Date.now() > deadline) {
      flush();
      return { status: 'timeup', nextKey: key, days: written };
    }
    if (!needs(key)) continue;
    const data = readMarginArchive_(key.replace(/-/g, ''));
    if (!data || !data.stocks) continue; // まだ保存していない日(公表前など)
    batch.push({ key: key, stocks: data.stocks });
    if (batch.length >= MARGIN_DB_DAY_BATCH) flush();
  }
  flush();
  return { status: 'done', days: written };
}

/** 過去のシートを埋めるときに Yahoo から取った分を信用残 DB にも入れる(失敗しても、シートを埋めるのは続ける) */
function saveWeeklyMarginToDb_(code, history, run) {
  try {
    writeMarginDb_({ [code]: history });
    run.marginDb = undefined; // 次は読み直す
  } catch (e) {
    console.log('信用残 DB に ' + code + ' を書けませんでした: ' + e.message);
  }
}

/** 銘柄を削除したとき: 信用残 DB の列(2列)も消す。消したら true */
function deleteStockFromMarginDb_(code) {
  const db = readMarginDb_();
  const col = db && db.colOf[String(code)];
  if (!col) return false;
  db.sheet.deleteColumns(col, 2);
  return true;
}
