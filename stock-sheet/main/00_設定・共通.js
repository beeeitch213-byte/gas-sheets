/**
 * 日本株 終値自動取得システム(プロジェクト: 株式情報) ― 設定・共通処理
 * ------------------------------------------------------------
 * 2026/10にメイン(株式情報)とDB(株式情報_DB、ライブラリStockLib)を1つのプロジェクトに統合した。
 * ファイル構成(Apps Scriptエディタ上で以下の順に並べる。00が先頭である必要がある):
 *   00_設定・共通      シート構成の定数、シート取得・PDF変換などの共通処理
 *   01_メニュー        「機能」メニュー、各ダイアログの呼び出し口、自動更新トリガーの設定
 *   02_銘柄操作        銘柄の追加・削除・並び替え、色の設定
 *   03_業種            業種情報の取得・設定
 *   04_終値・市場      終値・前日比・売買代金、市場ブロック(出来高・売買代金)、来月シート作成
 *   05_データベース・書式  データベースシート、スパークライン、書式の再適用
 *   06_信用残          JPX日次信用残(mtall.pdf)の解析と書き込み
 *   07_空売り集計      空売り集計シート
 *   08_投資部門別      投資部門別売買状況(T/V DB シート。前の名前は売買状況)
 *   09_チャート        ボタンチャート(ChartDialog)用のデータ組み立て
 *   10_決算情報        決算情報取得銘柄(決算評価のチャットの担当)
 *   11_過去シート連動  過去の月次シートを当月の銘柄・並び順に合わせる
 *   12_プログラム売買  プログラム売買・裁定取引(プログラムシート)
 *   13_米国株          米国株の月次シート(「{月}月{年}年_米」)
 *   共通_祝日          祝日(休場日)の判定。損益管理と共通(リポジトリの common/祝日.js を自動デプロイがコピーする)
 *
 * 【セットアップ】
 *  ・左メニュー「サービス」で Drive API と Google Sheets API を有効にする
 *  ・時間主導トリガー(設定済み。作り直すときはApps Scriptエディタの「トリガー」から手動で追加する):
 *      updateDailyClose            毎日16時台(大引け15:30後)
 *      updateMarketTradingValues   毎日17時台(商況プリント２(後場)16:10頃公表後)
 *      updateShortSellForToday     毎日18時台(空売り集計PDF 17:30頃公表後)
 *      updateMarginData            毎日19時台(日次信用残。直近分のドライブ保存も行う)
 *      updateJpxStatsForLatestWeek 毎日16時台(投資部門別。前の週の分は毎週第4営業日15:30掲載。掲載済みの未取得週だけ取得し、それ以外の日は何もしない)
 *      updateUsDailyClose          毎日7時台(米国株。米国の大引け(現地16:00=日本時間で冬6:00・夏5:00)のあと)
 *      updateProgramTrading        毎日17時台(プログラム売買・裁定取引。日ごとは毎営業日16時ごろ前々営業日分、週ごとは毎週第3営業日16時ごろ掲載。未取得の分だけ取得する)
 */

// ==== 設定項目 ====
const MAIN_SPREADSHEET_ID = '1WE6PgUNDmF-FkuidsgyRSaDKQXdkTngHZArOz1optZg'; // 通常は使わない(getMainSpreadsheetの予備)

const TEMPLATE_SHEET_NAME = 'TP JP';

const DB_SHEET_NAME = 'DB';

// 2026/12 にシートの名前を変えた(テンプレート → TP JP、データベース → DB、11月26年 → JP 11/26)。
// 「データ修正 → シート名を新しい形式にする」を実行するまでは、前の名前のシートも探す
const LEGACY_SHEET_NAMES_ = { 'TP JP': 'テンプレート', 'DB': 'データベース', 'T/V DB': '売買状況' };

/** 名前でシートを探す(無ければ前の名前でも探す) */
function getNamedSheet_(ss, name) {
  return ss.getSheetByName(name) || (LEGACY_SHEET_NAMES_[name] ? ss.getSheetByName(LEGACY_SHEET_NAMES_[name]) : null);
}

function isTemplateSheetName_(name) {
  return name === TEMPLATE_SHEET_NAME || name === LEGACY_SHEET_NAMES_[TEMPLATE_SHEET_NAME];
}

function isDbSheetName_(name) {
  return name === DB_SHEET_NAME || name === LEGACY_SHEET_NAMES_[DB_SHEET_NAME];
}

/** 日本株の月次シートの名前(例: JP 12/26 = 2026年12月) */
function jpMonthSheetName_(year, month) {
  return 'JP ' + month + '/' + String(year).slice(-2);
}

/**
 * 月次シート(JP・US)の並びの順位。大きいほど左(新しい月ほど左、同じ月は JP・US の順)。月次シートでなければ null
 */
function monthSheetRank_(name) {
  const jp = parseYearMonthFromSheetName(name), us = parseUsMonthSheetName_(name);
  const ym = jp || us;
  return ym ? (ym.year * 12 + ym.month) * 2 + (us ? 0 : 1) : null;
}

/**
 * 作った月次シートを決まった場所に動かす。月次シートは、ほかのシート(DB・T/V DB・TP JP・TP US・空売り集計・プログラムなど)の
 * 右に、新しい月ほど左で並ぶ(同じ月は JP・US の順)。自分より右に来る月次シートのうち一番左のもののすぐ左に置き、
 * そういうシートが無ければ、ほかの月次シートの右(月次シートが無ければ一番右)に置く。
 * タブの色はテンプレート(TP JP・TP US)と同じにする。
 */
function placeMonthSheet_(ss, sheet, template) {
  try {
    if (template) sheet.setTabColor(template.getTabColor()); // テンプレートに色が無ければ色も無し
  } catch (e) {} // 色を付けられなくても、シートは使える
  const rank = monthSheetRank_(sheet.getName());
  if (rank === null) return;
  const others = ss.getSheets().filter(s => s.getSheetId() !== sheet.getSheetId());
  const after = others.find(s => { const r = monthSheetRank_(s.getName()); return r !== null && r < rank; });
  let pos;
  if (after) {
    pos = after.getIndex(); // 動かす前の位置。自分がそれより右にいれば、そこに入るとそのシートが1つ右へずれる
    if (sheet.getIndex() < pos) pos -= 1;
  } else {
    const lastMonth = others.filter(s => monthSheetRank_(s.getName()) !== null).pop();
    pos = lastMonth ? lastMonth.getIndex() + (sheet.getIndex() < lastMonth.getIndex() ? 0 : 1) : ss.getNumSheets();
  }
  if (sheet.getIndex() === pos) return;
  try {
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(pos);
  } catch (e) {} // 並べ替えられなくても、シートは使える
}

/**
 * シートの名前を新しい形式にして、並べ直す(何度実行しても同じ結果になる)。
 *  名前: テンプレート → TP JP、データベース → DB、売買状況 → T/V DB、11月26年 → JP 11/26
 *  並び: DB → T/V DB → TP JP → TP US → ほかのシート(空売り集計・プログラムなど。今の順のまま)→ 月次シート(新しい月ほど左、同じ月は JP・US の順)
 * 数式・グラフの中のシート名は、シートの名前を変えると Google スプレッドシートが自動で直す。
 */
function renameSheetsToNewFormat() {
  const ss = getMainSpreadsheet();
  const state = readPastSyncState_();
  if (state && state.running) throw new Error('過去のシートを当月に合わせる処理が動いているため、終わってからもう一度実行してください');
  const renamed = [];
  const rename = (sheet, name) => {
    if (!sheet || sheet.getName() === name) return;
    if (ss.getSheetByName(name)) throw new Error('「' + name + '」シートがもうあるため、「' + sheet.getName() + '」の名前を変えられません');
    renamed.push(sheet.getName() + ' → ' + name);
    sheet.setName(name);
  };
  rename(ss.getSheetByName(LEGACY_SHEET_NAMES_[TEMPLATE_SHEET_NAME]), TEMPLATE_SHEET_NAME);
  rename(ss.getSheetByName(LEGACY_SHEET_NAMES_[DB_SHEET_NAME]), DB_SHEET_NAME);
  rename(ss.getSheetByName(LEGACY_SHEET_NAMES_[JPX_STATS_SHEET_NAME]), JPX_STATS_SHEET_NAME);
  ss.getSheets().forEach(sheet => {
    const m = sheet.getName().match(/^(\d+)月(\d+)年$/);
    if (m) rename(sheet, jpMonthSheetName_(2000 + parseInt(m[2], 10), parseInt(m[1], 10)));
  });

  // 並べ直す
  const sheets = ss.getSheets();
  const rankOf = s => monthSheetRank_(s.getName());
  const special = [DB_SHEET_NAME, JPX_STATS_SHEET_NAME, TEMPLATE_SHEET_NAME, US_TEMPLATE_SHEET_NAME];
  const others = sheets.filter(s => special.indexOf(s.getName()) === -1 && rankOf(s) === null);
  const months = sheets.filter(s => rankOf(s) !== null).sort((a, b) => rankOf(b) - rankOf(a));
  const wanted = special.map(n => ss.getSheetByName(n)).filter(s => s).concat(others, months);
  wanted.forEach((sheet, i) => {
    if (sheet.getIndex() === i + 1) return;
    ss.setActiveSheet(sheet);
    ss.moveActiveSheet(i + 1);
  });
  return (renamed.length > 0 ? 'シートの名前を変えました: ' + renamed.join('、') : 'シートの名前はもう新しい形式でした') + '。並びも直しました';
}

/** 前の形式の日本株の月次シートの名前(例: 12月26年) */
function legacyJpMonthSheetName_(year, month) {
  return month + '月' + String(year).slice(-2) + '年';
}

const STOCK_COL_WIDTH = 3;

const STOCK_START_COL = 12; // 通常銘柄はL列から(C〜K列はプライム/スタンダード/グロースの市場ブロックに固定で使う)

// 行構成: 5行目=見出し / 6〜36行目=日次の終値等(1日〜31日) / 38行目=信用残見出し / 39〜69行目=日次の信用残(1日〜31日)
const CLOSE_FIRST_ROW = 6;

const MARGIN_HEADER_ROW = 38; // 信用残の見出し行

const MARGIN_FIRST_ROW = 39;

const SHEET_DATA_MAX_ROW = 69;       // 当月シート・テンプレートの構造上、意味のあるデータが入りうる最終行

const DB_BACKFILL_YEARS = 3; // データベースに保持する過去データの年数

const RUN_TIME_LIMIT_MS = 4.5 * 60 * 1000; // 6分制限の手前で安全に止めるための実行時間上限

const MA_PERIOD = 25;

const CHART_DISPLAY_MONTHS = 6;      // チャート表示期間(月、通常銘柄のスパークライン用)

const CHART_DIALOG_HEIGHT = 820;     // 終値ボタンチャートのダイアログの高さ(px)

// ==== 市場ブロック(プライム/スタンダード/グロース。C:E・F:H・I:Kの3列ブロック) ====
// テンプレート・当月シートのC〜K列に固定配置。通常銘柄(3列ブロック)とは別枠として扱う。
//   日次行(6〜36行目): [出来高(百万株), 売買代金(10億円), 前日比(売買代金の前日比)]
//   信用残行(39〜69行目): [売残(千株), 買残(千株), 信用倍率]
const MARKET_VALUE_COL_WIDTH = 3;

const MARKET_VOLUME_OFFSET = 0;

const MARKET_VALUE_OFFSET = 1;

const MARKET_CHANGE_OFFSET = 2;

const MARKET_VALUE_ITEMS = [
  { code: '1001', name: 'プライム', col: 3 },
  { code: '1002', name: 'スタンダード', col: 6 },
  { code: '1003', name: 'グロース', col: 9 }
];

const HOLIDAY_LABEL = '休'; // 以前は休場日のセルにこの文字を入れていた(今は塗るだけ)。古いシートの判定にだけ使う

const HOLIDAY_COLOR = '#999999';

// 1回の実行の中では同じスプレッドシートを何度も開き直さないよう、最初に開いたものを使い回す
let mainSpreadsheetCache_ = null;

function getMainSpreadsheet() {
  if (!mainSpreadsheetCache_) {
    // このプロジェクトはスプレッドシートに紐付いているので、通常は getActiveSpreadsheet() で取得できる
    // (トリガー実行時も同じ)。念のため取得できない場合だけIDで開く。
    mainSpreadsheetCache_ = SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(MAIN_SPREADSHEET_ID);
  }
  return mainSpreadsheetCache_;
}

function columnToLetter(column) {
  let temp, letter = '';
  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }
  return letter;
}

/**
 * シート名(例: "9月26年")から年と月を抽出する
 */
function parseYearMonthFromSheetName(sheetName) {
  // 日本株の月次シート: JP 12/26(今の形式)か 12月26年(前の形式)。米国株(US 12/26)やほかのシートは null
  const match = String(sheetName).match(/^JP (\d{1,2})\/(\d{2})$/) || String(sheetName).match(/^(\d+)月(\d+)年$/);
  if (match) {
    const m = parseInt(match[1], 10);
    const yStr = match[2];
    const y = parseInt("20" + yStr, 10);
    return { year: y, month: m };
  }
  return null;
}

// ==== シート特定・日付ユーティリティ ====
function getTargetSheet(today) {
  const year = today.getFullYear(), month = today.getMonth() + 1;
  const ss = getMainSpreadsheet();
  return ss.getSheetByName(jpMonthSheetName_(year, month)) || ss.getSheetByName(legacyJpMonthSheetName_(year, month));
}

function getDaysInMonth(year, month) {
  return new Date(year, month, 0).getDate();
}

// ==== 日付指定更新(ダイアログから特定日・期間の終値・前日比を更新) ====

function parseDateStr_(dateStr) {
  const parts = String(dateStr).split('-').map(Number);
  return new Date(parts[0], parts[1] - 1, parts[2]);
}

// 祝日(休場日)の判定は、損益管理と共通の「共通_祝日.js」(リポジトリの common/祝日.js)の
// isJpHolidayOrYearEnd_ / isJpMarketHoliday_ を使う。

/**
 * 株式分割の補正係数を計算する。
 * YahooのチャートAPIは、過去の「終値」を直近までに起きた株式分割の比率に遡って調整して返すが、
 * 「出来高」は調整しない(発生当時の実株数のまま)。そのため分割発生日より前の日付について
 * 終値×出来高で売買代金を概算すると、分割後に取得し直した場合に実際より小さい値になってしまう。
 * この関数は、対象日より後(=対象日に対してYahooが遡って調整をかけた分)に発生した分割の比率を
 * すべて掛け合わせて返す。これを終値×出来高の結果に掛けることで実際の売買代金に戻す。
 */
function computeSplitCorrectionFactor_(targetDateStr, splits) {
  if (!splits || splits.length === 0) return 1;
  let factor = 1;
  splits.forEach(function (sp) {
    if (sp && sp.dateStr && sp.factor && sp.dateStr > targetDateStr) factor *= sp.factor;
  });
  return factor;
}

/**
 * 終値×出来高から、その日の概算売買代金を求め、10億円単位(十億円単位)に丸めて返す。
 * (セルに入る数値は「10億円の個数」。例: 12 → 120億円)
 * splitCorrectionFactorは、computeSplitCorrectionFactor_で求めた株式分割補正係数(省略時は1)。
 */
function roundTradingValueToOkuUnit_(close, volume, splitCorrectionFactor) {
  if (close === null || close === undefined || volume === null || volume === undefined) return null;
  const factor = splitCorrectionFactor || 1;
  return Math.round((close * volume * factor) / 1000000000);
}

/** PDFのBlobをGoogle ドキュメントに変換してテキストを取り出す(変換用ファイルは処理後に削除) */
function convertPdfBlobToText_(blob) {
  const resource = { name: 'temp_pdf_convert_' + new Date().getTime(), mimeType: MimeType.GOOGLE_DOCS };
  const file = Drive.Files.create(resource, blob, { convert: true });
  try {
    return DocumentApp.openById(file.id).getBody().getText();
  } finally {
    DriveApp.getFileById(file.id).setTrashed(true);
  }
}

function fetchPdfTextFromUrl_(url) {
  const response = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  if (response.getResponseCode() !== 200) return null;
  return convertPdfBlobToText_(response.getBlob());
}

function fetchPdfBytes_(url) {
  return pdfBytesFromResponse_(UrlFetchApp.fetch(url, { muteHttpExceptions: true }));
}

/**
 * PDFの応答からテキストを取り出す。自前のPDFパーサ(06_信用残のmtExtractPdfText_)で読み、
 * isReadable(text)がfalseならDrive変換で読み直す(Drive変換は一時ファイルの作成・削除で数秒かかるため、通常は使わない)。
 * PDFでない応答(404のページなど)はnull。
 */
function pdfResponseToText_(response, isReadable) {
  const bytes = pdfBytesFromResponse_(response);
  if (!bytes) return null;
  try {
    const text = mtExtractPdfText_(bytes);
    if (isReadable(text)) return text;
    Logger.log('PDFを自前の解析で読めなかったため、Drive変換で読み直します');
  } catch (e) {
    Logger.log('PDFの自前の解析に失敗したため、Drive変換で読み直します: ' + e);
  }
  return convertPdfBlobToText_(response.getBlob());
}

/** HTTPの応答がPDFならバイト列を返す(404のページなどPDFでなければnull) */
function pdfBytesFromResponse_(response) {
  if (!response || response.getResponseCode() !== 200) return null;
  const bytes = new Uint8Array(response.getContent()); // Javaのbyte(-128〜127)は0〜255に変換される
  if (bytes.length < 5 || String.fromCharCode(bytes[0], bytes[1], bytes[2], bytes[3]) !== '%PDF') return null;
  return bytes;
}