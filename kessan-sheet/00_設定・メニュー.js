// ==== 決算予定: 設定・メニュー ====
// 「決算情報」ファイルの「決算情報取得銘柄」シートの銘柄について、月ごとの決算発表スケジュールを
// このファイル(決算予定)に月ごとのシート(例: 2027年1月)で作る。上にカレンダー、下に一覧と注意書き。
// - 発表日: JPX の「決算発表予定日」(Excel)。載っていなければ SBI 証券の決算発表スケジュール
// - 予定時刻: SBI 証券の予定時刻(前年同期に決算短信が出た時刻)
// - 祝日・休場日: 共通_祝日.js(内閣府の CSV。自動デプロイが common/祝日.js をコピーする)
// - 指数イベント: このファイルの「指数イベント」シート(MSCI・日経225 の定期見直し)
// 時間主導トリガー(Apps Script エディタの「トリガー」から手動で追加する):
// - createNextMonthKessanSchedule: 毎月28日 17〜18時(来月のシートを作る)

const KESSAN_INFO_FILE_ID_DEFAULT = '1ZfDML_TIX4O84sVNVNjEruLSiKDl3MY03oShkbCfbMA'; // 「決算情報」

const KESSAN_INFO_FILE_ID_KEY = 'KESSAN_INFO_SPREADSHEET_ID'; // スクリプトプロパティにあればそちらを使う

const KESSAN_TARGET_SHEET_NAME = '決算情報取得銘柄';

const KESSAN_TARGET_FIRST_ROW = 3; // 1行目=最終更新日時、2行目=見出し

const INDEX_EVENT_SHEET_NAME = '指数イベント';

const KESSAN_TIME_ZONE = 'Asia/Tokyo';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('決算予定')
    .addItem('来月の予定を作る', 'menuCreateNextMonth')
    .addItem('今月の予定を作り直す', 'menuCreateThisMonth')
    .addItem('月を指定して作る…', 'menuCreateAnyMonth')
    .addToUi();
}

function menuCreateNextMonth() {
  const ym = shiftMonth_(new Date(), 1);
  runFromMenu_(() => buildKessanMonth_(ym.year, ym.month));
}

function menuCreateThisMonth() {
  const ym = shiftMonth_(new Date(), 0);
  runFromMenu_(() => buildKessanMonth_(ym.year, ym.month));
}

function menuCreateAnyMonth() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('月を指定して作る', '年と月を「2027/1」の形で入れてください', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const m = res.getResponseText().trim().match(/^(\d{4})\s*[\/年\-]\s*(\d{1,2})\s*月?$/);
  if (!m || +m[2] < 1 || +m[2] > 12) {
    ui.alert('「2027/1」の形で入れてください');
    return;
  }
  runFromMenu_(() => buildKessanMonth_(+m[1], +m[2]));
}

/** 時間主導トリガー用: 来月のシートを作る(毎月28日) */
function createNextMonthKessanSchedule() {
  const ym = shiftMonth_(new Date(), 1);
  console.log(buildKessanMonth_(ym.year, ym.month));
}

function runFromMenu_(fn) {
  const ss = SpreadsheetApp.getActive();
  ss.toast('作成中です(30秒ほどかかります)…', '決算予定', 60);
  try {
    SpreadsheetApp.getUi().alert(fn());
  } catch (e) {
    console.error(e && e.stack || e);
    SpreadsheetApp.getUi().alert('作成に失敗しました: ' + (e && e.message || e));
  }
}

/** date の月から n か月後の {year, month}(month は 1〜12) */
function shiftMonth_(date, n) {
  const d = new Date(date.getFullYear(), date.getMonth() + n, 1);
  return { year: d.getFullYear(), month: d.getMonth() + 1 };
}

function pad2_(n) {
  return ('0' + n).slice(-2);
}

/** Date(スクリプトのタイムゾーン=東京)を 'yyyy-MM-dd' にする */
function kessanDateKey_(date) {
  return date.getFullYear() + '-' + pad2_(date.getMonth() + 1) + '-' + pad2_(date.getDate());
}
