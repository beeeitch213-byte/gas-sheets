// ==== 決算予定: 設定・メニュー ====
// このファイルの「決算情報取得銘柄」シート(株式情報の「機能 → 決算情報取得銘柄」が書き出す)の銘柄について、月ごとの決算発表スケジュールを
// このファイル(決算予定)に月ごとのシート(例: 2027年1月)で作る。上にカレンダー、下に一覧と注意書き。
// - 発表日: JPX の「決算発表予定日」(Excel)。載っていなければ SBI 証券の決算発表スケジュール
// - 予定時刻: SBI 証券の予定時刻(前年同期に決算短信が出た時刻)
// - 祝日・休場日: 共通_祝日.js(内閣府の CSV。自動デプロイが common/祝日.js をコピーする)
// - 指数イベント: このファイルの「指数イベント」シート(MSCI・日経225 の定期見直し)
// - 海外決算: 米国の半導体株に効く海外企業の決算(TradingView。05_海外決算.js)
// 時間主導トリガー(Apps Script エディタの「トリガー」から手動で追加する):
// - createNextMonthKessanSchedule: 毎月28日 17〜18時(来月のシートを作る)

const KESSAN_TARGET_SHEET_NAME = '決算情報取得銘柄';

const KESSAN_TARGET_FIRST_ROW = 3; // 1行目=最終更新日時、2行目=見出し(株式情報の 10_決算情報.js と同じ)

const INDEX_EVENT_SHEET_NAME = '指数イベント';

const KESSAN_TIME_ZONE = 'Asia/Tokyo';

function onOpen() {
  SpreadsheetApp.getUi().createMenu('決算予定')
    .addItem('来月の予定を作る', 'menuCreateNextMonth')
    .addItem('今月の予定を作り直す', 'menuCreateThisMonth')
    .addItem('月を指定して作る…', 'menuCreateAnyMonth')
    .addSeparator()
    .addItem('スマホ用の画像を作る', 'menuMakePhoneImage')
    .addSeparator()
    .addItem('会合・経済指標の日程を取り込む', 'menuUpdateMacroEvents')
    .addItem('海外決算の出典を確かめる(調査用)', 'menuCheckOverseasSources')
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
    // 結果は右下の通知で知らせる(OK を押さなくてよいように)。注意はカレンダーの下の注意書きにも出ている
    const parts = String(fn()).split('\n\n注意:');
    ss.toast(parts[0] + (parts.length > 1 ? '\n注意があります(カレンダーの下の注意書きを見てください)' : ''), '決算予定', 10);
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
