// ==== 決算予定: スマホ用の画像(iPhone 17e の画面 1170×2532 ピクセル) ====
// 月のシートを作るときに、スマホ用のデータ(日ごとの印と発表)を隠しシート「_スマホ用データ」に残しておく。
// メニュー「スマホ用の画像を作る」で小さな画面(スマホ画像Dialog.html)を開き、ブラウザの中で縦長のカレンダーを描いて
// PNG にし、ドライブのフォルダ「決算予定_スマホ」に保存する(同じ名前の古い画像はゴミ箱に移す)。

const PHONE_DATA_SHEET_NAME = '_スマホ用データ';
const PHONE_IMAGE_FOLDER_NAME = '決算予定_スマホ';

/** 月のシートのスマホ用データを隠しシートに残す(A列 = シート名、B列 = JSON) */
function savePhoneData_(ss, sheetName, data) {
  let sheet = ss.getSheetByName(PHONE_DATA_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(PHONE_DATA_SHEET_NAME, ss.getSheets().length);
    sheet.hideSheet();
  }
  const json = JSON.stringify(data);
  const names = sheet.getLastRow() > 0 ? sheet.getRange(1, 1, sheet.getLastRow(), 1).getDisplayValues().map(r => r[0]) : [];
  const row = names.indexOf(sheetName) + 1 || names.length + 1;
  sheet.getRange(row, 1, 1, 2).setNumberFormat('@').setValues([[sheetName, json]]);
}

function readPhoneData_(ss, sheetName) {
  const sheet = ss.getSheetByName(PHONE_DATA_SHEET_NAME);
  if (!sheet || sheet.getLastRow() === 0) return null;
  const rows = sheet.getRange(1, 1, sheet.getLastRow(), 2).getValues();
  const hit = rows.find(r => String(r[0]) === sheetName);
  return hit ? JSON.parse(hit[1]) : null;
}

/** メニュー: 開いている月のシート(月のシートでなければ一番新しい月)のスマホ用の画像を作る */
function menuMakePhoneImage() {
  const ss = SpreadsheetApp.getActive();
  const ui = SpreadsheetApp.getUi();
  const isMonth = name => /^\d{4}年\d{1,2}月$/.test(name);
  let sheetName = ss.getActiveSheet().getName();
  if (!isMonth(sheetName)) {
    const first = ss.getSheets().map(s => s.getName()).find(isMonth);
    if (!first) {
      ui.alert('月のシートがありません。先に予定を作ってください');
      return;
    }
    sheetName = first;
  }
  const data = readPhoneData_(ss, sheetName);
  if (!data) {
    ui.alert(sheetName + 'のスマホ用データがありません。「今月の予定を作り直す」などで、このシートを作り直してから押してください');
    return;
  }
  const t = HtmlService.createTemplateFromFile('スマホ画像Dialog');
  t.dataJson = JSON.stringify({ sheetName: sheetName, data: data }).replace(/</g, '\\u003c');
  // 画像はブラウザの中でしか描けないので、小さなダイアログを出して描き、保存したら自動で閉じる(結果は右下の通知)
  ui.showModalDialog(t.evaluate().setWidth(280).setHeight(70), 'スマホ用の画像');
}

/**
 * ダイアログから呼ぶ: PNG(base64)をドライブのフォルダに保存する。
 * 同じ名前の古い画像はゴミ箱に移し、右下に「保存しました」と出す。戻り値: { folderUrl, files: [{ name, url }] }
 */
function savePhoneImages(sheetName, pngBase64List) {
  if (!/^\d{4}年\d{1,2}月$/.test(sheetName) || !Array.isArray(pngBase64List) || pngBase64List.length === 0 || pngBase64List.length > 10) {
    throw new Error('画像のデータが正しくありません');
  }
  const folders = DriveApp.getFoldersByName(PHONE_IMAGE_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHONE_IMAGE_FOLDER_NAME);
  const files = pngBase64List.map((b64, i) => {
    const name = '決算予定_' + sheetName + (pngBase64List.length > 1 ? '_' + (i + 1) : '') + '.png';
    const old = folder.getFilesByName(name);
    while (old.hasNext()) old.next().setTrashed(true);
    const file = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'image/png', name));
    return { name: name, url: file.getUrl() };
  });
  // 前に作ったときより枚数が減ったら、余った古い画像もゴミ箱に移す
  for (let i = pngBase64List.length + 1; i <= 10; i++) {
    const old = folder.getFilesByName('決算予定_' + sheetName + '_' + i + '.png');
    while (old.hasNext()) old.next().setTrashed(true);
  }
  if (pngBase64List.length > 1) {
    const single = folder.getFilesByName('決算予定_' + sheetName + '.png');
    while (single.hasNext()) single.next().setTrashed(true);
  } else {
    const one = folder.getFilesByName('決算予定_' + sheetName + '_1.png');
    while (one.hasNext()) one.next().setTrashed(true);
  }
  SpreadsheetApp.getActiveSpreadsheet().toast('保存しました', '決算予定', 5);
  return { folderUrl: folder.getUrl(), files: files };
}
