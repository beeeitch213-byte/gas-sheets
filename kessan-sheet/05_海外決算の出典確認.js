/**
 * 調査用(一時): 海外の決算日程の出典が Google のサーバーから読めるかを確かめる。
 * 結果を見て使う出典を決めたら、このファイルとメニューの項目は消す。
 */

function menuCheckEarningsSources() {
  const ui = SpreadsheetApp.getUi();
  try {
    ui.alert('海外決算の出典', checkEarningsSources_(), ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('確かめられませんでした: ' + e.message + '\n(途中までの結果はシート「_出典確認」にあります)');
  }
}

// 応答が返らない出典があると実行時間の上限(6分)を超えるので、結果は1つ取るごとにシート「_出典確認」に書く
function checkEarningsSources_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('_出典確認') || ss.insertSheet('_出典確認');
  sheet.clear();
  sheet.appendRow(['出典', '結果', '秒', 'URL']);
  // Nasdaq の決算カレンダー API は Google のサーバーからだとタイムアウトしたので外した(2026/12/13)
  const sources = [
    { name: 'Samsung IR(決算の予定)', url: 'https://www.samsung.com/global/ir/ir-events-presentations/events/', keyword: 'Earnings Conference Call' },
    { name: 'AMD IR(IR カレンダー)', url: 'https://ir.amd.com/news-events/ir-calendar', keyword: 'Earnings' },
    { name: 'Intel IR(IR カレンダー)', url: 'https://www.intc.com/news-events/ir-calendar', keyword: 'Earnings' },
    { name: 'KLA IR(IR カレンダー)', url: 'https://ir.kla.com/news-events/ir-calendar', keyword: 'Earnings' },
    { name: 'Microsoft IR(イベント)', url: 'https://www.microsoft.com/en-us/investor/events/default', keyword: 'Earnings' },
    { name: 'TSMC IR(四半期決算)', url: 'https://investor.tsmc.com/english/quarterly-results', keyword: 'Conference' },
    { name: 'ASML IR(決算の予定)', url: 'https://www.asml.com/en/investors/financial-calendar', keyword: 'results' },
    { name: 'SK hynix IR', url: 'https://www.skhynix.com/ir/UI-FR-IR07/', keyword: 'Earnings' }
  ];
  const lines = sources.map(s => {
    const start = Date.now();
    let line;
    try {
      const res = UrlFetchApp.fetch(s.url, { muteHttpExceptions: true, followRedirects: true });
      const code = res.getResponseCode();
      const text = res.getContentText();
      const found = text.indexOf(s.keyword) !== -1;
      line = (code === 200 && found ? '○ ' : '× ') + code + '、' + text.length + '文字' + (code === 200 && !found ? '(「' + s.keyword + '」が見つからない)' : '');
    } catch (e) {
      line = '× ' + e.message;
    }
    const sec = Math.round((Date.now() - start) / 1000);
    sheet.appendRow([s.name, line, sec, s.url]);
    SpreadsheetApp.flush();
    return s.name + ': ' + line + '(' + sec + '秒)';
  });
  const msg = 'Google のサーバーからの取得結果\n\n' + lines.join('\n');
  console.log(msg);
  return msg;
}
