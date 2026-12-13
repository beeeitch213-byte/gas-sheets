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
  // 1・2回目(2026/12/13): Nasdaq の API はタイムアウト。IR ページは Samsung・Intel・KLA・AMD・Microsoft だけ読めて、ほかは 403。
  // 3回目: TradingView のスクリーナー(各社の次の決算日・時刻、前回の発表時刻をまとめて返す)を確かめる
  const tv = (market, tickers) => ({
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify({ symbols: { tickers: tickers }, columns: ['name', 'earnings_release_next_date', 'earnings_release_next_time', 'earnings_release_date', 'earnings_release_time'] })
  });
  const sources = [
    { name: 'TradingView(米国 18社)', url: 'https://scanner.tradingview.com/america/scan', keyword: '"totalCount"',
      options: tv('america', ['NASDAQ:NVDA', 'NYSE:TSM', 'NASDAQ:ASML', 'NASDAQ:MU', 'NASDAQ:AVGO', 'NASDAQ:MSFT', 'NASDAQ:GOOGL', 'NASDAQ:META', 'NASDAQ:AMZN',
        'NASDAQ:AMD', 'NASDAQ:INTC', 'NASDAQ:AMAT', 'NASDAQ:LRCX', 'NASDAQ:KLAC', 'NASDAQ:TXN', 'NASDAQ:ARM', 'NASDAQ:QCOM', 'NASDAQ:ANT']) },
    { name: 'TradingView(韓国 2社)', url: 'https://scanner.tradingview.com/korea/scan', keyword: '"totalCount"', options: tv('korea', ['KRX:005930', 'KRX:000660']) }
  ];
  const lines = sources.map(s => {
    const start = Date.now();
    let line;
    try {
      const res = UrlFetchApp.fetch(s.url, Object.assign({ muteHttpExceptions: true, followRedirects: true }, s.options || {}));
      const code = res.getResponseCode();
      const text = res.getContentText();
      const found = text.indexOf(s.keyword) !== -1;
      line = (code === 200 && found ? '○ ' : '× ') + code + '、' + text.length + '文字' + (code === 200 && !found ? '(「' + s.keyword + '」が見つからない)' : '');
      if (code === 200 && found) {
        // 何社分の次の決算日が入っていたか(例: NVDA 2027-02-24)
        const rows = JSON.parse(text).data || [];
        line += '(' + rows.length + '社: ' + rows.slice(0, 3).map(r => r.d[0] + ' ' + (r.d[1] ? Utilities.formatDate(new Date(r.d[1] * 1000), 'Asia/Tokyo', 'yyyy-MM-dd') : '-')).join('、') + ' …)';
      }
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
