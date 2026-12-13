/**
 * 調査用(一時): 海外の決算日程の出典が Google のサーバーから読めるかを確かめる。
 * 結果を見て使う出典を決めたら、このファイルとメニューの項目は消す。
 */

function earningsCheckDate_(daysAhead) {
  const d = new Date();
  d.setDate(d.getDate() + daysAhead);
  while (d.getDay() === 0 || d.getDay() === 6) d.setDate(d.getDate() + 1);
  return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');
}

function menuCheckEarningsSources() {
  const ui = SpreadsheetApp.getUi();
  try {
    ui.alert('海外決算の出典', checkEarningsSources_(), ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('確かめられませんでした: ' + e.message);
  }
}

function checkEarningsSources_() {
  const browser = { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36', 'Accept': 'application/json, text/plain, */*' };
  const day = earningsCheckDate_(45); // 1〜2か月先の予定が載っているかを見る
  const sources = [
    { name: 'Nasdaq 決算カレンダー(' + day + ')', url: 'https://api.nasdaq.com/api/calendar/earnings?date=' + day, keyword: '"rows"' },
    { name: 'Nasdaq 決算カレンダー(ブラウザのふり)', url: 'https://api.nasdaq.com/api/calendar/earnings?date=' + day, keyword: '"rows"', headers: browser },
    { name: 'Nasdaq 銘柄ごとの決算日(TSM)', url: 'https://api.nasdaq.com/api/analyst/TSM/earnings-date', keyword: 'reportText', headers: browser },
    { name: 'Samsung IR(決算の予定)', url: 'https://www.samsung.com/global/ir/ir-events-presentations/events/', keyword: 'Earnings Conference Call' },
    { name: 'TSMC IR(四半期決算)', url: 'https://investor.tsmc.com/english/quarterly-results', keyword: 'Conference' },
    { name: 'ASML IR(決算の予定)', url: 'https://www.asml.com/en/investors/financial-calendar', keyword: 'results' },
    { name: 'SK hynix IR', url: 'https://www.skhynix.com/ir/UI-FR-IR07/', keyword: 'Earnings' }
  ];
  const res = UrlFetchApp.fetchAll(sources.map(s => ({ url: s.url, muteHttpExceptions: true, followRedirects: true, headers: s.headers || {} })));
  const lines = sources.map((s, i) => {
    const code = res[i].getResponseCode();
    const text = res[i].getContentText();
    const found = text.indexOf(s.keyword) !== -1;
    let extra = '';
    if (code === 200 && s.keyword === '"rows"') {
      try {
        const rows = ((JSON.parse(text).data || {}).rows) || [];
        extra = '(' + rows.length + '社)';
      } catch (e) { extra = '(JSON ではない)'; }
    }
    return (code === 200 && found ? '○ ' : '× ') + s.name + ': ' + code + '、' + text.length + '文字' + extra +
      (code === 200 && !found ? '(「' + s.keyword + '」が見つからない)' : '');
  });
  const msg = 'Google のサーバーからの取得結果\n\n' + lines.join('\n');
  console.log(msg);
  return msg;
}
