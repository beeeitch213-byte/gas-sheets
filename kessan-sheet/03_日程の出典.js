/**
 * 会合・経済指標の日程の出典(「指数イベント」シートに足す日程を取りに行くページ)。
 * checkScheduleSources は、Google のサーバー(UrlFetchApp)から各ページが読めるかを確かめる(メニュー「出典の接続を確かめる」)。
 */

const SCHEDULE_SOURCES = [
  { name: 'FOMC', url: 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm', keyword: 'FOMC Meetings' },
  { name: '日銀会合', url: 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm', keyword: '金融政策決定会合' },
  { name: '日CPI(e-Stat)', url: 'https://www.e-stat.go.jp/release-calendar', keyword: '消費者物価指数' },
  { name: '日CPI(統計局)', url: 'https://www.stat.go.jp/data/cpi/index.html', keyword: '消費者物価指数' },
  { name: '米CPI(BLS)', url: 'https://www.bls.gov/schedule/news_release/cpi.htm', keyword: 'Consumer Price Index' },
  { name: '米CPI(BLS カレンダー)', url: 'https://www.bls.gov/schedule/news_release/bls.ics', keyword: 'Consumer Price Index' }
];

function menuCheckScheduleSources() {
  SpreadsheetApp.getActive().toast('確かめています…', '決算予定', 60);
  SpreadsheetApp.getUi().alert(checkScheduleSources());
}

function checkScheduleSources() {
  const reqs = SCHEDULE_SOURCES.map(s => ({ url: s.url, muteHttpExceptions: true, followRedirects: true }));
  let res;
  try {
    res = UrlFetchApp.fetchAll(reqs);
  } catch (e) {
    return '取得に失敗しました: ' + (e && e.message || e);
  }
  const lines = SCHEDULE_SOURCES.map((s, i) => {
    const code = res[i].getResponseCode();
    const text = res[i].getContentText(); // 文字コードはレスポンスの指定に従う
    const ok = code === 200 && text.indexOf(s.keyword) !== -1;
    return (ok ? '○ ' : '× ') + s.name + ': ' + code + '、' + text.length + '文字' +
      (code === 200 ? (text.indexOf(s.keyword) !== -1 ? '' : '(「' + s.keyword + '」が見つからない)') : '');
  });
  const msg = 'Google のサーバーからの取得結果\n\n' + lines.join('\n');
  console.log(msg);
  return msg;
}
