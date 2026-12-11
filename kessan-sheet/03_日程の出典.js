/**
 * 会合・経済指標の日程の出典(「指数イベント」シートに足す日程を取りに行くページ)。
 * checkScheduleSources は、Google のサーバー(UrlFetchApp)から各ページが読めるかを確かめる(メニュー「出典の接続を確かめる」)。
 */

const SCHEDULE_SOURCES = [
  { name: 'FOMC', url: 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm', keyword: 'FOMC Meetings' },
  { name: '日銀会合', url: 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm', keyword: '金融政策決定会合' },
  { name: '日CPI(e-Stat)', url: 'https://www.e-stat.go.jp/release-calendar', keyword: '消費者物価指数' },
  { name: '米CPI(BLS)', url: 'https://www.bls.gov/schedule/news_release/cpi.htm', keyword: 'Consumer Price Index' },
  { name: '米CPI(US Inflation Calculator)', url: 'https://www.usinflationcalculator.com/inflation/consumer-price-index-release-schedule/', keyword: 'Reference Month' },
  { name: '米CPI(OMB 主要経済指標の公表予定 PDF)', url: 'https://www.whitehouse.gov/wp-content/uploads/2026/10/FY2027-PFEI.pdf', keyword: '' }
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
    const text = s.keyword ? res[i].getContentText() : ''; // 文字コードはレスポンスの指定に従う。PDF は中身を見ない
    const size = s.keyword ? text.length + '文字' : res[i].getBlob().getBytes().length + 'バイト';
    const found = !s.keyword || text.indexOf(s.keyword) !== -1;
    const ok = code === 200 && found;
    return (ok ? '○ ' : '× ') + s.name + ': ' + code + '、' + size +
      (code === 200 && !found ? '(「' + s.keyword + '」が見つからない)' : '');
  });
  const msg = 'Google のサーバーからの取得結果\n\n' + lines.join('\n');
  console.log(msg);
  return msg;
}
