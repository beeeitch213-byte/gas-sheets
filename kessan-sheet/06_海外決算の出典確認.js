/**
 * 調査用(一時): 海外決算の出典が Google のサーバーから読めるかを確かめる。
 * - SBI証券の決算発表スケジュール(外国株式・米国)のデータ(foreignData.do。ページが後から読み込む JSONP)
 * - マネックス証券の米国株決算カレンダー(ゲスト用のページ)
 * - TradingView のスクリーナー(取れたり 403 だったりするので、3回ずつ送って何回通るかを見る)
 * 結果を見て使う出典を決めたら、このファイルとメニューの項目は消す。
 */

const SBI_US_CALENDAR_DATA_URL = 'https://site0.sbisec.co.jp/marble/market/calendar/schedule/foreignData.do';

const MONEX_US_CALENDAR_URL = 'https://mst.monex.co.jp/mst/servlet/ITS/fi/FIClosingCalendarUSGuest?encodePrm=33nngahb2s7rojynpxy0t1brddf4tjvd4ui41ivxw23w4dyxz48e0leehhrx35b12h6gw4xstuqnhw3eur95rabsv2zp6hifzpxbhak5bqkxczyte9gt2p37mjb6c4nwhjfelht1qyz2md42at10qkp9dsxfyrtfipsza7ps1t6g0g5z8stx6zfvfjj62dhc0cmprabciun8ww4ush0920s09eymux6j5xnri13dxpqg75wgqd6rfz0a0xlo9fc5ab49b719zhwhwfwdvg&attrSrcKey=9899bb01bd4598e9b6';

function menuCheckOverseasSources() {
  const ui = SpreadsheetApp.getUi();
  try {
    ui.alert('海外決算の出典', checkOverseasSources_(), ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('確かめられませんでした: ' + e.message);
  }
}

function checkOverseasSources_() {
  const lines = [];
  // SBI: ティッカーで探し、発表日の新しい順の先頭2件(schDate・schTime は米国の日付・時刻、schFlg 0 は予定)
  ['NVDA', 'MSFT'].forEach(ticker => {
    try {
      const res = UrlFetchApp.fetch(SBI_US_CALENDAR_DATA_URL + '?dataKbn=info&ticker=' + ticker + '&sortOrder=2&sortTarget=1&callback=cb', { muteHttpExceptions: true });
      const code = res.getResponseCode();
      let detail = '';
      if (code === 200) {
        const text = res.getContentText('UTF-8');
        const data = JSON.parse(text.slice(text.indexOf('(') + 1, text.lastIndexOf(')')));
        detail = '(' + data.pager.dataList.filter(r => r.ticker === ticker).slice(0, 2)
          .map(r => r.schDate + ' ' + r.schTime + (r.schFlg === '0' ? ' 予定' : '')).join('、') + ')';
      }
      lines.push('SBI(' + ticker + '): ' + (code === 200 ? '○ ' : '× ') + code + detail);
    } catch (e) {
      lines.push('SBI(' + ticker + '): × ' + e.message);
    }
  });
  // マネックス: 応答と、ページの文字(タグを除く)の初めのほう
  try {
    const start = Date.now();
    const res = UrlFetchApp.fetch(MONEX_US_CALENDAR_URL, { muteHttpExceptions: true, followRedirects: true });
    const code = res.getResponseCode();
    let text = '';
    ['Shift_JIS', 'UTF-8'].some(cs => {
      text = res.getContentText(cs);
      return /決算|カレンダー/.test(text);
    });
    const plain = text.replace(/<script[\s\S]*?<\/script>|<style[\s\S]*?<\/style>/gi, ' ').replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ');
    const at = plain.search(/NVDA|MU |エヌビディア|マイクロン|発表日/);
    lines.push('マネックス: ' + (code === 200 ? '○ ' : '× ') + code + '、' + text.length + '文字(' + Math.round((Date.now() - start) / 1000) + '秒)');
    lines.push('  中身: ' + plain.slice(Math.max(0, at), Math.max(0, at) + 300));
  } catch (e) {
    lines.push('マネックス: × ' + e.message);
  }
  // TradingView: 3回ずつ
  [['america', ['NASDAQ:NVDA', 'NASDAQ:MU']], ['global', ['KRX:005930']]].forEach(([market, tickers]) => {
    const codes = [];
    for (let i = 0; i < 3; i++) {
      try {
        codes.push(UrlFetchApp.fetch(OVERSEAS_EARNINGS_URL + market + '/scan', {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true,
          payload: JSON.stringify({ symbols: { tickers: tickers }, columns: ['earnings_release_next_date'] })
        }).getResponseCode());
      } catch (e) {
        codes.push('エラー');
      }
      if (i < 2) Utilities.sleep(2000);
    }
    lines.push('TradingView(' + market + '): ' + codes.join(' / '));
  });
  const msg = 'Google のサーバーからの取得結果\n\n' + lines.join('\n');
  console.log(msg);
  return msg;
}
