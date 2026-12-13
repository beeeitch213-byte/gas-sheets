// ==== 決算予定: 海外決算(米国の半導体株に効く海外企業の決算) ====
/**
 * 出典は TradingView のスクリーナー(scanner.tradingview.com)。公式に公開された API ではないので、仕様が変わると取れなくなる。
 * 取るもの: 次の決算日(earnings_release_next_date)と時刻の区分(earnings_release_next_time: 1=引け後、-1=寄り前、0=不明)、
 * 前回の発表日時(earnings_release_date)。どれも UNIX 時間(秒)。
 * - 次の決算日がまだ会社から出ていないときは、日付は TradingView の予想で、時刻は 12:00(UTC)の仮の値・区分 0 になる。
 *   そのときは「(予定)」を付け、時刻は前回の発表の、その会社の地元の時刻から目安(「頃」)を出す(夏時間も考える)。
 * - 日付が決まっていて時刻も出ていれば(例: Micron 2026/12/17 16:01 米国東部)、その時刻を使う。
 * - 前回の発表もその月なら入れる(月の途中で作り直したときに消えないように)。
 * カレンダーには日本時間の日付・時刻で入れる(米国の引け後の発表は日本の翌朝)。
 * Google のサーバーからは、通ったり 403 で断られたりする(2026/12/13 に確かめた。同じ送り方でも結果が変わる)。
 * 韓国の市場(korea)は 403 が続いたので、韓国の2社は全市場(global)から取る。
 */

const OVERSEAS_EARNINGS_URL = 'https://scanner.tradingview.com/';

// zone: その会社が決算を出す地元のタイムゾーン(前回の時刻から次の時刻の目安を出すのに使う)
// listed: 上場日。これより前の「前回の発表」は使わない(上場前のデータが入っていることがあるため)
const OVERSEAS_EARNINGS = [
  { ticker: 'NASDAQ:NVDA', name: 'NVIDIA', zone: 'America/New_York' },
  { ticker: 'NYSE:TSM', name: 'TSMC', zone: 'Asia/Taipei' },
  { ticker: 'NASDAQ:ASML', name: 'ASML', zone: 'Europe/Amsterdam' },
  { ticker: 'NASDAQ:MU', name: 'Micron', zone: 'America/New_York' },
  { ticker: 'NASDAQ:AVGO', name: 'Broadcom', zone: 'America/New_York' },
  { ticker: 'NASDAQ:MSFT', name: 'Microsoft', zone: 'America/New_York' },
  { ticker: 'NASDAQ:GOOGL', name: 'Alphabet', zone: 'America/New_York' },
  { ticker: 'NASDAQ:META', name: 'Meta', zone: 'America/New_York' },
  { ticker: 'NASDAQ:AMZN', name: 'Amazon', zone: 'America/New_York' },
  { ticker: 'NASDAQ:AMD', name: 'AMD', zone: 'America/New_York' },
  { ticker: 'NASDAQ:INTC', name: 'Intel', zone: 'America/New_York' },
  { ticker: 'NASDAQ:AMAT', name: 'AMAT', zone: 'America/New_York' },
  { ticker: 'NASDAQ:LRCX', name: 'Lam', zone: 'America/New_York' },
  { ticker: 'NASDAQ:KLAC', name: 'KLA', zone: 'America/New_York' },
  { ticker: 'NASDAQ:TXN', name: 'TI', zone: 'America/New_York' },
  { ticker: 'NASDAQ:ARM', name: 'Arm', zone: 'America/New_York' },
  { ticker: 'NASDAQ:QCOM', name: 'Qualcomm', zone: 'America/New_York' },
  { ticker: 'NASDAQ:ANT', name: 'Anthropic', zone: 'America/New_York', listed: '2026-11-19' },
  { ticker: 'KRX:005930', name: 'Samsung', zone: 'Asia/Seoul' },
  { ticker: 'KRX:000660', name: 'SK hynix', zone: 'Asia/Seoul' }
];

// TradingView は Google のサーバーから 403 になることがある(送るたびに通ったり断られたりする)ので、
// 断られたら少し待って送り直し、それでも取れなければ、前に取れたときの値(隠しシート「_海外決算データ」)を使う
const OVERSEAS_FETCH_TRIES = 3;
const OVERSEAS_CACHE_SHEET_NAME = '_海外決算データ'; // A=ティッカー、B=会社、C=次の決算日(UNIX秒)、D=時刻の区分、E=前回の発表(UNIX秒)、F=取った日時

/**
 * 海外決算の発表を日本時間で返す。
 * 戻り値: { releases: [{date: 'yyyy-MM-dd'(日本時間), time: 'H:mm' または '未定', approx(時刻は目安), estimated(日付は予想), name, symbol}], warnings: [文字列] }
 */
function fetchOverseasEarnings_(ss) {
  const columns = ['earnings_release_next_date', 'earnings_release_next_time', 'earnings_release_date'];
  const groups = [
    { market: 'america', list: OVERSEAS_EARNINGS.filter(c => c.ticker.indexOf('KRX:') !== 0) },
    { market: 'global', list: OVERSEAS_EARNINGS.filter(c => c.ticker.indexOf('KRX:') === 0) }
  ];
  const cache = readOverseasCache_(ss);
  const fetchedAt = Utilities.formatDate(new Date(), KESSAN_TIME_ZONE, 'yyyy/MM/dd HH:mm');
  const releases = [], warnings = [], stale = {}, missing = [], fresh = {};
  groups.forEach(g => {
    let rows = null, error = '';
    for (let i = 0; i < OVERSEAS_FETCH_TRIES && !rows; i++) {
      if (i > 0) Utilities.sleep(2000);
      try {
        const res = UrlFetchApp.fetch(OVERSEAS_EARNINGS_URL + g.market + '/scan', {
          method: 'post', contentType: 'application/json', muteHttpExceptions: true,
          payload: JSON.stringify({ symbols: { tickers: g.list.map(c => c.ticker) }, columns: columns })
        });
        if (res.getResponseCode() !== 200) throw new Error('HTTP ' + res.getResponseCode());
        rows = JSON.parse(res.getContentText()).data || [];
      } catch (e) {
        error = e.message;
      }
    }
    if (rows) {
      error = 'TradingView の一覧に無い';
      rows.forEach(r => {
        if (r.d && r.d[0]) {
          cache[r.s] = { next: r.d[0], kind: r.d[1] || 0, last: r.d[2] || 0, at: fetchedAt };
          fresh[r.s] = true;
        }
      });
    }
    g.list.forEach(c => {
      const v = cache[c.ticker];
      if (!v) {
        missing.push(c.name);
        return;
      }
      if (!fresh[c.ticker]) {
        const key = error + '\t' + v.at;
        (stale[key] = stale[key] || []).push(c.name);
      }
      releases.push.apply(releases, overseasReleasesOf_(c, v.next, v.kind, v.last));
    });
  });
  if (Object.keys(fresh).length > 0) writeOverseasCache_(ss, cache);
  Object.keys(stale).forEach(k => {
    const p = k.split('\t');
    warnings.push('海外決算(' + stale[k].join('・') + ')は TradingView から取れなかった(' + p[0] + ')ので、' + p[1] + ' に取った日程を使っています');
  });
  if (missing.length > 0) warnings.push('海外決算(' + missing.join('・') + ')の日程を TradingView から取れませんでした(前に取った日程もありません)');
  return { releases: releases, warnings: warnings };
}

/** 隠しシート「_海外決算データ」を { ティッカー: {next, kind, last, at} } で読む */
function readOverseasCache_(ss) {
  const sheet = ss.getSheetByName(OVERSEAS_CACHE_SHEET_NAME);
  const out = {};
  if (!sheet || sheet.getLastRow() < 2) return out;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues().forEach(r => {
    if (r[0] && +r[2]) out[String(r[0])] = { next: +r[2], kind: +r[3] || 0, last: +r[4] || 0, at: String(r[5]) };
  });
  return out;
}

function writeOverseasCache_(ss, cache) {
  let sheet = ss.getSheetByName(OVERSEAS_CACHE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(OVERSEAS_CACHE_SHEET_NAME, ss.getSheets().length);
    sheet.hideSheet();
  }
  const names = {};
  OVERSEAS_EARNINGS.forEach(c => { names[c.ticker] = c.name; });
  const rows = Object.keys(cache).filter(t => names[t]).map(t => [t, names[t], cache[t].next, cache[t].kind, cache[t].last, cache[t].at]);
  sheet.clearContents();
  sheet.getRange(1, 1, 1, 6).setValues([['ティッカー', '会社', '次の決算日(UNIX秒)', '時刻の区分', '前回の発表(UNIX秒)', '取った日時']]);
  if (rows.length > 0) sheet.getRange(2, 1, rows.length, 6).setNumberFormat('@').setValues(rows.map(r => r.map(String)));
}

/** 1社分: 次の決算(と前回の決算)を日本時間にする */
function overseasReleasesOf_(company, nextSec, nextKind, lastSec) {
  const out = [];
  const symbol = company.ticker.split(':')[1];
  const last = lastSec ? new Date(lastSec * 1000) : null;
  const lastUsable = last && !(company.listed && Utilities.formatDate(last, company.zone, 'yyyy-MM-dd') < company.listed);
  if (lastUsable) {
    out.push({ date: Utilities.formatDate(last, KESSAN_TIME_ZONE, 'yyyy-MM-dd'), time: Utilities.formatDate(last, KESSAN_TIME_ZONE, 'H:mm'),
      approx: false, estimated: false, name: company.name, symbol: symbol });
  }
  const next = new Date(nextSec * 1000);
  // 時刻が仮の値(12:00 UTC)なら、日付だけを使う
  const placeholder = Utilities.formatDate(next, 'UTC', 'HH:mm:ss') === '12:00:00';
  const release = { estimated: placeholder && !nextKind, name: company.name, symbol: symbol };
  if (!placeholder) {
    out.push(Object.assign(release, { date: Utilities.formatDate(next, KESSAN_TIME_ZONE, 'yyyy-MM-dd'), time: Utilities.formatDate(next, KESSAN_TIME_ZONE, 'H:mm'), approx: false }));
    return out;
  }
  const day = Utilities.formatDate(next, 'UTC', 'yyyy-MM-dd'); // 地元の日付
  if (!lastUsable) {
    // 時刻の目安が無いときは、地元の日付のまま「未定」にする(米国の引け後なら日本では翌朝になる)
    out.push(Object.assign(release, { date: day, time: '未定', approx: false }));
    return out;
  }
  // 前回の地元の時刻を、次の日付に当てはめる(5分単位に切り捨て)
  const hm = Utilities.formatDate(last, company.zone, 'HH:mm').split(':');
  const minutes = +hm[0] * 60 + Math.floor(+hm[1] / 5) * 5;
  const at = zonedTimeToDate_(day, minutes, company.zone);
  out.push(Object.assign(release, { date: Utilities.formatDate(at, KESSAN_TIME_ZONE, 'yyyy-MM-dd'), time: Utilities.formatDate(at, KESSAN_TIME_ZONE, 'H:mm'), approx: true }));
  return out.filter((r, i) => out.findIndex(x => x.date === r.date) === i); // 発表のあと、次の決算日がまだ前回のままのとき
}

/** タイムゾーン zone の dayKey('yyyy-MM-dd')の minutes 分(0時から)を Date にする(夏時間も考える) */
function zonedTimeToDate_(dayKey, minutes, zone) {
  const p = dayKey.split('-');
  const guess = Date.UTC(+p[0], +p[1] - 1, +p[2], 0, minutes);
  const offsetOf = t => {
    const z = Utilities.formatDate(new Date(t), zone, 'Z').match(/([+-])(\d{2})(\d{2})/);
    return (z[1] === '-' ? -1 : 1) * (+z[2] * 60 + +z[3]) * 60000;
  };
  let t = guess - offsetOf(guess);
  t = guess - offsetOf(t); // 夏時間の切り替わりの近くで、もう一度合わせる
  return new Date(t);
}
