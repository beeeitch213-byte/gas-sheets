// ==== 一時的なテスト(終わったらファイルごと消す) ====
// Yahoo!ファイナンスの「信用残時系列」を、間隔を変えて続けて読んだときに、どれくらい断られるかを数える。
// Apps Script エディタで testYahooMarginInterval1s〜testYahooMarginInterval4s(1・2・2.5・3・3.5・4秒)を選んで実行し、ログの1行を見る。
// 1回ごとに5分以上あける。過去のシートの処理が動いているときと、毎日の自動更新の時間(16〜19時台・7時台)は避ける。

const TEST_MARGIN_REQUESTS = 60; // 1回のテストで読む回数

const TEST_MARGIN_TIME_LIMIT_MS = 5.5 * 60 * 1000; // これを過ぎたら途中で止めて、そこまでの結果を出す(6分の制限より前に)

const TEST_EGRESS_IP_URL = 'https://api.ipify.org'; // 呼んだ側の外向きIPアドレスを文字で返す(Yahoo から見た出口を調べる)

const TEST_EGRESS_IP_MAX_CHANGES = 10; // 成否が入れかわったときにIPを調べる回数の上限

function testYahooMarginInterval1s() { testYahooMarginInterval_(1000); }

function testYahooMarginInterval2s() { testYahooMarginInterval_(2000); }

function testYahooMarginInterval2_5s() { testYahooMarginInterval_(2500); }

function testYahooMarginInterval3s() { testYahooMarginInterval_(3000); }

function testYahooMarginInterval3_5s() { testYahooMarginInterval_(3500); }

function testYahooMarginInterval4s() { testYahooMarginInterval_(4000); }

/** 今の外向きIPアドレス(取れなければ「不明」) */
function testEgressIp_() {
  try {
    const res = UrlFetchApp.fetch(TEST_EGRESS_IP_URL, { muteHttpExceptions: true });
    if (res.getResponseCode() === 200) return res.getContentText().trim();
  } catch (e) {}
  return '不明';
}

/** 当月シートの銘柄の「信用残時系列」1ページ目を、intervalMs ずつあけて TEST_MARGIN_REQUESTS 回読み、結果を1行でログに出す */
function testYahooMarginInterval_(intervalMs) {
  const label = '間隔' + (intervalMs / 1000) + '秒';
  const syncState = readPastSyncState_(); // 終わったあとも running: false で残っている
  if (syncState && syncState.running) {
    Logger.log(label + ': 過去のシートの処理が動いているので、テストしませんでした(終わってから実行してね)');
    return;
  }
  const sheet = getTargetSheet(new Date());
  const codes = sheet ? readStockBlocks_(sheet).map(b => b.code).filter(c => !isIndexCode_(c)) : [];
  if (codes.length === 0) {
    Logger.log(label + ': 当月シートに銘柄が見つかりませんでした');
    return;
  }

  const startMs = Date.now();
  let ok = 0, noTable = 0, firstRefused = 0, count = 0, marks = '';
  const refused = {}; // {'403': 回数}
  const ips = ['開始=' + testEgressIp_()]; // 最初・成否が入れかわったとき・最後のIP
  let lastOk = null, changes = 0;
  for (let i = 0; i < TEST_MARGIN_REQUESTS; i++) {
    if (i > 0) Utilities.sleep(intervalMs);
    if (Date.now() - startMs > TEST_MARGIN_TIME_LIMIT_MS) break;
    const url = WEEKLY_MARGIN_URL_PREFIX + encodeURIComponent(codes[i % codes.length]) + '.T/history?styl=margin&page=1';
    let status;
    try {
      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
      const code = res.getResponseCode();
      if (code === 200) status = res.getContentText('UTF-8').indexOf('信用倍率') === -1 ? 'noTable' : 'ok';
      else status = String(code);
    } catch (e) {
      status = '例外';
    }
    count++;
    const isOk = status === 'ok' || status === 'noTable';
    if (lastOk !== null && isOk !== lastOk && changes < TEST_EGRESS_IP_MAX_CHANGES) {
      changes++;
      ips.push((i + 1) + '回目(' + (isOk ? '○' : '×') + 'に)=' + testEgressIp_());
    }
    lastOk = isOk;
    marks += status === 'ok' ? '○' : status === 'noTable' ? '△' : '×';
    if (status === 'ok') ok++;
    else if (status === 'noTable') noTable++;
    else {
      refused[status] = (refused[status] || 0) + 1;
      if (!firstRefused) firstRefused = i + 1;
    }
  }

  ips.push('最後=' + testEgressIp_());
  const refusedCount = Object.keys(refused).reduce((n, k) => n + refused[k], 0);
  const detail = Object.keys(refused).map(k => k + '×' + refused[k]).join(', ');
  Logger.log(label + ': ' + count + '回中' + (count < TEST_MARGIN_REQUESTS ? '(時間切れで途中まで)' : '') + ' 成功' + ok
    + ' / 断られた' + refusedCount + (detail ? '(' + detail + ')' : '')
    + ' / 表なし' + noTable
    + ' / 最初に断られたのは' + (firstRefused ? firstRefused + '回目' : 'なし')
    + ' / 所要' + Math.round((Date.now() - startMs) / 1000) + '秒'
    + ' / 開始' + Utilities.formatDate(new Date(startMs), 'Asia/Tokyo', 'HH:mm')
    + ' / ' + marks // ○=成功 ×=断られた △=表なし(読んだ順)
    + ' / IP: ' + ips.join(', '));
}
