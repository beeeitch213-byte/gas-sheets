// ==== 決算予定: データの取得(対象銘柄・SBI・JPX・指数イベント) ====

const SBI_PAGE_URL = 'https://www.sbisec.co.jp/ETGate/?_ControlID=WPLETmgR001Control&_PageID=WPLETmgR001Mdtl20' +
  '&_DataStoreID=DSWPLETmgR001Control&_ActionID=DefaultAID&burl=iris_economicCalendar&cat1=market&cat2=economicCalender' +
  '&dir=tl1-cal%7Ctl2-schedule%7Ctl3-stock%7Ctl4-calsel&file=index.html&getFlg=on';

const SBI_API_URL = 'https://vc.iris.sbisec.co.jp/calendar/settlement/stock/announcement_info_stock.do';

const JPX_PAGE_URL = 'https://www.jpx.co.jp/listing/event-schedules/financial-announcement/index.html';

const FETCH_BATCH_SIZE = 20; // UrlFetchApp.fetchAll で一度に送る数

/** このファイルの「決算情報取得銘柄」シートの銘柄を [{code, name}] で返す */
function readKessanTargets_(ss) {
  const sheet = ss.getSheetByName(KESSAN_TARGET_SHEET_NAME);
  if (!sheet) throw new Error('「' + KESSAN_TARGET_SHEET_NAME + '」シートがありません(株式情報の「機能 → 決算情報取得銘柄」で銘柄を選ぶと作られます)');
  const lastRow = sheet.getLastRow();
  if (lastRow < KESSAN_TARGET_FIRST_ROW) return [];
  // 表示どおりの文字で読む(7203 などが数値になるのを避ける)
  return sheet.getRange(KESSAN_TARGET_FIRST_ROW, 1, lastRow - KESSAN_TARGET_FIRST_ROW + 1, 2).getDisplayValues()
    .filter(r => r[0].trim() !== '')
    .map(r => ({ code: r[0].trim().toUpperCase(), name: r[1].trim() }));
}

// ---- SBI 証券(予定時刻) ----
// 決算発表スケジュールのページはデータを後から読み込むので、ページから ANNOUNCE_INFO_PARAM(hash)を抜き出し、
// データの配信元(JSONP、Shift_JIS)を銘柄ごとに読む。

/** codes の銘柄ごとに SBI の予定を {code: [{date, time, status, type}]} で返す(取れなかった銘柄は null) */
function fetchSbiSchedules_(codes) {
  const page = UrlFetchApp.fetch(SBI_PAGE_URL, { muteHttpExceptions: true });
  if (page.getResponseCode() !== 200) throw new Error('ページの取得に失敗(HTTP ' + page.getResponseCode() + ')');
  const m = page.getContentText('Shift_JIS').match(/ANNOUNCE_INFO_PARAM\s*=\s*'([^']+)'/);
  if (!m) {
    // メンテナンス中はお知らせのページ(UTF-8)に飛ばされる
    if (page.getContentText('UTF-8').indexOf('メンテナンス') !== -1) throw new Error('SBI証券がメンテナンス中でした。終わってから作り直してください');
    throw new Error('ページに ANNOUNCE_INFO_PARAM が見つかりません');
  }

  const result = {};
  for (let i = 0; i < codes.length; i += FETCH_BATCH_SIZE) {
    const batch = codes.slice(i, i + FETCH_BATCH_SIZE);
    const responses = UrlFetchApp.fetchAll(batch.map(code => ({
      url: SBI_API_URL + m[1] + '&productCode=' + encodeURIComponent(code) + '&inputWord=&callback=cb',
      headers: { Referer: 'https://www.sbisec.co.jp/' },
      muteHttpExceptions: true
    })));
    responses.forEach((res, j) => {
      result[batch[j]] = res.getResponseCode() === 200 ? parseSbiEntries_(res.getContentText('Shift_JIS'), batch[j]) : null;
    });
  }
  return result;
}

/** SBI の JSONP から、その銘柄の予定を取り出す。time は「15:30」の形(未定なら '') */
function parseSbiEntries_(text, code) {
  const entries = [];
  const re = /\{[^{}]*"productCode"\s*:\s*"([^"]*)"[^{}]*\}/g;
  let m;
  while ((m = re.exec(text)) !== null) {
    if (m[1].toUpperCase() !== code) continue;
    const field = key => {
      const f = m[0].match(new RegExp('"' + key + '"\\s*:\\s*"([^"]*)"'));
      return f ? f[1] : '';
    };
    const time = field('time').replace(/<br>/g, ' ').replace(/\(予定\)/g, '').trim();
    entries.push({
      date: field('date').replace(/<br>/g, ' ').trim(), // 「2026/12/17」、日が決まっていないときは「2027/01 上旬」など
      time: /^\d{1,2}:\d{2}$/.test(time) ? time : '',
      status: field('publishStatus'),
      type: field('type').replace(/<br>/g, '').replace(/<[^>]+>/g, '').trim()
    });
  }
  return entries;
}

// ---- JPX(決算発表予定日) ----
// ページに「○月に四半期末又は期末を迎えた会社」の Excel(.xlsx)が並んでいるので、全部読む。

/** {code: [{date: 'yyyy-MM-dd', fiscalEnd: 'yyyy-MM-dd', kind: '第2四半期'}]} と、読んだファイルの一覧を返す */
function fetchJpxSchedules_() {
  const page = UrlFetchApp.fetch(JPX_PAGE_URL, { muteHttpExceptions: true });
  if (page.getResponseCode() !== 200) throw new Error('ページの取得に失敗(HTTP ' + page.getResponseCode() + ')');
  const urls = [];
  const re = /href="([^"]+\.xlsx)"/g;
  let m;
  while ((m = re.exec(page.getContentText('UTF-8'))) !== null) {
    const url = m[1].startsWith('http') ? m[1] : 'https://www.jpx.co.jp' + m[1];
    if (urls.indexOf(url) === -1) urls.push(url);
  }
  if (urls.length === 0) throw new Error('ページに Excel のリンクが見つかりません');

  const byCode = {};
  UrlFetchApp.fetchAll(urls.map(url => ({ url: url, muteHttpExceptions: true }))).forEach((res, i) => {
    if (res.getResponseCode() !== 200) throw new Error(urls[i] + ' の取得に失敗(HTTP ' + res.getResponseCode() + ')');
    parseJpxRows_(readXlsxFirstSheet_(res.getBlob())).forEach(row => {
      (byCode[row.code] = byCode[row.code] || []).push(row);
    });
  });
  return { byCode: byCode, files: urls.map(u => u.split('/').pop()) };
}

/** JPX の Excel の行(見出しの行から下)を [{code, date, fiscalEnd, kind}] にする */
function parseJpxRows_(rows) {
  const headIndex = rows.findIndex(r => String(r[0] || '').indexOf('決算発表予定日') === 0);
  if (headIndex === -1) throw new Error('JPX の Excel に「決算発表予定日」の見出しが見つかりません');
  const col = label => rows[headIndex].findIndex(v => String(v || '').indexOf(label) === 0);
  const c = { date: col('決算発表予定日'), code: col('コード'), fiscalEnd: col('決算期末'), kind: col('種別') };
  if (c.code === -1 || c.fiscalEnd === -1 || c.kind === -1) throw new Error('JPX の Excel の列が想定と違います');
  const out = [];
  rows.slice(headIndex + 1).forEach(r => {
    const date = excelDateKey_(r[c.date]);
    const code = String(r[c.code] == null ? '' : r[c.code]).trim().toUpperCase();
    if (!date || !code) return;
    out.push({
      code: code,
      date: date,
      fiscalEnd: excelDateKey_(r[c.fiscalEnd]),
      kind: toHalfWidthDigits_(String(r[c.kind] || '').trim())
    });
  });
  return out;
}

/** Excel の日付(シリアル値)を 'yyyy-MM-dd' にする。日付でなければ '' */
function excelDateKey_(v) {
  const n = typeof v === 'number' ? v : (/^\d+(\.\d+)?$/.test(String(v)) ? +v : NaN);
  if (!(n > 20000 && n < 80000)) return '';
  return new Date(Math.round((n - 25569) * 86400000)).toISOString().slice(0, 10); // 25569 = 1970/1/1
}

function toHalfWidthDigits_(s) {
  return s.replace(/[０-９]/g, ch => String.fromCharCode(ch.charCodeAt(0) - 0xFEE0));
}

// ---- xlsx(Office Open XML)の読み取り ----
// Drive に一時ファイルを作らずに読むため、zip を開いて1枚目のシートの XML を正規表現で読む(値だけ)。

/** xlsx の1枚目のシートを2次元配列で返す(数値は number、それ以外は文字列) */
function readXlsxFirstSheet_(blob) {
  const files = {};
  Utilities.unzip(blob.setContentType('application/zip')).forEach(f => { files[f.getName()] = f; });
  const sheetName = Object.keys(files).filter(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n))
    .sort((a, b) => parseInt(a.match(/\d+/)[0], 10) - parseInt(b.match(/\d+/)[0], 10))[0];
  if (!sheetName) throw new Error('xlsx にシートがありません');
  const shared = files['xl/sharedStrings.xml'] ? files['xl/sharedStrings.xml'].getDataAsString('UTF-8') : '';
  return parseXlsxSheetXml_(files[sheetName].getDataAsString('UTF-8'), shared);
}

function parseXlsxSheetXml_(sheetXml, sharedXml) {
  const strings = [];
  const siRe = /<si>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = siRe.exec(sharedXml)) !== null) strings.push(xmlTextOf_(m[1]));

  const rows = [];
  const rowRe = /<row\b[^>]*?\br="(\d+)"[^>]*>([\s\S]*?)<\/row>/g;
  while ((m = rowRe.exec(sheetXml)) !== null) {
    const row = [];
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let c;
    while ((c = cellRe.exec(m[2])) !== null) {
      const ref = (c[1].match(/\br="([A-Z]+)\d+"/) || [])[1];
      if (!ref) continue;
      const type = (c[1].match(/\bt="(\w+)"/) || [])[1];
      const body = c[2] || '';
      const v = (body.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
      let value = '';
      if (type === 's') value = strings[+v] || '';
      else if (type === 'inlineStr') value = xmlTextOf_(body);
      else if (type === 'str' || type === 'b' || type === 'e') value = v == null ? '' : decodeXml_(v);
      else if (v != null) value = Number(v);
      row[columnIndexOf_(ref)] = value;
    }
    rows[+m[1] - 1] = row;
  }
  for (let i = 0; i < rows.length; i++) if (!rows[i]) rows[i] = [];
  return rows;
}

/** <t>…</t> の中身をつなげる(書式ごとに分かれた文字列もまとめる) */
function xmlTextOf_(xml) {
  let text = '';
  const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
  let m;
  while ((m = tRe.exec(xml)) !== null) text += decodeXml_(m[1]);
  return text;
}

function decodeXml_(s) {
  return s.replace(/&(lt|gt|quot|apos|amp|#\d+|#x[0-9a-fA-F]+);/g, (all, e) => {
    if (e[0] === '#') return String.fromCharCode(e[1] === 'x' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    return { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }[e];
  });
}

function columnIndexOf_(letters) {
  let n = 0;
  for (let i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
  return n - 1;
}

// ---- 指数イベント(このファイルの「指数イベント」シート) ----
// 列: 指数 / 回 / 発表日 / 発効日 / 採用 / 除外 / 出典(日付は yyyy-MM-dd の文字列)。
// 発表日は、MSCI・FOMC は米国時間の日付(日本ではその翌日の朝に分かる)、日経225 は日本の日付。
// 採用・除外は「コード 銘柄名」を「、」で区切る(日本株だけ)。シートが無ければ下の初期値で作る。

const INDEX_EVENT_HEADERS = ['指数', '回', '発表日', '発効日', '採用', '除外', '出典'];

const INDEX_EVENT_SEED = [
  ['日経225', '2026年10月', '2026-09-04', '2026-10-01', '5016 JX金属、6525 KOKUSAI ELECTRIC、9697 カプコン', '4902 コニカミノルタ、543A ARCHION、7004 カナデビア', 'https://indexes.nikkei.co.jp/nkave/archives/news/20260904J_1.pdf'],
  ['MSCI', '2026年11月', '2026-11-11', '2026-12-01', '', '', 'https://www.msci.com/eqb/pressreleases/archive/ir_dates.pdf'],
  ['MSCI', '2027年2月', '2027-02-09', '2027-03-01', '', '', 'https://www.msci.com/eqb/pressreleases/archive/ir_dates.pdf'],
  ['日経225', '2027年4月', '', '2027-04-01', '', '', 'https://indexes.nikkei.co.jp/nkave/archives/news/20260305J_1.pdf'],
  ['MSCI', '2027年5月', '2027-05-10', '2027-05-28', '', '', 'https://www.msci.com/eqb/pressreleases/archive/ir_dates.pdf'],
  ['MSCI', '2027年8月', '2027-08-12', '2027-09-01', '', '', 'https://www.msci.com/eqb/pressreleases/archive/ir_dates.pdf'],
  ['MSCI', '2027年11月', '2027-11-11', '2027-12-01', '', '', 'https://www.msci.com/eqb/pressreleases/archive/ir_dates.pdf'],
  ['MSCI', '2028年2月', '2028-02-10', '2028-03-01', '', '', 'https://www.msci.com/eqb/pressreleases/archive/ir_dates.pdf'],
  ['MSCI', '2028年5月', '2028-05-11', '2028-06-01', '', '', 'https://www.msci.com/eqb/pressreleases/archive/ir_dates.pdf'],
  ['MSCI', '2028年8月', '2028-08-14', '2028-09-01', '', '', 'https://www.msci.com/eqb/pressreleases/archive/ir_dates.pdf'],
  // 会合・経済指標(発効日は空欄。発表日の日付に印を付ける)
  ['FOMC', '2026年12月', '2026-12-09', '', '', '', 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'],
  ['FOMC', '2027年1月', '2027-01-27', '', '', '', 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'],
  ['FOMC', '2027年3月', '2027-03-17', '', '', '', 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'],
  ['FOMC', '2027年4月', '2027-04-28', '', '', '', 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'],
  ['FOMC', '2027年6月', '2027-06-09', '', '', '', 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'],
  ['FOMC', '2027年7月', '2027-07-28', '', '', '', 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'],
  ['FOMC', '2027年9月', '2027-09-15', '', '', '', 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'],
  ['FOMC', '2027年10月', '2027-10-27', '', '', '', 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'],
  ['FOMC', '2027年11月', '2027-11-17', '', '', '', 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm'],
  ['日銀会合', '2026年12月', '2026-12-18', '', '', '', 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm'],
  ['日銀会合', '2027年1月', '2027-01-22', '', '', '', 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm'],
  ['日銀会合', '2027年3月', '2027-03-18', '', '', '', 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm'],
  ['日銀会合', '2027年4月', '2027-04-28', '', '', '', 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm'],
  ['日銀会合', '2027年6月', '2027-06-11', '', '', '', 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm'],
  ['日銀会合', '2027年7月', '2027-07-22', '', '', '', 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm'],
  ['日銀会合', '2027年9月', '2027-09-22', '', '', '', 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm'],
  ['日銀会合', '2027年10月', '2027-10-29', '', '', '', 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm'],
  ['日銀会合', '2027年12月', '2027-12-17', '', '', '', 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm'],
  ['米CPI', '2026年12月', '2026-12-10', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年1月', '2027-01-13', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年2月', '2027-02-11', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年3月', '2027-03-10', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年4月', '2027-04-13', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年5月', '2027-05-12', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年6月', '2027-06-10', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年7月', '2027-07-14', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年8月', '2027-08-11', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年9月', '2027-09-14', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年10月', '2027-10-14', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年11月', '2027-11-10', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['米CPI', '2027年12月', '2027-12-10', '', '', '', 'https://www.bls.gov/schedule/news_release/cpi.htm'],
  ['日CPI', '2026年12月', '2026-12-18', '', '', '', 'https://www.e-stat.go.jp/release-calendar'],
  ['日CPI', '2027年1月', '2027-01-22', '', '', '', 'https://www.e-stat.go.jp/release-calendar'],
  ['日CPI', '2027年2月', '2027-02-19', '', '', '', 'https://www.e-stat.go.jp/release-calendar'],
  ['日CPI', '2027年3月', '2027-03-19', '', '', '', 'https://www.e-stat.go.jp/release-calendar']
];

/** 「指数イベント」シートを [{index, round, announce, effective, adds, removes}] で返す(無ければ作る) */
function readIndexEvents_(ss) {
  let sheet = ss.getSheetByName(INDEX_EVENT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(INDEX_EVENT_SHEET_NAME, ss.getSheets().length);
    sheet.getRange(1, 1, 1, INDEX_EVENT_HEADERS.length).setValues([INDEX_EVENT_HEADERS]).setFontWeight('bold').setBackground('#f1f3f4');
    // 日付を文字列のまま入れる(日付にするとタイムゾーンで1日ずれることがあるため)
    sheet.getRange(2, 1, INDEX_EVENT_SEED.length, INDEX_EVENT_HEADERS.length).setNumberFormat('@').setValues(INDEX_EVENT_SEED);
    sheet.setFrozenRows(1);
    sheet.getRange(INDEX_EVENT_SEED.length + 3, 1).setValue(
      '発表日: MSCI・FOMC は米国時間の日付(日本では翌日の朝に分かる)、日経225 は日本の日付。未定なら空欄。' +
      '発効日の前の営業日の大引けが実施日。採用・除外は「コード 銘柄名」を「、」で区切る(日本株だけ)。' +
      '会合・経済指標(FOMC・日銀会合・米CPI・日CPI・米雇用統計・日雇用統計・日銀短観・NVIDIA決算)は発効日を空欄にして、発表日だけ入れる(FOMC・NVIDIA決算は米国の日付、日銀会合は2日目)。予定を作るたびに出典から新しい日程を足す。').setFontColor('#666666');
    sheet.autoResizeColumns(1, 4);
  }
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, INDEX_EVENT_HEADERS.length).getValues()
    .map(r => ({
      index: String(r[0]).trim(), round: String(r[1]).trim(),
      announce: cellDateKey_(r[2]), effective: cellDateKey_(r[3]),
      adds: String(r[4]).trim(), removes: String(r[5]).trim()
    }))
    .filter(e => e.index && (e.effective || e.announce));
}

/** セルの日付(Date または 'yyyy-MM-dd' / 'yyyy/M/d' の文字列)を 'yyyy-MM-dd' にする。日付でなければ '' */
function cellDateKey_(v) {
  if (v instanceof Date) return kessanDateKey_(v);
  const m = String(v).trim().match(/^(\d{4})[\-\/](\d{1,2})[\-\/](\d{1,2})$/);
  return m ? m[1] + '-' + pad2_(+m[2]) + '-' + pad2_(+m[3]) : '';
}
