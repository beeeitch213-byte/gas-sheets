/**
 * 会合・経済指標(FOMC・日銀会合・米CPI・日CPI・米雇用統計・日雇用統計・日銀短観)の日程を出典のページから取り、
 * 「指数イベント」シートに無い日程だけを足す。今ある行は消さず、書き換えない。
 * 予定を作るとき(毎月の自動作成・メニュー)に動き、メニュー「会合・経済指標の日程を取り込む」でも動かせる。
 *
 * 出典(どれも Google のサーバーから読めることを確かめた):
 *   FOMC      : federalreserve.gov の会合日程。発表日は2日目(米国の日付。日本では翌日の朝に分かる)
 *   日銀会合   : boj.or.jp の会合日程。発表日は最終日
 *   米CPI     : BLS は Google のサーバーからのアクセスを 403 で断るので、BLS の日程を表にしている US Inflation Calculator を使う
 *   米雇用統計 : 同じ理由で、BLS の公表予定を載せているサウスカロライナ州の労働市場情報(lmi.sc.gov)の「national」の行を使う
 *               (米国の2つの公式の確認先は OMB「主要経済指標の公表予定」PDF。年ごとに URL が変わるので自動では使わない)
 *   日CPI     : e-Stat の公表予定(統計コード 00200573 の「全国」。数か月先までしか出ていない)
 *   日雇用統計 : e-Stat の公表予定(統計コード 00200531 労働力調査の「基本集計」。有効求人倍率も同じ日の 8:30)
 *   日銀短観   : 日銀「統計データの公表・掲載予定」Excel の「短観／概要及び要旨」の行(12か月分。6・12月下旬に更新)
 *   NVIDIA決算 : NVIDIA のニュースルームで「conference call」を検索し、「NVIDIA Sets Conference Call for … Financial Results」
 *               (決算の約1か月前に出る)から説明会の日付を取る(米国の日付。米国の引け後なので日本では翌日の朝に分かる)。
 *               投資家向けサイト(investor.nvidia.com)は Google のサーバーからのアクセスを 403 で断る
 * ISM製造業景況指数と権利付き最終日は、計算で決まるので出典を使わない(02_カレンダー.js)
 */

const MACRO_SOURCES = {
  fomc: 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm',
  boj: 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm',
  usCpi: 'https://www.usinflationcalculator.com/inflation/consumer-price-index-release-schedule/',
  usJobs: 'https://lmi.sc.gov/Other-Resources/Release-Calendar',
  estat: 'https://www.e-stat.go.jp/release-calendar',
  tankan: 'https://www.boj.or.jp/statistics/outline/tkohyos.xlsx',
  nvidia: 'https://nvidianews.nvidia.com/news?q=conference%20call'
};
const NVIDIA_NEWS_BASE = 'https://nvidianews.nvidia.com';
const ESTAT_TOUKEI = { '日CPI': '00200573', '日雇用統計': '00200531' }; // e-Stat の統計コード(消費者物価指数・労働力調査)
const ESTAT_MONTHS_AHEAD = 5; // e-Stat は今月からこの月数先までを見る
const EN_MONTHS_ = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

function menuUpdateMacroEvents() {
  const ss = SpreadsheetApp.getActive();
  ss.toast('日程を取り込んでいます…', '決算予定', 60);
  try {
    const r = updateMacroEvents_(ss);
    // 注意が無ければ右下の通知だけにする(OK を押さなくてよいように)
    if (r.warnings.length > 0) SpreadsheetApp.getUi().alert(r.summary + '\n\n注意:\n' + r.warnings.join('\n'));
    else ss.toast(r.summary, '決算予定', 10);
  } catch (e) {
    console.error(e && e.stack || e);
    SpreadsheetApp.getUi().alert('取り込みに失敗しました: ' + (e && e.message || e));
  }
}

/**
 * 出典から日程を取り、シートに無いものを足す。
 * 戻り値: { added: 足した行の数, summary: 結果の文, warnings: 注意書きに出す文の配列 }
 */
function updateMacroEvents_(ss) {
  const today = kessanDateKey_(new Date());
  const fetched = fetchMacroSchedules_(today);
  const warnings = fetched.warnings.slice();
  const existing = readIndexEvents_(ss);
  const has = {};
  existing.forEach(e => { if (e.announce) has[e.index + '|' + e.announce] = true; });

  const rows = [], counts = [];
  Object.keys(fetched.byIndex).forEach(index => {
    const list = fetched.byIndex[index];
    const dates = {};
    list.forEach(d => { dates[d] = true; });
    let n = 0;
    list.forEach(d => {
      if (has[index + '|' + d]) return;
      rows.push([index, roundOf_(d), d, '', '', '', fetched.urls[index]]);
      has[index + '|' + d] = true;
      n++;
    });
    counts.push(index + ' ' + n + '件');
    // シートにあるのに出典に無い日程(延期・取りやめ)。出典が出している範囲の中だけを見る
    const last = list[list.length - 1];
    existing.filter(e => e.index === index && !e.effective && e.announce >= today && e.announce <= last && !dates[e.announce])
      .forEach(e => warnings.push('「指数イベント」の ' + index + ' ' + shortDateOf_(e.announce) + ' が出典に見当たりません(日程が変わったかもしれません。確かめて行を直してください)'));
  });

  if (rows.length > 0) appendIndexEventRows_(ss, rows);
  return {
    added: rows.length, warnings: warnings,
    summary: '会合・経済指標の日程を取り込みました(足した行: ' + (counts.length > 0 ? counts.join('、') : 'なし') + ')'
  };
}

/**
 * 出典を読む。戻り値: { byIndex: { 名前: [yyyy-MM-dd, ...](今日以降、昇順) }, urls: { 名前: 出典 }, warnings }
 * 各出典の parse は HTTP の応答を受け取り { 名前: [日付...] } を返す。0件の名前は失敗として知らせる
 */
function fetchMacroSchedules_(today) {
  const y = +today.slice(0, 4), m = +today.slice(5, 7);
  const urls = {
    'FOMC': MACRO_SOURCES.fomc, '日銀会合': MACRO_SOURCES.boj, '米CPI': MACRO_SOURCES.usCpi, '米雇用統計': MACRO_SOURCES.usJobs,
    '日CPI': MACRO_SOURCES.estat, '日雇用統計': MACRO_SOURCES.estat, '日銀短観': MACRO_SOURCES.tankan, 'NVIDIA決算': MACRO_SOURCES.nvidia
  };
  const one = (index, fn) => r => ({ [index]: fn(r.getContentText()) });
  const jobs = [
    { indexes: ['FOMC'], url: MACRO_SOURCES.fomc, parse: one('FOMC', parseFomcSchedule_) },
    { indexes: ['日銀会合'], url: MACRO_SOURCES.boj, parse: one('日銀会合', parseBojSchedule_) },
    { indexes: ['米CPI'], url: MACRO_SOURCES.usCpi, parse: one('米CPI', parseUsCpiSchedule_) },
    { indexes: ['米雇用統計'], url: MACRO_SOURCES.usJobs, parse: one('米雇用統計', parseUsJobsSchedule_) },
    { indexes: ['日銀短観'], url: MACRO_SOURCES.tankan, parse: r => ({ '日銀短観': parseTankanSchedule_(r.getBlob()) }) },
    { indexes: ['NVIDIA決算'], url: MACRO_SOURCES.nvidia, parse: one('NVIDIA決算', fetchNvidiaEarningsDates_) }
  ];
  // e-Stat は月ごとのページ(その月の全部の統計)を読む
  for (let i = 0; i <= ESTAT_MONTHS_AHEAD; i++) {
    const t = new Date(y, m - 1 + i, 1);
    jobs.push({ indexes: Object.keys(ESTAT_TOUKEI), url: MACRO_SOURCES.estat + '?page_month=' + t.getFullYear() + pad2_(t.getMonth() + 1), parse: r => parseEstatSchedule_(r.getContentText()) });
  }

  const res = UrlFetchApp.fetchAll(jobs.map(j => ({ url: j.url, muteHttpExceptions: true, followRedirects: true })));
  const found = {}, failed = {};
  jobs.forEach((j, i) => {
    const code = res[i].getResponseCode();
    let got = null, why = '';
    if (code !== 200) why = 'HTTP ' + code;
    else {
      try {
        got = j.parse(res[i]);
      } catch (e) {
        console.error(j.indexes.join('・'), e && e.stack || e);
        why = 'ページの形が変わったかもしれません';
      }
    }
    j.indexes.forEach(index => {
      if (!got) failed[index] = failed[index] || why;
      else found[index] = (found[index] || []).concat(got[index] || []);
    });
  });

  const byIndex = {}, warnings = [];
  Object.keys(urls).forEach(index => {
    if (failed[index] || !(found[index] || []).length) {
      warnings.push(index + 'の日程を取れませんでした(' + (failed[index] || '日程が見つかりません。ページの形が変わったかもしれません') + ')。' + urls[index]);
      return;
    }
    const uniq = {};
    found[index].forEach(d => { if (d >= today) uniq[d] = true; });
    const list = Object.keys(uniq).sort();
    if (list.length > 0) byIndex[index] = list;
  });
  return { byIndex: byIndex, urls: urls, warnings: warnings };
}

/** FOMC: 年ごとの見出し「2027 FOMC Meetings」の下に、月(「Apr/May」もある)と日付(「27-28」「16-17*」「30-1」)が並ぶ。2日目を返す */
function parseFomcSchedule_(html) {
  const out = [];
  const parts = html.split(/<h4>\s*<a[^>]*>\s*(\d{4}) FOMC Meetings\s*<\/a>\s*<\/h4>/);
  for (let k = 1; k < parts.length; k += 2) {
    const year = +parts[k];
    const re = /fomc-meeting__month[^>]*>\s*<strong>([^<]*)<\/strong>[\s\S]*?fomc-meeting__date[^>]*>([^<]*)</g;
    let m;
    while ((m = re.exec(parts[k + 1])) !== null) {
      const d = m[2].trim().match(/^(\d{1,2})-(\d{1,2})\*?$/); // 「22 (notation vote)」「(unscheduled)」は除く
      if (!d) continue;
      const months = m[1].split('/');
      const mon = enMonthIndex_(months[months.length - 1]);
      if (mon < 0) continue;
      out.push(year + '-' + pad2_(mon + 1) + '-' + pad2_(+d[2]));
    }
  }
  return out;
}

/** 日銀: 見出し「<h2 id="p2027">」の下の表で、各行の1列目が「1月21日（木）・22日（金）」。最終日を返す */
function parseBojSchedule_(html) {
  const out = [];
  const parts = html.split(/<h2 id="p(\d{4})">/);
  for (let k = 1; k < parts.length; k += 2) {
    const year = +parts[k];
    const table = parts[k + 1].split('</table>')[0];
    const re = /<tr>\s*<td[^>]*>([\s\S]*?)<\/td>/g;
    let m;
    while ((m = re.exec(table)) !== null) {
      const text = toHalfWidthDigits_(m[1].replace(/<[^>]+>/g, ''));
      const dayRe = /(?:(\d{1,2})月)?\s*(\d{1,2})日/g;
      let d, mon = 0, day = 0;
      while ((d = dayRe.exec(text)) !== null) {
        if (d[1]) mon = +d[1];
        day = +d[2];
      }
      if (mon > 0 && day > 0) out.push(year + '-' + pad2_(mon) + '-' + pad2_(day));
    }
  }
  return out;
}

/**
 * 米CPI(US Inflation Calculator): 表の各行が「公表日 / 対象月 / 時刻」。
 * 公表日は「Jan. 13, 2027」か、延期のときは「Rescheduled to Feb. 13 from Feb. 11」(年なし)、取りやめは「Canceled …」
 */
function parseUsCpiSchedule_(html) {
  const out = [];
  const start = html.indexOf('Reference Month');
  if (start < 0) return out;
  const table = html.slice(start, html.indexOf('</table>', start));
  const re = /<tr[^>]*>([\s\S]*?)<\/tr>/g;
  let m;
  while ((m = re.exec(table)) !== null) {
    const cells = [];
    const cre = /<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/g;
    let c;
    while ((c = cre.exec(m[1])) !== null) cells.push(c[1].replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim());
    if (cells.length < 2 || /cancel/i.test(cells[0])) continue;
    const ref = cells[1].match(/^([A-Za-z]+)\.?\s+(\d{4})$/); // 対象月「December 2026」
    const rel = cells[0].replace(/^Rescheduled to\s+/i, '').match(/^([A-Za-z]+)\.?\s+(\d{1,2})(?:,\s*(\d{4}))?/);
    if (!rel) continue;
    const mon = enMonthIndex_(rel[1]);
    if (mon < 0) continue;
    let year = rel[3] ? +rel[3] : 0;
    if (!year && ref) { // 年が無いときは対象月から決める(公表は対象月より後)
      const refMon = enMonthIndex_(ref[1]);
      year = +ref[2] + (mon < refMon ? 1 : 0);
    }
    if (year) out.push(year + '-' + pad2_(mon + 1) + '-' + pad2_(+rel[2]));
  }
  return out;
}

/**
 * e-Stat の公表予定(1か月分): 日CPI は「消費者物価指数 全国」(東京都区部は除く)、日雇用統計は労働力調査の「基本集計」(詳細集計は除く)。
 * 戻り値: { 日CPI: [日付...], 日雇用統計: [日付...] }
 */
function parseEstatSchedule_(html) {
  if (html.indexOf('stat-announce') < 0) throw new Error('公表予定の一覧が見つからない');
  const out = {};
  Object.keys(ESTAT_TOUKEI).forEach(k => { out[k] = []; });
  const re = /stat-announce-keisaiday[^>]*>\s*(\d{4}-\d{2}-\d{2})[\s\S]*?data-toukei_cd="(\d+)"[\s\S]*?<a[^>]*>([\s\S]*?)<\/a>/g;
  let m;
  while ((m = re.exec(html)) !== null) {
    if (m[2] === ESTAT_TOUKEI['日CPI'] && /消費者物価指数\s*全国/.test(m[3])) out['日CPI'].push(m[1]);
    if (m[2] === ESTAT_TOUKEI['日雇用統計'] && /基本集計/.test(m[3])) out['日雇用統計'].push(m[1]);
  }
  return out;
}

/**
 * 米雇用統計(lmi.sc.gov の Release Calendar): 年ごとのまとまり(見出し「<span>2027</span>」)の中に
 * 「January 8: Employment Situation – December 2026 (national)」が並ぶ(state and local の行は除く)
 */
function parseUsJobsSchedule_(html) {
  const out = [];
  const text = html.replace(/<span>\s*(\d{4})\s*<\/span>/g, '\n@@$1\n').replace(/<\/div>|<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '')
    .replace(/&#160;|&nbsp;/g, ' ').replace(/&#8211;|&ndash;/g, '-');
  let year = 0;
  text.split('\n').forEach(line => {
    const l = line.trim();
    const y = l.match(/^@@(\d{4})$/);
    if (y) { year = +y[1]; return; }
    const m = l.match(/^([A-Za-z]+)\.?\s+(\d{1,2})\s*:\s*Employment Situation\b.*\(national\)/i);
    if (!m || !year) return;
    const mon = enMonthIndex_(m[1]);
    if (mon >= 0) out.push(year + '-' + pad2_(mon + 1) + '-' + pad2_(+m[2]));
  });
  return out;
}

/** 日銀短観(日銀「統計データの公表・掲載予定」Excel): 「短観」「概要及び要旨」の行に並ぶ日付(Excel の日付の数値) */
function parseTankanSchedule_(blob) {
  const files = {};
  Utilities.unzip(blob.setContentType('application/zip')).forEach(f => { files[f.getName()] = f; });
  const shared = files['xl/sharedStrings.xml'] ? files['xl/sharedStrings.xml'].getDataAsString('UTF-8') : '';
  const out = [];
  Object.keys(files).filter(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).forEach(n => {
    parseXlsxSheetXml_(files[n].getDataAsString('UTF-8'), shared).forEach(row => {
      if (!row.some(v => typeof v === 'string' && v.indexOf('短観') !== -1 && v.indexOf('概要及び要旨') !== -1)) return;
      row.forEach(v => { const d = typeof v === 'number' ? excelDateKey_(v) : ''; if (d) out.push(d); });
    });
  });
  return out;
}

/**
 * NVIDIA決算: ニュースルームの検索結果から「nvidia-sets-conference-call-for-…-financial-results」のリリースを開き、
 * 「October 28, 2026 NVIDIA will host a conference call on Tuesday, November 17, at 2 p.m. PT」から説明会の日付を取る
 * (年はリリースの日付の年。説明会の月がリリースの月より前なら翌年)。過去のリリースの日付も返すが、今日より前は呼び出し元で捨てる
 */
function fetchNvidiaEarningsDates_(searchHtml) {
  const links = {};
  const re = /href="(\/news\/nvidia-sets-conference-call-for-[a-z-]*financial-results[^"]*)"/g;
  let m;
  while ((m = re.exec(searchHtml)) !== null) links[m[1]] = true;
  const paths = Object.keys(links);
  if (paths.length === 0) throw new Error('説明会のリリースが見つからない');
  const out = [];
  UrlFetchApp.fetchAll(paths.map(p => ({ url: NVIDIA_NEWS_BASE + p, muteHttpExceptions: true }))).forEach(r => {
    if (r.getResponseCode() !== 200) return;
    const text = r.getContentText().replace(/<[^>]+>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ');
    const d = text.match(/([A-Z][a-z]+)\.? (\d{1,2}), (\d{4}) NVIDIA will host a conference call on [A-Za-z]+, ([A-Z][a-z]+)\.? (\d{1,2})/);
    if (!d) return;
    const relMon = enMonthIndex_(d[1]), callMon = enMonthIndex_(d[4]);
    if (relMon < 0 || callMon < 0) return;
    out.push((+d[3] + (callMon < relMon ? 1 : 0)) + '-' + pad2_(callMon + 1) + '-' + pad2_(+d[5]));
  });
  return out;
}

function enMonthIndex_(s) {
  return EN_MONTHS_.indexOf(String(s).trim().slice(0, 3).toLowerCase());
}

/** 回の欄: 発表日の年月(例: 2027年1月) */
function roundOf_(dateKey) {
  return dateKey.slice(0, 4) + '年' + (+dateKey.slice(5, 7)) + '月';
}

function shortDateOf_(dateKey) {
  return (+dateKey.slice(0, 4)) + '/' + (+dateKey.slice(5, 7)) + '/' + (+dateKey.slice(8, 10));
}

/** 「指数イベント」シートの最後の行(説明の行より上)の下に行を足す。日付は文字列のまま入れる */
function appendIndexEventRows_(ss, rows) {
  const sheet = ss.getSheetByName(INDEX_EVENT_SHEET_NAME);
  const values = sheet.getRange(1, 1, Math.max(sheet.getLastRow(), 1), INDEX_EVENT_HEADERS.length).getValues();
  let last = 1; // 見出し
  values.forEach((r, i) => { if (i > 0 && String(r[0]).trim() && (cellDateKey_(r[2]) || cellDateKey_(r[3]))) last = i + 1; });
  sheet.insertRowsAfter(last, rows.length);
  sheet.getRange(last + 1, 1, rows.length, INDEX_EVENT_HEADERS.length).setNumberFormat('@').setValues(rows)
    .setFontWeight('normal').setBackground(null).setFontColor(null);
}
