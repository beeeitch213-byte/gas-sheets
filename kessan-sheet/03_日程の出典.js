/**
 * 会合・経済指標(FOMC・日銀会合・米CPI・日CPI)の日程を出典のページから取り、
 * 「指数イベント」シートに無い日程だけを足す。今ある行は消さず、書き換えない。
 * 予定を作るとき(毎月の自動作成・メニュー)に動き、メニュー「会合・経済指標の日程を取り込む」でも動かせる。
 *
 * 出典(どれも Google のサーバーから読めることを 2026/12/11 に確かめた):
 *   FOMC    : federalreserve.gov の会合日程。発表日は2日目(米国の日付。日本では翌日の朝に分かる)
 *   日銀会合 : boj.or.jp の会合日程。発表日は最終日
 *   米CPI   : BLS は Google のサーバーからのアクセスを 403 で断るので、BLS の日程を表にしている US Inflation Calculator を使う
 *             (公式の確認先は OMB「主要経済指標の公表予定」PDF。年ごとに URL が変わるので自動では使わない)
 *   日CPI   : e-Stat の公表予定(統計コード 00200573 の「全国」。数か月先までしか出ていない)
 */

const MACRO_SOURCES = {
  fomc: 'https://www.federalreserve.gov/monetarypolicy/fomccalendars.htm',
  boj: 'https://www.boj.or.jp/mopo/mpmsche_minu/index.htm',
  usCpi: 'https://www.usinflationcalculator.com/inflation/consumer-price-index-release-schedule/',
  jpCpi: 'https://www.e-stat.go.jp/release-calendar'
};
const JP_CPI_TOUKEI_CD = '00200573'; // e-Stat の統計コード(消費者物価指数)
const JP_CPI_MONTHS_AHEAD = 5;        // e-Stat は今月からこの月数先までを見る
const EN_MONTHS_ = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

function menuUpdateMacroEvents() {
  SpreadsheetApp.getActive().toast('日程を取り込んでいます…', '決算予定', 60);
  try {
    const r = updateMacroEvents_(SpreadsheetApp.getActive());
    SpreadsheetApp.getUi().alert(r.summary + (r.warnings.length > 0 ? '\n\n注意:\n' + r.warnings.join('\n') : ''));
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

/** 4つの出典を読む。戻り値: { byIndex: { 名前: [yyyy-MM-dd, ...](今日以降、昇順) }, urls: { 名前: 出典 }, warnings } */
function fetchMacroSchedules_(today) {
  const y = +today.slice(0, 4), m = +today.slice(5, 7);
  const jpMonths = [];
  for (let i = 0; i <= JP_CPI_MONTHS_AHEAD; i++) {
    const t = new Date(y, m - 1 + i, 1);
    jpMonths.push(t.getFullYear() + pad2_(t.getMonth() + 1));
  }
  const jobs = [
    { index: 'FOMC', url: MACRO_SOURCES.fomc, parse: parseFomcSchedule_ },
    { index: '日銀会合', url: MACRO_SOURCES.boj, parse: parseBojSchedule_ },
    { index: '米CPI', url: MACRO_SOURCES.usCpi, parse: parseUsCpiSchedule_ }
  ].concat(jpMonths.map(ym => ({
    index: '日CPI', url: MACRO_SOURCES.jpCpi + '?page_month=' + ym + '&toukeiCd=' + JP_CPI_TOUKEI_CD, parse: parseJpCpiSchedule_
  })));

  const res = UrlFetchApp.fetchAll(jobs.map(j => ({ url: j.url, muteHttpExceptions: true, followRedirects: true })));
  const byIndex = {}, failed = {}, warnings = [];
  const urls = { 'FOMC': MACRO_SOURCES.fomc, '日銀会合': MACRO_SOURCES.boj, '米CPI': MACRO_SOURCES.usCpi, '日CPI': MACRO_SOURCES.jpCpi };
  jobs.forEach((j, i) => {
    if (failed[j.index]) return;
    const code = res[i].getResponseCode();
    let dates = null;
    if (code === 200) {
      try {
        dates = j.parse(res[i].getContentText());
      } catch (e) {
        console.error(j.index, e && e.stack || e);
      }
    }
    // 日CPI は月ごとに読むので、0件の月があってもよい(ページの形は parseJpCpiSchedule_ が確かめ、全部の月で0件なら下で知らせる)
    const empty = !dates || (dates.length === 0 && j.index !== '日CPI');
    if (code !== 200 || empty) {
      failed[j.index] = true;
      delete byIndex[j.index];
      warnings.push(j.index + 'の日程を取れませんでした(' + (code !== 200 ? 'HTTP ' + code : 'ページの形が変わったかもしれません') + ')。' + urls[j.index]);
      return;
    }
    byIndex[j.index] = (byIndex[j.index] || []).concat(dates);
  });
  if (!failed['日CPI'] && !(byIndex['日CPI'] || []).length) warnings.push('日CPIの日程が e-Stat の公表予定に見つかりませんでした。' + urls['日CPI']);
  Object.keys(byIndex).forEach(k => {
    const uniq = {};
    byIndex[k].forEach(d => { if (d >= today) uniq[d] = true; });
    byIndex[k] = Object.keys(uniq).sort();
    if (byIndex[k].length === 0) delete byIndex[k];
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

/** 日CPI(e-Stat の公表予定): 統計コードで絞った一覧から「消費者物価指数 全国」の公表日を返す(東京都区部は除く) */
function parseJpCpiSchedule_(html) {
  if (html.indexOf('stat-announce') < 0) throw new Error('公表予定の一覧が見つからない');
  const out = [];
  const re = /stat-announce-keisaiday[^>]*>\s*(\d{4}-\d{2}-\d{2})[\s\S]*?data-toukei_cd="(\d+)"[\s\S]*?<a[^>]*>([\s\S]*?)<\/a>/g;
  let m;
  while ((m = re.exec(html)) !== null) {
    if (m[2] === JP_CPI_TOUKEI_CD && /消費者物価指数\s*全国/.test(m[3])) out.push(m[1]);
  }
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
