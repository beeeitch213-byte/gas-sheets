/**
 * IP記録 — 家の外向けIPv4アドレスを、学習ノート(「クロエ・エミのプロンプト学習ノート」)の
 * 「IP記録」タブに書きこむウェブアプリ。
 *
 * PC の chloe_ip_report.ps1 が毎日 8:00・18:00(とログオン時)に JSON を POST してくる:
 *   { "token": "<合言葉>", "ip": "<外向けIPv4>" }
 * - 合言葉はスクリプトプロパティ IP_REPORT_TOKEN。合わないリクエストは何も書かずに { ok:false } を返す。
 * - IP が一番上の行(=前回)と同じなら行を増やさず、その行の「最終確認日時」だけ更新する。
 * - 変わったときだけ2行目に1行足す(新しいものが上)。IP_MAX_ROWS 行を超えた古い行は消す。
 * - IP や合言葉はログ(実行ログ)に出さない(setupIpReport が合言葉を1回だけ出すのを除く)。
 *
 * 単体の Apps Script プロジェクト(学習ノートに紐付けない)として作り、
 * 「ウェブアプリ・次のユーザーとして実行: 自分・アクセスできるユーザー: 全員」でデプロイする。
 * 手順は ip-report/CLAUDE.md。
 */

const IP_NOTE_SPREADSHEET_ID = '1QkUSqeUuT4Ma4sRvDvev2jPqgQ_lXBc0DTdY3iggEKE';
const IP_SHEET_NAME = 'IP記録';
const IP_TOKEN_PROP = 'IP_REPORT_TOKEN';
const IP_MAX_ROWS = 200; // 見出しを除いて残す行数
const IP_HEADERS = ['日時', 'IPv4アドレス', '前回から変わったか', '最終確認日時'];
const IP_DATE_FORMAT = 'yyyy/mm/dd hh:mm';

/** PC からの記録(ウェブアプリの POST)。 */
function doPost(e) {
  let body;
  try {
    const text = (e && e.postData && e.postData.contents) || '';
    if (text.length > 2000) return ipJson_({ ok: false });
    body = JSON.parse(text);
  } catch (err) {
    return ipJson_({ ok: false });
  }

  const token = PropertiesService.getScriptProperties().getProperty(IP_TOKEN_PROP);
  if (!token || !body || typeof body.token !== 'string' || !ipSafeEquals_(body.token, token)) {
    return ipJson_({ ok: false }); // 合言葉が違う: 何もしない
  }

  const ip = String(body.ip || '').trim();
  if (!isIpv4Address_(ip)) return ipJson_({ ok: false, error: 'IPv4アドレスではありません' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return ipJson_({ ok: false, error: '混み合っています' });
  try {
    const status = recordIpAddress_(ip, new Date());
    return ipJson_({ ok: true, status: status });
  } finally {
    lock.releaseLock();
  }
}

/**
 * 最初に1回、エディタから実行する。合言葉を作り(既にあればそのまま)、「IP記録」タブを用意して、
 * 合言葉を実行ログに出す。合言葉は PC 側の設定(chloe_ip_report.ps1 -Setup)に貼る。
 */
function setupIpReport() {
  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty(IP_TOKEN_PROP);
  if (!token) {
    token = newIpToken_();
    props.setProperty(IP_TOKEN_PROP, token);
  }
  getIpSheet_();
  console.log('IP記録の準備ができました。合言葉(人に見せないでください): ' + token);
}

/** 合言葉を作り直す(漏れたかもしれないとき)。PC 側の設定もやり直す。 */
function resetIpReportToken() {
  const token = newIpToken_();
  PropertiesService.getScriptProperties().setProperty(IP_TOKEN_PROP, token);
  console.log('合言葉を作り直しました。新しい合言葉(人に見せないでください): ' + token);
}

/** IP を書く。戻り値: 'first'(初回)/ 'changed'(変わった)/ 'same'(同じ)。 */
function recordIpAddress_(ip, now) {
  const sheet = getIpSheet_();
  const prevIp = sheet.getLastRow() >= 2 ? String(sheet.getRange(2, 2).getDisplayValue()).trim() : '';

  if (prevIp === ip) {
    sheet.getRange(2, 4).setValue(now);
    return 'same';
  }

  sheet.insertRowBefore(2);
  const row = sheet.getRange(2, 1, 1, IP_HEADERS.length);
  row.setFontWeight('normal').setBackground(null)
    .setNumberFormats([[IP_DATE_FORMAT, '@', '@', IP_DATE_FORMAT]])
    .setValues([[now, ip, prevIp ? '変わった' : '初回', now]]);

  const last = sheet.getLastRow();
  if (last > IP_MAX_ROWS + 1) sheet.deleteRows(IP_MAX_ROWS + 2, last - IP_MAX_ROWS - 1);
  return prevIp ? 'changed' : 'first';
}

/** 「IP記録」タブ(無ければ作る)。 */
function getIpSheet_() {
  const ss = SpreadsheetApp.openById(IP_NOTE_SPREADSHEET_ID);
  let sheet = ss.getSheetByName(IP_SHEET_NAME);
  if (sheet) return sheet;

  sheet = ss.insertSheet(IP_SHEET_NAME);
  sheet.getRange(1, 1, 1, IP_HEADERS.length).setValues([IP_HEADERS])
    .setFontWeight('bold').setBackground('#e8eaed');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 140);
  sheet.setColumnWidth(2, 140);
  sheet.setColumnWidth(3, 130);
  sheet.setColumnWidth(4, 140);
  return sheet;
}

function isIpv4Address_(s) {
  const part = '(25[0-5]|2[0-4]\\d|1\\d\\d|[1-9]?\\d)';
  return new RegExp('^' + part + '(\\.' + part + '){3}$').test(s);
}

/** 長さと中身を、途中で打ち切らずに比べる。 */
function ipSafeEquals_(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function newIpToken_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

function ipJson_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
