function onOpen() {
  try {
    const today = new Date();
    const sheet = getTargetSheet(today);
    if (sheet) sheet.activate();
  } catch (e) {
    Logger.log('onOpenでのシート切り替えに失敗: ' + e);
  }
  addStockMenu();
}

// ==== メニュー ====
// 「データ更新」「データ修正」は、サブメニューで中の機能が見える。選ぶと、まとめたダイアログ(DataUpdateDialog / DataFixDialog)が
// その項目を選んだ状態で開く(並びは50音順。項目の中身は DATA_DIALOG_ITEMS_)
function addStockMenu() {
  const ui = SpreadsheetApp.getUi();
  const sub = kind => {
    const menu = ui.createMenu(kind === 'fix' ? 'データ修正' : 'データ更新');
    DATA_DIALOG_ITEMS_[kind].forEach(item => menu.addItem(item.label, item.menuFn));
    return menu;
  };
  ui.createMenu('機能')
    .addItem('新規銘柄を追加', 'addNewStockUI')
    .addItem('銘柄を削除', 'deleteStockUI')
    .addItem('銘柄を並び替え', 'reorderStocksUI')
    .addItem('色の設定', 'colorSettingsUI')
    .addItem('決算情報取得銘柄', 'kessanTargetUI')
    .addSeparator()
    .addSubMenu(sub('update'))
    .addSubMenu(sub('fix'))
    .addToUi();
}

// ==== メニューから実行するためのラッパー ====

/**
 * 関数を実行し、返ってきたメッセージ(なければ既定文)をポップアップ表示する。
 * 時間のかかる処理は実行時間の上限前に安全に止まり、再実行で続きから進む作りになっている。
 */
function runLibFromMenu_(fn, defaultMessage, failPrefix) {
  const ui = SpreadsheetApp.getUi();
  try {
    const message = fn();
    ui.alert(message || defaultMessage);
  } catch (e) {
    ui.alert(failPrefix + ': ' + e.message);
  }
}

// ==== データ更新・データ修正のダイアログ ====

/**
 * ダイアログの項目(50音順)。key はダイアログとサーバーのやりとりに使う名前、menuFn はメニューから開く関数。
 * handoff: 実行すると別のダイアログに切り替わる / confirm: 実行の前にダイアログの中でもう一度確かめる文
 */
const DATA_DIALOG_ITEMS_ = {
  update: [
    { key: 'shortSell', menuFn: 'openDataUpdateShortSell', label: '空売り集計を更新(日付入力)',
      desc: '空売り集計シートに、指定した日(期間)の空売り集計(JPX の PDF)を入れます。新しい日ほど上に足します。', time: '1日あたり10秒ほど' },
    { key: 'close', menuFn: 'openDataUpdateClose', label: '終値・市場別売買代金・信用残を更新',
      desc: '日本株は、月次シートの終値・前日比・売買代金(銘柄)、市場別売買代金・出来高(市場ブロック)、信用残を、指定した日(期間)か月の分だけ取り直して上書きします(オン・オフで選べます)。'
        + '月を指定すると、シートが無ければ作ります(来月はシートだけ)。2026年9月より前の月は昔のレイアウトで作り、そのシートだけを当月の銘柄・並び順に合わせて終値・週ごとの信用残を埋めます(あれば「空いているところを埋める」も選べます)。米国株は終値・前日比・売買代金だけです。',
      time: '1日あたり10〜20秒ほど(1か月で数分。時間が足りないときは自動で続きを実行します)' },
    { key: 'jpxStats', menuFn: 'openDataUpdateJpxStats', label: '投資部門別売買状況を更新(週を選ぶ)',
      desc: '投資部門別売買状況(T/V DB シート)に、選んだ週の分を JPX の Excel から入れます(取れるのは 2026/9/24〜25 の週から)。', time: '1週あたり10秒ほど' },
    { key: 'program', menuFn: 'openDataUpdateProgram', label: 'プログラム売買・裁定取引を更新(過去分も)',
      desc: 'プログラムシートを更新します。日ごとはページにある直近10日分、週ごとはバックナンバー(2023年から)の、まだ入っていない週も入れます。', time: '数十秒〜数分' },
    { key: 'usDaily', menuFn: 'openDataUpdateUsDaily', label: '米国株の終値を今すぐ更新',
      desc: '米国株の月次シート(US)の直近14日の空いているところを、終値がそろった最後の米国の取引日まで埋めます(毎朝7時台の自動更新と同じ)。', time: '10秒ほど' }
  ],
  fix: [
    { key: 'pastSync', menuFn: 'openDataFixPastSync', label: '過去のシートを当月に合わせる', handoff: true,
      desc: '当月以外の月次シートを、当月の銘柄・並び順に合わせます(無い銘柄の列は消し、足りない銘柄は足して終値・信用残を埋め、並べ替えます)。バックグラウンドで進み、進み具合は小さなダイアログに出ます。',
      time: '数分〜数十分(バックグラウンド)' },
    { key: 'formats', menuFn: 'openDataFixFormats', label: '基準セルの書式を全銘柄に再適用',
      desc: 'テンプレート(TP JP)の基準行(6行目・39行目)の書式を、当月シートの市場ブロックと全銘柄にかけ直します。', time: '数十秒' },
    { key: 'industry', menuFn: 'openDataFixIndustry', label: '業種情報を取り直す(銘柄選択)', handoff: true,
      desc: '銘柄を選んで、業種を Yahoo!ファイナンスから取り直し、全部のシートの業種の欄を直します。銘柄を選ぶダイアログに切り替わります。', time: '1銘柄1〜2秒' },
    { key: 'trim', menuFn: 'openDataFixTrim', label: '使っていない行・列を消す',
      confirm: '全部のシートの、使っていない下の行・右の列を消して、余白を5行・5列にそろえます。よければもう一度「実行」を押してください。',
      desc: '全部のシートの、使っていない下の行・右の列を消して、余白を5行・5列にそろえます(値・式・ボタン・画像・グラフのある行・列は消しません)。', time: '1〜2分' },
    { key: 'db', menuFn: 'openDataFixDb', label: 'データベースを作り直す', handoff: true,
      confirm: '選んだデータベースを取り直して上書きします(3年より前の行はそのまま)。よければもう一度「実行」を押してください。',
      desc: '選んだデータベースを取り直します(「全部取り直す」は上書き、「空いているところだけ埋める」は入っている値をそのままにします)。'
        + '日本株の終値(DB)は全銘柄の直近3年分、米国株(US DB・US 代金)は全銘柄の直近3年分とスパークライン、'
        + '信用残(信用残 DB)は全銘柄の3年前〜2026/9/25 の週ごと(Yahoo!ファイナンス)と 2026/10/2 からの毎日(JPX。ドライブの保存データ)。'
        + 'バックグラウンドで進み、過去のシートを当月に合わせる処理が動いているときは、終わるまで待ちます。',
      time: '数分〜60分(実際に動いた時間が60分になったら止まり、もう一度実行すると続きから)' },
    { key: 'usPast', menuFn: 'openDataFixUsPast', label: '米国株の過去のシートを作る',
      desc: 'JP のシートがある月のうち、US のシートが無い月の分をテンプレート(TP US)から作り、米株のシートの全部の空いているところを埋めます。', time: '1〜2分' }
  ]
};

const DATA_DIALOG_LAST_RUN_PROPERTY = 'DATA_DIALOG_LAST_RUN'; // 項目ごとの前回の実行(メニューから実行したときだけ){key: '12/20 8:11 完了'}

// メニューの項目(サブメニューの関数は名前で呼ばれるので、項目ごとに1つずつ置く)
function openDataUpdateShortSell() { showDataDialog_('update', 'shortSell'); }
function openDataUpdateClose() { showDataDialog_('update', 'close'); }
function openDataUpdateJpxStats() { showDataDialog_('update', 'jpxStats'); }
function openDataUpdateProgram() { showDataDialog_('update', 'program'); }
function openDataUpdateUsDaily() { showDataDialog_('update', 'usDaily'); }
function openDataFixPastSync() { showDataDialog_('fix', 'pastSync'); }
function openDataFixFormats() { showDataDialog_('fix', 'formats'); }
function openDataFixIndustry() { showDataDialog_('fix', 'industry'); }
function openDataFixTrim() { showDataDialog_('fix', 'trim'); }
function openDataFixDb() { showDataDialog_('fix', 'db'); }
function openDataFixUsPast() { showDataDialog_('fix', 'usPast'); }

/** まとめたダイアログを、key の項目を選んだ状態で開く */
function showDataDialog_(kind, key) {
  const t = HtmlService.createTemplateFromFile(kind === 'fix' ? 'DataFixDialog' : 'DataUpdateDialog');
  t.infoJson = JSON.stringify(dataDialogInfo_(kind));
  t.initialKey = key;
  const html = t.evaluate().setWidth(560).setHeight(kind === 'fix' ? 600 : 720);
  SpreadsheetApp.getUi().showModalDialog(html, kind === 'fix' ? 'データ修正' : 'データ更新');
}

function readDataDialogLastRuns_() {
  try {
    return JSON.parse(PropertiesService.getScriptProperties().getProperty(DATA_DIALOG_LAST_RUN_PROPERTY) || '{}');
  } catch (e) {
    return {};
  }
}

/** 前回の実行を記録して、その文を返す(例: 12/20 8:11 完了) */
function recordDataDialogRun_(key, result) {
  const runs = readDataDialogLastRuns_();
  runs[key] = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'M/d H:mm') + ' ' + result;
  PropertiesService.getScriptProperties().setProperty(DATA_DIALOG_LAST_RUN_PROPERTY, JSON.stringify(runs));
  return runs[key];
}

/** ダイアログに渡す中身: 項目(前回の実行つき)と、月次シートの一覧(月を指定するときに、あるか・ないかを出す) */
function dataDialogInfo_(kind) {
  const runs = readDataDialogLastRuns_();
  const info = {
    items: DATA_DIALOG_ITEMS_[kind].map(item => ({
      key: item.key, label: item.label, desc: item.desc, time: item.time,
      handoff: !!item.handoff, confirm: item.confirm || '', lastRun: runs[item.key] || ''
    }))
  };
  if (kind === 'update') {
    const names = getMainSpreadsheet().getSheets().map(s => s.getName());
    info.jpSheets = names.filter(n => parseYearMonthFromSheetName(n));
    info.usSheets = names.filter(n => parseUsMonthSheetName_(n));
    info.currentLayoutFirstIndex = CURRENT_LAYOUT_FIRST_INDEX_;
    info.oldestIndex = MONTH_SHEET_OLDEST_INDEX_;
  } else {
    info.dbResume = dbRebuildResumeInfo_(); // データベースの作り直しが時間の上限で止まっていれば、その残り
  }
  return info;
}

/**
 * ダイアログの「実行」から。決まった項目(DATA_DIALOG_ITEMS_)だけを実行する。
 * 戻り値: { message, next(続きがあるとき。ダイアログが from に入れてもう一度呼ぶ), handoff(別のダイアログに切り替えた), lastRun }
 */
function runDataDialogItem(kind, key, params) {
  const item = (DATA_DIALOG_ITEMS_[kind] || []).find(i => i.key === key);
  if (!item) throw new Error('知らない項目です: ' + key);
  let result;
  try {
    result = runDataDialogItem_(key, params || {});
  } catch (e) {
    recordDataDialogRun_(key, 'エラー');
    throw e;
  }
  if (!result || typeof result === 'string') result = { message: result || '' };
  result.lastRun = recordDataDialogRun_(key, result.next ? '途中まで' : (result.handoff ? '開始' : '完了'));
  return result;
}

function runDataDialogItem_(key, p) {
  switch (key) {
    case 'shortSell':
      if (!p.start) throw new Error('日付を入力してください');
      if ((p.end || p.start) === p.start) return updateShortSellForDateInput(p.start);
      return updateShortSellForDateRangeInput(p.start, p.end);
    case 'close':
      return runCloseUpdateFromDialog_(p); // 04_終値・市場
    case 'jpxStats':
      if (!p.start) throw new Error('週を選択してください');
      return updateJpxStatsForDateRangeInput(p.start, p.end || p.start, !!p.force);
    case 'program':
      return programUpdate_(true) || 'プログラム売買を更新しました'; // 週ごとはバックナンバー(2023年から)も見る
    case 'usDaily':
      return updateUsDailyClose();
    case 'pastSync': {
      const state = startPastSheetSyncWithDialog_('過去のシートを当月に合わせます');
      return state ? { message: '過去のシートを当月に合わせています', handoff: true } : '当月シート以外の月次シートがありません';
    }
    case 'formats':
      return reapplyAllFormatsFromTemplate() || '基準セルの書式を再適用しました';
    case 'industry':
      addIndustryBulkUI(); // 銘柄を選ぶダイアログに切り替わる
      return { message: '銘柄を選ぶダイアログを開きました', handoff: true };
    case 'trim':
      return trimAllSheetsToMargin() || '使っていない行・列を消しました';
    case 'db':
      return startDatabaseRebuildFromDialog_(p); // 05_データベース・書式
    case 'usPast':
      return createUsPastSheets();
  }
  throw new Error('知らない項目です: ' + key);
}

/** DataUpdateDialog の「投資部門別売買状況を更新」の年プルダウンから。その年に存在する週の一覧(新しい順)を返す */
function listJpxWeeksForYearUI(year) {
  return listJpxWeeksForYear(year);
}
