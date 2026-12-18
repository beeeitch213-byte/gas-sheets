// ==== 決算予定: 月のシート(カレンダー・注意書き・一覧) ====
// シートの中身は、まず「モデル」(セルごとの文字・色・結合など)を組み立て、それをまとめてシートに書く。

const CAL_DAY_WIDTH = 180; // 月〜金の列の幅(px)

const CAL_WEEKEND_WIDTH = 44; // 土日の列の幅(px)。日付が入る最小限

const CAL_MIN_ITEM_ROWS = 2; // 1週の中で、発表を並べる行の最小数

// 米国時間に発表され、日本では翌日の朝に結果が分かるもの(「指数イベント」シートの発表日は米国の日付)
const US_TIME_NEXT_DAY_EVENTS = ['MSCI', 'FOMC'];

// 会合・経済指標の注意書きに添える、日本時間の目安
const MACRO_EVENT_NOTES = {
  'FOMC': '(日本時間の朝)', '米CPI': '(日本時間の夜)', '米雇用統計': '(日本時間の夜)', 'ISM製造業': '(日本時間の深夜。計算した目安)',
  '日CPI': '(8:30)', '日雇用統計': '(8:30)', '日銀会合': '(昼ごろ)', '日銀短観': '(8:50)'
};

const CAL_COLORS = {
  text: '#1f2933', sub: '#5b6670', border: '#c9d1d9',
  head: '#24364a', headSat: '#2f5d8a', headSun: '#9c3b3b',
  sat: '#2f5d8a', sun: '#b03a3a', holiday: '#b03a3a',
  outside: '#f1f3f5', closed: '#f6f7f9', holidayBg: '#fbf0f0',
  event: '#fff4dc', eventTbd: '#eef1f4', tbdText: '#7b8794', code: '#6b7580',
  sq: '#6b46c1', index: '#0f766e', macro: '#b45309', listHead: '#e8edf2',
  overseas: '#1d4ed8', overseasBg: '#e8f0fe'
};

/** year 年 month 月のシートを作り直す。結果の要約を返す */
function buildKessanMonth_(year, month) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30 * 1000)) throw new Error('ほかの作成処理が動いています。少し待ってからやり直してください');
  try {
    const ss = SpreadsheetApp.getActive();
    if (ss.getSpreadsheetTimeZone() !== KESSAN_TIME_ZONE) ss.setSpreadsheetTimeZone(KESSAN_TIME_ZONE);

    const targets = readKessanTargets_(ss);
    const warnings = [];
    let sbi = {};
    try {
      sbi = fetchSbiSchedules_(targets.map(t => t.code));
      const failed = targets.filter(t => sbi[t.code] === null).map(t => t.name);
      if (failed.length > 0) warnings.push('SBI証券から取れなかった銘柄: ' + failed.join('・'));
    } catch (e) {
      warnings.push('SBI証券から予定時刻を取れませんでした(' + e.message + ')。時刻はすべて未定にしています');
    }
    let overseas = [];
    try {
      const r = fetchOverseasEarnings_(ss);
      overseas = r.releases;
      warnings.push.apply(warnings, r.warnings);
    } catch (e) {
      warnings.push('海外決算の日程を取れませんでした(' + e.message + ')');
    }
    let jpx = {};
    try {
      jpx = fetchJpxSchedules_().byCode;
    } catch (e) {
      warnings.push('JPX の決算発表予定日を取れませんでした(' + e.message + ')。発表日は SBI証券の予定だけです');
    }

    // 会合・経済指標(FOMC・日銀会合・CPI・雇用統計・日銀短観)の新しい日程を「指数イベント」シートに足す
    try {
      warnings.push.apply(warnings, updateMacroEvents_(ss).warnings);
    } catch (e) {
      warnings.push('会合・経済指標の日程を取り込めませんでした(' + e.message + ')');
    }

    const schedule = mergeKessanSchedules_(year, month, targets, sbi, jpx);
    const model = buildMonthModel_({
      year: year, month: month, targets: targets, schedule: schedule,
      indexEvents: readIndexEvents_(ss), overseas: overseas, warnings: warnings,
      isClosed: isJpMarketHoliday_,
      holidayName: d => getJpHolidaysForYear_(d.getFullYear())[kessanDateKey_(d)] || '',
      csvFailed: typeof jpHolidayCsvCache_ !== 'undefined' && !!(jpHolidayCsvCache_ && jpHolidayCsvCache_.failed),
      now: Utilities.formatDate(new Date(), KESSAN_TIME_ZONE, 'yyyy/MM/dd HH:mm')
    });
    const sheetName = year + '年' + month + '月';
    writeModelToSheet_(ss, sheetName, model);
    savePhoneData_(ss, sheetName, model.phone);

    return sheetName + 'のシートを作りました。対象' + targets.length + '銘柄のうち、' + month + '月に発表するのは' +
      schedule.events.length + '銘柄です' + (warnings.length > 0 ? '。\n\n注意:\n' + warnings.join('\n') : '');
  } finally {
    lock.releaseLock();
  }
}

/**
 * 対象銘柄ごとに、その月の発表日・時刻・決算期を決める。
 * 発表日は JPX を優先し、無ければ SBI の日付。時刻は SBI の日付が発表日と同じときだけ使う(違えば未定)。
 * 戻り値: { events: [{date, time, code, name, period, source}], unknown: [{code, name, info}], mismatches: [文字列] }
 */
function mergeKessanSchedules_(year, month, targets, sbi, jpx) {
  const ym = year + '-' + pad2_(month);
  const events = [], unknown = [], mismatches = [];
  targets.forEach(t => {
    const sbiList = (sbi[t.code] || []).map(e => {
      const exact = e.date.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/);
      const vague = e.date.match(/^(\d{4})\/(\d{1,2})\s*(.*)$/);
      return Object.assign({}, e, {
        dateKey: exact ? exact[1] + '-' + pad2_(+exact[2]) + '-' + pad2_(+exact[3]) : '',
        vagueMonth: !exact && vague ? vague[1] + '-' + pad2_(+vague[2]) : '',
        vagueText: !exact && vague ? vague[3].trim() : ''
      });
    });
    const sbiHit = sbiList.find(e => e.dateKey.indexOf(ym) === 0);
    const jpxHit = (jpx[t.code] || []).filter(r => r.date.indexOf(ym) === 0).sort((a, b) => a.date < b.date ? -1 : 1)[0];
    const date = jpxHit ? jpxHit.date : sbiHit ? sbiHit.dateKey : '';

    if (!date) {
      const vague = sbiList.find(e => e.vagueMonth === ym);
      const other = sbiList.find(e => e.dateKey);
      unknown.push({
        code: t.code, name: t.name,
        info: vague ? 'SBI: ' + month + '月' + (vague.vagueText || '中') + '(日付は未確定)' :
          other ? (other.status === '発表済' ? 'SBI: 前回 ' + other.date + ' 発表済、次はまだ出ていない' : 'SBI: ' + other.date + ' ' + other.status) :
            'SBI・JPX に予定なし'
      });
      return;
    }
    if (jpxHit && sbiHit && sbiHit.dateKey !== jpxHit.date) {
      mismatches.push(t.name + '(' + t.code + '): JPX ' + shortDate_(jpxHit.date) + ' / SBI ' + shortDate_(sbiHit.dateKey) + '(JPX の日付にしています)');
    }
    const sameDaySbi = sbiHit && sbiHit.dateKey === date ? sbiHit : null;
    events.push({
      date: date,
      time: sameDaySbi && sameDaySbi.time ? sameDaySbi.time : '未定',
      code: t.code, name: t.name,
      period: jpxHit ? fiscalLabel_(jpxHit) : (sbiHit ? sbiHit.type : ''),
      source: [jpxHit ? 'JPX' : '', sameDaySbi ? 'SBI' : ''].filter(Boolean).join('・')
    });
  });
  events.sort((a, b) => a.date !== b.date ? (a.date < b.date ? -1 : 1) : timeOrder_(a.time) - timeOrder_(b.time));
  return { events: events, unknown: unknown, mismatches: mismatches };
}

function fiscalLabel_(row) {
  const m = row.fiscalEnd.match(/^(\d{4})-(\d{2})/);
  return (m ? m[1] + '年' + (+m[2]) + '月期 ' : '') + row.kind;
}

/** 時刻の並び順(未定は最後) */
function timeOrder_(time) {
  const m = time.match(/^(\d{1,2}):(\d{2})$/);
  return m ? +m[1] * 60 + +m[2] : 99999;
}

function shortDate_(key) {
  const p = key.split('-');
  return (+p[1]) + '/' + (+p[2]);
}

function parseDateKey_(key) {
  const p = key.split('-');
  return new Date(+p[0], +p[1] - 1, +p[2]);
}

/** その月の SQ(第2金曜日。休場日なら前の営業日) */
function sqDateOf_(year, month, isClosed) {
  const first = new Date(year, month - 1, 1);
  const d = new Date(year, month - 1, 1 + (5 - first.getDay() + 7) % 7 + 7);
  while (isClosed(d)) d.setDate(d.getDate() - 1);
  return d;
}

/**
 * 米国の SQ(月次オプションの満期): 米国の第3金曜日。NYSE が休場なら前の営業日。
 * 第3金曜(15〜21日)に重なりうる米国の休場日は、聖金曜日(イースターの2日前)と
 * ジューンティーンス(6/19。土曜なら前の金曜 6/18 に振替)だけ。その前の木曜は休場にならない
 */
function usSqDateOf_(year, month) {
  const first = new Date(year, month - 1, 1);
  const d = new Date(year, month - 1, 1 + (5 - first.getDay() + 7) % 7 + 14);
  const easter = easterDateOf_(year);
  const goodFriday = new Date(year, easter.getMonth(), easter.getDate() - 2);
  const juneteenth = new Date(year, 5, 19);
  if (juneteenth.getDay() === 6) juneteenth.setDate(18);
  if (kessanDateKey_(d) === kessanDateKey_(goodFriday) || kessanDateKey_(d) === kessanDateKey_(juneteenth)) d.setDate(d.getDate() - 1);
  return d;
}

/** イースター(復活祭)の日付(グレゴリオ暦。Meeus/Jones/Butcher の方法) */
function easterDateOf_(year) {
  const a = year % 19, b = Math.floor(year / 100), c = year % 100;
  const d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7, m = Math.floor((a + 11 * h + 22 * l) / 451);
  const month = Math.floor((h + l - 7 * m + 114) / 31), day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(year, month - 1, day);
}

/**
 * 米国の SQ の清算の値段が決まる時刻(米国の寄り付き 9:30)の日本時間。
 * 夏時間は3月第2日曜〜11月第1日曜なので、第3金曜は3〜10月が夏時間(22:30)、11〜2月が標準時間(23:30)
 */
function usSqTimeJst_(month) {
  return month >= 3 && month <= 10 ? '22:30' : '23:30';
}

/**
 * ISM製造業景況指数の公表日の目安: 米国の第1営業日(米国時間 10:00)。1月だけは第2営業日(2023〜2026年の実績)。
 * 公式の予定表(ismworld.org)はロボット対策で読めないので計算する。月の初めにかかる米国の祝日は、
 * 元日(日曜なら翌月曜が振替)とレイバーデー(9月第1月曜)だけ
 */
function ismReleaseDateOf_(year, month) {
  const d = new Date(year, month - 1, 1);
  const usHoliday = x => (x.getMonth() === 0 && (x.getDate() === 1 || (x.getDate() === 2 && x.getDay() === 1))) ||
    (x.getMonth() === 8 && x.getDay() === 1 && x.getDate() <= 7);
  const closed = x => x.getDay() === 0 || x.getDay() === 6 || usHoliday(x);
  while (closed(d)) d.setDate(d.getDate() + 1);
  if (month === 1) do d.setDate(d.getDate() + 1); while (closed(d));
  return d;
}

/** その日より前の営業日 */
function prevOpenDay_(date, isClosed) {
  const d = new Date(date.getTime());
  do d.setDate(d.getDate() - 1); while (isClosed(d));
  return d;
}

/**
 * 月のシートのモデルを作る。
 * p: {year, month, targets, schedule, indexEvents, overseas(05_海外決算.js の releases), warnings, isClosed(Date), holidayName(Date), csvFailed, now}
 * 戻り値: { cells: {'行,列': {runs:[{t, color, bold, size}], bg, align}}, rows, cols, merges, boxes, rowHeights, colWidths }
 */
function buildMonthModel_(p) {
  const C = CAL_COLORS;
  const model = { cells: {}, rows: 0, cols: 7, merges: [], boxes: [], rowHeights: {}, colWidths: [] };
  const set = (r, c, cell) => { model.cells[r + ',' + c] = cell; model.rows = Math.max(model.rows, r); };
  const ym = p.year + '-' + pad2_(p.month);
  const listed = {};
  p.targets.forEach(t => { listed[t.code] = true; });
  for (let c = 1; c <= 7; c++) model.colWidths.push(c <= 5 ? CAL_DAY_WIDTH : CAL_WEEKEND_WIDTH);

  // 指数イベント: 日付ごとの印と、注意書き。
  // 発効日がある行は指数の定期見直し(発表と実施の印)、発効日が無い行は会合・経済指標(その日だけの印)
  const C_MARK = { review: C.index, macro: C.macro, market: C.sq };
  const marks = {}, indexNotes = [], macroNotes = [];
  const monthStart = new Date(p.year, p.month - 1, 1);
  const addMark = (d, label, kind, time) => (marks[kessanDateKey_(d)] = marks[kessanDateKey_(d)] || []).push({ label: label, color: C_MARK[kind], time: time || '' });
  // スマホ用の画像で印に添える時刻の目安(「(日本時間の朝)」→「朝」)
  const macroTimeOf = index => (MACRO_EVENT_NOTES[index] || '').replace(/^\(|\)$/g, '').replace(/^日本時間の/, '').replace(/。.*$/, '');
  p.indexEvents.forEach(e => {
    if (e.index === 'NVIDIA決算') return; // 海外決算(05_海外決算.js)に移した。シートに残っている行は使わない
    // 遠い先の回は見ない(休場日の判定で、祝日がまだ出ていない年を調べに行かないため)
    if (Math.abs(parseDateKey_(e.effective || e.announce) - monthStart) > 75 * 86400000) return;
    let announceDay = e.announce ? parseDateKey_(e.announce) : null;
    if (announceDay && US_TIME_NEXT_DAY_EVENTS.indexOf(e.index) !== -1) announceDay.setDate(announceDay.getDate() + 1); // 米国時間の発表は日本の翌朝
    const inMonth = d => d && kessanDateKey_(d).indexOf(ym) === 0;

    if (!e.effective) {
      if (!inMonth(announceDay)) return;
      addMark(announceDay, e.index, 'macro', macroTimeOf(e.index));
      macroNotes.push({ key: kessanDateKey_(announceDay), text: e.index + ' ' + shortDate_(kessanDateKey_(announceDay)) + (MACRO_EVENT_NOTES[e.index] || '') });
      return;
    }
    const closeDay = prevOpenDay_(parseDateKey_(e.effective), p.isClosed);
    let hit = false;
    [[announceDay, e.index + '発表'], [closeDay, e.index + '実施']].forEach(([d, label]) => {
      if (inMonth(d)) {
        addMark(d, label, 'review');
        hit = true;
      }
    });
    if (!hit) return;
    const runs = [{ t: e.index + '(' + e.round + 'の見直し): ', bold: true },
      { t: '発表 ' + (announceDay ? shortDate_(kessanDateKey_(announceDay)) : '未定') + '、実施 ' + shortDate_(kessanDateKey_(closeDay)) + ' 大引け' }];
    if (e.adds || e.removes) {
      runs.push({ t: '。採用 ' });
      runs.push.apply(runs, stockListRuns_(e.adds, listed));
      runs.push({ t: ' / 除外 ' });
      runs.push.apply(runs, stockListRuns_(e.removes, listed));
    }
    indexNotes.push(runs);
  });
  // 計算で決まるもの: ISM製造業景況指数(米国の第1営業日)と、権利付き最終日(月末の営業日の2営業日前)
  const ismDay = ismReleaseDateOf_(p.year, p.month);
  addMark(ismDay, 'ISM製造業', 'macro', macroTimeOf('ISM製造業'));
  macroNotes.push({ key: kessanDateKey_(ismDay), text: 'ISM製造業 ' + shortDate_(kessanDateKey_(ismDay)) + MACRO_EVENT_NOTES['ISM製造業'] });
  const lastOpenDay = prevOpenDay_(new Date(p.year, p.month, 1), p.isClosed);
  addMark(prevOpenDay_(prevOpenDay_(lastOpenDay, p.isClosed), p.isClosed), '権利付最終', 'market');
  // 米国の SQ(第3金曜。3・6・9・12月は先物・オプションが同時に満期)。清算の値段は米国の寄り付きで決まる(日本の金曜の夜)
  const usSqDay = usSqDateOf_(p.year, p.month);
  const usSqLabel = [3, 6, 9, 12].indexOf(p.month) !== -1 ? '米MSQ' : '米SQ';
  addMark(usSqDay, usSqLabel, 'market', usSqTimeJst_(p.month));
  const usSqNote = [{ t: usSqLabel + ': ', bold: true, color: C.sq },
    { t: shortDate_(kessanDateKey_(usSqDay)) + ' ' + usSqTimeJst_(p.month) + '(日本時間)に米国の寄り付きで清算の値段が決まる' +
      (usSqLabel === '米MSQ' ? '。株価指数の先物・オプションと個別株オプションが同時に満期で、S&P500 の定期の入れ替えの実施日(大引け)とも重なる' : '') }];

  let macroNoteRuns = null;
  if (macroNotes.length > 0) {
    macroNotes.sort((a, b) => a.key < b.key ? -1 : a.key > b.key ? 1 : 0);
    indexNotes.push(macroNoteRuns = [{ t: '会合・経済指標: ', bold: true }, { t: macroNotes.map(n => n.text).join('、') }]);
  }

  // 見出し
  set(1, 1, { runs: [{ t: '決算発表スケジュール ' + p.year + '年' + p.month + '月', bold: true, size: 16 }] });
  model.merges.push([1, 1, 1, 7]);
  model.rowHeights[1] = 32;
  set(2, 1, { runs: [{ t: p.targets.length + '銘柄のうち' + p.month + '月発表 ' + p.schedule.events.length + '銘柄 / 発表日は JPX、時刻は SBI証券の予定時刻(前年同期の開示時刻) / ' + p.now + ' 時点', color: C.sub, size: 9 }] });
  model.merges.push([2, 1, 1, 7]);
  const dow = ['月', '火', '水', '木', '金', '土', '日'];
  const headRow = 4;
  dow.forEach((label, i) => set(headRow, i + 1, {
    runs: [{ t: label, bold: true, color: '#ffffff' }], align: 'center',
    bg: i === 5 ? C.headSat : i === 6 ? C.headSun : C.head
  }));
  model.rowHeights[headRow] = 24;

  // カレンダー(月曜始まり。1週 = 日付の行 + 発表の行)
  const byDate = {};
  p.schedule.events.forEach(e => { (byDate[e.date] = byDate[e.date] || []).push(e); });
  // 海外決算(日本時間)は、日本株の発表と同じ行に時刻順で並べる(青)。スマホ用の画像では印にする
  const overseas = (p.overseas || []).filter(o => o.date.indexOf(ym) === 0)
    .sort((a, b) => a.date !== b.date ? (a.date < b.date ? -1 : 1) : timeOrder_(a.time) - timeOrder_(b.time));
  const overseasByDate = {};
  overseas.forEach(o => { (overseasByDate[o.date] = overseasByDate[o.date] || []).push(o); });
  const overseasTime = o => o.time === '未定' ? '未定' : o.time + (o.approx ? '頃' : '');
  const overseasName = o => o.name + (o.estimated ? '(予定)' : '');
  const itemsOf = key => (overseasByDate[key] || []).concat(byDate[key] || [])
    .sort((a, b) => timeOrder_(a.time) - timeOrder_(b.time));
  const sq = kessanDateKey_(sqDateOf_(p.year, p.month, p.isClosed));
  const sqLabel = [3, 6, 9, 12].indexOf(p.month) !== -1 ? 'MSQ' : 'SQ'; // 3・6・9・12月はメジャーSQ
  const first = new Date(p.year, p.month - 1, 1);
  const start = new Date(p.year, p.month - 1, 1 - (first.getDay() + 6) % 7);
  let row = headRow + 1;
  for (let w = new Date(start.getTime()); w.getMonth() === p.month - 1 || w < first; w.setDate(w.getDate() + 7)) {
    const days = [];
    for (let i = 0; i < 7; i++) days.push(new Date(w.getFullYear(), w.getMonth(), w.getDate() + i));
    const itemRows = Math.max(CAL_MIN_ITEM_ROWS, ...days.map(d => itemsOf(kessanDateKey_(d)).length));
    days.forEach((d, i) => {
      const col = i + 1;
      const key = kessanDateKey_(d);
      const inMonth = d.getMonth() === p.month - 1;
      const closed = p.isClosed(d);
      const holiday = inMonth ? p.holidayName(d) : '';
      const bg = !inMonth ? C.outside : i >= 5 ? C.closed : closed ? C.holidayBg : null;
      const runs = [];
      if (inMonth) {
        runs.push({ t: String(d.getDate()), bold: true, size: 11, color: i === 5 ? C.sat : (i === 6 || closed) ? C.sun : C.text });
        if (i < 5 && holiday) runs.push({ t: ' ' + holiday, color: C.holiday, size: 8 });
        if (i < 5 && closed && !holiday) runs.push({ t: ' 休場', color: C.holiday, size: 8 });
        if (key === sq) runs.push({ t: ' ' + sqLabel, bold: true, color: C.sq, size: 8 });
        (marks[key] || []).forEach(m => runs.push({ t: ' ' + m.label, bold: true, color: m.color, size: 8 }));
      }
      set(row, col, { runs: runs, bg: bg, align: i >= 5 ? 'center' : null });
      const items = inMonth ? itemsOf(key) : [];
      for (let k = 0; k < itemRows; k++) {
        const e = items[k];
        const tbd = e && e.time === '未定';
        if (e && e.symbol) {
          set(row + 1 + k, col, {
            runs: [{ t: overseasTime(e) + ' ', bold: true, color: C.overseas }, { t: overseasName(e), color: C.overseas }, { t: ' ' + e.symbol, color: C.code, size: 8 }],
            bg: C.overseasBg
          });
          continue;
        }
        set(row + 1 + k, col, e ? {
          runs: [{ t: e.time + ' ', bold: true, color: tbd ? C.tbdText : C.text },
            { t: e.name, color: tbd ? C.tbdText : C.text }, { t: ' ' + e.code, color: C.code, size: 8 }],
          bg: tbd ? C.eventTbd : C.event
        } : { runs: [], bg: bg });
      }
      model.boxes.push([row, col, itemRows + 1, 1]);
    });
    model.rowHeights[row] = 22;
    row += itemRows + 1;
  }

  // 注意書き(その月に関係するものだけ)
  const notes = indexNotes.slice();
  notes.push(usSqNote);
  if (overseas.length > 0) {
    notes.push([{ t: '海外決算(青): ', bold: true, color: C.overseas },
      { t: '時刻は日本時間。「(予定)」は会社がまだ日付を出していない TradingView の予想、「頃」は前回の発表時刻からの目安' }]);
  }
  if (p.schedule.mismatches.length > 0) notes.push([{ t: 'JPX と SBI で日付が違う: ', bold: true }, { t: p.schedule.mismatches.join(' / ') }]);
  const vague = p.schedule.unknown.filter(u => /日付は未確定/.test(u.info)).map(u => u.name + '(' + u.info.replace(/^SBI: |\(日付は未確定\)$/g, '') + ')');
  if (vague.length > 0) notes.push([{ t: '日付が未確定: ', bold: true }, { t: vague.join('・') }]);
  const tbd = p.schedule.events.filter(e => e.time === '未定').map(e => e.name);
  const tbdRuns = tbd.length > 0 ? [{ t: '時刻が未定: ', bold: true }, { t: tbd.join('・') }] : null;
  if (tbdRuns) notes.push(tbdRuns);
  if (p.csvFailed) notes.push([{ t: '注意: ', bold: true }, { t: '内閣府の祝日 CSV が取れなかったため、祝日が抜けている可能性があります' }]);
  p.warnings.forEach(w => notes.push([{ t: '注意: ', bold: true, color: C.holiday }, { t: w }]));

  // スマホ用の画像(04_スマホ画像.js)に渡すデータ: その月の日ごとの印と発表、注意書き(文字だけ)
  model.phone = {
    year: p.year, month: p.month, now: p.now, targets: p.targets.length, count: p.schedule.events.length,
    days: [], notes: notes.filter(runs => runs !== macroNoteRuns && runs !== tbdRuns).map(runs => runs.map(r => r.t).join('')) // 会合・経済指標の時刻は印に、未定は一覧に出るので省く
  };
  for (let d = new Date(first.getTime()); d.getMonth() === p.month - 1; d.setDate(d.getDate() + 1)) {
    const key = kessanDateKey_(d);
    const dayMarks = (key === sq ? [{ label: sqLabel, color: C.sq }] : []).concat(marks[key] || [])
      .concat((overseasByDate[key] || []).map(o => ({ label: overseasName(o), color: C.overseas, time: overseasTime(o) })));
    model.phone.days.push({
      day: d.getDate(), dow: (d.getDay() + 6) % 7, closed: p.isClosed(d), holiday: p.holidayName(d),
      marks: dayMarks, events: (byDate[key] || []).map(e => ({ time: e.time, name: e.name, code: e.code }))
    });
  }
  row++;
  notes.forEach(runs => {
    set(row, 1, { runs: runs.map(r => Object.assign({ size: 9 }, r)), wrap: true });
    model.merges.push([row, 1, 1, 7]);
    const length = runs.reduce((n, r) => n + r.t.length, 0);
    model.rowHeights[row] = 6 + 16 * Math.max(1, Math.ceil(length / 95));
    row++;
  });

  // 一覧
  row++;
  set(row, 1, { runs: [{ t: '一覧(' + p.schedule.events.length + '銘柄)', bold: true, size: 12 }] });
  model.rowHeights[row] = 26;
  row++;
  const listHead = ['発表日', '時刻', '銘柄', '決算期', '出典'];
  listHead.forEach((h, i) => set(row, i + 1, { runs: [{ t: h, bold: true }], bg: C.listHead }));
  const tableTop = row;
  row++;
  p.schedule.events.forEach(e => {
    const d = parseDateKey_(e.date);
    const tbdRow = e.time === '未定';
    set(row, 1, { runs: [{ t: shortDate_(e.date) + '(' + dow[(d.getDay() + 6) % 7] + ')' }] });
    set(row, 2, { runs: [{ t: e.time, bold: !tbdRow, color: tbdRow ? C.tbdText : C.text }] });
    set(row, 3, { runs: [{ t: e.name + ' ' }, { t: e.code, color: C.code, size: 8 }] });
    set(row, 4, { runs: [{ t: e.period }] });
    set(row, 5, { runs: [{ t: e.source, color: C.sub }] });
    row++;
  });
  if (p.schedule.events.length === 0) {
    set(row, 1, { runs: [{ t: 'この月に発表する銘柄はありません', color: C.sub }] });
    model.merges.push([row, 1, 1, 5]);
    row++;
  }
  model.boxes.push([tableTop, 1, row - tableTop, 5]);

  if (p.schedule.unknown.length > 0) {
    row++;
    set(row, 1, { runs: [{ t: 'この月の発表予定が確認できない銘柄(' + p.schedule.unknown.length + '銘柄)', bold: true, size: 12 }] });
    model.merges.push([row, 1, 1, 5]);
    model.rowHeights[row] = 26;
    row++;
    const top = row;
    p.schedule.unknown.forEach(u => {
      set(row, 1, { runs: [{ t: u.name + ' ' }, { t: u.code, color: C.code, size: 8 }] });
      set(row, 2, { runs: [{ t: u.info, color: C.sub }] });
      model.merges.push([row, 2, 1, 4]);
      row++;
    });
    model.boxes.push([top, 1, row - top, 5]);
  }
  model.rows = Math.max(model.rows, row - 1);
  return model;
}

/** 「5016 JX金属、6525 …」を runs にする(決算情報取得銘柄に入っている銘柄は太字) */
function stockListRuns_(text, listed) {
  if (!text) return [{ t: 'なし' }];
  const runs = [];
  text.split('、').filter(Boolean).forEach((s, i) => {
    if (i > 0) runs.push({ t: '、' });
    runs.push({ t: s, bold: !!listed[s.split(' ')[0].toUpperCase()] });
  });
  return runs;
}

/** モデルをシートに書く(シートが無ければ作る。あれば中身を消して書き直す) */
function writeModelToSheet_(ss, sheetName, model) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName, monthSheetPosition_(ss, sheetName));
  } else {
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
    sheet.clear();
  }
  if (sheet.getMaxRows() < model.rows) sheet.insertRowsAfter(sheet.getMaxRows(), model.rows - sheet.getMaxRows());
  sheet.setHiddenGridlines(true);

  const rich = [], bgs = [], aligns = [];
  for (let r = 1; r <= model.rows; r++) {
    const richRow = [], bgRow = [], alignRow = [];
    for (let c = 1; c <= model.cols; c++) {
      const cell = model.cells[r + ',' + c] || { runs: [] };
      richRow.push(toRichText_(cell.runs));
      bgRow.push(cell.bg || '#ffffff');
      alignRow.push(cell.align || 'left');
    }
    rich.push(richRow);
    bgs.push(bgRow);
    aligns.push(alignRow);
  }
  const all = sheet.getRange(1, 1, model.rows, model.cols);
  all.setRichTextValues(rich).setBackgrounds(bgs).setHorizontalAlignments(aligns).setVerticalAlignment('middle').setWrap(false);
  model.merges.forEach(m => sheet.getRange(m[0], m[1], m[2], m[3]).merge());
  Object.keys(model.cells).forEach(key => {
    if (model.cells[key].wrap) sheet.getRange(+key.split(',')[0], +key.split(',')[1]).setWrap(true).setVerticalAlignment('top');
  });
  model.boxes.forEach(b => sheet.getRange(b[0], b[1], b[2], b[3])
    .setBorder(true, true, true, true, null, null, CAL_COLORS.border, SpreadsheetApp.BorderStyle.SOLID));
  model.colWidths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
  for (let r = 1; r <= model.rows; r++) sheet.setRowHeight(r, model.rowHeights[r] || 21);
  removeBlankDefaultSheet_(ss, sheet);
  sheet.activate();
}

function toRichText_(runs) {
  const text = runs.map(r => r.t).join('');
  const builder = SpreadsheetApp.newRichTextValue().setText(text);
  let pos = 0;
  runs.forEach(r => {
    if (r.t.length > 0) {
      const style = SpreadsheetApp.newTextStyle().setForegroundColor(r.color || CAL_COLORS.text).setBold(!!r.bold).setFontSize(r.size || 10).build();
      builder.setTextStyle(pos, pos + r.t.length, style);
    }
    pos += r.t.length;
  });
  return builder.build();
}

/** 月のシートは新しい月が左に来るように並べる(指数イベントなど、月のシートでないものは右) */
function monthSheetPosition_(ss, sheetName) {
  const order = name => {
    const m = name.match(/^(\d{4})年(\d{1,2})月$/);
    return m ? +m[1] * 12 + +m[2] : null;
  };
  const mine = order(sheetName);
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    const o = order(sheets[i].getName());
    if (o === null || o < mine) return i;
  }
  return sheets.length;
}

/** ファイルを作ったときの空の「シート1」は、ほかのシートができたら消す */
function removeBlankDefaultSheet_(ss, keep) {
  ss.getSheets().forEach(s => {
    if (s.getSheetId() !== keep.getSheetId() && /^(シート|Sheet)1$/.test(s.getName()) && s.getLastRow() === 0 && s.getLastColumn() === 0) {
      ss.deleteSheet(s);
    }
  });
}
