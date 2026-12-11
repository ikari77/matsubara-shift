// 初回セットアップ：GASエディタで setup() を1回実行する
function setup() {
  const missing = ['DATA_SS_ID', 'ADMIN_PIN'].filter(k => !PROPS.getProperty(k));
  if (missing.indexOf('DATA_SS_ID') >= 0) {
    const ss = SpreadsheetApp.create('松原シフト作成アプリ_データ');
    PROPS.setProperty('DATA_SS_ID', ss.getId());
    console.log('データ用スプレッドシートを作成しました: ' + ss.getUrl());
  }
  const ss = db_();
  Object.keys(SHEETS).forEach(name => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const head = SHEETS[name];
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
    sh.setFrozenRows(1);
  });
  const def = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);

  if (!readAll_('shiftTypes').length) replaceAll_('shiftTypes', defaultShiftTypes_());
  if (!readAll_('rules').length) replaceAll_('rules', [
    { id: Utilities.getUuid(), key: 'needWeekday', value: '3-4' },
    { id: Utilities.getUuid(), key: 'needSaturday', value: '2-3' },
    { id: Utilities.getUuid(), key: 'needSunday', value: '0' },
    { id: Utilities.getUuid(), key: 'aiNote', value: '' },
  ]);
  if (PROPS.getProperty('SOURCE_SS_ID') && !readAll_('staff').length) importFromOriginal();

  const still = ['ADMIN_PIN'].filter(k => !PROPS.getProperty(k));
  console.log(still.length ? '未設定のスクリプトプロパティ: ' + still.join(', ') : 'セットアップ完了');
  console.log('任意: SOURCE_SS_ID（元のシフト表）, HOLIDAY_SS_ID（年間休日表）, ANTHROPIC_API_KEY（AIで下書き）');
}

function defaultShiftTypes_() {
  // category: 出勤 / 有給 / 休み    dailyGroup: 日ごとの人数を数える区分
  return [
    ['B型 9:00-18:00', 'B9-18', '出勤', 'B型', 'する', '#dbeafe'],
    ['B型 9:00-17:00', 'B9-17', '出勤', 'B型', 'する', '#e0f2fe'],
    ['B型花屋 9:00-18:00', '花9-18', '出勤', '花屋', 'する', '#fce7f3'],
    ['B型 9:00-12:00', 'B9-12', '出勤', '', 'する', '#ecfccb'],
    ['有給', '有給', '有給', '', 'する', '#fef3c7'],
    ['×', '×', '休み', '', 'しない', '#f3f4f6'],
    ['法定休日', '法休', '休み', '', 'しない', '#e5e7eb'],
  ].map((r, i) => ({
    id: Utilities.getUuid(), order: i + 1, label: r[0], short: r[1],
    category: r[2], dailyGroup: r[3], toOplus: r[4], color: r[5],
  }));
}

// 元のスプレッドシート（SOURCE_SS_ID）の「設定」「マスタ」「oplus-D」「入力」を取り込む
// 何度実行しても、スタッフとシフト種類は上書き、月のシフトはその月だけ入れ替え
function importFromOriginal() {
  if (!PROPS.getProperty('ADMIN_PIN')) throw new Error('先にスクリプトプロパティ ADMIN_PIN を設定してください');
  const src = SpreadsheetApp.openById(PROPS.getProperty('SOURCE_SS_ID'));

  // シフト種類
  const master = src.getSheetByName('マスタ').getDataRange().getDisplayValues().slice(1)
    .map(r => r[0]).filter(String);
  const defs = defaultShiftTypes_();
  const types = master.map((label, i) => {
    const d = defs.find(x => x.label === label);
    return d ? Object.assign({}, d, { order: i + 1 }) : {
      id: Utilities.getUuid(), order: i + 1, label, short: label.replace('B型', 'B').replace(/:00/g, ''),
      category: /B型/.test(label) ? '出勤' : '休み', dailyGroup: '', toOplus: 'する', color: '#f5f5f5',
    };
  });
  replaceAll_('shiftTypes', types);

  // スタッフ（設定シート）
  const conf = src.getSheetByName('設定').getDataRange().getDisplayValues().slice(1);
  const staff = [];
  conf.forEach(r => {
    const name = String(r[0]).trim();
    if (!name || /^\d|：/.test(name)) return; // メモ行は除く
    staff.push({
      id: Utilities.getUuid(), order: staff.length + 1, name, empNo: r[1], weeklyDays: r[2],
      hours: r[3], defaultShift: r[4], fixedDays: /[月火水木金土日]/.test(r[5]) ? r[5] : '',
      note: /[月火水木金土日]/.test(r[5]) ? '' : r[5], active: 'はい',
    });
  });
  replaceAll_('staff', staff);

  // 今入っている月（oplus-D と 入力）
  const od = src.getSheetByName('oplus-D').getDataRange().getDisplayValues();
  const inp = src.getSheetByName('入力').getDataRange().getDisplayValues();
  const dates = od[0].slice(2).map(normDate_).filter(Boolean);
  if (!dates.length) return;
  const monthKey = dates[0].slice(0, 7);
  const cells = [];
  const ids = [];
  od.slice(1).forEach((r, i) => {
    const name = String(r[0]).trim();
    if (!name) return;
    const st = matchStaff_(staff, name, r[1]);
    if (!st) return;
    if (r[1] && !st.empNo) st.empNo = r[1];
    ids.push(st.id);
    const ir = inp.find(x => normName_(x[0]) === normName_(name)) || [];
    dates.forEach((d, j) => {
      const oplus = r[j + 2] || '';
      const value = ir[j + 4] || oplus;
      if (oplus || value) cells.push({ staffId: st.id, date: d, oplus, value });
    });
  });
  replaceAll_('staff', staff);
  const res = apiSaveMonth(PROPS.getProperty('ADMIN_PIN'), monthKey, { staffIds: ids, cells });
  console.log(JSON.stringify(res));
}

function normName_(s) { return String(s || '').normalize('NFKC').replace(/[\s（）()]/g, ''); }

function matchStaff_(staff, name, empNo) {
  return staff.find(s => empNo && String(s.empNo) === String(empNo))
    || staff.find(s => normName_(s.name) === normName_(name))
    || staff.find(s => normName_(s.name).indexOf(normName_(name)) === 0);
}

function normDate_(v) {
  const m = String(v).match(/(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
  return m ? m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2) : '';
}
