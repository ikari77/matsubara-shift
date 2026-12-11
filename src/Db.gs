// データ用スプレッドシートの読み書き（1行目＝見出し）
// 値はすべて文字列（表示形式＝書式なしテキスト）で保存し、日付の自動変換を防ぐ

const SHEETS = {
  staff:      ['id', 'order', 'name', 'empNo', 'weeklyDays', 'hours', 'defaultShift', 'fixedDays', 'note', 'active'],
  shiftTypes: ['id', 'order', 'label', 'short', 'category', 'dailyGroup', 'toOplus', 'color'],
  targets:    ['id', 'monthKey', 'workDays', 'offDays'],
  rules:      ['id', 'key', 'value'],
  months:     ['monthKey', 'staffIds', 'note', 'updatedAt'],
  shifts:     ['monthKey', 'staffId', 'date', 'oplus', 'value', 'updatedAt'],
};

function db_() { return SpreadsheetApp.openById(PROPS.getProperty('DATA_SS_ID')); }

function sheet_(name) {
  const sh = db_().getSheetByName(name);
  if (!sh) throw new Error('シート「' + name + '」がありません。setup() を実行してください');
  return sh;
}

function clearCache_(name) { CacheService.getScriptCache().remove('all_' + name); }

function readAll_(name) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('all_' + name);
  if (hit) return JSON.parse(hit);
  const values = sheet_(name).getDataRange().getDisplayValues();
  const head = values.shift() || [];
  const list = values.filter(r => r.some(x => x !== ''))
    .map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
  const json = JSON.stringify(list);
  if (json.length < 90000) cache.put('all_' + name, json, 300);
  return list;
}

function writeRows_(sh, head, list) {
  if (!list.length) return;
  const rows = list.map(o => head.map(h => (o[h] === undefined || o[h] === null) ? '' : String(o[h])));
  sh.getRange(2, 1, rows.length, head.length).setNumberFormat('@').setValues(rows);
}

// シートの中身を丸ごと入れ替え
function replaceAll_(name, list) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(name);
    const head = SHEETS[name];
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
    writeRows_(sh, head, list);
    clearCache_(name);
  } finally { lock.releaseLock(); }
}

// key列 = value の行だけを rows に入れ替え（他の行はそのまま）
function replaceWhere_(name, key, value, rows) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(name);
    const head = SHEETS[name];
    const ki = head.indexOf(key);
    const all = sh.getDataRange().getDisplayValues().slice(1)
      .filter(r => r.some(x => x !== '') && String(r[ki]) !== String(value))
      .map(r => Object.fromEntries(head.map((h, i) => [h, r[i]])));
    const next = all.concat(rows);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
    writeRows_(sh, head, next);
    clearCache_(name);
  } finally { lock.releaseLock(); }
}

// key列で1行を追加または更新
function upsertBy_(name, key, obj) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = sheet_(name);
    const head = SHEETS[name];
    const ki = head.indexOf(key);
    const values = sh.getDataRange().getDisplayValues();
    const idx = values.findIndex((r, i) => i > 0 && String(r[ki]) === String(obj[key]));
    const row = [head.map(h => (obj[h] === undefined || obj[h] === null) ? '' : String(obj[h]))];
    const rowNo = idx > 0 ? idx + 1 : Math.max(sh.getLastRow(), 1) + 1;
    sh.getRange(rowNo, 1, 1, head.length).setNumberFormat('@').setValues(row);
    clearCache_(name);
  } finally { lock.releaseLock(); }
}
