const APP_TITLE = '松原シフト作成';
const PROPS = PropertiesService.getScriptProperties();
const TZ = 'Asia/Tokyo';

function doGet(e) {
  return HtmlService.createTemplateFromFile('index').evaluate()
    .setTitle(APP_TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function wrap_(fn) {
  try { return { ok: true, data: toPlain_(fn()) }; }
  catch (err) { console.error(err); return { ok: false, error: String(err.message || err) }; }
}

function toPlain_(v) {
  return JSON.parse(JSON.stringify(v === undefined ? null : v, (k, x) =>
    (typeof x === 'string' && /^\d{4}-\d{2}-\d{2}T/.test(x))
      ? Utilities.formatDate(new Date(x), TZ, 'yyyy-MM-dd HH:mm') : x));
}

function assertAdmin_(pin) {
  const real = PROPS.getProperty('ADMIN_PIN');
  if (!real) throw new Error('管理者PINが未設定です（スクリプトプロパティ ADMIN_PIN）');
  if (String(pin) !== String(real)) throw new Error('管理者PINが違います');
}

/* ---------- 読み込み ---------- */

// 起動時に1回で返す：マスタ類・月一覧・最新月のシフト
function apiBootstrap() {
  return wrap_(() => {
    const months = readAll_('months').sort((a, b) => String(b.monthKey).localeCompare(String(a.monthKey)));
    const current = months.length ? String(months[0].monthKey) : Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
    return {
      staff: readAll_('staff'),
      shiftTypes: readAll_('shiftTypes'),
      targets: readAll_('targets'),
      rules: readRules_(),
      aiReady: !!PROPS.getProperty('ANTHROPIC_API_KEY'),
      months,
      month: loadMonth_(current),
    };
  });
}

function apiLoadMonth(monthKey) { return wrap_(() => loadMonth_(monthKey)); }

function loadMonth_(monthKey) {
  const rows = readAll_('shifts').filter(r => String(r.monthKey) === String(monthKey));
  const meta = readAll_('months').find(m => String(m.monthKey) === String(monthKey)) || null;
  return { monthKey, meta, cells: rows, holidays: holidays_(monthKey) };
}

// 祝日（Googleカレンダーの日本の祝日）
function holidays_(monthKey) {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('hol_' + monthKey);
  if (hit) return JSON.parse(hit);
  let list = [];
  try {
    const [y, m] = monthKey.split('-').map(Number);
    const cal = CalendarApp.getCalendarById('ja.japanese#holiday@group.v.calendar.google.com');
    list = cal.getEvents(new Date(y, m - 1, 1), new Date(y, m, 1)).map(ev => ({
      date: Utilities.formatDate(ev.getAllDayStartDate(), TZ, 'yyyy-MM-dd'),
      name: ev.getTitle(),
    }));
  } catch (e) { console.warn('祝日取得失敗', e); }
  cache.put('hol_' + monthKey, JSON.stringify(list), 21600);
  return list;
}

/* ---------- 保存（管理者） ---------- */

function apiCheckPin(pin) { return wrap_(() => { assertAdmin_(pin); return true; }); }

// 1か月分のシフトをまとめて保存（その月の行を入れ替え）
// payload = { staffIds:[...], cells:[{staffId,date,oplus,value}], note }
function apiSaveMonth(pin, monthKey, payload) {
  return wrap_(() => {
    assertAdmin_(pin);
    if (!/^\d{4}-\d{2}$/.test(monthKey)) throw new Error('月の形式が正しくありません');
    const now = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm');
    const cells = (payload.cells || [])
      .filter(c => c.staffId && c.date && (c.oplus || c.value))
      .map(c => ({ monthKey, staffId: c.staffId, date: c.date, oplus: c.oplus || '', value: c.value || '', updatedAt: now }));
    replaceWhere_('shifts', 'monthKey', monthKey, cells);
    upsertBy_('months', 'monthKey', {
      monthKey, staffIds: (payload.staffIds || []).join(','), note: payload.note || '', updatedAt: now,
    });
    return { monthKey, saved: cells.length, updatedAt: now };
  });
}

// マスタ（staff / shiftTypes / targets）を丸ごと保存
function apiSaveMaster(pin, name, list) {
  return wrap_(() => {
    assertAdmin_(pin);
    if (['staff', 'shiftTypes', 'targets', 'rules'].indexOf(name) < 0) throw new Error('保存できない種類です');
    list = (list || []).map(o => Object.assign({}, o, { id: o.id || Utilities.getUuid() }));
    replaceAll_(name, list);
    return list;
  });
}

// 年間休日表（別スプレッドシート）から月ごとの出勤日数を取り込む
function apiSyncTargets(pin, year) {
  return wrap_(() => {
    assertAdmin_(pin);
    const id = PROPS.getProperty('HOLIDAY_SS_ID');
    if (!id) throw new Error('スクリプトプロパティ HOLIDAY_SS_ID が未設定です');
    const sh = SpreadsheetApp.openById(id).getSheetByName(PROPS.getProperty('HOLIDAY_SHEET') || 'B型');
    const values = sh.getDataRange().getDisplayValues();
    // 列：A=月, S=光明池以外 休日合計, T=光明池以外 出勤日数（元シートの並び）
    const colOff = Number(PROPS.getProperty('HOLIDAY_COL_OFF') || 19) - 1;  // S列
    const colWork = Number(PROPS.getProperty('HOLIDAY_COL_WORK') || 20) - 1; // T列
    const current = readAll_('targets').filter(t => String(t.monthKey).slice(0, 4) !== String(year));
    const added = [];
    values.forEach(r => {
      const m = String(r[0]).normalize('NFKC').match(/^(\d{1,2})月$/);
      if (!m) return;
      added.push({
        id: Utilities.getUuid(),
        monthKey: year + '-' + ('0' + m[1]).slice(-2),
        workDays: Number(r[colWork]) || '',
        offDays: Number(r[colOff]) || '',
      });
    });
    if (!added.length) throw new Error('年間休日表から月の行が見つかりませんでした');
    const list = current.concat(added).sort((a, b) => String(a.monthKey).localeCompare(String(b.monthKey)));
    replaceAll_('targets', list);
    return list;
  });
}

// oplusへ戻す表をデータ用スプレッドシートの「出力_yyyy-MM」シートに書き出す
function apiWriteOutput(pin, monthKey, table) {
  return wrap_(() => {
    assertAdmin_(pin);
    const ss = db_();
    const name = '出力_' + monthKey;
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.clear();
    sh.getRange(1, 1, table.length, table[0].length).setNumberFormat('@').setValues(table);
    sh.setFrozenRows(1); sh.setFrozenColumns(2);
    return { url: ss.getUrl() + '#gid=' + sh.getSheetId(), sheet: name };
  });
}

function readRules_() {
  try { return readAll_('rules'); } catch (e) { return []; } // 古いデータ用シートには rules がない
}
