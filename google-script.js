/**
 * Task Manager: связь приложения с Google Таблицей.
 * Скрипт видит только таблицу, в которой он создан, и пишет в листы App_Days, App_Tasks, App_Notes и App_Sync.
 * Первое подключенное устройство запоминается, остальные входят по коду подключения из приложения.
 * @OnlyCurrentDoc
 */

// Потерялись все устройства и код? Выбери вверху resetKey, нажми Run, затем подключи приложение заново по адресу Web app.
function resetKey() {
  PropertiesService.getScriptProperties().deleteProperty('KEY');
}

function doGet() {
  return ContentService.createTextOutput('Скрипт Task Manager работает. Скопируй адрес этой страницы в приложение.');
}

function doPost(e) {
  let q;
  try { q = JSON.parse(e.postData.contents); } catch (x) { return answer({ error: 'format' }); }
  if (!q || !/^[0-9a-f]{48}$/.test(q.key)) return answer({ error: 'key' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return answer({ error: 'busy' });
  try {
    const props = PropertiesService.getScriptProperties(), known = props.getProperty('KEY');
    if (known ? known !== q.key : !q.claim) return answer({ error: 'key' });
    const book = SpreadsheetApp.getActiveSpreadsheet(), a = sync(book, q);
    if (!known) props.setProperty('KEY', q.key);
    a.sheet = book.getId();
    return answer(a);
  }
  catch (x) { return answer({ error: 'script', text: String(x) }); }
  finally { lock.releaseLock(); }
}

function answer(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// App_Sync: строка на запись - имя, номер версии, содержимое (до трех ячеек по 45 000 знаков)
const PART = 45000, PARTS = 3;

function sync(book, q) {
  let sh = book.getSheetByName('App_Sync');
  if (!sh) {
    sh = book.insertSheet('App_Sync', book.getNumSheets());
    sh.getRange(1, 1, 1, 2 + PARTS).setValues([['key', 'rev', 'data', 'data2', 'data3']]);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('C:E').setNumberFormat('@');
    sh.hideSheet();
  }
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, 2 + PARTS).getValues().map(r => r.map(String)) : [];
  const rev = rows.reduce((m, r) => Math.max(m, Number(r[1]) || 0), 0);
  const text = r => r.slice(2).join('');

  // В таблице есть то, чего приложение еще не видело: сначала отдаем это, ничего не записывая
  if (q.rev !== rev) {
    const reset = q.rev > rev, records = {};
    rows.forEach(r => { if (reset || Number(r[1]) > q.rev) records[r[0]] = text(r) || null; });
    return { v: 1, rev: rev, reset: reset, records: records };
  }
  const keys = Object.keys(q.changes || {});
  if (!keys.length) return { v: 1, rev: rev, saved: true };

  const at = {};
  rows.forEach((r, i) => { at[r[0]] = i; });
  const touched = [];
  keys.forEach(k => {
    const s = q.changes[k] === null ? '' : String(q.changes[k]);
    if (s.length > PART * PARTS) throw new Error('Слишком длинная запись: ' + k);
    const row = [k, rev + 1];
    for (let i = 0; i < PARTS; i++) row.push(s.slice(i * PART, (i + 1) * PART));
    if (at[k] === undefined) { at[k] = rows.length; rows.push(row); } else rows[at[k]] = row;
    touched.push(at[k]);
  });
  room(sh, rows.length + 1);
  if (touched.length > 15) sh.getRange(2, 1, rows.length, 2 + PARTS).setValues(rows);
  else touched.forEach(i => sh.getRange(i + 2, 1, 1, 2 + PARTS).setValues([rows[i]]));

  const all = {};
  rows.forEach(r => { const s = text(r.map(String)); if (s) all[r[0]] = JSON.parse(s); });
  let view = '';
  try { show(book, all, keys); } catch (x) { view = String(x); } // данные уже записаны, не обновился только вид
  SpreadsheetApp.flush();
  return { v: 1, rev: rev + 1, saved: true, view: view };
}

// Листы для чтения: заполняются заново из App_Sync, правки в них приложение не видит
function show(book, all, keys) {
  const some = p => keys.some(k => k.indexOf(p) === 0), pick = p => Object.keys(all).filter(k => k.indexOf(p) === 0);
  if (some('d:')) {
    const head = ['Date', 'Task', 'Category', 'Result', 'Points', 'Notes', 'Possible', 'Number'];
    const sh = page(book, 'App_Days', head), from = keys.filter(k => k.indexOf('d:') === 0).sort()[0].slice(2);
    // Дни идут по порядку, поэтому переписывается только хвост с первой измененной даты
    const last = sh.getLastRow(), dates = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues() : [];
    let n = 0;
    while (n < dates.length && dates[n][0] < from) n++;
    const out = [];
    pick('d:').sort().forEach(k => {
      const d = k.slice(2);
      if (d >= from) all[k].forEach(r => out.push([d, safe(r[1]), safe(r[2]), !!r[3], r[3] ? r[4] || 0 : 0, safe(r[5]), r[4] === null ? '' : r[4], r[6] === null ? '' : r[6]]));
    });
    fill(sh, n + 2, out, head.length);
  }
  if (some('t:') || some('p:') || some('order')) {
    const head = ['Type', 'Task', 'Category', 'Points', 'Created Date', 'Completed Date', 'Notes'];
    const order = all.order || [], daily = pick('t:').sort((a, b) => order.indexOf(a.slice(2)) - order.indexOf(b.slice(2))).map(k => all[k]);
    const perm = pick('p:').map(k => all[k]).sort((a, b) => (a.done ? 1 : 0) - (b.done ? 1 : 0) || String(b.done || b.created).localeCompare(String(a.done || a.created)));
    fill(page(book, 'App_Tasks', head), 2, daily.map(t => ['Daily', safe(t.name), safe(t.cat), t.pts, '', '', ''])
      .concat(perm.map(p => ['Permanent', safe(p.name), safe(p.cat), p.pts, p.created, p.done || '', safe(p.note)])), head.length);
  }
  if (some('n:')) {
    const tz = book.getSpreadsheetTimeZone(), when = ms => Utilities.formatDate(new Date(ms), tz, 'yyyy-MM-dd HH:mm');
    const notes = pick('n:').map(k => all[k]).sort((a, b) => b.at - a.at);
    fill(page(book, 'App_Notes', ['Date', 'Note']), 2, notes.map(x => [when(x.at), safe(x.text)]), 2);
  }
}

function page(book, name, head) {
  let sh = book.getSheetByName(name);
  if (!sh) {
    sh = book.insertSheet(name, book.getNumSheets());
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#d9eaf7');
    sh.setFrozenRows(1);
    if (name === 'App_Tasks') sh.getRange('E:F').setNumberFormat('yyyy-mm-dd');
    if (name === 'App_Days') sh.getRange('A:A').setNumberFormat('yyyy-mm-dd');
    if (name === 'App_Notes') { sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm'); sh.setColumnWidth(2, 700); sh.getRange('B:B').setWrap(true); }
  }
  return sh;
}

function fill(sh, row, data, width) {
  const last = sh.getLastRow();
  if (last >= row) sh.getRange(row, 1, last - row + 1, width).clearContent();
  if (!data.length) return;
  room(sh, row + data.length);
  sh.getRange(row, 1, data.length, width).setValues(data);
}

function room(sh, need) {
  const max = sh.getMaxRows();
  if (max < need) sh.insertRowsAfter(max, need - max + 300);
}

// Текст, похожий на формулу, остается текстом
function safe(s) {
  s = String(s === null || s === undefined ? '' : s);
  return /^[=+\-@']/.test(s) ? "'" + s : s;
}
