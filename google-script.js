/**
 * Task Manager: связь приложения с Google Таблицей.
 * Скрипт видит только таблицу, в которой он создан, и пишет в листы App_Days, App_Tasks, App_Notes и App_Sync.
 * Первое подключенное устройство запоминается, остальные входят по коду подключения из приложения.
 * Вечером по просьбе приложения пишет в Telegram через твоего бота.
 * @OnlyCurrentDoc
 */

// Запускается один раз вручную из редактора: Google покажет окно с разрешениями, которых не хватает для напоминаний
function allowTelegram() {
  ScriptApp.requireScopes(ScriptApp.AuthMode.FULL, ['https://www.googleapis.com/auth/spreadsheets.currentonly', 'https://www.googleapis.com/auth/script.external_request', 'https://www.googleapis.com/auth/script.scriptapp']);
  console.log('Разрешения на месте, можно включать бота в приложении');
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
    if (!(q.app >= 4)) return answer({ error: 'script', text: 'вышла новая версия приложения, обнови страницу два раза' });
    const book = SpreadsheetApp.getActiveSpreadsheet(), a = q.tg ? telegram(props, q.tg) : sync(book, q);
    if (!known) props.setProperty('KEY', q.key);
    a.sheet = book.getId();
    a.tg = Number(props.getProperty('TG_HOUR')) || null;
    return answer(a);
  }
  catch (x) { return answer(x && x.tg ? { error: 'tg', text: x.tg } : { error: 'script', text: String(x) }); }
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

  const all = records(rows);
  let view = '';
  try { show(book, all, keys); } catch (x) { view = String(x); } // данные уже записаны, не обновился только вид
  SpreadsheetApp.flush();
  return { v: 1, rev: rev + 1, saved: true, view: view };
}

function records(rows) {
  const all = {};
  rows.forEach(r => { const s = r.slice(2).map(String).join(''); if (s) all[String(r[0])] = JSON.parse(s); });
  return all;
}

// --- Telegram: токен бота лежит только в свойствах этого скрипта ---
function telegram(props, c) {
  const drop = () => ScriptApp.getProjectTriggers().forEach(t => { if (t.getHandlerFunction() === 'evening') ScriptApp.deleteTrigger(t); });
  if (c.test) { evening(true); return { v: 2 }; }
  if (c.off) { drop(); ['TG_TOKEN', 'TG_CHAT', 'TG_HOUR'].forEach(k => props.deleteProperty(k)); return { v: 2 }; }
  const hour = Math.min(23, Math.max(18, Math.round(Number(c.hour)) || 21));
  if (c.token) {
    const r = bot(c.token, 'getUpdates', { limit: 100 });
    if (r.error_code === 409) throw { tg: 'Этот бот уже занят другим сервисом. Создай для приложения отдельного бота' };
    if (!r.ok) throw { tg: 'Telegram не принял токен. Скопируй его у @BotFather еще раз' };
    const m = r.result.map(u => u.message || u.edited_message).filter(x => x && x.chat && x.chat.type === 'private').pop();
    if (!m) throw { tg: 'Бот найден, но ты ему еще не писал. Открой бота в Telegram, отправь любое сообщение и нажми «Включить» еще раз' };
    const hi = bot(c.token, 'sendMessage', { chat_id: m.chat.id, text: 'Связь есть. Буду писать около ' + hour + ':00: сколько набрано и что осталось.' });
    if (!hi.ok) throw { tg: 'Бот не смог написать: ' + hi.description };
    props.setProperty('TG_TOKEN', c.token);
    props.setProperty('TG_CHAT', String(m.chat.id));
  } else if (!props.getProperty('TG_TOKEN')) throw { tg: 'Нужен токен бота' };
  if (c.app) props.setProperty('TG_APP', String(c.app).slice(0, 200));
  drop();
  ScriptApp.newTrigger('evening').timeBased().everyDays(1).atHour(hour).nearMinute(0).inTimezone(SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone()).create();
  props.setProperty('TG_HOUR', String(hour));
  return { v: 2 };
}

function bot(token, method, data) {
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, { method: 'post', contentType: 'application/json', payload: JSON.stringify(data), muteHttpExceptions: true });
  try { return JSON.parse(r.getContentText()); } catch (x) { return { ok: false, description: 'нет ответа' }; }
}

// Запускается каждый вечер сам
function evening(loud) {
  const props = PropertiesService.getScriptProperties(), token = props.getProperty('TG_TOKEN'), chat = props.getProperty('TG_CHAT');
  if (!token || !chat) { if (loud === true) throw { tg: 'Напоминание не включено' }; return; }
  const book = SpreadsheetApp.getActiveSpreadsheet(), sh = book.getSheetByName('App_Sync'), last = sh ? sh.getLastRow() : 0;
  const all = last > 1 ? records(sh.getRange(2, 1, last - 1, 2 + PARTS).getValues()) : {};
  const r = bot(token, 'sendMessage', { chat_id: chat, text: report(all, book.getSpreadsheetTimeZone(), props.getProperty('TG_APP') || ''), link_preview_options: { is_disabled: true } });
  if (!r.ok && loud === true) throw { tg: 'Бот не смог написать: ' + r.description };
}

// Очки задачи: вся задача или уже сделанные подзадачи [id, название, очки, сделано]
function earned(r) { return r[3] ? Number(r[4]) || 0 : (r[8] || []).reduce((t, s) => t + (s[3] ? Number(s[2]) || 0 : 0), 0); }
function total(t) { return (Number(t.pts) || 0) + (t.subs || []).reduce((n, s) => n + (Number(s.pts) || 0), 0); }
function steps(r) { return r[8] ? r[8].filter(s => s[3]).length + ' из ' + r[8].length : ''; }

function report(all, tz, app) {
  const now = new Date(), day = Utilities.formatDate(now, tz, 'yyyy-MM-dd'), week = Number(Utilities.formatDate(now, tz, 'u'));
  const order = all.order || [], tmpl = {};
  Object.keys(all).forEach(k => { if (k.indexOf('t:') === 0) tmpl[k.slice(2)] = all[k]; });
  // День без единой отметки приложение не присылает: тогда список берется из шаблона
  const rows = all['d:' + day] || Object.keys(tmpl).filter(id => !tmpl[id].days || tmpl[id].days.indexOf(week) >= 0)
    .sort((a, b) => order.indexOf(a) - order.indexOf(b)).map(id => [id, tmpl[id].name, tmpl[id].cat, 0, total(tmpl[id]), '', null, tmpl[id].key ? 1 : 0].concat(tmpl[id].subs ? [tmpl[id].subs.map(s => [s.id, s.name, s.pts, 0])] : []));
  const perm = Object.keys(all).filter(k => k.indexOf('p:') === 0).map(k => all[k]);
  const sum = a => a.reduce((t, x) => t + (Number(x) || 0), 0);
  const got = sum(rows.map(earned)) + sum(perm.filter(p => p.done === day).map(p => p.pts)), max = sum(rows.map(r => r[4]));
  const main = rows.filter(r => r[7]), left = rows.filter(r => !r[3] && !r[9]), miss = rows.filter(r => r[9] && !r[3]).length, out = [];
  const part = r => (tmpl[r[0]] || {}).part, short = t => t.length > 80 ? t.slice(0, 78).trim() + '...' : t, list = a => a.map(r => '- ' + short(r[1]) + (r[8] ? ': ' + steps(r) : ''));
  out.push('Сегодня ' + got + ' из ' + max + '.' + (main.length ? ' Минимум: ' + main.filter(r => r[3]).length + ' из ' + main.length + (main.every(r => r[3]) ? ', день засчитан.' : '.') : ''));
  if (rows.length && !left.length) out.push('', miss ? 'Открытых дел нет.' : 'Все дела сделаны.');
  const must = left.filter(r => r[7]), rest = left.filter(r => !r[7] && part(r) !== 'm'), am = left.filter(r => !r[7] && part(r) === 'm').length;
  if (must.length) out.push.apply(out, ['', 'Осталось до минимума:'].concat(list(must)));
  if (rest.length) out.push.apply(out, ['', must.length ? 'Еще можно успеть:' : 'Осталось:'].concat(list(rest.slice(0, 8)), rest.length > 8 ? ['и еще ' + (rest.length - 8)] : []));
  if (am) out.push('', 'Утренних дел без отметки: ' + am + '. Если сделал, отметь.');
  if (miss) out.push('', 'Отмечено невыполненными: ' + miss + '.');
  const days = d => Math.round((Date.parse(d) - Date.parse(day)) / 864e5);
  const due = perm.filter(p => !p.done && p.due && days(p.due) <= 1).sort((a, b) => a.due < b.due ? -1 : 1);
  if (due.length) out.push.apply(out, ['', 'Сроки:'].concat(due.map(p => '- ' + short(p.name) + ': ' + (days(p.due) < 0 ? 'просрочено, дней: ' + -days(p.due) : days(p.due) ? 'завтра' : 'сегодня'))));
  if (app) out.push('', app);
  return out.join('\n').slice(0, 4000);
}

// Листы для чтения: заполняются заново из App_Sync, правки в них приложение не видит
function show(book, all, keys) {
  const some = p => keys.some(k => k.indexOf(p) === 0), pick = p => Object.keys(all).filter(k => k.indexOf(p) === 0);
  if (some('d:')) {
    const head = ['Date', 'Task', 'Category', 'Result', 'Points', 'Notes', 'Possible', 'Number', 'Minimum', 'Subtasks', 'Missed'];
    const sh = page(book, 'App_Days', head), from = keys.filter(k => k.indexOf('d:') === 0).sort()[0].slice(2);
    // Дни идут по порядку, поэтому переписывается только хвост с первой измененной даты
    const last = sh.getLastRow(), dates = last > 1 ? sh.getRange(2, 1, last - 1, 1).getDisplayValues() : [];
    let n = 0;
    while (n < dates.length && dates[n][0] < from) n++;
    const out = [];
    pick('d:').sort().forEach(k => {
      const d = k.slice(2);
      if (d >= from) all[k].forEach(r => out.push([d, safe(r[1]), safe(r[2]), !!r[3], earned(r), safe(r[5]), r[4] === null ? '' : r[4], r[6] === null ? '' : r[6], !!r[7], steps(r), !!r[9] && !r[3]]));
    });
    fill(sh, n + 2, out, head.length);
  }
  if (some('t:') || some('p:') || some('order')) {
    const head = ['Type', 'Task', 'Category', 'Points', 'Created Date', 'Completed Date', 'Notes', 'Due Date', 'Part of Day', 'Minimum', 'Subtasks'];
    const when = { m: 'Утро', d: 'День', e: 'Вечер' };
    const order = all.order || [], daily = pick('t:').sort((a, b) => order.indexOf(a.slice(2)) - order.indexOf(b.slice(2))).map(k => all[k]);
    const perm = pick('p:').map(k => all[k]).sort((a, b) => (a.done ? 1 : 0) - (b.done ? 1 : 0) || String(b.done || b.created).localeCompare(String(a.done || a.created)));
    fill(page(book, 'App_Tasks', head), 2, daily.map(t => ['Daily', safe(t.name), safe(t.cat), total(t), '', '', '', '', when[t.part] || '', !!t.key, safe((t.subs || []).map(s => s.name + ' (' + s.pts + ')').join('; '))])
      .concat(perm.map(p => ['Permanent', safe(p.name), safe(p.cat), p.pts, p.created, p.done || '', safe(p.note), p.due || '', '', '', ''])), head.length);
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
    sh.setFrozenRows(1);
    if (name === 'App_Days') sh.getRange('A:A').setNumberFormat('yyyy-mm-dd');
    if (name === 'App_Notes') { sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm'); sh.setColumnWidth(2, 700); sh.getRange('B:B').setWrap(true); }
  }
  // Шапка дописывается, когда в новой версии появились столбцы
  if (sh.getLastColumn() < head.length) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#d9eaf7');
    if (name === 'App_Tasks') { sh.getRange('E:F').setNumberFormat('yyyy-mm-dd'); sh.getRange('H:H').setNumberFormat('yyyy-mm-dd'); }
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

// Потерялись все устройства и код? Выбери вверху resetKey, нажми Run, затем подключи приложение заново по адресу Web app.
function resetKey() {
  PropertiesService.getScriptProperties().deleteProperty('KEY');
}
