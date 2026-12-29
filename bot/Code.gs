// NovaSkill demo. Only Script Properties contain deployment settings.
const ANSWERS = {
  start: 'Отправьте один тестовый email на example.com, например pilot29@example.com. Я добавлю его на лист «Задача 2». Реальные адреса не отправляйте.',
  invalid: 'Проверьте формат email. Пример — pilot29@example.com.',
  demo: 'Демо принимает только тестовые адреса на example.com. Реальные адреса не сохраняются.',
  duplicate: 'Этот адрес уже есть в таблице. Новая строка не создана.',
  saved: 'Готово! Адрес сохранён на листе «Задача 2».',
  failure: 'Не удалось подтвердить запись в таблицу. Попробуйте отправить адрес ещё раз позже.'
};

function classify_(text) {
  const value = typeof text === 'string' ? text.trim().toLowerCase() : '';
  if (/^\/start(?:@[a-z0-9_]+)?(?:\s.*)?$/.test(value)) return {kind:'start'};
  const parts = value.split('@');
  if (value.length > 254 || parts.length !== 2 || parts[0].length > 64 ||
      !/^[a-z0-9][a-z0-9._%+-]*$/.test(parts[0]) || value.includes('..') ||
      parts[0].endsWith('.') || !/^[a-z]{2,63}$/.test(parts[1].split('.').pop()) ||
      !parts[1].includes('.') ||
      !parts[1].split('.').every(s => /^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?$/.test(s))) {
    return {kind:'invalid'};
  }
  if (parts[1] !== 'example.com') return {kind:'demo'};
  return {kind:'email',email:value};
}

function prop_(key) {
  const value = PropertiesService.getScriptProperties().getProperty(key);
  if (!value) throw new Error('В настройках проекта заполните ' + key);
  return value.trim();
}

function sheet_() {
  const tab = SpreadsheetApp.openById(prop_('SHEET_ID')).getSheetByName('Задача 2');
  if (!tab || tab.getRange('B5').getDisplayValue() !== 'Email') {
    throw new Error('Проверьте название листа и заголовок B5.');
  }
  return tab;
}

// Called with a script lock. No chat ID, name or raw message is stored.
function save_(email, source) {
  if (classify_(email).kind !== 'email') throw new Error('Недопустимый адрес');
  const tab = sheet_();
  const last = tab.getLastRow();
  if (last >= 6 && tab.getRange(6,2,last-5,1).getDisplayValues()
      .some(row => row[0].trim().toLowerCase() === email)) return 'duplicate';
  const date = Utilities.formatDate(new Date(),'Europe/Moscow','dd.MM.yyyy HH:mm:ss');
  const row = tab.getRange(Math.max(6,last+1),2,1,3);
  row.setNumberFormat('@');
  row.setValues([[email,date,source]]);
  SpreadsheetApp.flush();
  if (row.getDisplayValues()[0][0] !== email) throw new Error('Не удалось проверить строку');
  return 'saved';
}

function telegram_(method, payload) {
  try {
    const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('BOT_TOKEN') + '/' + method, {
      method:'post', contentType:'application/json', payload:JSON.stringify(payload),
      muteHttpExceptions:true,followRedirects:false
    });
    if (res.getResponseCode() !== 200) throw new Error();
    const body = JSON.parse(res.getContentText());
    if (!body.ok) throw new Error();
    return body.result;
  } catch (_) {
    throw new Error('Ошибка Telegram API. Проверьте настройки бота.');
  }
}

function handle_(update) {
  const m = update && update.message;
  if (!m || !m.chat || m.chat.type !== 'private' || !Number.isSafeInteger(m.chat.id) ||
      !Number.isSafeInteger(update.update_id) || update.update_id < 0 || (m.from && m.from.is_bot)) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  try {
    const props = PropertiesService.getScriptProperties();
    // One bounded journal entry per bucket. Only update IDs and delivery states.
    const id = String(update.update_id);
    const key = 'RECEIPTS_' + (update.update_id % 32);
    const receipts = JSON.parse(props.getProperty(key) || '{}');
    if (receipts[id] === 'done') return;
    let reply = receipts[id];
    if (!reply) {
      const item = classify_(m.text);
      reply = item.kind;
      if (item.kind === 'email') {
        try { reply = save_(item.email,'Telegram'); }
        catch (_) { reply = 'failure'; }
      }
      const ids = Object.keys(receipts);
      if (ids.length >= 180) delete receipts[ids[0]];
      receipts[id] = reply;
      props.setProperty(key,JSON.stringify(receipts));
    }
    telegram_('sendMessage',{chat_id:m.chat.id,text:ANSWERS[reply]});
    receipts[id] = 'done';
    props.setProperty(key,JSON.stringify(receipts));
  } finally { lock.releaseLock(); }
}

function doPost(e) {
  const ok = () => HtmlService.createHtmlOutput('OK');
  const secret = PropertiesService.getScriptProperties().getProperty('WEBHOOK_SECRET');
  if (!secret || !e || e.pathInfo !== secret || !e.postData ||
      typeof e.postData.contents !== 'string' || e.postData.contents.length > 65536) return ok();
  let update;
  try { update = JSON.parse(e.postData.contents); } catch (_) { return ok(); }
  handle_(update);
  return ok();
}

// Manually run once after deployment. Do not replace an unrelated webhook.
function setupWebhook() {
  const props = PropertiesService.getScriptProperties();
  sheet_();
  const app = props.getProperty('WEB_APP_URL') || ScriptApp.getService().getUrl();
  if (!app || !/^https:\/\/script\.google\.com\/macros\/s\/[a-zA-Z0-9_-]+\/exec$/.test(app))
    throw new Error('Нужен адрес опубликованного веб-приложения с окончанием /exec.');
  const bot = telegram_('getMe',{});
  if (!/^iloyou[a-z0-9_]+bot$/i.test(bot.username)) throw new Error('Проверьте имя бота для тестового задания.');
  let key = props.getProperty('WEBHOOK_SECRET');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g,'') + Utilities.getUuid().replace(/-/g,'');
    props.setProperty('WEBHOOK_SECRET',key);
  }
  const url = app + '/' + key;
  const previous = telegram_('getWebhookInfo',{}).url;
  if (previous && previous !== url) throw new Error('У этого бота уже настроен другой webhook.');
  telegram_('setWebhook',{url:url,allowed_updates:['message'],max_connections:1,drop_pending_updates:false});
  if (telegram_('getWebhookInfo',{}).url !== url) throw new Error('Webhook не подтверждён.');
  props.setProperty('BOT_USERNAME',bot.username);
}

// Owner-only integration check without Telegram. Its origin is explicit in the sheet.
function testSheet() {
  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  try {
    const email = 'apps-script-check@example.com';
    const result = save_(email,'Проверка Apps Script');
    if (!['saved','duplicate'].includes(result) || save_(email,'Проверка Apps Script') !== 'duplicate')
      throw new Error('Ошибка записи или проверки дублей');
  } finally { lock.releaseLock(); }
}
