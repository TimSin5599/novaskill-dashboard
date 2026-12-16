/** Telegram → Google Sheets. Без VPS, через минутный триггер Apps Script.
 * В настройках проекта → Свойства скрипта добавьте BOT_TOKEN и SPREADSHEET_ID.
 * Не публикуйте токен. Запустите install() один раз, подтвердите разрешения.
 */
const TAB = 'Задача 2';
const EMAIL = /^[a-zA-Z0-9.!#$%&'*+/=?^_`{|}~-]+@[a-zA-Z0-9](?:[a-zA-Z0-9-]*[a-zA-Z0-9])?(?:\.[a-zA-Z0-9](?:[a-zA-Z0-9-]*[a-zA-Z0-9])?)+$/;
function telegram_(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  if (!token) throw new Error('Добавьте BOT_TOKEN в свойства скрипта.');
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(payload || {}), muteHttpExceptions: true
  });
  const body = JSON.parse(res.getContentText());
  if (!body.ok) throw new Error('Telegram API: ' + method + ' / ' + res.getResponseCode());
  return body.result;
}
function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('Добавьте SPREADSHEET_ID в свойства скрипта.');
  const sheet = SpreadsheetApp.openById(id).getSheetByName(TAB);
  if (!sheet) throw new Error('Нет листа «' + TAB + '».');
  if (sheet.getLastRow() === 0) sheet.appendRow(['Email', 'Дата записи', 'Update ID']);
  if (sheet.getRange(1,1,1,3).getValues()[0].join('|') !== 'Email|Дата записи|Update ID') {
    throw new Error('В A1:C1 должны быть Email, Дата записи, Update ID.');
  }
  return sheet;
}
function install() {
  const sheet = sheet_();
  // Проверка токена и имени до активации.
  const bot = telegram_('getMe');
  if (!/^iloyou/i.test(bot.username)) throw new Error('Имя бота должно начинаться с iloyou.');
  telegram_('deleteWebhook', {drop_pending_updates: false});
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'pollTelegram').forEach(t => ScriptApp.deleteTrigger(t));
  sheet.getRange('A:A').setNumberFormat('@');
  sheet.getRange('B:B').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  ScriptApp.newTrigger('pollTelegram').timeBased().everyMinutes(1).create();
  console.log('Бот установлен: https://t.me/' + bot.username);
}
function uninstall() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'pollTelegram').forEach(t => ScriptApp.deleteTrigger(t));
}
function pollTelegram() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    const sheet = sheet_();
    const params = {limit: 100, timeout: 0, allowed_updates: ['message']};
    const stored = props.getProperty('NEXT_OFFSET');
    if (stored) params.offset = Number(stored);
    const updates = telegram_('getUpdates', params);
    for (const update of updates) {
      const message = update.message;
      if (message && message.chat && message.chat.type === 'private') {
        const value = typeof message.text === 'string' ? message.text.trim() : '';
        let reply;
        if (/^\/(start|help)(?:@\w+)?(?:\s|$)/.test(value)) {
          reply = 'Отправьте один тестовый email. Он будет записан в общедоступную таблицу для проверки задания. Не отправляйте реальные личные данные.';
        } else if (value.length > 254 || !EMAIL.test(value)) {
          reply = 'Пожалуйста, отправьте один корректный тестовый email, например demo@example.com.';
        } else {
          const count = sheet.getLastRow() - 1;
          const exists = count > 0 && sheet.getRange(2, 3, count, 1).createTextFinder(String(update.update_id)).matchEntireCell(true).findNext();
          if (!exists) {
            // Апостроф принудительно сохраняет строку как текст (защита от формул).
            sheet.appendRow(["'" + value, new Date(), update.update_id]);
            SpreadsheetApp.flush();
          }
          reply = 'Готово! Email записан в таблицу.';
        }
        try { telegram_('sendMessage', {chat_id: message.chat.id, text: reply}); }
        catch (e) { console.warn('Не удалось отправить подтверждение.'); }
      }
      props.setProperty('NEXT_OFFSET', String(update.update_id + 1));
    }
  } finally { lock.releaseLock(); }
}
