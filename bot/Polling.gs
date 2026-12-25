/** Telegram -> Google Sheets; token and sheet ID are Script Properties.
 * Install one one-minute trigger by running install() as the owner.
 */
function install() {
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('BOT_TOKEN') || !p.getProperty('SHEET_ID')) throw new Error('Set BOT_TOKEN and SHEET_ID');
  telegram_('getMe', {});
  const s = SpreadsheetApp.openById(p.getProperty('SHEET_ID')).getSheetByName('Задача 2');
  if (!s) throw new Error('Required worksheet missing');
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'pollTelegram')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('pollTelegram').timeBased().everyMinutes(1).create();
}
function telegram_(method, body) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method,
    {method:'post',contentType:'application/json',payload:JSON.stringify(body),muteHttpExceptions:true});
  const parsed = JSON.parse(res.getContentText());
  if (!parsed.ok) throw new Error('Telegram API error: ' + method);
  return parsed.result;
}
function pollTelegram() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;
  try {
    const p = PropertiesService.getScriptProperties();
    const sheet = SpreadsheetApp.openById(p.getProperty('SHEET_ID')).getSheetByName('Задача 2');
    if (!sheet) throw new Error('Required worksheet missing');
    let offset = Number(p.getProperty('OFFSET') || '0');
    const updates = telegram_('getUpdates',{offset:offset,limit:50,timeout:0,allowed_updates:['message']});
    for (const update of updates) {
      const msg = update.message;
      if (msg && msg.chat.type === 'private') {
        const text = String(msg.text || '').trim();
        let reply;
        if (text === '/start' || text === '/help') {
          reply = 'Пришлите тестовый email, например test@example.com. Адрес будет записан в демонстрационную Google Таблицу, открытую по ссылке. Не присылайте чужие или конфиденциальные адреса. Ответ может занять до минуты.';
        } else if (text.length <= 254 && /^[A-Za-z0-9.!#$%&'*+/=?^_`{|}~\-]+@[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?)+$/.test(text) && !text.startsWith('.') && !text.split('@')[0].includes('..')) {
          const last = sheet.getLastRow();
          if (!sheet.getRange(1,3).getValue()) {
            sheet.getRange(1,3).setValue('Update ID');
            sheet.hideColumns(3);
          }
          const previous = last > 1 && sheet.getRange(2,3,last-1,1)
            .createTextFinder(String(update.update_id)).matchEntireCell(true).findNext();
          if (!previous) {
            const literal = /^[=+\-@]/.test(text) ? "'" + text : text;
            const stamp = new Date().toISOString().replace('T',' ').slice(0,19);
            sheet.getRange(last+1,1,1,3).setValues([[literal,stamp,String(update.update_id)]]);
            SpreadsheetApp.flush();
          }
          reply = 'Готово! Email записан в Google Таблицу.';
        } else {
          reply = 'Отправьте один email в формате test@example.com.';
        }
        telegram_('sendMessage',{chat_id:msg.chat.id,text:reply});
      }
      offset = update.update_id + 1;
      p.setProperty('OFFSET',String(offset));
    }
  } finally {
    lock.releaseLock();
  }
}
