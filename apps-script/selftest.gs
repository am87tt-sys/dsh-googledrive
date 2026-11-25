/**
 * selftest.gs — необязательная локальная проверка (в поставку моста не входит).
 *
 * Как запустить:
 *  1. Открыть проект Apps Script, где уже лежит Code.gs.
 *  2. «Файл» → «Создать» → «Скрипт» (File → New → Script; в новом редакторе «+»).
 *  3. Вставить весь этот файл, сохранить.
 *  4. Вверху выбрать функцию selftest и нажать «Выполнить» (Run).
 *  5. Посмотреть «Журнал выполнения» (Execution log).
 *
 * Проверка ничего не меняет и не разворачивает: она просто вызывает handle()
 * из Code.gs так же, как это сделал бы плагин, но без сети и без токена.
 */

function selftest() {
  var lines = [];
  var okCount = 0;

  try {
    var ping = handle('ping', {});
    lines.push(
      'ping: OK — версия ' + ping.version + ', аккаунт ' + (ping.account || '(e-mail недоступен)') +
      ', часовой пояс ' + (ping.timezone || '?') +
      ', drive/sheets/docs = ' + ping.capabilities.drive + '/' + ping.capabilities.sheets + '/' + ping.capabilities.docs
    );
    okCount++;
  } catch (err) {
    lines.push('ping: ОШИБКА — ' + String((err && err.message) || err));
  }

  try {
    var tree = handle('tree', { depth: 1, limit: 5 });
    lines.push(
      'tree: OK — корень «' + tree.root.name + '», элементов ' + tree.items.length +
      ' (глубина ' + tree.depth + ', обрезано: ' + (tree.truncated ? 'да' : 'нет') + ')'
    );
    okCount++;
  } catch (err) {
    lines.push('tree: ОШИБКА — ' + String((err && err.message) || err));
  }

  if (TOKEN === 'CHANGE_ME_GENERATE_A_RANDOM_32_HEX') {
    lines.push('ВНИМАНИЕ: в Code.gs всё ещё стоит заглушка TOKEN — замените её своим токеном и разверните новую версию.');
  }

  lines.push('');
  lines.push(
    okCount === 2
      ? 'ИТОГ: обе половины связаны — Code.gs жив и видит Диск. Если плагин всё равно не подключается, проверьте URL (должен заканчиваться на /exec), токен и «Кто имеет доступ = Все».'
      : 'ИТОГ: см. ошибки выше. Пока они не исправлены, плагин работать не будет.'
  );

  var report = lines.join('\n');
  Logger.log(report);
  return report;
}
