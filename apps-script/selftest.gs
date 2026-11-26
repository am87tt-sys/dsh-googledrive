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
 * Проверка ничего не меняет и не разворачивает: она вызывает handle()
 * из Code.gs так же, как это сделал бы плагин, но без сети и без токена.
 * Шесть форматирующих действий проверяются «на входе»: без spreadsheetId они
 * обязаны ответить BAD_REQUEST, а не «неизвестное действие» — так видно, что
 * развёрнута версия 3.0.0, а не старая.
 */

function selftest() {
  var lines = [];
  var passed = 0;
  var failed = 0;

  function ok(name, note) {
    passed += 1;
    lines.push(name + ': OK' + (note ? ' — ' + note : ''));
  }

  function bad(name, err) {
    failed += 1;
    lines.push(name + ': ОШИБКА — ' + String((err && err.message) || err || 'неизвестная ошибка'));
  }

  try {
    var ping = handle('ping', {});
    var caps = ping.capabilities || {};
    if (ping.version !== SCRIPT_VERSION) {
      throw new Error('версия ' + ping.version + ', ожидалась ' + SCRIPT_VERSION);
    }
    if (caps.format !== true) {
      throw new Error('в capabilities нет format:true — развёрнута версия старше 3.0.0');
    }
    ok(
      'ping',
      'версия ' + ping.version + ', аккаунт ' + (ping.account || '(e-mail недоступен)') +
        ', часовой пояс ' + (ping.timezone || '?') +
        ', drive/sheets/docs/format = ' + caps.drive + '/' + caps.sheets + '/' + caps.docs + '/' + caps.format
    );
  } catch (err) {
    bad('ping', err);
  }

  try {
    var tree = handle('tree', { depth: 1, limit: 5 });
    ok(
      'tree',
      'корень «' + tree.root.name + '», элементов ' + tree.items.length +
        ' (глубина ' + tree.depth + ', обрезано: ' + (tree.truncated ? 'да' : 'нет') + ')'
    );
  } catch (err) {
    bad('tree', err);
  }

  var formatActions = ['styleRead', 'styleApply', 'merge', 'dimensions', 'copyStyle', 'sheetFormat'];
  var registered = 0;
  for (var i = 0; i < formatActions.length; i++) {
    var action = formatActions[i];
    try {
      handle(action, {});
      bad(action, new Error('действие приняло пустой набор параметров — ожидался BAD_REQUEST'));
    } catch (err) {
      // Отсутствие spreadsheetId — это BAD_REQUEST, а не «неизвестное действие».
      var known = err && err.code === 'BAD_REQUEST' && String((err && err.message) || '').indexOf('неизвестное действие') === -1;
      if (known) {
        registered += 1;
        ok(action, 'действие есть в развёрнутой версии');
      } else {
        bad(action, err);
      }
    }
  }

  if (TOKEN === 'CHANGE_ME_GENERATE_A_RANDOM_32_HEX') {
    lines.push('ВНИМАНИЕ: в Code.gs всё ещё стоит заглушка TOKEN — замените её своим токеном и разверните новую версию.');
  }

  lines.push('');
  var allOk = failed === 0 && registered === formatActions.length;
  lines.push(
    allOk
      ? 'ИТОГ: всё связано — Code.gs жив, видит Диск и умеет оформление Таблиц (v3): ' +
        formatActions.join(', ') + '. Если плагин всё равно не подключается, проверьте URL ' +
        '(должен заканчиваться на /exec), токен и «Кто имеет доступ = Все».'
      : 'ИТОГ: проверок пройдено ' + passed + ', провалено ' + failed +
        (registered !== formatActions.length ? ', действий оформления найдено ' + registered + ' из ' + formatActions.length : '') +
        '. Пока ошибки не исправлены, соответствующая часть моста работать не будет.'
  );

  var report = lines.join('\n');
  Logger.log(report);
  return report;
}
