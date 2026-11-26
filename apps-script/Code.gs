/**
 * ============================================================================
 *  DSH Google Drive connector — серверная половина (Google Apps Script)
 *  Версия 3.0.0. Контракт: ../PROTOCOL.md (v2 + раздел «Sheets: оформление
 *  (v3)»). Это ЕДИНСТВЕННЫЙ файл, который нужно вставить в редактор
 *  script.google.com.
 * ============================================================================
 *
 *  Что это.
 *  Web App, который работает под ВАШИМ аккаунтом Google и даёт DSH-плагину
 *  доступ к Google Drive, Таблицам и Документам. Плагин присылает
 *  POST {"token","action","params"}, скрипт отвечает {"ok":true,"data":{…}}
 *  либо {"ok":false,"error":"…","code":"…"}. Никакого fetch, внешних
 *  библиотек и async/await: весь код синхронный, нативные сервисы Apps Script.
 *
 *  Установка (4 шага).
 *   1. script.google.com → «Новый проект» (New project) → вставить весь этот
 *      файл вместо заготовки `function myFunction() {}`.
 *   2. Сверху заменить TOKEN на свой секрет (см. README.md рядом с файлом);
 *      он должен БАЙТ В БАЙТ совпадать с токеном в настройках плагина.
 *   3. «Развернуть» (Deploy) → «Новое развёртывание» (New deployment) →
 *      тип «Веб-приложение» (Web app):
 *         • Запускать от имени (Execute as): «Я» (Me);
 *         • У кого есть доступ (Who has access): «Все» (Anyone).
 *      Нажать «Развернуть» и пройти экран «Google hasn't verified this app»:
 *      «Дополнительные настройки» (Advanced) → «Перейти в проект (небезопасно)»
 *      (Go to project (unsafe)) → «Разрешить» (Allow). Скрипт ваш собственный,
 *      вы разрешаете ему доступ к своему же Диску.
 *   4. Скопировать URL веб-приложения (он заканчивается на "/exec") и вставить
 *      в настройки плагина вместе с тем же токеном.
 *
 *  Важно: «Кто имеет доступ: Все» — это не ошибка. Защита не в ссылке, а в
 *  TOKEN: любой, кто знает URL И токен, действует от имени вашего аккаунта.
 *  Токен = пароль. После правки кода нужно развернуть НОВУЮ ВЕРСИЮ
 *  (Управление развёртываниями → ✏️ → Версия: Новая версия → Развернуть),
 *  иначе /exec продолжит отдавать старый код; URL при этом не меняется.
 *
 *  Экспорт Google-нативных файлов (Docs/Sheets/Slides/Drawings/Apps Script).
 *  Идёт через Drive REST endpoint files.export (HTTPS + OAuth-токен скрипта), а
 *  НЕ через File.getAs(): в Apps Script getAs() принимает только устаревшие MIME
 *  (MimeType.MICROSOFT_EXCEL / MICROSOFT_WORD) и на современные OOXML отвечает
 *  «Conversion from … to … is not supported» — то есть main-сценарий
 *  «Docs → .docx» через него не работает вообще. Advanced Drive Service для
 *  files.export не нужен: Drive-scope у скрипта уже есть (его выдаёт DriveApp),
 *  а UrlFetchApp получает свой scope script.external_request при первой
 *  авторизации. Пользователю не нужно делать шаг «Сервисы → +»; на экране
 *  согласия это выглядит как обычное «подключиться к внешнему сервису». Если
 *  скрипт обновляется с версии без экспорта, после развёртывания новой версии
 *  нужно один раз авторизоваться заново (новый scope script.external_request).
 *
 *  Отклонения/ограничения против PROTOCOL.md (подробно — в отчёте и README):
 *   • upload с overwrite:true НЕ переписывает содержимое существующего файла
 *     «на месте» (в DriveApp нет байт-безопасного setContent без Advanced
 *     Drive Service, а строка испортила бы бинарник). Скрипт создаёт новый
 *     файл, а старый уводит в корзину. Поэтому id меняется: ответ содержит
 *     новый id и replacedId (это осознанное отклонение от «id сохраняется»).
 *   • docEdit: DocumentApp.replaceText/findText в Apps Script принципиально
 *     регистронезависимы и принимают regexp, поэтому буквальная замена с
 *     честным matchCase сделана обходом текстовых элементов (Text). Следствие:
 *     искомая строка должна целиком лежать внутри одного текстового прогона
 *     (обычный случай); совпадение, разорванное по формату на два прогона, не
 *     найдено. Зато results[].replaced точен, а «$» в замене не является
 *     ссылкой на группу.
 *   • copyStyle в режиме readAndApply не переносит заметки, условное
 *     форматирование и проверку данных: в Apps Script их нельзя прочитать как
 *     оформление диапазона. Цвета, шрифты, выравнивание, форматы чисел, слияния
 *     и ширины столбцов переносятся. При разных размерах диапазонов стиль
 *     источника повторяется по периодам, а слияния кладутся один раз со
 *     смещением от левого верхнего угла.
 *   • Подчёркивание и зачёркивание в Apps Script — одно свойство fontLine.
 *     Комбинация ставится значением 'underline+line-through' (Sheets его
 *     понимает); если сборка откажет, остаётся только подчёркивание.
 *   • copyStyle (readAndApply) применяет оформление прямоугольными блоками
 *     одинаковой сигнатуры: 200×50 однородного стиля — 13 вызовов сеттеров, а не
 *     10 000 (лимит Apps Script — 6 минут). На сверхпёстром источнике (больше
 *     1500 блоков) возвращается LIMIT, чтобы не упасть по таймауту.
 * ============================================================================
 */

// ── Константы ───────────────────────────────────────────────────────────────
// Токен должен совпадать с настройками плагина. Сгенерировать: README.md.
const TOKEN = 'CHANGE_ME_GENERATE_A_RANDOM_32_HEX';
const SCRIPT_VERSION = '3.0.0';
const MAX_RESPONSE_BYTES = 20 * 1024 * 1024;
const MAX_EXPORT_BYTES = 40 * 1024 * 1024;

// Сколько байт файла разрешено по умолчанию (PROTOCOL: maxBytes 1..40 МиБ, 15 МиБ).
const DEFAULT_MAX_BYTES = 15 * 1024 * 1024;

// Запас под JSON-обёртку: base64 занимает 4/3 от размера байтов.
const MAX_PAYLOAD_BYTES = Math.floor((MAX_RESPONSE_BYTES * 3) / 4) - 8192;

// Google-нативные типы.
const MIME_DOC = 'application/vnd.google-apps.document';
const MIME_SHEET = 'application/vnd.google-apps.spreadsheet';
const MIME_SLIDES = 'application/vnd.google-apps.presentation';
const MIME_DRAWING = 'application/vnd.google-apps.drawing';
const MIME_SCRIPT = 'application/vnd.google-apps.script';
const MIME_SCRIPT_JSON = 'application/vnd.google-apps.script+json';
const MIME_FOLDER = 'application/vnd.google-apps.folder';

// Форматы экспорта.
const MIME_DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const MIME_XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const MIME_PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const MIME_PDF = 'application/pdf';
const MIME_TEXT = 'text/plain';
const MIME_MARKDOWN = 'text/markdown';
const MIME_HTML = 'text/html';
const MIME_CSV = 'text/csv';

// download: Google-нативный MIME → формат и MIME, в который его экспортирует
// Drive REST (files.export). Таблица из PROTOCOL.md + проект Apps Script.
const NATIVE_DOWNLOAD = {};
NATIVE_DOWNLOAD[MIME_DOC] = { format: 'docx', mime: MIME_DOCX };
NATIVE_DOWNLOAD[MIME_SHEET] = { format: 'xlsx', mime: MIME_XLSX };
NATIVE_DOWNLOAD[MIME_SLIDES] = { format: 'pptx', mime: MIME_PPTX };
NATIVE_DOWNLOAD[MIME_DRAWING] = { format: 'png', mime: 'image/png' };
NATIVE_DOWNLOAD[MIME_SCRIPT] = { format: 'json', mime: MIME_SCRIPT_JSON };

// exportFile: пользовательский формат → точный MIME, который понимает Drive export.
const EXPORT_FORMATS = {
  pdf: MIME_PDF,
  docx: MIME_DOCX,
  xlsx: MIME_XLSX,
  pptx: MIME_PPTX,
  txt: MIME_TEXT,
  md: MIME_MARKDOWN,
  html: MIME_HTML,
  csv: MIME_CSV,
};

// exportFile: какие форматы Google реально поддерживает для каждого нативного
// типа. Неподдерживаемая комбинация (Sheets→pptx и т.п.) отсекается до запроса.
const EXPORT_TARGETS = {};
EXPORT_TARGETS[MIME_DOC] = { pdf: MIME_PDF, docx: MIME_DOCX, txt: MIME_TEXT, md: MIME_MARKDOWN, html: MIME_HTML };
EXPORT_TARGETS[MIME_SHEET] = { pdf: MIME_PDF, xlsx: MIME_XLSX, csv: MIME_CSV };
EXPORT_TARGETS[MIME_SLIDES] = { pdf: MIME_PDF, pptx: MIME_PPTX, txt: MIME_TEXT };
EXPORT_TARGETS[MIME_DRAWING] = { pdf: MIME_PDF };

// Человеческие названия нативных типов — только для сообщений об ошибках.
const NATIVE_LABELS = {};
NATIVE_LABELS[MIME_DOC] = 'Google Документ';
NATIVE_LABELS[MIME_SHEET] = 'Google Таблица';
NATIVE_LABELS[MIME_SLIDES] = 'Google Презентация';
NATIVE_LABELS[MIME_DRAWING] = 'Google Рисунок';
NATIVE_LABELS[MIME_SCRIPT] = 'проект Apps Script';

// Заголовки docAppend: уровень 1..6 → ParagraphHeading.
const HEADINGS = [
  DocumentApp.ParagraphHeading.HEADING1,
  DocumentApp.ParagraphHeading.HEADING2,
  DocumentApp.ParagraphHeading.HEADING3,
  DocumentApp.ParagraphHeading.HEADING4,
  DocumentApp.ParagraphHeading.HEADING5,
  DocumentApp.ParagraphHeading.HEADING6,
];

// ── Точка входа ─────────────────────────────────────────────────────────────

/**
 * POST /exec — единственный рабочий вход.
 * Любая ошибка (включая синтаксис JSON) уезжает в конверте ok:false.
 */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return reply({ ok: false, error: 'пустой запрос', code: 'BAD_REQUEST' });
    }
    var body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (parseError) {
      return reply({ ok: false, error: 'тело запроса не является корректным JSON', code: 'BAD_REQUEST' });
    }
    if (!body || typeof body !== 'object' || Array.isArray(body)) {
      return reply({ ok: false, error: 'тело запроса должно быть JSON-объектом', code: 'BAD_REQUEST' });
    }
    if (TOKEN && !tokenMatches(body.token)) {
      // Точная строка из PROTOCOL.md: клиент отличает её от прочих ошибок.
      return reply({ ok: false, error: 'invalid token', code: 'TOKEN' });
    }
    var action = String(body.action || '').trim();
    if (!action) {
      return reply({ ok: false, error: 'action обязателен', code: 'BAD_REQUEST' });
    }
    var params = body.params && typeof body.params === 'object' && !Array.isArray(body.params) ? body.params : {};

    var data = handle(action, params);
    var text = JSON.stringify({ ok: true, data: data });
    if (text.length > MAX_RESPONSE_BYTES) {
      return reply({
        ok: false,
        error: 'ответ превысил лимит моста: ' + text.length + ' символов, лимит ' + MAX_RESPONSE_BYTES,
        code: 'TOO_LARGE',
      });
    }
    return replyText(text);
  } catch (err) {
    return reply(envelopeForError(err));
  }
}

/**
 * GET /exec — браузерный визит. json-ответ доказывает, что развёртывание живое
 * (если вместо JSON пришла HTML-страница логина — доступ не «Все»).
 */
function doGet() {
  return reply({ ok: false, error: 'use POST' });
}

/** Собирает JSON-ответ в конверте протокола. */
function reply(payload) {
  return replyText(JSON.stringify(payload));
}

function replyText(text) {
  return ContentService.createTextOutput(text).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Сравнение токена «почти постоянное время»: не выходим из цикла на первом
 * расхождении и не даём длине токена утечь отдельной ветвью.
 */
function tokenMatches(given) {
  var expected = String(TOKEN || '');
  var actual = String(given === undefined || given === null ? '' : given);
  var diff = expected.length ^ actual.length;
  var length = Math.max(expected.length, actual.length, 1);
  for (var i = 0; i < length; i++) {
    var a = i < expected.length ? expected.charCodeAt(i) : 0;
    var b = i < actual.length ? actual.charCodeAt(i) : 0;
    diff |= a ^ b;
  }
  return diff === 0;
}

// ── Диспетчер ───────────────────────────────────────────────────────────────

/**
 * handle(action, params) → data (без конверта ok).
 * Полный набор действий PROTOCOL.md: v2 (Drive, Таблицы, Документы) плюс
 * v3 «Sheets: оформление» — styleRead, styleApply, merge, dimensions,
 * copyStyle, sheetFormat.
 */
function handle(action, p) {
  p = p || {};
  switch (action) {
    // служебное
    case 'ping':
      return ping();
    // Drive: обзор
    case 'tree':
      return tree(p);
    case 'find':
      return findFiles(p);
    // Drive: один файл
    case 'download':
      return downloadFile(p);
    case 'exportFile':
      return exportFile(p);
    case 'upload':
      return uploadFile(p);
    case 'mkdir':
      return makeFolder(p);
    case 'move':
      return moveFile(p);
    case 'trash':
      return trashItem(p);
    // Таблицы
    case 'list':
      return listFiles(p);
    case 'metadata':
      return metadata(p);
    case 'get':
      return getValues(p);
    case 'batchGet':
      return batchGet(p);
    case 'update':
      return updateValues(p);
    case 'append':
      return appendValues(p);
    case 'clear':
      return clearValues(p);
    case 'create':
      return createSpreadsheet(p);
    case 'addSheet':
      return addSheet(p);
    // Таблицы: оформление (v3)
    case 'styleRead':
      return styleRead(p);
    case 'styleApply':
      return styleApply(p);
    case 'merge':
      return mergeCells(p);
    case 'dimensions':
      return dimensions(p);
    case 'copyStyle':
      return copyStyle(p);
    case 'sheetFormat':
      return sheetFormat(p);
    // Таблицы: управление листами и переименование файлов (v3)
    case 'renameSheet':
      return renameSheet(p);
    case 'deleteSheet':
      return deleteSheet(p);
    case 'duplicateSheet':
      return duplicateSheet(p);
    case 'rename':
      return renameItem(p);
    // Документы
    case 'docInfo':
      return docInfo(p);
    case 'docRead':
      return docRead(p);
    case 'docEdit':
      return docEdit(p);
    case 'docAppend':
      return docAppend(p);
    case 'docCreate':
      return docCreate(p);
    default:
      fail('BAD_REQUEST', 'неизвестное действие: ' + action);
  }
}

// ── ping ────────────────────────────────────────────────────────────────────

function ping() {
  var account = '';
  var timezone = '';
  try {
    account = Session.getEffectiveUser().getEmail() || '';
  } catch (err) {
    account = '';
  }
  try {
    timezone = Session.getScriptTimeZone() || '';
  } catch (err) {
    timezone = '';
  }
  return {
    version: SCRIPT_VERSION,
    account: account,
    timezone: timezone,
    time: new Date().toISOString(),
    capabilities: { drive: true, sheets: true, docs: true, format: true, manage: true },
  };
}

// ── Drive: обзор ────────────────────────────────────────────────────────────

/** Папки и файлы ниже папки (обход в ширину). depth 1..5 (2), limit 1..1000 (300). */
function tree(p) {
  return withLock(function () {
    var root = p.folderId ? openFolder(p.folderId, 'folderId') : DriveApp.getRootFolder();
    var depth = intParam(p.depth, 2, 1, 5);
    var limit = intParam(p.limit, 300, 1, 1000);
    var items = [];
    var queue = [{ folder: root, depth: 1, path: root.getName() }];
    var truncated = false;

    while (queue.length > 0) {
      var current = queue.shift();

      var files = current.folder.getFiles();
      while (files.hasNext() && items.length < limit) {
        items.push(describeItem(files.next(), 'file', current.path));
      }
      if (files.hasNext()) {
        truncated = true;
        break;
      }

      var subs = current.folder.getFolders();
      while (subs.hasNext() && items.length < limit) {
        var sub = subs.next();
        items.push(describeItem(sub, 'folder', current.path));
        if (current.depth < depth) {
          queue.push({ folder: sub, depth: current.depth + 1, path: current.path + '/' + sub.getName() });
        }
      }
      if (subs.hasNext()) {
        truncated = true;
        break;
      }
    }

    return {
      root: { id: root.getId(), name: root.getName() },
      depth: depth,
      truncated: truncated,
      items: items,
    };
  });
}

/** Поиск по подстроке заголовка. limit 1..100 (30), mimeType — точный фильтр. */
function findFiles(p) {
  return withLock(function () {
    var query = String(p.query === undefined || p.query === null ? '' : p.query).trim();
    if (!query) fail('BAD_REQUEST', 'query обязателен');
    var limit = intParam(p.limit, 30, 1, 100);
    // Экранирование до DriveApp.searchFiles: кавычки и обратный слэш ломают запрос.
    var safe = query.replace(/['"\\]/g, ' ');
    var driveQuery = 'title contains "' + safe + '" and trashed = false';
    if (p.mimeType) {
      var mime = String(p.mimeType).replace(/['"\\]/g, '').trim();
      if (mime) driveQuery += " and mimeType = '" + mime + "'";
    }
    var found = DriveApp.searchFiles(driveQuery);
    var files = [];
    while (found.hasNext() && files.length < limit) {
      files.push(describeItem(found.next(), 'file', ''));
    }
    return { query: query, files: files };
  });
}

/**
 * Единая форма элемента Drive для tree/find.
 * DriveApp.searchFiles может вернуть и папку — у Folder нет getMimeType(),
 * поэтому определяем папку защищённо и не роняем весь запрос.
 */
function describeItem(item, kind, pathPrefix) {
  var isFolder = kind === 'folder';
  var mimeType = 'folder';
  var size = 0;
  var exportedAs = null;
  var url;

  if (!isFolder) {
    try {
      mimeType = item.getMimeType();
    } catch (mimeError) {
      isFolder = true;
      mimeType = 'folder';
    }
    if (mimeType === MIME_FOLDER) isFolder = true;
  }

  if (isFolder) {
    url = folderUrl(item.getId());
  } else {
    try {
      size = Number(item.getSize()) || 0;
    } catch (sizeError) {
      size = 0; // Google-нативные файлы и ярлыки могут не отдавать размер
    }
    exportedAs = exportFormatFor(mimeType);
    url = item.getUrl();
  }

  return {
    kind: isFolder ? 'folder' : 'file',
    id: item.getId(),
    name: item.getName(),
    path: (pathPrefix || '') + '/' + item.getName(),
    mimeType: mimeType,
    size: size,
    updated: item.getLastUpdated().toISOString(),
    exportedAs: exportedAs,
    url: url,
  };
}

function folderUrl(id) {
  return 'https://drive.google.com/drive/folders/' + id;
}

function exportFormatFor(mime) {
  var entry = NATIVE_DOWNLOAD[mime];
  return entry ? entry.format : null;
}

/** Google-нативный (Docs/Sheets/Slides/Drawings/Script) — тот, что нельзя скачать как есть. */
function isGoogleNative(mime) {
  var value = String(mime || '');
  return value.indexOf('application/vnd.google-apps.') === 0 && value !== MIME_FOLDER;
}

/** Русское название нативного типа для сообщений об ошибках. */
function nativeLabel(mime) {
  return NATIVE_LABELS[mime] || String(mime || '');
}

// ── Drive: один файл ────────────────────────────────────────────────────────

/**
 * Экспорт Google-нативного файла через Drive REST endpoint files.export.
 *
 * Почему именно так, а не File.getAs(): в Apps Script getAs() поддерживает лишь
 * устаревшие MIME (MimeType.MICROSOFT_EXCEL = application/vnd.ms-excel,
 * MICROSOFT_WORD = application/msword) и на современные OOXML
 * (…spreadsheetml.sheet, …wordprocessingml.document, …presentationml.presentation)
 * отвечает «Conversion from … to … is not supported». Поэтому getAs() здесь не
 * используется вообще: основной путь — REST export.
 *
 * Почему не Advanced Drive Service: files.export доступен обычным HTTPS с
 * OAuth-токеном скрипта. Drive-scope у скрипта уже есть (его даёт DriveApp), а
 * UrlFetchApp получает собственный scope script.external_request при первой
 * авторизации — пользователю НЕ нужно добавлять сервис через «Сервисы → +».
 */
function exportBlob_(file, mime) {
  var response = requestExport_(file, mime);

  // text/markdown поддерживается не всеми аккаунтами и не для всех документов:
  // при отказе отдаём обычный текст, чтобы `format: "md"` не падал целиком.
  if (response.getResponseCode() !== 200 && mime === MIME_MARKDOWN) {
    var fallback = requestExport_(file, MIME_TEXT);
    if (fallback.getResponseCode() === 200) return fallback.getBlob().setName(file.getName());
    fail(
      'EXPORT',
      'Google отказал в экспорте в text/markdown и text/plain (HTTP ' +
        fallback.getResponseCode() + '): ' + String(fallback.getContentText() || '').slice(0, 300)
    );
  }

  var code = response.getResponseCode();
  if (code !== 200) {
    fail(
      'EXPORT',
      'Google отказал в экспорте в ' + mime + ' (HTTP ' + code + '): ' +
        String(response.getContentText() || '').slice(0, 300)
    );
  }
  return response.getBlob().setName(file.getName());
}

/** Один запрос к files.export; сетевую ошибку превращает в EXPORT. */
function requestExport_(file, mime) {
  var url =
    'https://www.googleapis.com/drive/v3/files/' +
    encodeURIComponent(file.getId()) +
    '/export?mimeType=' +
    encodeURIComponent(mime);
  try {
    return UrlFetchApp.fetch(url, {
      headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
      muteHttpExceptions: true,
    });
  } catch (err) {
    fail('EXPORT', 'не удалось обратиться к Drive export: ' + String((err && err.message) || err));
  }
}

/** Байты обычного (не Google-нативного) файла; понятная ошибка вместо стека. */
function binaryBlob_(file) {
  try {
    return file.getBlob();
  } catch (err) {
    fail('EXPORT', 'Google не отдаёт байты файла типа ' + file.getMimeType());
  }
}

/** Скачивание байтов; Google-нативные файлы экспортируются через Drive export. */
function downloadFile(p) {
  return withLock(function () {
    var file = openFile(p.fileId, 'fileId');
    var mime = file.getMimeType();
    var blob;
    var exportedAs = null;

    if (isGoogleNative(mime)) {
      var target = NATIVE_DOWNLOAD[mime];
      if (!target) {
        fail(
          'EXPORT',
          'для файла «' + file.getName() + '» (' + nativeLabel(mime) + ') нет формата скачивания: ' + mime
        );
      }
      exportedAs = target.format;
      blob = exportBlob_(file, target.mime);
    } else {
      blob = binaryBlob_(file);
    }

    return filePayload(file, blob, exportedAs, p);
  });
}

/** Экспорт в явно заданный формат: pdf|docx|xlsx|pptx|txt|md|html|csv. */
function exportFile(p) {
  return withLock(function () {
    var file = openFile(p.fileId, 'fileId');
    var format = String(p.format === undefined || p.format === null ? '' : p.format).toLowerCase().trim();
    if (!format) fail('BAD_REQUEST', 'format обязателен: pdf|docx|xlsx|pptx|txt|md|html|csv');

    var canonical = EXPORT_FORMATS[format];
    if (!canonical) {
      fail('BAD_REQUEST', 'неизвестный формат: ' + format + ' (pdf|docx|xlsx|pptx|txt|md|html|csv)');
    }

    var mime = file.getMimeType();

    if (isGoogleNative(mime)) {
      // Формат → точный MIME экспорта; неподдерживаемую пару отсекаем до запроса.
      var allowed = EXPORT_TARGETS[mime];
      if (!allowed || !allowed[format]) {
        fail(
          'EXPORT',
          'формат ' + format + ' не поддерживается для ' + nativeLabel(mime) +
            (allowed ? ' (доступно: ' + Object.keys(allowed).join(', ') + ')' : '')
        );
      }
      var exported = exportBlob_(file, allowed[format]);
      return filePayload(file, exported, format, p);
    }

    // Обычный бинарный файл: если он уже в этом формате — отдаём байты как есть.
    if (mime === canonical) {
      return filePayload(file, binaryBlob_(file), null, p);
    }
    fail('EXPORT', 'формат ' + format + ' не применим к файлу типа ' + mime);
  });
}

/**
 * Общая сборка ответа download/exportFile: проверка размера, затем base64.
 * Превышение → TOO_LARGE с реальным размером (не обрезаем молча).
 */
function filePayload(file, blob, exportedAs, p) {
  var bytes = blob.getBytes();
  var limit = byteLimit(p);
  if (bytes.length > limit) {
    fail(
      'TOO_LARGE',
      'файл слишком большой для ответа моста: ' + bytes.length + ' байт, лимит ' + limit +
        ' байт. Скачайте файл вручную и загрузите его отдельно.'
    );
  }
  var base64 = Utilities.base64Encode(bytes);
  if (base64.length > MAX_PAYLOAD_BYTES) {
    fail(
      'TOO_LARGE',
      'ответ превысил бы лимит моста 20 МБ: base64 ' + base64.length + ' символов. Скачайте файл вручную.'
    );
  }
  return {
    id: file.getId(),
    name: file.getName(),
    mimeType: blob.getContentType(),
    exportedAs: exportedAs,
    size: bytes.length,
    updated: file.getLastUpdated().toISOString(),
    base64: base64,
  };
}

/** maxBytes: 1..40 МиБ, по умолчанию 15 МиБ, но не больше лимита ответа. */
function byteLimit(p) {
  var requested = 0;
  if (p && p.maxBytes !== undefined && p.maxBytes !== null && p.maxBytes !== '') {
    requested = Math.floor(Number(p.maxBytes));
    if (isNaN(requested) || !isFinite(requested) || requested <= 0) requested = 0;
  }
  var limit = requested > 0 ? requested : DEFAULT_MAX_BYTES;
  limit = Math.min(limit, MAX_EXPORT_BYTES);
  return Math.min(limit, MAX_PAYLOAD_BYTES);
}

/**
 * Запись байтов в Drive.
 * overwrite:true — если в папке есть файл с тем же именем, он уводится в
 * корзину, а на его место создаётся новый (см. отклонение в шапке файла:
 * DriveApp не умеет байт-безопасно переписать содержимое на месте, поэтому
 * id меняется — в ответе есть replacedId).
 */
function uploadFile(p) {
  return withLock(function () {
    var name = String(p.name === undefined || p.name === null ? '' : p.name).trim();
    if (!name) fail('BAD_REQUEST', 'name обязателен');
    if (p.base64 === undefined || p.base64 === null || p.base64 === '') {
      fail('BAD_REQUEST', 'base64 обязателен');
    }

    var parent = p.parentId ? openFolder(p.parentId, 'parentId') : DriveApp.getRootFolder();
    var base64 = String(p.base64).replace(/\s+/g, '');
    var dataUrlAt = base64.indexOf('base64,');
    if (dataUrlAt !== -1) base64 = base64.substring(dataUrlAt + 7);

    if (base64.length > MAX_EXPORT_BYTES * 1.4) {
      fail('TOO_LARGE', 'файл слишком большой для загрузки: base64 ' + base64.length + ' символов');
    }

    var bytes;
    try {
      bytes = Utilities.base64Decode(base64);
    } catch (err) {
      fail('BAD_REQUEST', 'base64 не декодируется: ' + String((err && err.message) || err));
    }
    if (bytes.length > MAX_EXPORT_BYTES) {
      fail('TOO_LARGE', 'файл слишком большой для загрузки: ' + bytes.length + ' байт, лимит ' + MAX_EXPORT_BYTES);
    }

    var mimeType = p.mimeType ? String(p.mimeType) : 'application/octet-stream';
    var blob = Utilities.newBlob(bytes, mimeType, name);

    var replacedId = null;
    if (p.overwrite) {
      var existing = findChildFile(parent, name);
      if (existing) replacedId = existing.getId();
    }

    var created = parent.createFile(blob);
    if (replacedId) {
      try {
        DriveApp.getFileById(replacedId).setTrashed(true);
      } catch (trashError) {
        // Старую копию убрать не удалось — не фатально: новый файл уже записан.
      }
    }

    return {
      id: created.getId(),
      name: created.getName(),
      url: created.getUrl(),
      size: bytes.length,
      created: !replacedId,
      replaced: !!replacedId,
      replacedId: replacedId,
    };
  });
}

/** Идемпотентное создание папки. */
function makeFolder(p) {
  return withLock(function () {
    var name = String(p.name === undefined || p.name === null ? '' : p.name).trim();
    if (!name) fail('BAD_REQUEST', 'name обязателен');
    var parent = p.parentId ? openFolder(p.parentId, 'parentId') : DriveApp.getRootFolder();
    var existing = findChildFolder(parent, name);
    var folder = existing || parent.createFolder(name);
    return {
      id: folder.getId(),
      name: folder.getName(),
      parentId: parent.getId(),
      created: !existing,
      url: folderUrl(folder.getId()),
    };
  });
}

/** Перемещение файла в другую папку. */
function moveFile(p) {
  return withLock(function () {
    var file = openFile(p.fileId, 'fileId');
    var target = openFolder(p.folderId, 'folderId');
    file.moveTo(target);
    return {
      id: file.getId(),
      name: file.getName(),
      folderId: target.getId(),
      folderName: target.getName(),
    };
  });
}

/** В корзину: работает и для файла, и для папки (папка — рекурсивно). */
function trashItem(p) {
  return withLock(function () {
    var id = requiredString(p.fileId, 'fileId');
    try {
      DriveApp.getFileById(id).setTrashed(true);
      return { id: id, trashed: true };
    } catch (fileError) {
      try {
        DriveApp.getFolderById(id).setTrashed(true);
        return { id: id, trashed: true };
      } catch (folderError) {
        fail('NOT_FOUND', 'файл или папка не найдены: ' + id);
      }
    }
  });
}

// ── Таблицы (логика v1, расширенная кодами ошибок) ──────────────────────────

/** Таблицы аккаунта (или папки). limit 1..1000 (50). */
function listFiles(p) {
  return withLock(function () {
    var limit = intParam(p.limit, 50, 1, 1000);
    var items = [];
    if (p.folderId) {
      var folder = openFolder(p.folderId, 'folderId');
      var files = folder.getFiles();
      while (files.hasNext() && items.length < limit) {
        var file = files.next();
        if (file.getMimeType() === MimeType.GOOGLE_SHEETS) items.push(describeFile(file));
      }
      return { folder: { id: folder.getId(), name: folder.getName() }, files: items };
    }
    var all = DriveApp.getFilesByType(MimeType.GOOGLE_SHEETS);
    while (all.hasNext() && items.length < limit) items.push(describeFile(all.next()));
    return { files: items };
  });
}

function describeFile(file) {
  return {
    id: file.getId(),
    name: file.getName(),
    url: file.getUrl(),
    updated: file.getLastUpdated().toISOString(),
  };
}

/** Структура таблицы: листы, размеры. */
function metadata(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var sheets = ss.getSheets().map(function (sheet, index) {
      return {
        sheetId: sheet.getSheetId(),
        title: sheet.getName(),
        index: index,
        rows: sheet.getMaxRows(),
        columns: sheet.getMaxColumns(),
      };
    });
    return { spreadsheetId: ss.getId(), title: ss.getName(), url: ss.getUrl(), sheets: sheets };
  });
}

/** Чтение диапазона. maxRows 1..5000 (200), maxColumns 1..100 (30). */
function getValues(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var range = sheetRange(ss, requiredString(p.range, 'range'));
    var values = range.getValues();
    var capped = capMatrix(values, p.maxRows, p.maxColumns);
    return {
      range: range.getA1Notation(),
      rows: values.length,
      columns: values.length ? values[0].length : 0,
      truncated: capped.truncated,
      values: capped.values,
    };
  });
}

/** До 20 диапазонов за вызов; ответ — массив формы get. */
function batchGet(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var ranges = Array.isArray(p.ranges) ? p.ranges : [];
    if (!ranges.length) fail('BAD_REQUEST', 'ranges обязателен (массив от 1 до 20 диапазонов)');
    if (ranges.length > 20) fail('BAD_REQUEST', 'слишком много диапазонов: ' + ranges.length + ', максимум 20');
    return ranges.map(function (a1) {
      var range = sheetRange(ss, a1);
      var values = range.getValues();
      var capped = capMatrix(values, p.maxRows, p.maxColumns);
      return {
        range: range.getA1Notation(),
        rows: values.length,
        columns: values.length ? values[0].length : 0,
        truncated: capped.truncated,
        values: capped.values,
      };
    });
  });
}

/** Запись матрицы от якорной ячейки; строки выравниваются по ширине. */
function updateValues(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var values = normalizeMatrix(p.values);
    var anchor = sheetRange(ss, requiredString(p.range, 'range'));
    var sheet = anchor.getSheet();
    var lastRow = anchor.getRow() + values.length - 1;
    if (lastRow > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), lastRow - sheet.getMaxRows());
    }
    var target = sheet.getRange(anchor.getRow(), anchor.getColumn(), values.length, values[0].length);
    target.setValues(values);
    return {
      updatedRange: target.getA1Notation(),
      rows: values.length,
      columns: values[0].length,
    };
  });
}

/** Дописывание после последней непустой строки; при нехватке сетки — insertRowsAfter. */
function appendValues(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var sheet = resolveSheet(ss, p.sheetName || p.range);
    var values = normalizeMatrix(p.values);
    var width = values[0].length;
    var startRow = Math.max(sheet.getLastRow() + 1, 1);
    var needed = startRow + values.length - 1;
    if (needed > sheet.getMaxRows()) {
      sheet.insertRowsAfter(sheet.getMaxRows(), needed - sheet.getMaxRows());
    }
    sheet.getRange(startRow, 1, values.length, width).setValues(values);
    return { sheet: sheet.getName(), appendedRows: values.length, startRow: startRow };
  });
}

/** Очистка содержимого без потери форматирования. */
function clearValues(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var range = sheetRange(ss, requiredString(p.range, 'range'));
    range.clearContent();
    return { cleared: range.getA1Notation() };
  });
}

/** Новая таблица, при необходимости сразу в папке. */
function createSpreadsheet(p) {
  return withLock(function () {
    var name = String(p.name === undefined || p.name === null ? '' : p.name).trim() || 'Новая таблица';
    var ss = SpreadsheetApp.create(name);
    if (p.folderId) {
      var parent = openFolder(p.folderId, 'folderId');
      DriveApp.getFileById(ss.getId()).moveTo(parent);
    }
    return { spreadsheetId: ss.getId(), title: ss.getName(), url: ss.getUrl() };
  });
}

/** Новый лист. */
function addSheet(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var title = requiredString(p.title, 'title');
    var sheet;
    try {
      sheet = ss.insertSheet(title);
    } catch (err) {
      fail('BAD_REQUEST', 'не удалось создать лист «' + title + '» (возможно, лист с таким именем уже есть)');
    }
    return { sheetId: sheet.getSheetId(), title: sheet.getName() };
  });
}

// ── Оформление (v3) ─────────────────────────────────────────────────────────
//
// Шесть действий PROTOCOL.md, раздел «Sheets: оформление (v3)»: styleRead,
// styleApply, merge, dimensions, copyStyle, sheetFormat. Значения и формулы они
// не трогают: оформление диапазона накладывается поверх содержимого.

// Канонический порядок полей styleApply: он же — порядок массива `applied`
// и порядок матриц в styleRead.style (PROTOCOL.md, «Sheets: оформление (v3)»).
const STYLE_FIELDS = [
  'background',
  'fontColor',
  'fontFamily',
  'fontSize',
  'bold',
  'italic',
  'underline',
  'strikethrough',
  'horizontalAlignment',
  'verticalAlignment',
  'wrap',
  'numberFormat',
  'note',
];

// Поле styleApply → имя его матрицы в styleRead.style (единственное число ↔
// множественное). У `note` матрицы нет: заметки styleRead не читает.
const STYLE_MATRICES = {
  background: 'backgrounds',
  fontColor: 'fontColors',
  fontFamily: 'fontFamilies',
  fontSize: 'fontSizes',
  bold: 'fontBolds',
  italic: 'fontItalics',
  underline: 'fontUnderlines',
  strikethrough: 'fontStrikethroughs',
  horizontalAlignment: 'horizontalAlignments',
  verticalAlignment: 'verticalAlignments',
  wrap: 'wraps',
  numberFormat: 'numberFormats',
};

// Явным null очищаются только эти поля (PROTOCOL: «null clears the property»).
const STYLE_NULLABLE = { background: true, fontColor: true, note: true };

// Псевдонимы numberFormat → реальный формат Google Таблиц.
const NUMBER_FORMAT_ALIASES = {
  number: '#,##0.00',
  integer: '0',
  currency: '#,##0.00 [$₽-ru-RU]',
  percent: '0.0%',
  date: 'dd.mm.yyyy',
  datetime: 'dd.mm.yyyy hh:mm',
  time: 'hh:mm',
  text: '@',
};

// Допустимые значения выравниваний и переноса в styleApply.
const HORIZONTAL_ALIGNMENTS = { left: true, center: true, right: true };
const VERTICAL_ALIGNMENTS = { top: true, middle: true, bottom: true };
const WRAPS = { overflow: true, wrap: true, clip: true };
const MERGE_MODES = { all: true, across: true, vertically: true, none: true };

/**
 * Google отдаёт авто-выравнивание как «general», «general-left», «general-right».
 * Это не значение, которое можно выставить, — это отсутствие явного выравнивания,
 * поэтому в styleRead оно превращается в null, иначе копирование оформления между
 * файлами пыталось бы применить «general» и падало на валидации.
 */
const GENERAL_ALIGNMENTS = { general: true, 'general-left': true, 'general-right': true };

// styleRead: 100×20 по умолчанию, 1000×50 максимум (PROTOCOL.md).
const STYLE_READ_ROWS = 100;
const STYLE_READ_COLUMNS = 20;
const STYLE_READ_MAX_ROWS = 1000;
const STYLE_READ_MAX_COLUMNS = 50;

// dimensions: не больше 200 записей в каждом списке (PROTOCOL.md).
const DIMENSION_MAX_ENTRIES = 200;

// copyStyle (readAndApply): предохранитель от 6-минутного лимита Apps Script.
// Каждый блок — это до 12 вызовов сеттеров, поэтому 1500 блоков ≈ 18 000
// вызовов: больше уже не гарантирует уложиться в лимит.
const COPY_STYLE_MAX_BLOCKS = 1500;

// ── styleRead: текущий вид диапазона ────────────────────────────────────────

/**
 * styleRead {spreadsheetId, range, maxRows?, maxColumns?} → матрицы текущего
 * оформления, слияния диапазона и вид листа.
 *
 * Значения не читаются: только оформление. Размер матриц ограничен
 * (100×20 по умолчанию, 1000×50 максимум), превышение выставляет truncated,
 * а не ошибку.
 */
function styleRead(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var range = sheetRange(ss, requiredString(p.range, 'range'));
    var rowLimit = intParam(p.maxRows, STYLE_READ_ROWS, 1, STYLE_READ_MAX_ROWS);
    var columnLimit = intParam(p.maxColumns, STYLE_READ_COLUMNS, 1, STYLE_READ_MAX_COLUMNS);
    var rows = range.getNumRows();
    var columns = range.getNumColumns();
    var sheet = range.getSheet();
    var look = sheetLook_(sheet);
    return {
      range: range.getA1Notation(),
      truncated: rows > rowLimit || columns > columnLimit,
      sheet: {
        title: sheet.getName(),
        tabColor: look.tabColor,
        freezeRows: look.freezeRows,
        freezeColumns: look.freezeColumns,
        gridlinesHidden: look.gridlinesHidden,
      },
      merges: mergesIntersecting_(range),
      style: capStyleBlock_(styleBlock_(range), rowLimit, columnLimit),
    };
  });
}

/**
 * Матрицы оформления диапазона ровно того же размера, что и сам диапазон.
 * Пустые и null-значения нормализуются в null (не в «»): PROTOCOL.md требует
 * именно null, чтобы клиент отличал «свойства нет» от пустой строки.
 */
function styleBlock_(range) {
  var rows = range.getNumRows();
  var columns = range.getNumColumns();
  var lines = styleLineMatrices_(range, rows, columns);
  return {
    backgrounds: styleMatrix_(range, 'getBackgrounds', rows, columns, styleText_),
    fontColors: styleMatrix_(range, 'getFontColors', rows, columns, styleText_),
    fontFamilies: styleMatrix_(range, 'getFontFamilies', rows, columns, styleText_),
    fontSizes: styleMatrix_(range, 'getFontSizes', rows, columns, styleNumber_),
    fontBolds: styleMatrix_(range, 'getFontWeights', rows, columns, styleBold_),
    fontItalics: styleMatrix_(range, 'getFontStyles', rows, columns, styleItalic_),
    fontUnderlines: lines.underlines,
    fontStrikethroughs: lines.strikethroughs,
    horizontalAlignments: styleMatrix_(range, 'getHorizontalAlignments', rows, columns, styleAlignment_),
    verticalAlignments: styleMatrix_(range, 'getVerticalAlignments', rows, columns, styleLowerText_),
    wraps: styleWrapMatrix_(range, rows, columns),
    numberFormats: styleMatrix_(range, 'getNumberFormats', rows, columns, styleText_),
  };
}

/** Обрезает матрицы styleBlock_ до rowLimit×columnLimit для styleRead. */
function capStyleBlock_(style, rowLimit, columnLimit) {
  var capped = {};
  var names = Object.keys(style);
  for (var i = 0; i < names.length; i++) {
    var name = names[i];
    capped[name] = style[name].slice(0, rowLimit).map(function (row) {
      return row.slice(0, columnLimit);
    });
  }
  return capped;
}

/**
 * Сырая матрица range[method]() размером rows×columns. Метод вызывается
 * защищённо: у разных сборок Apps Script набор геттеров отличается (например,
 * getWrapStrategies против getWraps), а падение одного геттера не должно ронять
 * весь styleRead.
 */
function styleRawMatrix_(range, method, rows, columns) {
  var matrix = null;
  try {
    var getter = range[method];
    if (typeof getter === 'function') matrix = getter.call(range);
  } catch (err) {
    matrix = null;
  }
  var out = blankMatrix_(rows, columns);
  if (!matrix) return out;
  for (var r = 0; r < rows && r < matrix.length; r++) {
    var sourceRow = matrix[r];
    if (!sourceRow) continue;
    for (var c = 0; c < columns && c < sourceRow.length; c++) out[r][c] = sourceRow[c];
  }
  return out;
}

/** Матрица с нормализацией каждого значения через mapper. */
function styleMatrix_(range, method, rows, columns, mapper) {
  var raw = styleRawMatrix_(range, method, rows, columns);
  var out = blankMatrix_(rows, columns);
  for (var r = 0; r < rows; r++) {
    for (var c = 0; c < columns; c++) out[r][c] = mapper(raw[r][c]);
  }
  return out;
}

/**
 * Перенос текста: в одних сборках это getWrapStrategies() (WRAP/CLIP/OVERFLOW),
 * в других — getWraps()/getWrap() (булево). Пробуем по очереди и приводим всё
 * к нижнему регистру: 'wrap', 'clip', 'overflow'.
 */
function styleWrapMatrix_(range, rows, columns) {
  var raw = styleRawMatrix_(range, 'getWrapStrategies', rows, columns);
  if (!matrixHasValue_(raw)) {
    var legacy = styleRawMatrix_(range, 'getWraps', rows, columns);
    if (!matrixHasValue_(legacy)) legacy = styleRawMatrix_(range, 'getWrap', rows, columns);
    if (matrixHasValue_(legacy)) raw = legacy;
  }
  var out = blankMatrix_(rows, columns);
  for (var r = 0; r < rows; r++) {
    for (var c = 0; c < columns; c++) out[r][c] = styleWrap_(raw[r][c]);
  }
  return out;
}

/**
 * fontLine у ячейки один, а в протоколе это два поля: fontUnderlines и
 * fontStrikethroughs. 'underline+line-through' даёт true в обеих матрицах,
 * 'none' — false в обеих, пустое значение — null в обеих.
 */
function styleLineMatrices_(range, rows, columns) {
  var raw = styleRawMatrix_(range, 'getFontLines', rows, columns);
  var underlines = blankMatrix_(rows, columns);
  var strikethroughs = blankMatrix_(rows, columns);
  for (var r = 0; r < rows; r++) {
    for (var c = 0; c < columns; c++) {
      var line = styleText_(raw[r][c]);
      if (line === null) continue;
      var lower = line.toLowerCase();
      underlines[r][c] = lower.indexOf('underline') >= 0;
      strikethroughs[r][c] = lower.indexOf('line-through') >= 0;
    }
  }
  return { underlines: underlines, strikethroughs: strikethroughs };
}

/** Матрица rows×columns, заполненная null. */
function blankMatrix_(rows, columns) {
  var out = [];
  for (var r = 0; r < rows; r++) {
    var row = [];
    for (var c = 0; c < columns; c++) row.push(null);
    out.push(row);
  }
  return out;
}

/** Есть ли в матрице хоть одно непустое значение. */
function matrixHasValue_(matrix) {
  for (var r = 0; r < matrix.length; r++) {
    for (var c = 0; c < matrix[r].length; c++) {
      var value = matrix[r][c];
      if (value !== null && value !== undefined && value !== '') return true;
    }
  }
  return false;
}

/**
 * Слияния листа, пересекающиеся с диапазоном, в абсолютных 1-based координатах
 * листа. Основной путь — все слияния листа, потому что Range.getMergedRanges()
 * отдаёт только слияния, целиком лежащие в диапазоне или содержащие его, и
 * частичное пересечение по краю иначе потерялось бы.
 */
function mergesIntersecting_(range) {
  var sheet = range.getSheet();
  var found = null;
  try {
    found = sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).getMergedRanges();
  } catch (err) {
    found = null;
  }
  if (!found) {
    try {
      found = range.getMergedRanges();
    } catch (err2) {
      found = [];
    }
  }
  var row = range.getRow();
  var column = range.getColumn();
  var lastRow = row + range.getNumRows() - 1;
  var lastColumn = column + range.getNumColumns() - 1;
  var items = [];
  for (var i = 0; i < found.length; i++) {
    var merged = found[i];
    var mergedRow = merged.getRow();
    var mergedColumn = merged.getColumn();
    var mergedRows = merged.getNumRows();
    var mergedColumns = merged.getNumColumns();
    if (mergedRow + mergedRows - 1 < row || mergedRow > lastRow) continue;
    if (mergedColumn + mergedColumns - 1 < column || mergedColumn > lastColumn) continue;
    items.push({
      row: mergedRow,
      column: mergedColumn,
      numRows: mergedRows,
      numColumns: mergedColumns,
    });
  }
  items.sort(function (a, b) {
    return a.row - b.row || a.column - b.column;
  });
  return items;
}

/** Текущее оформление листа: цвет ярлычка, заморозки, скрытая сетка. */
function sheetLook_(sheet) {
  var tabColor = null;
  try {
    tabColor = styleText_(sheet.getTabColor());
  } catch (err) {
    tabColor = null;
  }
  var freezeRows = 0;
  try {
    freezeRows = Number(sheet.getFrozenRows()) || 0;
  } catch (err2) {
    freezeRows = 0;
  }
  var freezeColumns = 0;
  try {
    freezeColumns = Number(sheet.getFrozenColumns()) || 0;
  } catch (err3) {
    freezeColumns = 0;
  }
  var gridlinesHidden = false;
  try {
    if (typeof sheet.hasHiddenGridlines === 'function') {
      gridlinesHidden = sheet.hasHiddenGridlines() === true;
    }
  } catch (err4) {
    gridlinesHidden = false;
  }
  return {
    tabColor: tabColor,
    freezeRows: freezeRows,
    freezeColumns: freezeColumns,
    gridlinesHidden: gridlinesHidden,
  };
}

// ── styleApply: выставить оформление ────────────────────────────────────────

/**
 * styleApply {spreadsheetId, range, style} → {updatedRange, applied}.
 *
 * Все поля style необязательны и применяются ко всему диапазону. Неизвестный
 * ключ — BAD_REQUEST с его именем: опечатка в поле должна быть видна сразу, а
 * не молча игнорироваться. `applied` перечисляет реально применённые поля в
 * каноническом порядке STYLE_FIELDS.
 */
function styleApply(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var range = sheetRange(ss, requiredString(p.range, 'range'));
    var style = p.style;
    if (!style || typeof style !== 'object' || Array.isArray(style)) {
      fail('BAD_REQUEST', 'style обязателен: объект с полями оформления');
    }

    var keys = Object.keys(style);
    for (var i = 0; i < keys.length; i++) {
      if (STYLE_FIELDS.indexOf(keys[i]) === -1) {
        fail(
          'BAD_REQUEST',
          'неизвестное поле стиля: ' + keys[i] + '. Допустимо: ' + STYLE_FIELDS.join(', ')
        );
      }
    }

    var prepared = {};
    var applied = [];
    for (var f = 0; f < STYLE_FIELDS.length; f++) {
      var field = STYLE_FIELDS[f];
      if (!hasOwn_(style, field)) continue;
      prepared[field] = prepareStyleValue_(field, style[field]);
      applied.push(field);
    }
    if (!applied.length) fail('BAD_REQUEST', 'style не содержит ни одного поля оформления');

    // underline и strikethrough в Apps Script — одно свойство fontLine, поэтому
    // они ставятся одной операцией после остальных полей (см. applyFontLines_).
    for (var a = 0; a < applied.length; a++) {
      var name = applied[a];
      if (name === 'underline' || name === 'strikethrough') continue;
      applyStyleField_(range, name, prepared[name]);
    }
    if (hasOwn_(prepared, 'underline') || hasOwn_(prepared, 'strikethrough')) {
      var current = fontLineBits_(range);
      applyFontLines_(
        range,
        hasOwn_(prepared, 'underline') ? prepared.underline : current.underline,
        hasOwn_(prepared, 'strikethrough') ? prepared.strikethrough : current.strikethrough
      );
    }

    return { updatedRange: range.getA1Notation(), applied: applied };
  });
}

/**
 * Проверка и нормализация одного поля style. Неверное значение — BAD_REQUEST с
 * русским текстом: клиент показывает его модели как есть.
 */
function prepareStyleValue_(field, value) {
  if (value === null) {
    if (STYLE_NULLABLE[field] === true) return null;
    fail('BAD_REQUEST', 'поле ' + field + ' не может быть null (null допустим для background, fontColor, note)');
  }
  if (field === 'background' || field === 'fontColor') return styleColor_(value, field);
  if (field === 'note') {
    // Заметка — строка (число и булево приведём к строке), но не объект:
    // вложенный объект в note — это ошибка клиента, а не повод писать «[object Object]».
    if (value !== null && typeof value === 'object') {
      fail('BAD_REQUEST', 'поле note должно быть строкой или null');
    }
    return String(value);
  }
  if (field === 'fontFamily') {
    var family = styleText_(value);
    if (family === null) fail('BAD_REQUEST', 'поле fontFamily должно быть непустой строкой');
    return family;
  }
  if (field === 'fontSize') {
    var size = Number(value);
    if (typeof value === 'boolean' || isNaN(size) || !isFinite(size) || size <= 0) {
      fail('BAD_REQUEST', 'поле fontSize должно быть положительным числом');
    }
    return size;
  }
  if (field === 'bold' || field === 'italic' || field === 'underline' || field === 'strikethrough') {
    if (typeof value !== 'boolean') fail('BAD_REQUEST', 'поле ' + field + ' должно быть true или false');
    return value;
  }
  if (field === 'horizontalAlignment') {
    var horizontal = styleText_(value);
    horizontal = horizontal === null ? '' : horizontal.toLowerCase();
    if (HORIZONTAL_ALIGNMENTS[horizontal] !== true) {
      fail('BAD_REQUEST', 'поле horizontalAlignment: left, center или right');
    }
    return horizontal;
  }
  if (field === 'verticalAlignment') {
    var vertical = styleText_(value);
    vertical = vertical === null ? '' : vertical.toLowerCase();
    if (VERTICAL_ALIGNMENTS[vertical] !== true) {
      fail('BAD_REQUEST', 'поле verticalAlignment: top, middle или bottom');
    }
    return vertical;
  }
  if (field === 'wrap') {
    var wrap = styleText_(value);
    wrap = wrap === null ? '' : wrap.toLowerCase();
    if (WRAPS[wrap] !== true) fail('BAD_REQUEST', 'поле wrap: wrap, clip или overflow');
    return wrap;
  }
  if (field === 'numberFormat') {
    var format = styleText_(value);
    if (format === null) fail('BAD_REQUEST', 'поле numberFormat должно быть непустой строкой или псевдонимом');
    return NUMBER_FORMAT_ALIASES[format.toLowerCase()] || format;
  }
  fail('BAD_REQUEST', 'неизвестное поле стиля: ' + field);
}

/** Цвет: #rrggbb (допускается без «#», а также #rgb). null — очистить. */
function styleColor_(value, field) {
  var text = styleText_(value);
  if (text === null) fail('BAD_REQUEST', 'поле ' + field + ' должно быть цветом #rrggbb');
  var color = text.charAt(0) === '#' ? text : '#' + text;
  if (!/^#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/.test(color)) {
    fail('BAD_REQUEST', 'поле ' + field + ' должно быть цветом вида #rrggbb, получено: ' + text);
  }
  return color;
}

/** Одно поле оформления в готовом диапазоне (кроме underline/strikethrough). */
function applyStyleField_(range, field, value) {
  if (field === 'background') return range.setBackground(value);
  if (field === 'fontColor') return range.setFontColor(value);
  if (field === 'fontFamily') return range.setFontFamily(value);
  if (field === 'fontSize') return range.setFontSize(value);
  if (field === 'bold') return range.setFontWeight(value ? 'bold' : 'normal');
  if (field === 'italic') return range.setFontStyle(value ? 'italic' : 'normal');
  if (field === 'horizontalAlignment') return range.setHorizontalAlignment(value);
  if (field === 'verticalAlignment') return range.setVerticalAlignment(value);
  if (field === 'wrap') return setRangeWrap_(range, value);
  if (field === 'numberFormat') return range.setNumberFormat(value);
  if (field === 'note') return range.setNote(value);
  fail('BAD_REQUEST', 'неизвестное поле стиля: ' + field);
}

/**
 * Перенос текста: setWrapStrategy(WrapStrategy) — точный путь, setWrap(boolean)
 * — откат для старых сборок, где enum WrapStrategy недоступен.
 */
function setRangeWrap_(range, wrap) {
  var strategy = null;
  try {
    var list = SpreadsheetApp.WrapStrategy;
    if (list) strategy = wrap === 'clip' ? list.CLIP : wrap === 'overflow' ? list.OVERFLOW : list.WRAP;
  } catch (err) {
    strategy = null;
  }
  if (strategy !== null && typeof range.setWrapStrategy === 'function') {
    return range.setWrapStrategy(strategy);
  }
  return range.setWrap(wrap === 'wrap');
}

/**
 * underline+strikethrough одной операцией. Если пришло только одно из полей,
 * второе берётся из текущего вида первой ячейки диапазона, чтобы не сбросить
 * его случайно (fontLine — одно свойство на ячейку).
 */
function applyFontLines_(range, underline, strikethrough) {
  if (underline && strikethrough) {
    try {
      return range.setFontLine('underline+line-through');
    } catch (err) {
      return range.setFontLine('underline');
    }
  }
  if (underline) return range.setFontLine('underline');
  if (strikethrough) return range.setFontLine('line-through');
  return range.setFontLine('none');
}

/** Биты fontLine первой ячейки диапазона. */
function fontLineBits_(range) {
  var raw = styleRawMatrix_(range, 'getFontLines', 1, 1);
  var line = styleText_(raw[0][0]);
  var lower = line === null ? '' : line.toLowerCase();
  return {
    underline: lower.indexOf('underline') >= 0,
    strikethrough: lower.indexOf('line-through') >= 0,
  };
}

// ── merge: объединение и разъединение ячеек ─────────────────────────────────

/**
 * merge {spreadsheetId, range, mode} → {range, mode, changed}.
 * mode: all | across | vertically | none. changed честно сравнивает слияния
 * до и после: повторное объединение уже объединённого даёт changed: false.
 */
function mergeCells(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var range = sheetRange(ss, requiredString(p.range, 'range'));
    var mode = styleText_(p.mode);
    mode = mode === null ? '' : mode.trim().toLowerCase();
    if (!mode) fail('BAD_REQUEST', 'mode обязателен: all, across, vertically или none');
    if (MERGE_MODES[mode] !== true) {
      fail('BAD_REQUEST', 'неизвестный mode: ' + mode + ' (all, across, vertically, none)');
    }

    var before = JSON.stringify(mergesIntersecting_(range));
    var rows = range.getNumRows();
    var columns = range.getNumColumns();
    if (mode === 'all') {
      if (rows * columns > 1) range.merge();
    } else if (mode === 'across') {
      if (columns > 1) range.mergeAcross();
    } else if (mode === 'vertically') {
      if (rows > 1) range.mergeVertically();
    } else {
      range.breakApart();
    }
    var after = JSON.stringify(mergesIntersecting_(range));
    return { range: range.getA1Notation(), mode: mode, changed: before !== after };
  });
}

// ── dimensions: ширины столбцов и высоты строк ──────────────────────────────

/**
 * dimensions {spreadsheetId, sheetName?, columns?, rows?} → применённые размеры.
 * index 1-based; width/height в пикселях, fit:true подгоняет под содержимое;
 * максимум 200 записей в списке; index вне листа — BAD_REQUEST.
 */
function dimensions(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var sheet = p.sheetName ? resolveSheet(ss, p.sheetName) : ss.getSheets()[0];
    var maxColumns = sheet.getMaxColumns();
    var maxRows = sheet.getMaxRows();
    var columnPlan = dimensionPlan_(p.columns, 'columns', maxColumns);
    var rowPlan = dimensionPlan_(p.rows, 'rows', maxRows);
    if (!columnPlan.length && !rowPlan.length) {
      fail('BAD_REQUEST', 'columns или rows обязателен: непустой массив записей {index, width|height} или {index, fit:true}');
    }

    // Сначала проверяем весь план целиком (см. dimensionPlan_), и только потом
    // меняем лист: иначе ошибка в 199-й записи оставила бы лист полуизменённым.
    var columns = [];
    var rows = [];
    var i;
    for (i = 0; i < columnPlan.length; i++) {
      var column = columnPlan[i];
      if (column.fit) sheet.autoResizeColumn(column.index);
      else sheet.setColumnWidth(column.index, column.size);
      columns.push({ index: column.index, width: sheet.getColumnWidth(column.index) });
    }
    for (i = 0; i < rowPlan.length; i++) {
      var row = rowPlan[i];
      if (row.fit) sheet.autoResizeRows(row.index, 1);
      else sheet.setRowHeight(row.index, row.size);
      rows.push({ index: row.index, height: sheet.getRowHeight(row.index) });
    }
    return { sheet: sheet.getName(), columns: columns, rows: rows };
  });
}

/** Проверенный план dimensions: [{index, fit, size}]. Ошибки — BAD_REQUEST. */
function dimensionPlan_(list, name, max) {
  if (list === undefined || list === null || list === '') return [];
  if (!Array.isArray(list)) fail('BAD_REQUEST', name + ' должен быть массивом записей {index, …}');
  if (list.length > DIMENSION_MAX_ENTRIES) {
    fail(
      'BAD_REQUEST',
      'слишком много записей в ' + name + ': ' + list.length + ', максимум ' + DIMENSION_MAX_ENTRIES
    );
  }
  var isColumn = name === 'columns';
  var unit = isColumn ? 'width' : 'height';
  var plan = [];
  for (var i = 0; i < list.length; i++) {
    var entry = list[i];
    var where = name + '[' + i + ']';
    if (!entry || typeof entry !== 'object' || Array.isArray(entry)) {
      fail('BAD_REQUEST', where + ' должен быть объектом {index, ' + unit + '} или {index, fit:true}');
    }
    var rawIndex = entry.index;
    var index = Math.floor(Number(rawIndex));
    if (rawIndex === undefined || rawIndex === null || rawIndex === '' || isNaN(index) || !isFinite(index)) {
      fail('BAD_REQUEST', where + '.index обязателен: номер ' + (isColumn ? 'столбца' : 'строки') + ' с 1');
    }
    if (index < 1 || index > max) {
      fail('BAD_REQUEST', where + '.index вне листа: ' + index + ', допустимо 1..' + max);
    }
    if (entry.fit === true) {
      plan.push({ index: index, fit: true, size: null });
      continue;
    }
    var rawSize = entry[unit];
    var size = Math.round(Number(rawSize));
    if (rawSize === undefined || rawSize === null || rawSize === '' || isNaN(size) || !isFinite(size) || size <= 0) {
      fail('BAD_REQUEST', where + ' требует ' + unit + ' в пикселях или fit:true');
    }
    plan.push({ index: index, fit: false, size: size });
  }
  return plan;
}

// ── copyStyle: оформление по образцу ────────────────────────────────────────

/**
 * copyStyle {spreadsheetId, sourceRange, targetRange, sourceSpreadsheetId?}
 * → {mode, sourceRange, targetRange, cells}.
 *
 * Одна таблица (sourceSpreadsheetId нет или совпадает) — Google copyTo с
 * PASTE_FORMAT: переносится всё, включая границы, слияния, условное
 * форматирование и проверку данных; размеры диапазонов обязаны совпадать.
 * Разные таблицы — readAndApply: читаем оформление источника по правилам
 * styleRead и накладываем блоками (заметки, условное форматирование и проверку
 * данных между файлами не переносим — в Apps Script их не прочитать как
 * оформление).
 */
function copyStyle(p) {
  return withLock(function () {
    var spreadsheetId = requiredString(p.spreadsheetId, 'spreadsheetId');
    var targetSs = openSpreadsheet(spreadsheetId);
    var targetRange = sheetRange(targetSs, requiredString(p.targetRange, 'targetRange'));
    var sourceA1 = requiredString(p.sourceRange, 'sourceRange');
    var sourceId = styleText_(p.sourceSpreadsheetId);
    var sameSpreadsheet = sourceId === null || sourceId === spreadsheetId || sourceId === targetSs.getId();
    var sourceSs = sameSpreadsheet ? targetSs : openSpreadsheet(sourceId);
    var sourceRange = sheetRange(sourceSs, sourceA1);
    if (sameSpreadsheet) return copyStyleSameSpreadsheet_(sourceRange, targetRange);
    return copyStyleAcrossSpreadsheets_(sourceRange, targetRange);
  });
}

/** Режим copyTo: одна таблица, диапазоны одного размера. */
function copyStyleSameSpreadsheet_(sourceRange, targetRange) {
  var sourceRows = sourceRange.getNumRows();
  var sourceColumns = sourceRange.getNumColumns();
  var targetRows = targetRange.getNumRows();
  var targetColumns = targetRange.getNumColumns();
  if (sourceRows !== targetRows || sourceColumns !== targetColumns) {
    fail(
      'BAD_REQUEST',
      'copyTo требует одинаковых размеров: ' + sourceRange.getA1Notation() + ' — ' +
        sourceRows + '×' + sourceColumns + ', ' + targetRange.getA1Notation() + ' — ' +
        targetRows + '×' + targetColumns + '. Возьмите диапазоны одного размера.'
    );
  }
  sourceRange.copyTo(targetRange, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  return {
    mode: 'copyTo',
    sourceRange: sourceRange.getA1Notation(),
    targetRange: targetRange.getA1Notation(),
    cells: sourceRows * sourceColumns,
  };
}

/**
 * Режим readAndApply: источник в другой таблице. Читаем матрицы оформления,
 * склеиваем их в прямоугольные блоки одинакового стиля и применяем по одному
 * вызову сеттера на блок. Слияния переносим со смещением, ширины столбцов —
 * для столбцов, которые покрывают оба диапазона.
 */
function copyStyleAcrossSpreadsheets_(sourceRange, targetRange) {
  var sourceSheet = sourceRange.getSheet();
  var targetSheet = targetRange.getSheet();
  var sourceRows = sourceRange.getNumRows();
  var sourceColumns = sourceRange.getNumColumns();
  var targetRows = targetRange.getNumRows();
  var targetColumns = targetRange.getNumColumns();

  var style = styleBlock_(sourceRange);
  var merges = mergesIntersecting_(sourceRange);
  var blocks = styleBlocks_(style, sourceRows, sourceColumns, targetRows, targetColumns);
  if (blocks.length > COPY_STYLE_MAX_BLOCKS) {
    fail(
      'LIMIT',
      'оформление источника слишком пёстрое: ' + blocks.length + ' блоков, максимум ' +
        COPY_STYLE_MAX_BLOCKS + '. Упростите оформление источника или скопируйте его действием copyTo внутри одной таблицы.'
    );
  }

  // Слияния приёмника могут конфликтовать с переносимыми — освобождаем диапазон.
  if (merges.length) {
    try {
      targetRange.breakApart();
    } catch (breakError) {
      // Разъединять нечего или нельзя — перенос слияний ниже сообщит сам.
    }
  }

  for (var i = 0; i < blocks.length; i++) applyStyleBlock_(targetSheet, targetRange, blocks[i]);

  // Ширины столбцов: только те столбцы, которые покрывают оба диапазона.
  var widthColumns = Math.min(sourceColumns, targetColumns);
  for (var c = 0; c < widthColumns; c++) {
    var width = sourceSheet.getColumnWidth(sourceRange.getColumn() + c);
    targetSheet.setColumnWidth(targetRange.getColumn() + c, width);
  }

  for (var m = 0; m < merges.length; m++) {
    mergeTranslated_(targetSheet, sourceRange, targetRange, merges[m]);
  }

  return {
    mode: 'readAndApply',
    sourceRange: sourceRange.getA1Notation(),
    targetRange: targetRange.getA1Notation(),
    cells: targetRows * targetColumns,
  };
}

/** Можно ли выставить это значение через styleApply (иначе это «значение по умолчанию»). */
function styleValueSupported_(field, value) {
  var text = styleText_(value);
  if (text === null) return true;
  var lower = text.toLowerCase();
  if (field === 'horizontalAlignment') return HORIZONTAL_ALIGNMENTS[lower] === true;
  if (field === 'verticalAlignment') return VERTICAL_ALIGNMENTS[lower] === true;
  if (field === 'wrap') return WRAPS[lower] === true;
  return true;
}
/** Применяет один прямоугольный блок стиля к приёмнику (по вызову на поле). */
function applyStyleBlock_(sheet, targetRange, block) {
  var range = sheet.getRange(
    targetRange.getRow() + block.row,
    targetRange.getColumn() + block.column,
    block.numRows,
    block.numColumns
  );
  var applied = 0;
  for (var i = 0; i < STYLE_FIELDS.length; i++) {
    var field = STYLE_FIELDS[i];
    // note между файлами не переносим, а underline/strikethrough ставятся парой.
    if (field === 'note' || field === 'underline' || field === 'strikethrough') continue;
    if (!hasOwn_(block.style, field)) continue;
    var value = block.style[field];
    if (value === null) continue;
    // Значение, которым Google обозначает «по умолчанию», выставить нельзя —
    // пропускаем, чтобы перенос между файлами не падал на валидации styleApply.
    if (!styleValueSupported_(field, value)) continue;
    applyStyleField_(range, field, value);
    applied += 1;
  }
  var underline = hasOwn_(block.style, 'underline') ? block.style.underline : null;
  var strikethrough = hasOwn_(block.style, 'strikethrough') ? block.style.strikethrough : null;
  if (underline !== null || strikethrough !== null) {
    applyFontLines_(range, underline === true, strikethrough === true);
    applied += 1;
  }
  return applied;
}

/**
 * Прямоугольные блоки одинакового стиля для приёмника.
 *
 * Сигнатура ячейки источника считается по всем полям; при разных размерах
 * диапазонов источник повторяется по периодам (строки — по строкам, столбцы —
 * по столбцам). Соседние строки с одинаковой сигнатурой и одинаковой шириной
 * склеиваются в один блок — поэтому однородные 200×50 дают один блок и 12
 * вызовов сеттеров вместо 10 000 (лимит Apps Script — 6 минут).
 */
function styleBlocks_(style, sourceRows, sourceColumns, targetRows, targetColumns) {
  var names = styleCopyFields_();
  var sourceIds = [];
  var fieldsBySignature = [];
  var indexByKey = {};
  var r;
  var c;
  var i;
  for (r = 0; r < sourceRows; r++) {
    var ids = [];
    for (c = 0; c < sourceColumns; c++) {
      var fields = {};
      var parts = [];
      for (i = 0; i < names.length; i++) {
        var field = names[i];
        var matrix = style[STYLE_MATRICES[field]];
        var value = matrix ? copyStyleValue_(field, matrix[r][c]) : null;
        fields[field] = value;
        parts.push(signaturePart_(value));
      }
      var key = parts.join('\u0001');
      var id = indexByKey[key];
      if (id === undefined) {
        id = fieldsBySignature.length;
        indexByKey[key] = id;
        fieldsBySignature.push(fields);
      }
      ids.push(id);
    }
    sourceIds[r] = ids;
  }

  var blocks = [];
  var open = {};
  for (var targetRow = 0; targetRow < targetRows; targetRow++) {
    var sourceRow = sourceIds[targetRow % sourceRows];
    var next = {};
    var runStart = 0;
    for (var targetColumn = 1; targetColumn <= targetColumns; targetColumn++) {
      var continues =
        targetColumn < targetColumns &&
        sourceRow[targetColumn % sourceColumns] === sourceRow[runStart % sourceColumns];
      if (continues) continue;
      var signatureId = sourceRow[runStart % sourceColumns];
      var numColumns = targetColumn - runStart;
      var blockKey = signatureId + ':' + runStart;
      var existing = open[blockKey];
      if (
        existing !== undefined &&
        blocks[existing].column === runStart &&
        blocks[existing].numColumns === numColumns
      ) {
        blocks[existing].numRows += 1;
        next[blockKey] = existing;
      } else {
        blocks.push({
          row: targetRow,
          column: runStart,
          numRows: 1,
          numColumns: numColumns,
          style: fieldsBySignature[signatureId],
        });
        next[blockKey] = blocks.length - 1;
      }
      runStart = targetColumn;
    }
    open = next;
  }
  return blocks;
}

/** Поля style, которые переносятся между файлами (без note). */
function styleCopyFields_() {
  var names = [];
  for (var i = 0; i < STYLE_FIELDS.length; i++) {
    if (STYLE_FIELDS[i] !== 'note') names.push(STYLE_FIELDS[i]);
  }
  return names;
}

/**
 * Значение оформления источника, пригодное для применения на приёмнике.
 * null — «не переносить»: например, выравнивание 'general' выставить нельзя.
 */
function copyStyleValue_(field, value) {
  if (value === null || value === undefined) return null;
  if (field === 'horizontalAlignment') return HORIZONTAL_ALIGNMENTS[value] === true ? value : null;
  if (field === 'verticalAlignment') return VERTICAL_ALIGNMENTS[value] === true ? value : null;
  if (field === 'wrap') return WRAPS[value] === true ? value : null;
  if (field === 'fontFamily') return styleText_(value);
  if (field === 'fontSize') {
    var size = Number(value);
    return isNaN(size) || !isFinite(size) || size <= 0 ? null : size;
  }
  if (field === 'numberFormat') return styleText_(value);
  if (field === 'background' || field === 'fontColor') return styleText_(value);
  return value; // bold/italic/underline/strikethrough — уже boolean или null
}

/** Часть сигнатуры стиля: тип важен, чтобы false, 0, '' и null не слиплись. */
function signaturePart_(value) {
  if (value === null || value === undefined) return 'n';
  if (typeof value === 'boolean') return value ? 'b1' : 'b0';
  if (typeof value === 'number') return 'd' + value;
  return 's' + String(value);
}

/** Переносит одно слияние источника в координаты приёмника (со смещением). */
function mergeTranslated_(targetSheet, sourceRange, targetRange, merged) {
  var offsetRow = merged.row - sourceRange.getRow();
  var offsetColumn = merged.column - sourceRange.getColumn();
  if (offsetRow < 0 || offsetColumn < 0) return false;
  if (offsetRow >= targetRange.getNumRows() || offsetColumn >= targetRange.getNumColumns()) return false;
  var numRows = Math.min(merged.numRows, targetRange.getNumRows() - offsetRow);
  var numColumns = Math.min(merged.numColumns, targetRange.getNumColumns() - offsetColumn);
  if (numRows * numColumns <= 1) return false;
  targetSheet
    .getRange(
      targetRange.getRow() + offsetRow,
      targetRange.getColumn() + offsetColumn,
      numRows,
      numColumns
    )
    .merge();
  return true;
}

// ── sheetFormat: оформление листа целиком ───────────────────────────────────

/**
 * sheetFormat {spreadsheetId, sheetName?, tabColor?, freezeRows?,
 * freezeColumns?, gridlinesHidden?} → текущие значения (эхо).
 *
 * Опущенные поля не меняются и возвращаются как есть; tabColor: null снимает
 * цвет ярлычка; freezeRows/freezeColumns: 0 размораживает.
 */
function sheetFormat(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var sheet = p.sheetName ? resolveSheet(ss, p.sheetName) : ss.getSheets()[0];

    if (hasOwn_(p, 'tabColor') && p.tabColor !== undefined) {
      var tabColor = p.tabColor === null ? null : styleColor_(p.tabColor, 'tabColor');
      sheet.setTabColor(tabColor);
    }
    if (hasValue_(p.freezeRows)) {
      sheet.setFrozenRows(sheetFreeze_(p.freezeRows, 'freezeRows', sheet.getMaxRows(), 'строк'));
    }
    if (hasValue_(p.freezeColumns)) {
      sheet.setFrozenColumns(sheetFreeze_(p.freezeColumns, 'freezeColumns', sheet.getMaxColumns(), 'столбцов'));
    }
    if (hasOwn_(p, 'gridlinesHidden') && p.gridlinesHidden !== undefined) {
      setSheetGridlines_(sheet, sheetBool_(p.gridlinesHidden, 'gridlinesHidden'));
    }

    var look = sheetLook_(sheet);
    return {
      sheet: sheet.getName(),
      tabColor: look.tabColor,
      freezeRows: look.freezeRows,
      freezeColumns: look.freezeColumns,
      gridlinesHidden: look.gridlinesHidden,
    };
  });
}

/** Заморозка: целое от 0, не больше размера листа. */
function sheetFreeze_(value, field, max, unit) {
  var number = Math.floor(Number(value));
  if (typeof value === 'boolean' || isNaN(number) || !isFinite(number) || number < 0) {
    fail('BAD_REQUEST', 'поле ' + field + ' должно быть целым числом от 0');
  }
  if (number > max) {
    fail('BAD_REQUEST', 'поле ' + field + ' больше листа: ' + number + ', максимум ' + max + ' ' + unit);
  }
  return number;
}

/** Булев параметр sheetFormat. */
function sheetBool_(value, field) {
  if (typeof value === 'boolean') return value;
  fail('BAD_REQUEST', 'поле ' + field + ' должно быть true или false');
}

/**
 * Скрыть/показать сетку листа.
 *
 * В части сборок Apps Script есть `setHiddenGridlines(hidden)`, но в стабильной
 * ветке методов два отдельных: `hideGridlines()` и `showGridlines()`, и они НЕ
 * принимают аргумент — `showGridlines(false)` ничего не скрывает. Поэтому ветка
 * выбирается по значению, а не передачей флага в showGridlines.
 */
function setSheetGridlines_(sheet, hidden) {
  if (typeof sheet.setHiddenGridlines === 'function') return sheet.setHiddenGridlines(hidden);
  if (hidden) {
    if (typeof sheet.hideGridlines === 'function') return sheet.hideGridlines();
    return;
  }
  if (typeof sheet.showGridlines === 'function') return sheet.showGridlines();
}

// ── Управление листами и переименование (v3) ────────────────────────────────

/**
 * Лист по `sheetId` или `sheetName`; при обоих выигрывает `sheetId`.
 *
 * Отсутствие идентификатора — BAD_REQUEST, а не «первый лист»: действия этого
 * раздела меняют имя или удаляют, и угадывать цель нельзя.
 */
function sheetRef_(ss, p) {
  if (hasValue_(p.sheetId)) {
    var wanted = Math.floor(Number(p.sheetId));
    if (isNaN(wanted) || !isFinite(wanted)) fail('BAD_REQUEST', 'sheetId должен быть числом');
    var sheets = ss.getSheets();
    for (var i = 0; i < sheets.length; i++) {
      if (sheets[i].getSheetId() === wanted) return sheets[i];
    }
    fail('NOT_FOUND', 'лист с sheetId ' + wanted + ' не найден');
  }
  var name = styleText_(p.sheetName);
  if (name === null) fail('BAD_REQUEST', 'нужен sheetName или sheetId');
  var sheet = ss.getSheetByName(name);
  if (!sheet) fail('NOT_FOUND', 'лист не найден: ' + name);
  return sheet;
}

/** renameSheet {spreadsheetId, sheetName?|sheetId?, newName} → {sheetId, title, renamedFrom}. */
function renameSheet(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var sheet = sheetRef_(ss, p);
    var previous = sheet.getName();
    var name = styleText_(p.newName);
    if (name === null) fail('BAD_REQUEST', 'newName обязателен');
    if (name === previous) {
      return { sheetId: sheet.getSheetId(), title: previous, renamedFrom: previous };
    }
    var clash = ss.getSheetByName(name);
    if (clash && clash.getSheetId() !== sheet.getSheetId()) {
      fail('BAD_REQUEST', 'лист с именем «' + name + '» уже есть — выберите другое имя');
    }
    try {
      sheet.setName(name);
    } catch (err) {
      fail('BAD_REQUEST', 'не удалось переименовать лист: ' + String((err && err.message) || err));
    }
    return { sheetId: sheet.getSheetId(), title: sheet.getName(), renamedFrom: previous };
  });
}

/** deleteSheet {spreadsheetId, sheetName?|sheetId?, confirm:true} → {sheetId, title, deleted}. */
function deleteSheet(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var sheet = sheetRef_(ss, p);
    var title = sheet.getName();
    var sheetId = sheet.getSheetId();
    if (ss.getSheets().length <= 1) {
      fail('BAD_REQUEST', 'нельзя удалить единственный лист таблицы');
    }
    if (p.confirm !== true) {
      fail(
        'BAD_REQUEST',
        'удаление листа необратимо: подтвердите параметром confirm: true (лист «' + title + '»)'
      );
    }
    try {
      ss.deleteSheet(sheet);
    } catch (err) {
      fail('BAD_REQUEST', 'не удалось удалить лист «' + title + '»: ' + String((err && err.message) || err));
    }
    return { sheetId: sheetId, title: title, deleted: true };
  });
}

/** duplicateSheet {spreadsheetId, sheetName?|sheetId?, newName?, insertIndex?}. */
function duplicateSheet(p) {
  return withLock(function () {
    var ss = openSpreadsheet(p.spreadsheetId);
    var source = sheetRef_(ss, p);
    var copy;
    try {
      copy = source.copyTo(ss);
    } catch (err) {
      fail('BAD_REQUEST', 'не удалось скопировать лист: ' + String((err && err.message) || err));
    }
    var name = styleText_(p.newName);
    if (name !== null && name !== source.getName()) {
      var clash = ss.getSheetByName(name);
      if (clash && clash.getSheetId() !== copy.getSheetId()) {
        // Имя занято — копию убираем, чтобы не оставлять мусор в таблице.
        try {
          ss.deleteSheet(copy);
        } catch (cleanupError) {
          // Если убрать не удалось, таблица всё равно останется валидной.
        }
        fail('BAD_REQUEST', 'лист с именем «' + name + '» уже есть — выберите другое имя');
      }
      try {
        copy.setName(name);
      } catch (err) {
        fail('BAD_REQUEST', 'не удалось назвать копию: ' + String((err && err.message) || err));
      }
    }
    if (hasValue_(p.insertIndex)) {
      var position = Math.floor(Number(p.insertIndex));
      var total = ss.getSheets().length;
      if (isNaN(position) || !isFinite(position) || position < 1 || position > total) {
        fail('BAD_REQUEST', 'insertIndex должен быть от 1 до ' + total);
      }
      ss.setActiveSheet(copy);
      ss.moveActiveSheet(position);
    }
    return { sheetId: copy.getSheetId(), title: copy.getName(), copiedFrom: source.getName() };
  });
}

/** rename {fileId, name} → {id, name, previousName, kind}; работает и для папок. */
function renameItem(p) {
  return withLock(function () {
    var id = requiredString(p.fileId, 'fileId');
    var name = styleText_(p.name);
    if (name === null) fail('BAD_REQUEST', 'name обязателен');
    var file;
    try {
      file = DriveApp.getFileById(id);
    } catch (err) {
      fail('NOT_FOUND', 'файл не найден: ' + id);
    }
    var previous = file.getName();
    var kind = 'file';
    try {
      if (file.getMimeType() === MIME_FOLDER) kind = 'folder';
    } catch (mimeError) {
      kind = 'file';
    }
    if (previous === name) return { id: id, name: name, previousName: previous, kind: kind };
    try {
      file.setName(name);
    } catch (err) {
      fail('BAD_REQUEST', 'не удалось переименовать: ' + String((err && err.message) || err));
    }
    return { id: id, name: file.getName(), previousName: previous, kind: kind };
  });
}

// ── Мелкие утилиты раздела ──────────────────────────────────────────────────

function hasOwn_(object, key) {
  return Object.prototype.hasOwnProperty.call(object, key);
}

function hasValue_(value) {
  return value !== undefined && value !== null && value !== '';
}

/** Строковое свойство ячейки; пустое или null → null (не «»). */
function styleText_(value) {
  if (value === undefined || value === null) return null;
  var text = String(value);
  return text === '' ? null : text;
}

/** Числовое свойство ячейки; мусор → null. */
function styleNumber_(value) {
  if (value === undefined || value === null || value === '') return null;
  var number = Number(value);
  return isNaN(number) || !isFinite(number) ? null : number;
}

/** Строковое свойство в нижнем регистре (выравнивания). */
/**
 * Выравнивание по горизонтали: нижний регистр, авто-выравнивание → null.
 * См. GENERAL_ALIGNMENTS — «general» нельзя выставить через styleApply.
 */
function styleAlignment_(value) {
  var text = styleLowerText_(value);
  if (text === null) return null;
  return GENERAL_ALIGNMENTS[text] === true ? null : text;
}
function styleLowerText_(value) {
  var text = styleText_(value);
  return text === null ? null : text.toLowerCase();
}

/** getFontWeights: 'bold'/'normal' → true/false, пусто → null. */
function styleBold_(value) {
  var text = styleLowerText_(value);
  if (text === null) return null;
  if (text === 'bold') return true;
  if (text === 'normal') return false;
  return null;
}

/** getFontStyles: 'italic'/'normal' → true/false, пусто → null. */
function styleItalic_(value) {
  var text = styleLowerText_(value);
  if (text === null) return null;
  if (text === 'italic') return true;
  if (text === 'normal') return false;
  return null;
}

/**
 * Свойство переноса текста → 'wrap' | 'clip' | 'overflow' | null.
 * Понимает и enum WrapStrategy ('WRAP', 'OVERFLOW', 'CLIP'), и булево.
 */
function styleWrap_(value) {
  if (value === true) return 'wrap';
  if (value === false) return 'overflow';
  var text = styleText_(value);
  if (text === null) return null;
  var letters = text.toLowerCase().replace(/[^a-z]/g, '');
  if (letters.indexOf('overflow') >= 0) return 'overflow';
  if (letters.indexOf('clip') >= 0) return 'clip';
  if (letters.indexOf('wrap') >= 0) return 'wrap';
  return null;
}

// ── Документы ───────────────────────────────────────────────────────────────

/** Сводка структуры документа. */
function docInfo(p) {
  return withLock(function () {
    var doc = openDocument(p.documentId);
    var body = doc.getBody();
    var paragraphs = 0;
    var tables = 0;
    var lists = 0;
    var count = body.getNumChildren();
    for (var i = 0; i < count; i++) {
      var type = body.getChild(i).getType();
      if (type === DocumentApp.ElementType.PARAGRAPH) paragraphs += 1;
      else if (type === DocumentApp.ElementType.TABLE) tables += 1;
      else if (type === DocumentApp.ElementType.LIST_ITEM) lists += 1;
    }
    var text = bodyText(body);
    var words = 0;
    var chunks = text.split(/\s+/);
    for (var j = 0; j < chunks.length; j++) {
      if (chunks[j]) words += 1;
    }
    return {
      id: doc.getId(),
      title: doc.getName(),
      url: doc.getUrl(),
      paragraphs: paragraphs,
      tables: tables,
      lists: lists,
      words: words,
    };
  });
}

/** Плоский текст: абзацы через \n, таблицы — ячейки через \t, строки через \n. */
function docRead(p) {
  return withLock(function () {
    var doc = openDocument(p.documentId);
    var maxChars = intParam(p.maxChars, 20000, 1, 200000);
    var full = bodyText(doc.getBody());
    var truncated = full.length > maxChars;
    var text = truncated ? full.substring(0, maxChars) : full;
    return {
      id: doc.getId(),
      title: doc.getName(),
      text: text,
      chars: text.length,
      truncated: truncated,
    };
  });
}

/** Поиск и замена по телу, колонтитулам и футеру. Замена буквальная. */
function docEdit(p) {
  return withLock(function () {
    var doc = openDocument(p.documentId);
    var replacements = Array.isArray(p.replacements) ? p.replacements : [];
    if (!replacements.length) fail('BAD_REQUEST', 'replacements обязателен (непустой массив)');

    var containers = documentContainers(doc);
    var results = [];
    var total = 0;

    for (var i = 0; i < replacements.length; i++) {
      var rule = replacements[i] || {};
      var find = rule.find === undefined || rule.find === null ? '' : String(rule.find);
      if (!find) fail('BAD_REQUEST', 'find не может быть пустым (replacements[' + i + '])');
      var replace = rule.replace === undefined || rule.replace === null ? '' : String(rule.replace);
      var matchCase = rule.matchCase !== false;

      var replaced = 0;
      for (var c = 0; c < containers.length; c++) {
        replaced += replaceLiteral(containers[c], find, replace, matchCase);
      }
      results.push({ find: find, replaced: replaced });
      total += replaced;
    }

    return { id: doc.getId(), title: doc.getName(), results: results, total: total };
  });
}

/** Добавление блоков в конец тела документа. */
function docAppend(p) {
  return withLock(function () {
    var doc = openDocument(p.documentId);
    var appended = appendBlocks(doc.getBody(), p.blocks);
    return { id: doc.getId(), appended: appended };
  });
}

/** Новый документ, опционально с блоками. */
function docCreate(p) {
  return withLock(function () {
    var name = String(p.name === undefined || p.name === null ? '' : p.name).trim() || 'Новый документ';
    var doc = DocumentApp.create(name);
    if (p.folderId) {
      var parent = openFolder(p.folderId, 'folderId');
      DriveApp.getFileById(doc.getId()).moveTo(parent);
    }
    var appended = 0;
    if (p.blocks !== undefined && p.blocks !== null) {
      if (!Array.isArray(p.blocks)) fail('BAD_REQUEST', 'blocks должен быть массивом блоков');
      if (p.blocks.length > 0) appended = appendBlocks(doc.getBody(), p.blocks);
    }
    return { id: doc.getId(), title: doc.getName(), url: doc.getUrl(), appended: appended };
  });
}

/**
 * Текстовое представление тела/колонтитула: структурный обход, а не getText(),
 * иначе теряется структура таблиц.
 */
function bodyText(container) {
  var parts = [];
  var count = container.getNumChildren();
  for (var i = 0; i < count; i++) {
    var child = container.getChild(i);
    var type = child.getType();
    if (type === DocumentApp.ElementType.PARAGRAPH) {
      parts.push(child.asParagraph().getText());
    } else if (type === DocumentApp.ElementType.LIST_ITEM) {
      parts.push(child.asListItem().getText());
    } else if (type === DocumentApp.ElementType.TABLE) {
      parts.push(tableText(child.asTable()));
    } else if (type === DocumentApp.ElementType.PAGE_BREAK) {
      parts.push('');
    } else if (type === DocumentApp.ElementType.SECTION_BREAK) {
      parts.push('');
    }
    // прочие элементы (картинки, оглавление) текст не добавляют
  }
  return parts.join('\n');
}

/** Таблица → ячейки через \t, строки через \n. */
function tableText(table) {
  var rows = [];
  var rowCount = table.getNumRows();
  for (var r = 0; r < rowCount; r++) {
    var row = table.getRow(r);
    var cells = [];
    var cellCount = row.getNumCells();
    for (var c = 0; c < cellCount; c++) {
      cells.push(row.getCell(c).getText());
    }
    rows.push(cells.join('\t'));
  }
  return rows.join('\n');
}

/**
 * Тело документа плюс его колонтитулы, если они есть.
 *
 * У `Document` в Apps Script НЕТ `getHeaderSections()`/`getFooterSections()`
 * (это методы Docs API, а не Apps Script) — есть `getHeader()`/`getFooter()`,
 * возвращающие один раздел. Их отсутствие не ошибка: вызываем защищённо, чтобы
 * документ без колонтитула не ломал замену текста во всём теле.
 */
function documentContainers(doc) {
  var list = [doc.getBody()];
  try {
    var header = doc.getHeader();
    if (header) list.push(header);
  } catch (headerError) {
    // Колонтитула нет либо API недоступен — тело всё равно обрабатываем.
  }
  try {
    var footer = doc.getFooter();
    if (footer) list.push(footer);
  } catch (footerError) {
    // То же для футера.
  }
  return list;
}

/**
 * Обход всех текстовых элементов контейнера (абзацы, пункты списков, ячейки
 * таблиц, колонтитулы). getNumChildren есть не у всех элементов — защищаемся.
 */
function eachTextElement(container, visitor) {
  var count = 0;
  try {
    count = container.getNumChildren();
  } catch (err) {
    count = 0;
  }
  for (var i = 0; i < count; i++) {
    var child;
    try {
      child = container.getChild(i);
    } catch (err) {
      continue;
    }
    if (!child) continue;
    if (child.getType() === DocumentApp.ElementType.TEXT) {
      visitor(child.asText());
    } else {
      eachTextElement(child, visitor);
    }
  }
}

/**
 * Буквальная (без regexp) замена во всех текстовых прогонах контейнера,
 * с честным подсчётом. matchCase по умолчанию true.
 */
function replaceLiteral(container, find, replace, matchCase) {
  var needle = matchCase ? find : find.toLowerCase();
  var replaced = 0;
  eachTextElement(container, function (textElement) {
    var value = textElement.getText();
    if (!value) return;
    var haystack = matchCase ? value : value.toLowerCase();
    var index = haystack.indexOf(needle);
    if (index === -1) return;
    var out = '';
    var from = 0;
    while (index !== -1) {
      out += value.substring(from, index) + replace;
      from = index + needle.length;
      replaced += 1;
      index = haystack.indexOf(needle, from);
    }
    out += value.substring(from);
    textElement.setText(out);
  });
  return replaced;
}

/** Блоки docAppend/docCreate. Возвращает число созданных верхнеуровневых элементов. */
function appendBlocks(body, blocks) {
  if (!Array.isArray(blocks) || blocks.length === 0) {
    fail('BAD_REQUEST', 'blocks обязателен (непустой массив блоков)');
  }
  var appended = 0;
  for (var i = 0; i < blocks.length; i++) {
    var block = blocks[i] || {};
    var type = String(block.type === undefined || block.type === null ? '' : block.type).toLowerCase();

    if (type === 'heading') {
      var level = intParam(block.level, 1, 1, 6);
      var heading = body.appendParagraph(textOf(block.text));
      heading.setHeading(HEADINGS[level - 1]);
      appended += 1;
    } else if (type === 'paragraph') {
      body.appendParagraph(textOf(block.text));
      appended += 1;
    } else if (type === 'bullet' || type === 'numbered') {
      var items = Array.isArray(block.items) ? block.items : [];
      if (!items.length) fail('BAD_REQUEST', 'блок ' + type + ' требует непустой items');
      var glyph = type === 'bullet' ? DocumentApp.GlyphType.BULLET : DocumentApp.GlyphType.NUMBER;
      for (var k = 0; k < items.length; k++) {
        var listItem = body.appendListItem(textOf(items[k]));
        listItem.setGlyphType(glyph);
        appended += 1;
      }
    } else if (type === 'table') {
      body.appendTable(blockRows(block.rows));
      appended += 1;
    } else if (type === 'pagebreak') {
      body.appendPageBreak();
      appended += 1;
    } else {
      fail('BAD_REQUEST', 'неизвестный тип блока: ' + (block.type ? block.type : '(пусто)'));
    }
  }
  return appended;
}

/** rows для appendTable: прямоугольная матрица строк. */
function blockRows(rows) {
  if (!Array.isArray(rows) || rows.length === 0) fail('BAD_REQUEST', 'блок table требует непустой rows');
  var width = 0;
  var i;
  for (i = 0; i < rows.length; i++) {
    var row = Array.isArray(rows[i]) ? rows[i] : [rows[i]];
    width = Math.max(width, row.length);
  }
  if (!width) fail('BAD_REQUEST', 'блок table требует непустой rows');
  var matrix = [];
  for (i = 0; i < rows.length; i++) {
    var source = Array.isArray(rows[i]) ? rows[i] : [rows[i]];
    var cells = [];
    for (var c = 0; c < width; c++) cells.push(textOf(source[c]));
    matrix.push(cells);
  }
  return matrix;
}

function textOf(value) {
  return value === undefined || value === null ? '' : String(value);
}

// ── Доступ к объектам Google ────────────────────────────────────────────────

function openFile(fileId, paramName) {
  var id = requiredString(fileId, paramName || 'fileId');
  var file;
  try {
    file = DriveApp.getFileById(id);
  } catch (err) {
    // Отдельно объясняем самый частый случай: пришёл id папки, а не файла.
    var isFolder = false;
    try {
      DriveApp.getFolderById(id);
      isFolder = true;
    } catch (folderError) {
      isFolder = false;
    }
    if (isFolder) {
      fail(
        'NOT_FOUND',
        'это папка, а не файл: ' + id + '. Содержимое папки смотрите действием tree с параметром folderId.'
      );
    }
    fail('NOT_FOUND', 'файл не найден: ' + id);
  }

  // DriveApp отдаёт ПАПКУ как File с MIME папки, поэтому проверка нужна и на
  // успешном пути: иначе getBlob() вернёт пустые байты и клиент сообщит
  // «пустой файл» вместо понятной причины.
  var mime = null;
  try {
    mime = file.getMimeType();
  } catch (mimeError) {
    mime = null;
  }
  if (mime === MIME_FOLDER) {
    fail(
      'NOT_FOUND',
      'это папка, а не файл: ' + id + '. Содержимое папки смотрите действием tree с параметром folderId.'
    );
  }
  return file;
}

function openFolder(folderId, paramName) {
  var id = requiredString(folderId, paramName || 'folderId');
  try {
    return DriveApp.getFolderById(id);
  } catch (err) {
    fail('NOT_FOUND', 'папка не найдена: ' + id);
  }
}

function openSpreadsheet(spreadsheetId) {
  var id = requiredString(spreadsheetId, 'spreadsheetId');
  try {
    return SpreadsheetApp.openById(id);
  } catch (err) {
    fail('NOT_FOUND', 'таблица не найдена: ' + id);
  }
}

function openDocument(documentId) {
  var id = requiredString(documentId, 'documentId');
  try {
    return DocumentApp.openById(id);
  } catch (err) {
    fail('NOT_FOUND', 'документ не найден: ' + id);
  }
}

function findChildFolder(parent, name) {
  var folders = parent.getFoldersByName(name);
  return folders.hasNext() ? folders.next() : null;
}

function findChildFile(parent, name) {
  var files = parent.getFilesByName(name);
  return files.hasNext() ? files.next() : null;
}

// ── Утилиты ─────────────────────────────────────────────────────────────────

/** ScriptLock, ожидание 30 с — как в v1: сериализует операции над аккаунтом. */
function withLock(fn) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
  } catch (err) {
    fail('LIMIT', 'не удалось получить блокировку скрипта за 30 секунд, повторите запрос');
  }
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/** Ошибка с машинным кодом; верхний catch превращает её в ok:false. */
function fail(code, message) {
  var error = new Error(message);
  error.code = code;
  error.isBridge = true;
  throw error;
}

/** Любое исключение → конверт протокола; код угадываем только если он не задан. */
function envelopeForError(err) {
  if (err && err.isBridge === true && err.code) {
    return { ok: false, error: String(err.message || err), code: String(err.code) };
  }
  var message = String((err && err.message) || err || 'неизвестная ошибка');
  var envelope = { ok: false, error: message };
  var code = guessErrorCode(message);
  if (code) envelope.code = code;
  return envelope;
}

/** Эвристика для исключений самого Apps Script (свои ошибки всегда с кодом). */
function guessErrorCode(message) {
  var text = String(message || '');
  if (/quota|rate limit|too many|exceeded|превышен|исчерпан/i.test(text)) return 'LIMIT';
  if (/timed out|timeout|time out|превышено время/i.test(text)) return 'LIMIT';
  if (/too large|maximum size|слишком больш/i.test(text)) return 'TOO_LARGE';
  if (/no item with the given|not found|could not be found|does not exist|permission|не найден|не найдена|нет доступа/i.test(text)) {
    return 'NOT_FOUND';
  }
  if (/export|convert/i.test(text)) return 'EXPORT';
  return null;
}

/** Обязательный строковый параметр. */
function requiredString(value, name) {
  if (value === undefined || value === null || String(value).trim() === '') {
    fail('BAD_REQUEST', name + ' обязателен');
  }
  return String(value).trim();
}

/** Целое с зажимом в [min, max]; пусто/мусор → fallback. */
function intParam(value, fallback, min, max) {
  if (value === undefined || value === null || value === '') return fallback;
  var number = Math.floor(Number(value));
  if (isNaN(number) || !isFinite(number)) return fallback;
  return Math.min(Math.max(number, min), max);
}

/**
 * Снять кавычки вокруг имени листа: `'График 2026'!A1` → `График 2026`.
 * Внутри кавычек удвоенная одинарная кавычка означает одну.
 */
function unquoteSheetName(name) {
  var value = String(name === undefined || name === null ? '' : name).trim();
  if (value.length >= 2 && value.charAt(0) === "'" && value.charAt(value.length - 1) === "'") {
    value = value.substring(1, value.length - 1).replace(/''/g, "'");
  }
  return value;
}

/**
 * Диапазон A1 → Range с понятной русской ошибкой.
 *
 * Основной путь — `Spreadsheet.getRange(a1)`. Второй путь нужен, потому что эта
 * перегрузка ведёт себя по-разному в разных исполнениях: разбираем имя листа
 * сами (с кавычками и кириллицей) и берём `Sheet.getRange`. Оба падения
 * превращаем в BAD_REQUEST, а не в стектрейс.
 */
function sheetRange(ss, a1) {
  var notation = String(a1 === undefined || a1 === null ? '' : a1).trim();
  if (!notation) fail('BAD_REQUEST', 'range обязателен');
  try {
    return ss.getRange(notation);
  } catch (err) {
    var bang = notation.lastIndexOf('!');
    var sheetName = bang >= 0 ? unquoteSheetName(notation.substring(0, bang)) : null;
    var rest = bang >= 0 ? notation.substring(bang + 1) : notation;
    var sheet = sheetName === null ? ss.getSheets()[0] : ss.getSheetByName(sheetName);
    if (!sheet) fail('NOT_FOUND', 'лист не найден: ' + sheetName);
    try {
      return sheet.getRange(rest);
    } catch (err2) {
      fail('BAD_REQUEST', 'некорректный диапазон: ' + notation);
    }
  }
}

/** Лист по имени или по «Имя!A1:B2»; кавычки вокруг имени снимаются. */
function resolveSheet(ss, nameOrRange) {
  if (!nameOrRange) return ss.getSheets()[0];
  var raw = String(nameOrRange);
  var name = unquoteSheetName(raw.indexOf('!') >= 0 ? raw.split('!')[0] : raw);
  var sheet = ss.getSheetByName(name);
  if (!sheet) fail('NOT_FOUND', 'лист не найден: ' + name);
  return sheet;
}

/** Прямоугольная матрица: короткие строки дополняются пустыми строками. */
function normalizeMatrix(values) {
  if (!Array.isArray(values) || values.length === 0) fail('BAD_REQUEST', 'values обязателен (непустой массив строк)');
  var matrix = values.map(function (row) {
    var list = Array.isArray(row) ? row : [row];
    return list.map(function (cell) {
      if (cell === null || cell === undefined) return '';
      return cell;
    });
  });
  var width = matrix.reduce(function (max, row) {
    return Math.max(max, row.length);
  }, 0);
  if (!width) fail('BAD_REQUEST', 'values не может быть пустым');
  return matrix.map(function (row) {
    var copy = row.slice();
    while (copy.length < width) copy.push('');
    return copy;
  });
}

/** Ограничение матрицы по строкам/столбцам с флагом truncated. */
function capMatrix(values, maxRows, maxColumns) {
  var rowLimit = intParam(maxRows, 200, 1, 5000);
  var columnLimit = intParam(maxColumns, 30, 1, 100);
  var rows = values.slice(0, rowLimit).map(function (row) {
    return row.slice(0, columnLimit);
  });
  return {
    values: rows,
    truncated: values.length > rowLimit || (values.length > 0 && values[0].length > columnLimit),
  };
}
