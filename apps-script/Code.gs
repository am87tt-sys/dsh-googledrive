/**
 * ============================================================================
 *  DSH Google Drive connector — серверная половина (Google Apps Script)
 *  Версия 2.0.0. Контракт: ../PROTOCOL.md (v2). Это ЕДИНСТВЕННЫЙ файл,
 *  который нужно вставить в редактор script.google.com.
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
 * ============================================================================
 */

// ── Константы ───────────────────────────────────────────────────────────────
// Токен должен совпадать с настройками плагина. Сгенерировать: README.md.
const TOKEN = 'CHANGE_ME_GENERATE_A_RANDOM_32_HEX';
const SCRIPT_VERSION = '2.0.0';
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
 * Полный набор действий PROTOCOL.md v2.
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
    capabilities: { drive: true, sheets: true, docs: true },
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
