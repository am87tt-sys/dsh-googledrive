/**
 * Model-facing tools.
 *
 * Every tool is a thin, explicit mapping from model arguments to one bridge
 * action (PROTOCOL.md), plus local work where it belongs: writing a downloaded
 * file to disk, reading an upload from disk, and the setup handshake.
 *
 * Definitions use the plain-JSON-Schema shape the harness also uses for MCP
 * tools (`parameters` + `output` + `execute`), so no schema library is needed
 * and the plugin declares zero runtime dependencies.
 */
import { promises as fsp } from 'node:fs'
import path from 'node:path'

import { callBridge, normaliseBridgeUrl } from './bridge.js'
import { fileNameFor, mimeForFile, resolveDownloadTarget, safeFileName } from './paths.js'

/** Largest local file the upload path will read into memory (Apps Script payload cap). */
const MAX_UPLOAD_BYTES = 25 * 1024 * 1024

/** Canonical tool result: one text block of pretty JSON, or raw text. */
function result(value) {
  const text = typeof value === 'string' ? value : JSON.stringify(value, null, 2)
  return { content: [{ type: 'text', text }] }
}

/** Declared output every tool shares; the harness renders the text blocks. */
const OUTPUT = {
  schema: {
    type: 'object',
    properties: { content: { type: 'array', items: {} } },
    required: ['content'],
    additionalProperties: false,
  },
  render: (_args, value) => [
    {
      type: 'text',
      text: Array.isArray(value?.content)
        ? value.content
            .filter((block) => block !== null && typeof block === 'object' && block.type === 'text')
            .map((block) => block.text)
            .join('\n')
        : '',
    },
  ],
}

/** Build a JSON Schema object node, omitting an empty `required`. */
function objectSchema(properties, required = []) {
  const schema = { type: 'object', properties, additionalProperties: false }
  if (required.length > 0) schema.required = required
  return schema
}

const str = (description) => ({ type: 'string', description })
const bool = (description) => ({ type: 'boolean', description })
const int = (description, minimum, maximum) => {
  const node = { type: 'integer', description }
  if (minimum !== undefined) node.minimum = minimum
  if (maximum !== undefined) node.maximum = maximum
  return node
}

const fileIdParam = str('Drive file id. Take it from a drive.google.com link (…/d/<ID>/view) or from gdrive_ls / gdrive_find.')
const folderIdParam = str('Drive folder id from …/folders/<ID>. Omit for the root of My Drive.')
const spreadsheetIdParam = str('Spreadsheet id from docs.google.com/spreadsheets/d/<ID>/edit.')
const documentIdParam = str('Google Doc id from docs.google.com/document/d/<ID>/edit.')
const rangeParam = str('A1 range such as "Sheet1!A1:D20". Without a sheet name the first sheet is used.')
const matrixParam = {
  type: 'array',
  items: { type: 'array', items: {} },
  description: 'Two-dimensional array of rows. Cell strings starting with "=" become formulas.',
}

/**
 * Turn the deployed script's capability flags into one actionable sentence.
 *
 * Kept next to the tools because a user who just ran `gdrive_setup` needs to
 * know what this deployment can do — «docs» and «format» appear only after the
 * matching script version is deployed.
 */
function describeCapabilities(capabilities) {
  const known = ['drive', 'sheets', 'docs', 'format', 'manage']
  const present = known.filter((name) => capabilities[name] === true)
  const missing = known.filter((name) => capabilities[name] !== true)
  const label = {
    drive: 'Диск',
    sheets: 'Таблицы',
    docs: 'Документы',
    format: 'оформление Таблиц',
    manage: 'переименование и удаление листов',
  }
  if (missing.length === 0) return 'Поддерживается всё: Диск, Таблицы, Документы, оформление и управление листами. Начните с gdrive_ls.'
  return (
    `Поддерживается: ${present.map((name) => label[name]).join(', ') || 'ничего'}. ` +
    `Не поддерживается: ${missing.map((name) => label[name]).join(', ')} — ` +
    'переразверните apps-script/Code.gs (Deploy → Manage deployments → ✏️ → New version) и запустите gdrive_setup снова; URL и токен менять не нужно.'
  )
}

/** Block list shared by gdrive_doc_append and gdrive_doc_create. */
const blocksParam = {
  type: 'array',
  description:
    'Elements appended in order. paragraph/heading use `text` (heading also `level` 1-6); bullet/numbered use `items`; table uses `rows`; pageBreak takes nothing.',
  items: {
    type: 'object',
    properties: {
      type: { type: 'string', enum: ['paragraph', 'heading', 'bullet', 'numbered', 'table', 'pageBreak'] },
      text: { type: 'string' },
      level: { type: 'integer', minimum: 1, maximum: 6 },
      items: { type: 'array', items: { type: 'string' } },
      rows: { type: 'array', items: { type: 'array', items: { type: 'string' } } },
    },
    required: ['type'],
  },
}

/**
 * Build every tool definition.
 *
 * @param {object} runtime - settings and persistence supplied by index.js.
 * @param {() => Promise<{url: string, token: string, timeoutMs: number, downloadDir: string}>} runtime.settings
 * @param {(value: {url: string, token: string}) => Promise<{persisted: boolean, reason?: string}>} runtime.store
 * @param {() => Promise<object>} runtime.status
 * @param {(message: string) => void} [runtime.log]
 * @returns {Array<object>} tool definitions ready for `ctx.tools.register`.
 */
export function createToolDefinitions(runtime) {
  /** Call the bridge with the current settings. */
  const call = async (action, params, signal) => {
    const settings = await runtime.settings()
    return callBridge(settings, action, params, { signal })
  }

  const definitions = []

  // ── Setup and health ──────────────────────────────────────────────────────

  definitions.push({
    name: 'gdrive_setup',
    description:
      'Connect the connector to a deployed Google Apps Script web app. Verifies the URL and token with a live ping, then stores them as a credential record so no file or config needs editing. Run this once, or again to rotate the token.',
    parameters: objectSchema(
      {
        url: str('Deployment URL from Deploy → Manage deployments. It must end with /exec.'),
        token: str('The TOKEN constant copied from the Apps Script source, character for character.'),
      },
      ['url', 'token'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      const url = normaliseBridgeUrl(args.url)
      const token = String(args.token ?? '').trim()
      if (token.length === 0) throw new Error('Токен пустой: скопируйте значение константы TOKEN из скрипта целиком.')
      const candidate = { url, token, timeoutMs: 120_000 }
      const ping = await callBridge(candidate, 'ping', {}, { signal: exec.signal })
      const stored = await runtime.store({ url, token })
      runtime.log?.(`connected to ${ping?.account ?? 'unknown account'} (script v${ping?.version ?? '?'})`)
      return result({
        connected: true,
        account: ping?.account ?? null,
        timezone: ping?.timezone ?? null,
        scriptVersion: ping?.version ?? null,
        capabilities: ping?.capabilities ?? null,
        downloadDir: await runtime.downloadRoot(exec),
        storage: stored.persisted
          ? 'saved as a credential record; it survives restarts and is not written to any config file'
          : `not persisted (${stored.reason ?? 'credential store unavailable'}); this session works, but re-run gdrive_setup after a restart`,
        nextStep: describeCapabilities(ping?.capabilities ?? {}),
      })
    },
  })

  definitions.push({
    name: 'gdrive_status',
    description:
      'Report how the connector is configured: whether a URL and token are present, which deployment host is used (token masked), where downloads land, and whether the credential record is persistent. Never prints the token.',
    parameters: objectSchema({}),
    output: OUTPUT,
    async execute(_args, exec) {
      return result(await runtime.status(exec))
    },
  })

  definitions.push({
    name: 'gdrive_ping',
    description:
      'Check that the bridge is reachable and report the Google account, script time zone and version, plus which capability groups (drive, sheets, docs) the deployed script supports. Use it first when a call fails for an unclear reason.',
    parameters: objectSchema({}),
    output: OUTPUT,
    async execute(_args, exec) {
      return result(await call('ping', {}, exec.signal))
    },
  })

  // ── Drive ─────────────────────────────────────────────────────────────────

  definitions.push({
    name: 'gdrive_ls',
    description:
      'List files and folders of Google Drive, any format (docs, sheets, pdf, docx, images…), breadth first. Use it to discover ids before reading or downloading.',
    parameters: objectSchema({
      folderId: folderIdParam,
      depth: int('How many folder levels to descend, 1-5. Default 2.', 1, 5),
      limit: int('Maximum items to return, 1-1000. Default 300.', 1, 1000),
    }),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('tree', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_find',
    description:
      'Search Drive by a case-insensitive substring of the file name. Optionally restrict to one exact MIME type, for example application/vnd.google-apps.document for Google Docs.',
    parameters: objectSchema(
      {
        query: str('Part of the file name, e.g. "договор" or "2026 budget".'),
        limit: int('Maximum results, 1-100. Default 30.', 1, 100),
        mimeType: str('Optional exact MIME type filter, e.g. application/vnd.google-apps.spreadsheet.'),
      },
      ['query'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('find', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_download',
    description:
      'Download a Drive file into the local download directory and return its absolute path, so other file tools can open it. Google-native files are exported automatically (Docs → .docx, Sheets → .xlsx, Slides → .pptx) unless `format` asks for something else.',
    parameters: objectSchema(
      {
        fileId: fileIdParam,
        format: str(
          'Force an export format. Which formats a file supports depends on its type: Docs → pdf/docx/txt/md/html, Sheets → pdf/xlsx/csv, Slides → pdf/pptx/txt, Drawings → pdf.',
        ),
        subdir: str('Subdirectory inside the download root, e.g. "contracts/2026".'),
        fileName: str('Local file name. Defaults to the Drive name; the extension is inferred.'),
      },
      ['fileId'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      const settings = await runtime.settings()
      const action = args.format === undefined ? 'download' : 'exportFile'
      const params = args.format === undefined ? { fileId: args.fileId } : { fileId: args.fileId, format: args.format }
      const data = await callBridge(settings, action, params, { signal: exec.signal })

      // A folder id reaches here as a file object with the folder MIME; say so
      // instead of writing a zero-byte file.
      if (data?.mimeType === 'application/vnd.google-apps.folder') {
        throw new Error(
          `это папка, а не файл: ${args.fileId}. Содержимое папки смотрите через gdrive_ls с параметром folderId.`,
        )
      }
      if (typeof data?.base64 !== 'string' || data.base64.length === 0) {
        throw new Error(
          `мост вернул пустое содержимое для ${args.fileId}. Возможные причины: это папка, файл нулевого размера или Google не смог его выгрузить.`,
        )
      }

      const root = await runtime.downloadRoot(exec)
      const dir = resolveDownloadTarget(root, args.subdir)
      await fsp.mkdir(dir, { recursive: true })
      const name = fileNameFor(args.fileName ?? data?.name, data ?? {})
      const target = path.join(dir, name)
      if (!target.startsWith(dir + path.sep)) throw new Error(`недопустимое имя файла: ${name}`)

      const buffer = Buffer.from(String(data?.base64 ?? ''), 'base64')
      if (buffer.length === 0) throw new Error('мост вернул пустой файл')
      await fsp.writeFile(target, buffer)
      return result({
        path: target,
        name,
        bytes: buffer.length,
        mimeType: data?.mimeType ?? null,
        exportedAs: data?.exportedAs ?? null,
        sourceId: data?.id ?? args.fileId,
      })
    },
  })

  definitions.push({
    name: 'gdrive_upload',
    description:
      'Upload a local file to Drive. Use it to close the round trip after editing a downloaded .docx/.xlsx: download, edit locally, upload back. With overwrite=true a same-named file in the folder is replaced, but the replacement is a new Drive id.',
    parameters: objectSchema(
      {
        path: str('Absolute local path of the file to upload.'),
        name: str('Name on Drive. Defaults to the local file name.'),
        parentId: folderIdParam,
        overwrite: bool('Replace a same-named file in the folder instead of creating a duplicate. Default false.'),
        mimeType: str('Explicit MIME type; by default it is inferred from the extension.'),
      },
      ['path'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      const absolute = path.resolve(String(args.path ?? ''))
      const stat = await fsp.stat(absolute)
      if (!stat.isFile()) throw new Error(`это не файл: ${absolute}`)
      if (stat.size > MAX_UPLOAD_BYTES) {
        throw new Error(
          `файл ${stat.size} байт превышает лимит загрузки ${MAX_UPLOAD_BYTES} байт — разбейте его или загрузите вручную.`,
        )
      }
      const buffer = await fsp.readFile(absolute)
      const driveName = safeFileName(args.name ?? path.basename(absolute))
      const data = await callBridge(
        await runtime.settings(),
        'upload',
        {
          name: driveName,
          parentId: args.parentId,
          mimeType: args.mimeType ?? mimeForFile(driveName),
          base64: buffer.toString('base64'),
          overwrite: args.overwrite === true,
        },
        { signal: exec.signal },
      )
      return result({ ...data, localPath: absolute, bytes: buffer.length })
    },
  })

  definitions.push({
    name: 'gdrive_mkdir',
    description: 'Create a Drive folder, or return the existing one with the same name in the same parent. Idempotent.',
    parameters: objectSchema({ name: str('Folder name.'), parentId: folderIdParam }, ['name']),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('mkdir', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_move',
    description: 'Move a file into another Drive folder. Use gdrive_mkdir first when the destination does not exist yet.',
    parameters: objectSchema({ fileId: fileIdParam, folderId: folderIdParam }, ['fileId', 'folderId']),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('move', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_trash',
    description: 'Move a file or folder to the Drive trash. Recoverable for 30 days by the account owner.',
    parameters: objectSchema({ fileId: fileIdParam }, ['fileId']),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('trash', args, exec.signal))
    },
  })

  // ── Sheets ────────────────────────────────────────────────────────────────

  definitions.push({
    name: 'gdrive_sheet_list',
    description: 'List Google Sheets visible to the account, optionally restricted to one folder.',
    parameters: objectSchema({
      folderId: folderIdParam,
      limit: int('Maximum spreadsheets to return, 1-200. Default 50.', 1, 200),
    }),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('list', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_meta',
    description: 'Title, URL and sheet tabs of a spreadsheet, with each tab\'s grid size. Read it before addressing a tab by name.',
    parameters: objectSchema({ spreadsheetId: spreadsheetIdParam }, ['spreadsheetId']),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('metadata', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_read',
    description:
      'Read an A1 range as a two-dimensional array. Formulas come back as computed values, dates as ISO strings. Defaults to at most 200 rows by 30 columns.',
    parameters: objectSchema(
      {
        spreadsheetId: spreadsheetIdParam,
        range: rangeParam,
        maxRows: int('Row cap, 1-5000. Default 200.', 1, 5000),
        maxColumns: int('Column cap, 1-100. Default 30.', 1, 100),
      },
      ['spreadsheetId', 'range'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('get', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_batch_read',
    description: 'Read up to 20 A1 ranges of one spreadsheet in a single call — cheaper than repeating gdrive_sheet_read.',
    parameters: objectSchema(
      {
        spreadsheetId: spreadsheetIdParam,
        ranges: { type: 'array', items: { type: 'string' }, description: 'A1 ranges, 1-20 entries.' },
        maxRows: int('Row cap per range, 1-5000. Default 200.', 1, 5000),
        maxColumns: int('Column cap per range, 1-100. Default 30.', 1, 100),
      },
      ['spreadsheetId', 'ranges'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('batchGet', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_write',
    description:
      'Write a matrix of rows starting at the anchor cell of `range`; the block grows to the data size. Strings beginning with "=" become formulas.',
    parameters: objectSchema(
      { spreadsheetId: spreadsheetIdParam, range: rangeParam, values: matrixParam },
      ['spreadsheetId', 'range', 'values'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('update', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_append',
    description: 'Append rows after the last non-empty row of a sheet, growing the grid when needed. The safe way to add records.',
    parameters: objectSchema(
      {
        spreadsheetId: spreadsheetIdParam,
        sheetName: str('Tab name. Defaults to the first tab.'),
        values: matrixParam,
      },
      ['spreadsheetId', 'values'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('append', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_clear',
    description: 'Clear the contents of an A1 range while keeping all formatting.',
    parameters: objectSchema({ spreadsheetId: spreadsheetIdParam, range: rangeParam }, ['spreadsheetId', 'range']),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('clear', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_create',
    description: 'Create a spreadsheet, optionally inside a folder, and return its id, title and URL.',
    parameters: objectSchema({ name: str('Spreadsheet title.'), folderId: folderIdParam }, ['name']),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('create', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_add',
    description: 'Add a tab (sheet) to an existing spreadsheet. Tab names must be unique inside the file.',
    parameters: objectSchema({ spreadsheetId: spreadsheetIdParam, title: str('New tab name.') }, ['spreadsheetId', 'title']),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('addSheet', args, exec.signal))
    },
  })

  // ── Sheets: оформление (требует скрипт 3.0.0) ─────────────────────────────

  /** Style field that accepts a value or null; null clears it. */
  const nullableStr = (description) => ({ description })

  const styleProperties = {
    background: nullableStr('Заливка ячеек, "#rrggbb". null убирает заливку.'),
    fontColor: nullableStr('Цвет текста, "#rrggbb". null возвращает цвет по умолчанию.'),
    fontFamily: { type: 'string', description: 'Шрифт, например "Arial" или "Calibri".' },
    fontSize: { type: 'number', description: 'Размер шрифта в пунктах, например 11.' },
    bold: { type: 'boolean', description: 'Жирный.' },
    italic: { type: 'boolean', description: 'Курсив.' },
    underline: { type: 'boolean', description: 'Подчёркивание.' },
    strikethrough: { type: 'boolean', description: 'Зачёркивание.' },
    horizontalAlignment: { type: 'string', enum: ['left', 'center', 'right'], description: 'Выравнивание по горизонтали.' },
    verticalAlignment: { type: 'string', enum: ['top', 'middle', 'bottom'], description: 'Выравнивание по вертикали.' },
    wrap: {
      type: 'string',
      enum: ['wrap', 'clip', 'overflow'],
      description: 'Перенос текста: wrap — переносить, clip — обрезать, overflow — выходить за границу.',
    },
    numberFormat: {
      type: 'string',
      description:
        'Формат числа ("#,##0.00", "dd.mm.yyyy", "0.0%") или псевдоним: number, integer, currency, percent, date, datetime, time, text.',
    },
    note: nullableStr('Заметка к ячейке. null удаляет заметку.'),
  }

  definitions.push({
    name: 'gdrive_sheet_style_read',
    description:
      'Read how a range currently looks: fills, font colours and sizes, bold/italic, alignment, wrap, number formats, merges and sheet-level freeze/tab colour. Use it before replicating an existing layout, and before formatting a range whose current look must be preserved.',
    parameters: objectSchema(
      {
        spreadsheetId: spreadsheetIdParam,
        range: rangeParam,
        maxRows: int('Row cap, 1-1000. Default 100.', 1, 1000),
        maxColumns: int('Column cap, 1-50. Default 20.', 1, 50),
      },
      ['spreadsheetId', 'range'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'format')
      return result(await call('styleRead', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_style_apply',
    description:
      'Apply formatting to a whole range: fill, font colour/family/size, bold, italic, underline, strikethrough, alignment, wrap, number format and cell note. Values and formulas are untouched. Pass null to clear a colour or a note.',
    parameters: objectSchema(
      {
        spreadsheetId: spreadsheetIdParam,
        range: rangeParam,
        style: {
          type: 'object',
          additionalProperties: false,
          properties: styleProperties,
          description: 'Поля оформления; все необязательные.',
        },
      },
      ['spreadsheetId', 'range', 'style'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'format')
      return result(await call('styleApply', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_merge',
    description:
      'Merge or unmerge cells in a range. mode "all" merges the block, "across" merges each row, "vertically" each column, "none" splits them apart. Merging keeps the top-left value, as Google does.',
    parameters: objectSchema(
      {
        spreadsheetId: spreadsheetIdParam,
        range: rangeParam,
        mode: { type: 'string', enum: ['all', 'across', 'vertically', 'none'], description: 'Как объединять; none — разъединить.' },
      },
      ['spreadsheetId', 'range', 'mode'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'format')
      return result(await call('merge', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_dimensions',
    description:
      'Set column widths and row heights in pixels, or let them fit their contents. Indices are 1-based; nothing else on the sheet changes.',
    parameters: objectSchema({
      spreadsheetId: spreadsheetIdParam,
      sheetName: str('Tab name. Defaults to the first tab.'),
      columns: {
        type: 'array',
        description: 'Столбцы: до 200 записей.',
        items: {
          type: 'object',
          additionalProperties: false,
          properties: {
            index: { type: 'integer', minimum: 1, description: 'Номер столбца, с 1.' },
            width: { type: 'number', minimum: 1, description: 'Ширина в пикселях.' },
            fit: { type: 'boolean', description: 'Подогнать под содержимое.' },
          },
          required: ['index'],
        },
      },
      rows: {
        type: 'array',
        description: 'Строки: до 200 записей.',
        items: {
          type: 'object',
          additionalProperties: false,
          properties: {
            index: { type: 'integer', minimum: 1, description: 'Номер строки, с 1.' },
            height: { type: 'number', minimum: 1, description: 'Высота в пикселях.' },
            fit: { type: 'boolean', description: 'Подогнать под содержимое.' },
          },
          required: ['index'],
        },
      },
    }, ['spreadsheetId']),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'format')
      return result(await call('dimensions', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_copy_style',
    description:
      'Copy formatting from one range to another — "сделай как в прошлом месяце". Within one spreadsheet it uses Google\'s own format paste, so borders, merges, number formats and conditional formatting arrive exactly. From another spreadsheet it reads the style and re-applies it (colours, fonts, alignment, number formats, merges, column widths; notes and conditional formatting are not carried).',
    parameters: objectSchema(
      {
        spreadsheetId: spreadsheetIdParam,
        sourceRange: str('Образец: диапазон с нужным оформлением, например "Sheet1!B2:F40".'),
        targetRange: str('Куда применить оформление, например "Sheet1!B42:F80".'),
        sourceSpreadsheetId: str('ID таблицы-образца, если она другая. По умолчанию — та же таблица.'),
      },
      ['spreadsheetId', 'sourceRange', 'targetRange'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'format')
      return result(await call('copyStyle', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_format',
    description:
      'Sheet-level formatting: tab colour, frozen rows and columns, gridlines visibility. Omitted fields are left unchanged and echoed back.',
    parameters: objectSchema({
      spreadsheetId: spreadsheetIdParam,
      sheetName: str('Tab name. Defaults to the first tab.'),
      tabColor: nullableStr('Цвет вкладки "#rrggbb"; null убирает цвет.'),
      freezeRows: int('Закрепить N верхних строк; 0 снимает закрепление.', 0, 1000),
      freezeColumns: int('Закрепить N левых столбцов; 0 снимает закрепление.', 0, 100),
      gridlinesHidden: { type: 'boolean', description: 'Скрыть сетку листа.' },
    }, ['spreadsheetId']),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'format')
      return result(await call('sheetFormat', args, exec.signal))
    },
  })

  // ── Таблицы: управление листами и переименование файлов (требует скрипт 3.0.0) ──

  const sheetRefParams = {
    sheetName: str('Имя листа. Можно вместо sheetId.'),
    sheetId: { type: 'integer', description: 'ID листа (из gdrive_sheet_meta). Выигрывает, если переданы оба.' },
  }

  definitions.push({
    name: 'gdrive_sheet_rename',
    description:
      'Rename a sheet tab. A name already used by another tab is refused with an explicit error instead of creating a duplicate.',
    parameters: objectSchema({ spreadsheetId: spreadsheetIdParam, ...sheetRefParams, newName: str('Новое имя листа.') }, [
      'spreadsheetId',
      'newName',
    ]),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'manage')
      return result(await call('renameSheet', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_delete',
    description:
      'Delete a sheet tab. Irreversible from the bridge, so it requires confirm: true — ask the user before setting it. Deleting the only remaining tab is refused.',
    parameters: objectSchema(
      {
        spreadsheetId: spreadsheetIdParam,
        ...sheetRefParams,
        confirm: { type: 'boolean', description: 'Обязательное подтверждение: true удаляет лист.' },
      },
      ['spreadsheetId'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'manage')
      return result(await call('deleteSheet', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_sheet_duplicate',
    description:
      'Copy a whole sheet tab — values, formulas, formatting, column widths, merges and conditional formatting. The natural way to start a new month from the previous one.',
    parameters: objectSchema(
      {
        spreadsheetId: spreadsheetIdParam,
        ...sheetRefParams,
        newName: str('Имя копии. По умолчанию «Копия <имя>».'),
        insertIndex: int('Позиция копии в списке листов, с 1. По умолчанию — в конец.', 1, 200),
      },
      ['spreadsheetId'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'manage')
      return result(await call('duplicateSheet', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_rename',
    description:
      'Rename a Drive file or folder. The id, sharing, location and version history stay untouched, which makes this safer than re-uploading a file under a new name.',
    parameters: objectSchema({ fileId: fileIdParam, name: str('Новое имя файла или папки.') }, ['fileId', 'name']),
    output: OUTPUT,
    async execute(args, exec) {
      await runtime.requireCapability(exec, 'manage')
      return result(await call('rename', args, exec.signal))
    },
  })

  // ── Docs ──────────────────────────────────────────────────────────────────

  definitions.push({
    name: 'gdrive_doc_info',
    description: 'Structure summary of a Google Doc: title, URL, paragraph, table, list and word counts. Cheaper than reading the text when only the shape matters.',
    parameters: objectSchema({ documentId: documentIdParam }, ['documentId']),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('docInfo', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_doc_read',
    description:
      'Read a Google Doc as plain text. Paragraphs are separated by newlines and tables become tab-separated rows, so the result stays usable for analysis and rewriting.',
    parameters: objectSchema(
      {
        documentId: documentIdParam,
        maxChars: int('Character cap, 1-200000. Default 20000.', 1, 200000),
      },
      ['documentId'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('docRead', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_doc_edit',
    description:
      'Find and replace literal text across a Google Doc body, headers and footers, reporting how many occurrences each pattern replaced. No regular expressions. This is the way to update placeholders without rewriting the whole document.',
    parameters: objectSchema(
      {
        documentId: documentIdParam,
        replacements: {
          type: 'array',
          description: 'Replacements applied in order.',
          items: {
            type: 'object',
            properties: {
              find: { type: 'string', description: 'Literal text to find. Must not be empty.' },
              replace: { type: 'string', description: 'Replacement text; empty deletes the match.' },
              matchCase: { type: 'boolean', description: 'Default true.' },
            },
            required: ['find', 'replace'],
          },
        },
      },
      ['documentId', 'replacements'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('docEdit', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_doc_append',
    description:
      'Append blocks to the end of a Google Doc: paragraphs, headings, bullet or numbered lists, tables and page breaks. Appending never disturbs existing content.',
    parameters: objectSchema({ documentId: documentIdParam, blocks: blocksParam }, ['documentId', 'blocks']),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('docAppend', args, exec.signal))
    },
  })

  definitions.push({
    name: 'gdrive_doc_create',
    description: 'Create a Google Doc, optionally inside a folder and pre-filled with blocks, and return its id and URL.',
    parameters: objectSchema(
      {
        name: str('Document title.'),
        folderId: folderIdParam,
        blocks: blocksParam,
      },
      ['name'],
    ),
    output: OUTPUT,
    async execute(args, exec) {
      return result(await call('docCreate', args, exec.signal))
    },
  })

  return definitions
}
