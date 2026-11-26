/**
 * A local stand-in for the Apps Script web app, implementing the PROTOCOL.md
 * envelope over HTTP so the client half can be tested without Google.
 *
 * It records every request so tests can assert what the plugin actually sent.
 */
import { createServer } from 'node:http'

const PNG_1X1 = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg==',
  'base64',
)

/** Handler table: action → (params) => data. Throwing yields `{ok:false}`. */
function actions(state, options) {
  const fail = (code, message) => {
    const error = new Error(message)
    error.code = code
    throw error
  }

  /** Rows and columns an A1 range covers, e.g. "Sheet1!A1:D4". */
  function rangeSize(a1) {
    const body = String(a1).includes('!') ? String(a1).split('!').pop() : String(a1)
    const [start, end] = body.split(':')
    if (end === undefined) return { rows: 1, columns: 1 }
    const parse = (cell) => {
      const match = /^([A-Z]+)(\d+)$/i.exec(cell.trim())
      if (match === null) return { column: 1, row: 1 }
      let column = 0
      for (const letter of match[1].toUpperCase()) column = column * 26 + (letter.charCodeAt(0) - 64)
      return { column, row: Number(match[2]) }
    }
    const from = parse(start)
    const to = parse(end)
    return { rows: to.row - from.row + 1, columns: to.column - from.column + 1 }
  }

  return {
    ping: () => ({
      // An older script omits the formatting capability and reports its own version.
      version: options.formatCapability === true ? '3.0.0' : '2.0.0',
      account: 'tester@example.com',
      timezone: 'Europe/Minsk',
      time: new Date(0).toISOString(),
      capabilities: {
        drive: true,
        sheets: true,
        docs: true,
        format: options.formatCapability === true,
        manage: options.formatCapability === true,
      },
    }),

    tree: (p) => ({
      root: { id: p.folderId ?? 'root-id', name: p.folderId === undefined ? 'My Drive' : 'Folder' },
      depth: p.depth ?? 2,
      truncated: false,
      items: [
        { kind: 'folder', id: 'folder-1', name: 'Contracts', path: '/My Drive/Contracts', mimeType: 'folder', size: 0, updated: '2026-01-01T00:00:00.000Z', exportedAs: null, url: 'https://drive.google.com/drive/folders/folder-1' },
        { kind: 'file', id: 'doc-1', name: 'Договор', path: '/My Drive/Договор', mimeType: 'application/vnd.google-apps.document', size: 0, updated: '2026-01-02T00:00:00.000Z', exportedAs: 'docx', url: 'https://docs.google.com/document/d/doc-1/edit' },
      ],
    }),

    find: (p) => ({ query: p.query, files: [{ kind: 'file', id: 'doc-1', name: 'Договор', path: '/Договор', mimeType: 'application/vnd.google-apps.document', size: 0, updated: '2026-01-02T00:00:00.000Z', exportedAs: 'docx', url: 'https://docs.google.com/document/d/doc-1/edit' }] }),

    download: (p) => {
      if (p.fileId === 'missing') throw Object.assign(new Error('файл не найден: missing'), { code: 'NOT_FOUND' })
      return { id: p.fileId, name: 'picture', mimeType: 'image/png', exportedAs: null, size: PNG_1X1.length, updated: '2026-01-01T00:00:00.000Z', base64: PNG_1X1.toString('base64') }
    },

    exportFile: (p) => ({
      id: p.fileId,
      name: 'Договор',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      exportedAs: p.format,
      size: 11,
      updated: '2026-01-01T00:00:00.000Z',
      base64: Buffer.from('fake-docx!!').toString('base64'),
    }),

    upload: (p) => {
      const bytes = Buffer.from(p.base64, 'base64')
      state.uploads.push({ name: p.name, parentId: p.parentId, mimeType: p.mimeType, overwrite: p.overwrite, size: bytes.length })
      return { id: 'uploaded-1', name: p.name, url: 'https://drive.google.com/file/d/uploaded-1/view', size: bytes.length, created: p.overwrite !== true, replaced: p.overwrite === true }
    },

    mkdir: (p) => ({ id: 'new-folder', name: p.name, parentId: p.parentId ?? 'root-id', created: true, url: 'https://drive.google.com/drive/folders/new-folder' }),
    move: (p) => ({ id: p.fileId, name: 'Договор', folderId: p.folderId, folderName: 'Archive' }),
    trash: (p) => ({ id: p.fileId, trashed: true }),

    list: () => ({ files: [{ id: 'sheet-1', name: 'Бюджет', url: 'https://docs.google.com/spreadsheets/d/sheet-1/edit', updated: '2026-01-01T00:00:00.000Z' }] }),
    metadata: (p) => ({ spreadsheetId: p.spreadsheetId, title: 'Бюджет', url: 'https://docs.google.com/spreadsheets/d/sheet-1/edit', sheets: [{ sheetId: 0, title: 'Sheet1', index: 0, rows: 1000, columns: 26 }] }),
    get: (p) => ({ range: p.range, rows: 2, columns: 2, truncated: false, values: [['a', 'b'], [1, 2]] }),
    batchGet: (p) => p.ranges.map((range) => ({ range, rows: 1, columns: 1, truncated: false, values: [['x']] })),
    update: (p) => {
      state.writes.push({ range: p.range, values: p.values })
      return { updatedRange: p.range, rows: p.values.length, columns: p.values[0].length }
    },
    append: (p) => {
      state.appends.push({ sheetName: p.sheetName, values: p.values })
      return { sheet: p.sheetName ?? 'Sheet1', appendedRows: p.values.length, startRow: 43 }
    },
    clear: (p) => ({ cleared: p.range }),
    create: (p) => ({ spreadsheetId: 'new-sheet', title: p.name, url: 'https://docs.google.com/spreadsheets/d/new-sheet/edit' }),
    addSheet: (p) => ({ sheetId: 7, title: p.title }),

    docInfo: (p) => ({ id: p.documentId, title: 'Договор', url: `https://docs.google.com/document/d/${p.documentId}/edit`, paragraphs: 12, tables: 1, lists: 0, words: 340 }),
    docRead: (p) => {
      const text = 'Первый абзац.\nВторой абзац.\nЯчейка1\tЯчейка2'
      const max = Number(p.maxChars) > 0 ? Number(p.maxChars) : 20000
      const sliced = text.slice(0, max)
      return { id: p.documentId, title: 'Договор', text: sliced, chars: sliced.length, truncated: sliced.length < text.length }
    },
    docEdit: (p) => ({ id: p.documentId, title: 'Договор', results: p.replacements.map((r) => ({ find: r.find, replaced: 2 })), total: 2 * p.replacements.length }),
    docAppend: (p) => ({ id: p.documentId, appended: p.blocks.length }),
    docCreate: (p) => ({ id: 'new-doc', title: p.name, url: 'https://docs.google.com/document/d/new-doc/edit', appended: Array.isArray(p.blocks) ? p.blocks.length : 0 }),

    // ── Оформление (v3) ──
    styleRead: (p) => {
      if (options.formatCapability !== true) fail('BAD_REQUEST', 'неизвестное действие: styleRead')
      const size = rangeSize(p.range)
      const rows = Math.min(size.rows, Number(p.maxRows) || 100)
      const columns = Math.min(size.columns, Number(p.maxColumns) || 20)
      const matrix = (fill) => Array.from({ length: rows }, () => Array.from({ length: columns }, () => fill))
      const firstRow = (value, rest) => matrix(rest).map((row, index) => row.map(() => (index === 0 ? value : rest)))
      return {
        range: String(p.range).includes('!') ? String(p.range).split('!')[1] : String(p.range),
        truncated: size.rows > rows || size.columns > columns,
        sheet: { title: 'Sheet1', tabColor: '#1f4e78', freezeRows: 1, freezeColumns: 0, gridlinesHidden: false },
        merges: [{ row: 1, column: 1, numRows: 1, numColumns: 3 }],
        style: {
          backgrounds: firstRow('#eeeeee', null),
          fontColors: firstRow('#000000', null),
          fontFamilies: matrix('Arial'),
          fontSizes: matrix(11),
          fontBolds: firstRow(true, false),
          fontItalics: matrix(false),
          fontUnderlines: matrix(false),
          fontStrikethroughs: matrix(false),
          horizontalAlignments: matrix('left'),
          verticalAlignments: matrix('middle'),
          wraps: matrix('overflow'),
          numberFormats: matrix('#,##0.00'),
        },
      }
    },

    styleApply: (p) => {
      if (options.formatCapability !== true) fail('BAD_REQUEST', 'неизвестное действие: styleApply')
      const known = [
        'background', 'fontColor', 'fontFamily', 'fontSize', 'bold', 'italic', 'underline',
        'strikethrough', 'horizontalAlignment', 'verticalAlignment', 'wrap', 'numberFormat', 'note',
      ]
      const style = p.style ?? {}
      for (const key of Object.keys(style)) {
        if (!known.includes(key)) fail('BAD_REQUEST', 'неизвестное поле оформления: ' + key)
      }
      state.styles.push({ range: p.range, style })
      return {
        updatedRange: String(p.range).includes('!') ? String(p.range).split('!')[1] : String(p.range),
        applied: known.filter((key) => key in style),
      }
    },

    merge: (p) => {
      if (!['all', 'across', 'vertically', 'none'].includes(p.mode)) fail('BAD_REQUEST', 'mode: all|across|vertically|none')
      state.merges.push({ range: p.range, mode: p.mode })
      return { range: p.range, mode: p.mode, changed: true }
    },

    dimensions: (p) => {
      state.dimensions.push({ sheetName: p.sheetName, columns: p.columns, rows: p.rows })
      return {
        sheet: p.sheetName ?? 'Sheet1',
        columns: (p.columns ?? []).map((entry) => ({ index: entry.index, width: entry.fit === true ? 96 : entry.width })),
        rows: (p.rows ?? []).map((entry) => ({ index: entry.index, height: entry.fit === true ? 21 : entry.height })),
      }
    },

    copyStyle: (p) => {
      const sameSheet = p.sourceSpreadsheetId === undefined || p.sourceSpreadsheetId === p.spreadsheetId
      const size = rangeSize(p.sourceRange)
      state.copies.push({ sourceRange: p.sourceRange, targetRange: p.targetRange, sameSheet })
      return {
        mode: sameSheet ? 'copyTo' : 'readAndApply',
        sourceRange: p.sourceRange,
        targetRange: p.targetRange,
        cells: size.rows * size.columns,
      }
    },

    sheetFormat: (p) => ({
      sheet: p.sheetName ?? 'Sheet1',
      tabColor: p.tabColor === undefined ? '#1f4e78' : p.tabColor,
      freezeRows: p.freezeRows === undefined ? 1 : p.freezeRows,
      freezeColumns: p.freezeColumns === undefined ? 0 : p.freezeColumns,
      gridlinesHidden: p.gridlinesHidden === undefined ? false : p.gridlinesHidden,
    }),

    // ── Управление листами (v3) ──
    renameSheet: (p) => {
      const tab = findTab(state, p)
      const wanted = String(p.newName ?? '').trim()
      if (wanted === '') fail('BAD_REQUEST', 'newName обязателен')
      if (state.tabs.some((entry) => entry.title === wanted && entry.id !== tab.id)) {
        fail('BAD_REQUEST', 'лист с именем «' + wanted + '» уже есть — выберите другое имя')
      }
      const previous = tab.title
      tab.title = wanted
      return { sheetId: tab.id, title: tab.title, renamedFrom: previous }
    },

    deleteSheet: (p) => {
      const tab = findTab(state, p)
      if (state.tabs.length <= 1) fail('BAD_REQUEST', 'нельзя удалить единственный лист таблицы')
      if (p.confirm !== true) {
        fail('BAD_REQUEST', 'удаление листа необратимо: подтвердите параметром confirm: true (лист «' + tab.title + '»)')
      }
      state.tabs = state.tabs.filter((entry) => entry.id !== tab.id)
      return { sheetId: tab.id, title: tab.title, deleted: true }
    },

    duplicateSheet: (p) => {
      const tab = findTab(state, p)
      const wanted = p.newName === undefined ? 'Копия ' + tab.title : String(p.newName).trim()
      if (state.tabs.some((entry) => entry.title === wanted)) {
        fail('BAD_REQUEST', 'лист с именем «' + wanted + '» уже есть — выберите другое имя')
      }
      const copy = { id: Math.max(...state.tabs.map((entry) => entry.id)) + 1, title: wanted }
      state.tabs.push(copy)
      return { sheetId: copy.id, title: copy.title, copiedFrom: tab.title }
    },

    rename: (p) => {
      const name = String(p.name ?? '').trim()
      if (name === '') fail('BAD_REQUEST', 'name обязателен')
      state.renames.push({ fileId: p.fileId, name })
      return { id: p.fileId, name, previousName: 'старое.docx', kind: 'file' }
    },
  }
}

/** Найти вкладку мока по sheetId или sheetName. */
function findTab(state, params) {
  if (params.sheetId !== undefined && params.sheetId !== null) {
    const tab = state.tabs.find((entry) => entry.id === Number(params.sheetId))
    if (tab === undefined) {
      const error = new Error('лист с sheetId ' + params.sheetId + ' не найден')
      error.code = 'NOT_FOUND'
      throw error
    }
    return tab
  }
  const name = params.sheetName
  if (name === undefined || name === null || String(name).trim() === '') {
    const error = new Error('нужен sheetName или sheetId')
    error.code = 'BAD_REQUEST'
    throw error
  }
  const tab = state.tabs.find((entry) => entry.title === String(name))
  if (tab === undefined) {
    const error = new Error('лист не найден: ' + name)
    error.code = 'NOT_FOUND'
    throw error
  }
  return tab
}

/**
 * Start the mock bridge.
 *
 * @param {{token?: string, port?: number, formatCapability?: boolean}} [options]
 *   `formatCapability` defaults to false so a test must opt in to the v3
 *   formatting action set, mirroring an older deployment unless asked otherwise.
 * @returns {Promise<{url: string, calls: Array<{action: string, params: object}>, state: object, close: () => Promise<void>}>}
 */
export async function startMockBridge(options = {}) {
  const token = options.token ?? 'test-token'
  const settings = { formatCapability: options.formatCapability === true }
  const state = {
    uploads: [], writes: [], appends: [], styles: [], merges: [], dimensions: [], copies: [], renames: [],
    tabs: [{ id: 0, title: 'Sheet1' }, { id: 1, title: 'Второй' }],
  }
  const calls = []
  const table = actions(state, settings)
  let mode = 'normal'

  const server = createServer((request, response) => {
    const chunks = []
    request.on('data', (chunk) => chunks.push(chunk))
    request.on('end', () => {
      // A browser-ish GET proves the endpoint exists, like a real deployment.
      if (request.method === 'GET') {
        response.writeHead(200, { 'content-type': 'text/html; charset=utf-8' })
        response.end('<html><body>use POST</body></html>')
        return
      }
      if (mode === 'login') {
        response.writeHead(200, { 'content-type': 'text/html; charset=utf-8' })
        response.end('<html><head><title>Sign in</title></head><body><a href="https://accounts.google.com/ServiceLogin">Sign in</a></body></html>')
        return
      }

      let body
      try {
        body = JSON.parse(Buffer.concat(chunks).toString('utf8'))
      } catch {
        response.writeHead(200, { 'content-type': 'application/json' })
        response.end(JSON.stringify({ ok: false, error: 'пустой запрос', code: 'BAD_REQUEST' }))
        return
      }

      const send = (payload) => {
        response.writeHead(200, { 'content-type': 'application/json; charset=utf-8' })
        response.end(JSON.stringify(payload))
      }

      if (body.token !== token) {
        send({ ok: false, error: 'неверный токен', code: 'TOKEN' })
        return
      }
      const action = body.action
      calls.push({ action, params: body.params ?? {} })
      const handler = table[action]
      if (handler === undefined) {
        send({ ok: false, error: `неизвестное действие: ${action}`, code: 'BAD_REQUEST' })
        return
      }
      try {
        send({ ok: true, data: handler(body.params ?? {}) })
      } catch (error) {
        send({ ok: false, error: String(error?.message ?? error), code: error?.code ?? 'ERROR' })
      }
    })
  })

  await new Promise((resolve) => server.listen(options.port ?? 0, '127.0.0.1', resolve))
  const address = server.address()
  const url = `http://127.0.0.1:${address.port}/exec`

  return {
    url,
    calls,
    state,
    /** Switch the mock into returning a Google login page. */
    setLoginPage(value) {
      mode = value ? 'login' : 'normal'
    },
    close: () => new Promise((resolve) => server.close(resolve)),
  }
}
