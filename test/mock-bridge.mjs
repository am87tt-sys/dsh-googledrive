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
function actions(state) {
  const fail = (code, message) => {
    const error = new Error(message)
    error.code = code
    throw error
  }

  return {
    ping: () => ({
      version: '2.0.0',
      account: 'tester@example.com',
      timezone: 'Europe/Minsk',
      time: new Date(0).toISOString(),
      capabilities: { drive: true, sheets: true, docs: true },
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
  }
}

/**
 * Start the mock bridge.
 *
 * @param {{token?: string, port?: number}} [options]
 * @returns {Promise<{url: string, calls: Array<{action: string, params: object}>, state: object, close: () => Promise<void>}>}
 */
export async function startMockBridge(options = {}) {
  const token = options.token ?? 'test-token'
  const state = { uploads: [], writes: [], appends: [] }
  const calls = []
  const table = actions(state)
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
