/**
 * Behavioural tests for the client half: every tool against a local mock of the
 * Apps Script web app, plus the pure helpers that decide local file names.
 *
 * Run with `node --test test/`.
 */
import assert from 'node:assert/strict'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { after, before, describe, it } from 'node:test'

import { BridgeError, callBridge, normaliseBridgeUrl } from '../lib/bridge.js'
import { defaultDownloadDir, fileNameFor, mimeForFile, resolveDownloadTarget, safeFileName } from '../lib/paths.js'
import { createRuntime } from '../lib/runtime.js'
import { createToolDefinitions } from '../lib/tools.js'
import { startMockBridge } from './mock-bridge.mjs'

/** In-memory stand-in for the credential service. */
function fakeCredentialStore(records = new Map()) {
  return {
    records,
    async readRecord(key) {
      return records.get(key)
    },
    async describeRecord(key) {
      return { configured: records.has(key), writable: true }
    },
    async modifyRecord(key, mutation) {
      const next = await mutation(records.get(key))
      if (next !== undefined) records.set(key, next)
    },
  }
}

/** @type {Awaited<ReturnType<typeof startMockBridge>>} */
let bridge
/** @type {string} */
let downloadRoot
/** @type {Array<object>} */
let definitions
/** @type {ReturnType<typeof createRuntime>} */
let runtime

before(async () => {
  downloadRoot = await mkdtemp(path.join(tmpdir(), 'dsh-drive-test-'))
  process.env.DSH_DRIVE_DOWNLOAD_DIR = downloadRoot
  bridge = await startMockBridge({ formatCapability: true })
  runtime = createRuntime({
    options: { bridgeUrl: bridge.url, bridgeToken: 'test-token', timeoutMs: 8000 },
    getCredentials: () => fakeCredentialStore(),
    getWorkingDirectory: () => downloadRoot,
    logger: {},
  })
  definitions = createToolDefinitions({ ...runtime, log: () => {} })
})

after(async () => {
  await bridge?.close()
  await rm(downloadRoot, { recursive: true, force: true })
  delete process.env.DSH_DRIVE_DOWNLOAD_DIR
})

/** Find one tool by name. */
function tool(name) {
  const found = definitions.find((definition) => definition.name === name)
  assert.ok(found !== undefined, `tool ${name} is registered`)
  return found
}

/** Execute a tool and parse its JSON result. */
async function run(name, args = {}) {
  const outcome = await tool(name).execute(args, { signal: AbortSignal.timeout(15_000) })
  assert.ok(Array.isArray(outcome.content), 'result carries content blocks')
  assert.equal(outcome.content[0].type, 'text')
  return JSON.parse(outcome.content[0].text)
}

describe('tool definitions', () => {
  it('registers the full documented surface', () => {
    const names = definitions.map((definition) => definition.name).sort()
    assert.deepEqual(names, [
      'gdrive_doc_append',
      'gdrive_doc_create',
      'gdrive_doc_edit',
      'gdrive_doc_info',
      'gdrive_doc_read',
      'gdrive_download',
      'gdrive_find',
      'gdrive_ls',
      'gdrive_mkdir',
      'gdrive_move',
      'gdrive_ping',
      'gdrive_rename',
      'gdrive_setup',
      'gdrive_sheet_add',
      'gdrive_sheet_append',
      'gdrive_sheet_batch_read',
      'gdrive_sheet_clear',
      'gdrive_sheet_copy_style',
      'gdrive_sheet_create',
      'gdrive_sheet_delete',
      'gdrive_sheet_dimensions',
      'gdrive_sheet_duplicate',
      'gdrive_sheet_format',
      'gdrive_sheet_list',
      'gdrive_sheet_merge',
      'gdrive_sheet_meta',
      'gdrive_sheet_read',
      'gdrive_sheet_rename',
      'gdrive_sheet_style_apply',
      'gdrive_sheet_style_read',
      'gdrive_sheet_write',
      'gdrive_status',
      'gdrive_trash',
      'gdrive_upload',
    ])
  })

  it('uses harness-legal names, descriptions and schemas', () => {
    for (const definition of definitions) {
      assert.match(definition.name, /^[A-Za-z0-9_-]{1,64}$/)
      assert.ok(definition.description.length >= 20, `${definition.name} has a useful description`)
      assert.equal(definition.parameters.type, 'object', `${definition.name} takes an object`)
      assert.equal(typeof definition.execute, 'function')
      assert.equal(typeof definition.output.render, 'function')
      // Every declared required key must exist in properties.
      for (const key of definition.parameters.required ?? []) {
        assert.ok(key in definition.parameters.properties, `${definition.name}: required ${key} is declared`)
      }
    }
  })
})

describe('health', () => {
  it('pings the bridge', async () => {
    const data = await run('gdrive_ping')
    assert.equal(data.account, 'tester@example.com')
    assert.equal(data.version, '3.0.0')
    assert.deepEqual(data.capabilities, { drive: true, sheets: true, docs: true, format: true, manage: true })
  })

  it('reports configuration without leaking the token', async () => {
    const data = await run('gdrive_status')
    assert.equal(data.configured, true)
    assert.equal(data.tokenPresent, true)
    assert.ok(!JSON.stringify(data).includes('test-token'), 'token never appears in status output')
    assert.equal(data.tokenHint, '…oken')
    assert.equal(data.urlHost, new URL(bridge.url).host)
    assert.equal(data.downloadDir, path.resolve(downloadRoot))
    assert.equal(data.persistent, false, 'nothing stored yet')
    assert.equal(data.script.reached, true)
    assert.equal(data.script.account, 'tester@example.com')
  })
})

describe('runtime settings and credential storage', () => {
  it('lets the stored record win over config and environment', async () => {
    const credentials = fakeCredentialStore()
    const isolated = createRuntime({
      options: { bridgeUrl: 'https://config.example/macros/s/x/exec', bridgeToken: 'config-token' },
      getCredentials: () => credentials,
      logger: {},
    })

    const before = await isolated.settings()
    assert.equal(before.token, 'config-token')

    const saved = await isolated.store({ url: bridge.url, token: 'test-token' })
    assert.equal(saved.persisted, true)
    assert.ok(credentials.records.has('dsh-drive/bridge'), 'record written under the plugin key')

    const after = await isolated.settings()
    assert.equal(after.url, bridge.url)
    assert.equal(after.token, 'test-token')

    const status = await isolated.status()
    assert.equal(status.persistent, true)
    assert.equal(status.otherSources.config, true)
    assert.equal(status.script.reached, true)
  })

  it('reports honestly when no credential store is mounted', async () => {
    const isolated = createRuntime({ options: {}, getCredentials: () => undefined, logger: {} })

    assert.equal((await isolated.store({ url: 'u', token: 't' })).persisted, false)

    const status = await isolated.status()
    assert.equal(status.configured, false)
    assert.equal(status.persistent, false)
    assert.equal(status.credentialSource, 'credential service not mounted')
    assert.equal(status.script.reached, false)

    await assert.rejects(() => isolated.settings().then(() => callBridge({ url: '', token: '' }, 'ping', {})))
  })

  it('defaults downloads to `_drive` inside the session workspace', async () => {
    const workspace = path.join(tmpdir(), 'some-workspace')
    const isolated = createRuntime({
      options: {},
      getCredentials: () => undefined,
      getWorkingDirectory: () => workspace,
      logger: {},
    })
    // No config and no environment override: the workspace wins over the
    // process directory, because only the workspace is readable by the agent.
    const previous = process.env.DSH_DRIVE_DOWNLOAD_DIR
    delete process.env.DSH_DRIVE_DOWNLOAD_DIR
    try {
      assert.equal(await isolated.downloadRoot({}), path.join(path.resolve(workspace), '_drive'))
    } finally {
      if (previous !== undefined) process.env.DSH_DRIVE_DOWNLOAD_DIR = previous
    }
  })

  it('survives a failing working-directory lookup', async () => {
    const isolated = createRuntime({
      options: {},
      getCredentials: () => undefined,
      getWorkingDirectory: () => {
        throw new Error('no session directory')
      },
      logger: {},
    })
    const previous = process.env.DSH_DRIVE_DOWNLOAD_DIR
    delete process.env.DSH_DRIVE_DOWNLOAD_DIR
    try {
      assert.equal(await isolated.downloadRoot({}), path.join(process.cwd(), '_drive'))
    } finally {
      if (previous !== undefined) process.env.DSH_DRIVE_DOWNLOAD_DIR = previous
    }
  })
})

describe('drive', () => {
  it('lists a folder tree', async () => {
    const data = await run('gdrive_ls', { depth: 1, limit: 5 })
    assert.equal(data.items.length, 2)
    assert.equal(data.items[0].kind, 'folder')
    assert.equal(data.items[1].exportedAs, 'docx')
    assert.deepEqual(bridge.calls.at(-1).params, { depth: 1, limit: 5 })
  })

  it('finds by name', async () => {
    const data = await run('gdrive_find', { query: 'Договор' })
    assert.equal(data.files.length, 1)
    assert.equal(data.files[0].id, 'doc-1')
  })

  it('downloads a binary file and infers the extension', async () => {
    const data = await run('gdrive_download', { fileId: 'file-1' })
    assert.ok(data.path.startsWith(path.resolve(downloadRoot)))
    assert.ok(data.name.endsWith('.png'), `name got an extension: ${data.name}`)
    const bytes = await readFile(data.path)
    assert.equal(bytes.length, data.bytes)
    assert.equal(bytes.subarray(1, 4).toString('ascii'), 'PNG')
  })

  it('honours a forced export format', async () => {
    const data = await run('gdrive_download', { fileId: 'doc-1', format: 'docx' })
    assert.ok(data.name.endsWith('.docx'))
    assert.equal(data.exportedAs, 'docx')
    assert.equal(bridge.calls.at(-1).action, 'exportFile')
  })

  it('creates subdirectories inside the download root', async () => {
    const data = await run('gdrive_download', { fileId: 'file-2', subdir: 'contracts/2026' })
    assert.equal(path.dirname(data.path), path.join(path.resolve(downloadRoot), 'contracts', '2026'))
  })

  it('refuses a subdirectory escaping the download root', async () => {
    await assert.rejects(() => run('gdrive_download', { fileId: 'file-3', subdir: '../escape' }), /внутри/)
  })

  it('surfaces a bridge error verbatim', async () => {
    await assert.rejects(() => run('gdrive_download', { fileId: 'missing' }), /файл не найден/)
  })

  it('uploads a local file as base64', async () => {
    const localPath = path.join(downloadRoot, 'report.csv')
    await writeFile(localPath, 'a,b\n1,2\n', 'utf8')
    const data = await run('gdrive_upload', { path: localPath, parentId: 'folder-1' })
    assert.equal(data.name, 'report.csv')
    assert.equal(data.bytes, 8)
    const sent = bridge.state.uploads.at(-1)
    assert.equal(sent.name, 'report.csv')
    assert.equal(sent.mimeType, 'text/csv')
    assert.equal(sent.parentId, 'folder-1')
    assert.equal(sent.size, 8)
  })

  it('passes overwrite through to the bridge', async () => {
    const localPath = path.join(downloadRoot, 'report.csv')
    await run('gdrive_upload', { path: localPath, overwrite: true })
    assert.equal(bridge.state.uploads.at(-1).overwrite, true)
  })

  it('creates, moves and trashes', async () => {
    assert.equal((await run('gdrive_mkdir', { name: 'Reports' })).created, true)
    assert.equal((await run('gdrive_move', { fileId: 'doc-1', folderId: 'folder-1' })).folderName, 'Archive')
    assert.equal((await run('gdrive_trash', { fileId: 'doc-1' })).trashed, true)
  })
})

describe('sheets', () => {
  it('lists and inspects spreadsheets', async () => {
    assert.equal((await run('gdrive_sheet_list')).files.length, 1)
    const meta = await run('gdrive_sheet_meta', { spreadsheetId: 'sheet-1' })
    assert.equal(meta.sheets[0].title, 'Sheet1')
  })

  it('reads a range', async () => {
    const data = await run('gdrive_sheet_read', { spreadsheetId: 'sheet-1', range: 'Sheet1!A1:B2' })
    assert.deepEqual(data.values, [['a', 'b'], [1, 2]])
  })

  it('reads several ranges in one call', async () => {
    const data = await run('gdrive_sheet_batch_read', { spreadsheetId: 'sheet-1', ranges: ['A1:A1', 'B2:B2'] })
    assert.equal(data.length, 2)
    assert.equal(bridge.calls.at(-1).action, 'batchGet')
  })

  it('writes a matrix from the anchor cell', async () => {
    const data = await run('gdrive_sheet_write', { spreadsheetId: 'sheet-1', range: 'Sheet1!B2', values: [[1, '=A1*2']] })
    assert.equal(data.rows, 1)
    assert.deepEqual(bridge.state.writes.at(-1).values, [[1, '=A1*2']])
  })

  it('appends rows to a named tab', async () => {
    const data = await run('gdrive_sheet_append', { spreadsheetId: 'sheet-1', sheetName: 'Журнал', values: [[1, 2]] })
    assert.equal(data.sheet, 'Журнал')
    assert.equal(data.startRow, 43)
    assert.equal(bridge.state.appends.at(-1).sheetName, 'Журнал')
  })

  it('clears, creates and adds tabs', async () => {
    assert.equal((await run('gdrive_sheet_clear', { spreadsheetId: 'sheet-1', range: 'A1:A2' })).cleared, 'A1:A2')
    assert.equal((await run('gdrive_sheet_create', { name: 'Q3' })).spreadsheetId, 'new-sheet')
    assert.equal((await run('gdrive_sheet_add', { spreadsheetId: 'sheet-1', title: 'Q4' })).title, 'Q4')
  })
})

describe('docs', () => {
  it('reports document structure', async () => {
    const data = await run('gdrive_doc_info', { documentId: 'doc-1' })
    assert.equal(data.paragraphs, 12)
    assert.equal(data.words, 340)
  })

  it('reads text and respects the character cap', async () => {
    const full = await run('gdrive_doc_read', { documentId: 'doc-1' })
    assert.ok(full.text.includes('Второй абзац'))
    assert.equal(full.truncated, false)
    const short = await run('gdrive_doc_read', { documentId: 'doc-1', maxChars: 10 })
    assert.equal(short.chars, 10)
    assert.equal(short.truncated, true)
  })

  it('applies literal replacements', async () => {
    const data = await run('gdrive_doc_edit', {
      documentId: 'doc-1',
      replacements: [{ find: '{{client}}', replace: 'ACME' }],
    })
    assert.equal(data.total, 2)
    assert.equal(data.results[0].find, '{{client}}')
    assert.deepEqual(bridge.calls.at(-1).params.replacements, [{ find: '{{client}}', replace: 'ACME' }])
  })

  it('appends blocks', async () => {
    const data = await run('gdrive_doc_append', {
      documentId: 'doc-1',
      blocks: [
        { type: 'heading', text: 'Итоги', level: 1 },
        { type: 'paragraph', text: 'Выручка выросла.' },
        { type: 'bullet', items: ['раз', 'два'] },
      ],
    })
    assert.equal(data.appended, 3)
  })

  it('creates a document with content', async () => {
    const data = await run('gdrive_doc_create', { name: 'Смета', blocks: [{ type: 'paragraph', text: 'hi' }] })
    assert.equal(data.id, 'new-doc')
    assert.equal(data.appended, 1)
  })
})

describe('bridge transport', () => {
  it('rejects a wrong token with the bridge message', async () => {
    await assert.rejects(
      () => callBridge({ url: bridge.url, token: 'wrong', timeoutMs: 5000 }, 'ping', {}),
      (error) => error instanceof BridgeError && /неверный токен/.test(error.message),
    )
  })

  it('explains a private deployment instead of dumping HTML', async () => {
    bridge.setLoginPage(true)
    try {
      await assert.rejects(
        () => callBridge({ url: bridge.url, token: 'test-token', timeoutMs: 5000 }, 'ping', {}),
        (error) => error instanceof BridgeError && error.code === 'DEPLOYMENT_PRIVATE',
      )
    } finally {
      bridge.setLoginPage(false)
    }
  })

  it('refuses to run unconfigured', async () => {
    await assert.rejects(
      () => callBridge({ url: '', token: '', timeoutMs: 1000 }, 'ping', {}),
      (error) => error instanceof BridgeError && error.code === 'NOT_CONFIGURED',
    )
  })

  it('honours caller cancellation', async () => {
    const controller = new AbortController()
    controller.abort()
    await assert.rejects(
      () => callBridge({ url: bridge.url, token: 'test-token', timeoutMs: 5000 }, 'ping', {}, { signal: controller.signal }),
      (error) => error instanceof BridgeError && error.code === 'ABORTED',
    )
  })
})

describe('deployment URL normalisation', () => {
  const valid = 'https://script.google.com/macros/s/AKfycbxyz123/exec'

  it('accepts a proper /exec URL and strips query and hash', () => {
    assert.equal(normaliseBridgeUrl(`${valid}?foo=1#bar`), valid)
  })

  it('rejects the /dev test URL with an actionable message', () => {
    assert.throws(
      () => normaliseBridgeUrl('https://script.google.com/macros/s/AKfycbxyz123/dev'),
      /\/dev/,
    )
  })

  it('rejects a URL without /exec', () => {
    assert.throws(() => normaliseBridgeUrl('https://script.google.com/macros/s/AKfycbxyz123'), /\/exec/)
  })

  it('rejects a foreign host and non-URL input', () => {
    assert.throws(() => normaliseBridgeUrl('https://example.com/macros/s/x/exec'), /script\.google\.com/)
    assert.throws(() => normaliseBridgeUrl('not a url'), /URL/)
    assert.throws(() => normaliseBridgeUrl('   '), /пустой/)
  })
})

describe('local path helpers', () => {
  it('sanitises Drive names for every platform', () => {
    assert.equal(safeFileName('a/b\\c:d*e?f"g<h>i|j'), 'a-b-c-d-e-f-g-h-i-j')
    assert.equal(safeFileName('  Договор 2026 .docx  '), 'Договор 2026 .docx')
    assert.equal(safeFileName('...'), 'file')
    assert.equal(safeFileName(''), 'file')
    const traversal = safeFileName('../../etc/passwd')
    assert.ok(!traversal.includes('/') && !traversal.includes('\\'), `no separators: ${traversal}`)
    assert.ok(!traversal.startsWith('.'), `no leading dot: ${traversal}`)
  })

  it('infers extensions from MIME and forced formats', () => {
    assert.equal(fileNameFor('picture', { mimeType: 'image/png' }), 'picture.png')
    assert.equal(fileNameFor('picture.jpg', { mimeType: 'image/png' }), 'picture.jpg')
    assert.equal(fileNameFor('Договор', { exportedAs: 'docx' }), 'Договор.docx')
    assert.equal(fileNameFor('Договор.docx', { exportedAs: 'docx' }), 'Договор.docx')
    assert.equal(fileNameFor('raw', { mimeType: 'application/x-unknown' }), 'raw')
  })

  it('keeps subdirectories inside the root', () => {
    const root = path.resolve('C:/tmp/root')
    assert.equal(resolveDownloadTarget(root, 'a/b'), path.join(root, 'a', 'b'))
    assert.throws(() => resolveDownloadTarget(root, '..'), /внутри/)
    const outside = process.platform === 'win32' ? 'C:/Windows' : '/etc/passwd'
    assert.throws(() => resolveDownloadTarget(root, outside), /внутри/)
  })

  it('guesses upload MIME types', () => {
    assert.equal(mimeForFile('a.docx'), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
    assert.equal(mimeForFile('a.bin'), 'application/octet-stream')
  })

  it('resolves a default download directory', () => {
    assert.equal(defaultDownloadDir('C:/x'), path.resolve('C:/x'))
    assert.ok(defaultDownloadDir('').length > 0)
  })
})

describe('sheets formatting', () => {
  it('reads the current look of a range', async () => {
    const data = await run('gdrive_sheet_style_read', { spreadsheetId: 'sheet-1', range: 'Sheet1!A1:C2' })
    assert.equal(data.range, 'A1:C2')
    assert.equal(data.sheet.freezeRows, 1)
    assert.deepEqual(data.merges, [{ row: 1, column: 1, numRows: 1, numColumns: 3 }])
    assert.equal(data.style.backgrounds.length, 2)
    assert.equal(data.style.backgrounds[0][0], '#eeeeee')
    assert.equal(data.style.backgrounds[1][0], null, 'вторая строка без заливки — null, а не ""')
    assert.equal(data.style.fontBolds[0][0], true)
    assert.equal(data.style.fontBolds[1][0], false)
    assert.equal(data.style.numberFormats[0][0], '#,##0.00')
    assert.equal(data.truncated, false)
  })

  it('marks a matrix truncated instead of failing at the caps', async () => {
    const data = await run('gdrive_sheet_style_read', {
      spreadsheetId: 'sheet-1',
      range: 'Sheet1!A1:Z100',
      maxRows: 2,
      maxColumns: 3,
    })
    assert.equal(data.truncated, true)
    assert.equal(data.style.backgrounds.length, 2)
    assert.equal(data.style.backgrounds[0].length, 3)
  })

  it('applies a style and reports which fields were sent', async () => {
    const data = await run('gdrive_sheet_style_apply', {
      spreadsheetId: 'sheet-1',
      range: 'Sheet1!A1:C1',
      style: { background: '#1f4e78', fontColor: '#ffffff', bold: true, numberFormat: 'currency' },
    })
    assert.deepEqual(data.applied, ['background', 'fontColor', 'bold', 'numberFormat'])
    assert.equal(data.updatedRange, 'A1:C1')
    assert.deepEqual(bridge.state.styles.at(-1).style, {
      background: '#1f4e78',
      fontColor: '#ffffff',
      bold: true,
      numberFormat: 'currency',
    })
  })

  it('merges and splits cells', async () => {
    const merged = await run('gdrive_sheet_merge', { spreadsheetId: 'sheet-1', range: 'Sheet1!A1:C1', mode: 'all' })
    assert.equal(merged.changed, true)
    const split = await run('gdrive_sheet_merge', { spreadsheetId: 'sheet-1', range: 'Sheet1!A1:C1', mode: 'none' })
    assert.equal(split.mode, 'none')
    assert.equal(bridge.state.merges.length, 2)
  })

  it('sets column widths and row heights', async () => {
    const data = await run('gdrive_sheet_dimensions', {
      spreadsheetId: 'sheet-1',
      sheetName: 'Sheet1',
      columns: [{ index: 1, width: 140 }, { index: 2, fit: true }],
      rows: [{ index: 1, height: 40 }],
    })
    assert.equal(data.columns[0].width, 140)
    assert.equal(data.columns[1].width, 96, 'fit даёт вычисленную ширину')
    assert.equal(data.rows[0].height, 40)
  })

  it('copies formatting inside one spreadsheet through Google paste', async () => {
    const data = await run('gdrive_sheet_copy_style', {
      spreadsheetId: 'sheet-1',
      sourceRange: 'Sheet1!B2:C11',
      targetRange: 'Sheet1!E2:F11',
    })
    assert.equal(data.mode, 'copyTo')
    assert.equal(data.cells, 20)
  })

  it('falls back to read-and-apply across spreadsheets', async () => {
    const data = await run('gdrive_sheet_copy_style', {
      spreadsheetId: 'sheet-1',
      sourceSpreadsheetId: 'sheet-2',
      sourceRange: 'Sheet1!A1:B2',
      targetRange: 'Sheet1!D1:E2',
    })
    assert.equal(data.mode, 'readAndApply')
    assert.equal(bridge.state.copies.at(-1).sameSheet, false)
  })

  it('sets sheet-level formatting', async () => {
    const data = await run('gdrive_sheet_format', {
      spreadsheetId: 'sheet-1',
      tabColor: '#ff0000',
      freezeColumns: 2,
      gridlinesHidden: true,
    })
    assert.equal(data.tabColor, '#ff0000')
    assert.equal(data.freezeColumns, 2)
    assert.equal(data.gridlinesHidden, true)
  })
})

describe('sheet management', () => {
  it('renames a tab and reports the previous name', async () => {
    const data = await run('gdrive_sheet_rename', { spreadsheetId: 'sheet-1', sheetName: 'Второй', newName: 'Февраль' })
    assert.equal(data.title, 'Февраль')
    assert.equal(data.renamedFrom, 'Второй')
  })

  it('refuses a name another tab already uses', async () => {
    await assert.rejects(
      () => run('gdrive_sheet_rename', { spreadsheetId: 'sheet-1', sheetName: 'Февраль', newName: 'Sheet1' }),
      /уже есть/,
    )
  })

  it('duplicates a tab with its formatting', async () => {
    const data = await run('gdrive_sheet_duplicate', { spreadsheetId: 'sheet-1', sheetName: 'Sheet1', newName: 'Март' })
    assert.equal(data.title, 'Март')
    assert.equal(data.copiedFrom, 'Sheet1')
    assert.ok(bridge.state.tabs.some((tab) => tab.title === 'Март'))
  })

  it('refuses to duplicate onto an existing name', async () => {
    await assert.rejects(
      () => run('gdrive_sheet_duplicate', { spreadsheetId: 'sheet-1', sheetName: 'Sheet1', newName: 'Март' }),
      /уже есть/,
    )
  })

  it('requires confirm before deleting a tab', async () => {
    await assert.rejects(
      () => run('gdrive_sheet_delete', { spreadsheetId: 'sheet-1', sheetName: 'Март' }),
      /confirm/,
    )
  })

  it('deletes a tab once confirmed', async () => {
    const data = await run('gdrive_sheet_delete', { spreadsheetId: 'sheet-1', sheetName: 'Март', confirm: true })
    assert.equal(data.deleted, true)
    assert.ok(!bridge.state.tabs.some((tab) => tab.title === 'Март'))
  })

  it('renames a Drive file without touching its id', async () => {
    const data = await run('gdrive_rename', { fileId: 'file-1', name: 'новое.docx' })
    assert.equal(data.name, 'новое.docx')
    assert.equal(data.previousName, 'старое.docx')
    assert.equal(data.kind, 'file')
    assert.equal(bridge.state.renames.at(-1).name, 'новое.docx')
  })
})

describe('capability gating', () => {
  it('explains an older deployment instead of firing an unknown action', async () => {
    const legacy = await startMockBridge({ formatCapability: false })
    try {
      const legacyRuntime = createRuntime({
        options: { bridgeUrl: legacy.url, bridgeToken: 'test-token', timeoutMs: 8000 },
        getCredentials: () => fakeCredentialStore(),
        getWorkingDirectory: () => downloadRoot,
        logger: {},
      })
      const legacyTools = createToolDefinitions({ ...legacyRuntime, log: () => {} })
      const styleApply = legacyTools.find((definition) => definition.name === 'gdrive_sheet_style_apply')
      await assert.rejects(
        () => styleApply.execute({ spreadsheetId: 's', range: 'A1', style: { bold: true } }, { signal: AbortSignal.timeout(8000) }),
        /нет поддержки «format»/,
      )
      // Reads still work: the failure is scoped to the formatting action set.
      const ping = await legacyTools
        .find((definition) => definition.name === 'gdrive_ping')
        .execute({}, { signal: AbortSignal.timeout(8000) })
      assert.equal(JSON.parse(ping.content[0].text).version, '2.0.0')
    } finally {
      await legacy.close()
    }
  })
})
