// Временный стенд проверки Code.gs (не входит в поставку; удаляется после прогона).
// Запуск: node harness.mjs
import fs from 'node:fs'
import vm from 'node:vm'
import path from 'node:path'
import assert from 'node:assert'

const ROOT = 'D:/YandexDisk/AI project/dsh-googledrive/apps-script'
const CODE = fs.readFileSync(path.join(ROOT, 'Code.gs'), 'utf8')
const SELFTEST = fs.readFileSync(path.join(ROOT, 'selftest.gs'), 'utf8')
const TOKEN_VALUE = 'CHANGE_ME_GENERATE_A_RANDOM_32_HEX'

let checks = 0
const failures = []

function plain(value) {
  return value === undefined ? undefined : JSON.parse(JSON.stringify(value))
}

function check(name, fn) {
  checks += 1
  try {
    fn()
    console.log('  ok   ' + String(checks).padStart(2, '0') + '  ' + name)
  } catch (err) {
    failures.push({ name, err })
    console.log('  FAIL ' + String(checks).padStart(2, '0') + '  ' + name + '  ::  ' + String((err && err.message) || err))
  }
}

function group(name) {
  console.log('\n== ' + name)
}

function expectFail(fn, code, pattern) {
  let thrown = null
  try {
    fn()
  } catch (err) {
    thrown = err
  }
  assert.ok(thrown, 'ожидалась ошибка, но её нет')
  assert.equal(thrown.isBridge, true, 'ошибка должна быть конвертом моста: ' + thrown.message)
  assert.equal(thrown.code, code, 'код ' + thrown.code + ' вместо ' + code + ': ' + thrown.message)
  if (pattern) assert.match(String(thrown.message), pattern)
  return thrown
}

// ── мир-заглушка ────────────────────────────────────────────────────────────

function columnToNumber(letters) {
  let n = 0
  for (const ch of String(letters).toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n
}

function numberToColumn(n) {
  let s = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    s = String.fromCharCode(65 + rem) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

function parseA1Part(part) {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(String(part).trim())
  if (!m) throw new Error('некорректный диапазон: ' + part)
  const row1 = Number(m[2])
  const col1 = columnToNumber(m[1])
  const row2 = m[4] ? Number(m[4]) : row1
  const col2 = m[3] ? columnToNumber(m[3]) : col1
  return {
    row: Math.min(row1, row2),
    column: Math.min(col1, col2),
    numRows: Math.abs(row2 - row1) + 1,
    numColumns: Math.abs(col2 - col1) + 1,
  }
}

function sameRect(a, b) {
  return a.row === b.row && a.column === b.column && a.numRows === b.numRows && a.numColumns === b.numColumns
}

function rectsOverlap(a, b) {
  return !(
    a.row + a.numRows - 1 < b.row ||
    b.row + b.numRows - 1 < a.row ||
    a.column + a.numColumns - 1 < b.column ||
    b.column + b.numColumns - 1 < a.column
  )
}

function makeWorld() {
  const stats = { calls: {}, total: 0 }
  const state = { wrapStrategiesThrow: false, rejectCombinedLines: false }
  const logs = []
  const count = (name) => {
    stats.total += 1
    stats.calls[name] = (stats.calls[name] || 0) + 1
  }

  const spreadsheets = new Map()
  const files = new Map()
  const folders = new Map()
  const documents = new Map()
  let sheetIdCounter = 1
  let fileIdCounter = 1
  let folderIdCounter = 1
  let createdCounter = 0

  function iteratorOf(items) {
    let index = 0
    return {
      hasNext() {
        return index < items.length
      },
      next() {
        return items[index++]
      },
    }
  }

  function defaultCell() {
    return {
      value: '',
      background: '#ffffff',
      fontColor: '#000000',
      fontFamily: 'Arial',
      fontSize: 10,
      fontWeight: 'normal',
      fontStyle: 'normal',
      fontLine: 'none',
      hAlign: 'general',
      vAlign: 'bottom',
      wrap: 'overflow',
      numberFormat: '0.########',
      note: null,
    }
  }

  function makeSheet(name, maxRows = 1000, maxColumns = 26) {
    const cells = new Map()
    const widths = new Map()
    const heights = new Map()
    const sheet = {
      sheetId: sheetIdCounter++,
      name,
      cells,
      merges: [],
      tabColor: null,
      frozenRows: 0,
      frozenColumns: 0,
      hiddenGridlines: false,
      getName: () => name,
      getSheetId: () => sheet.sheetId,
      getMaxRows: () => maxRows,
      getMaxColumns: () => maxColumns,
      cell(row, column) {
        const key = row + ':' + column
        let cell = cells.get(key)
        if (!cell) {
          cell = defaultCell()
          cells.set(key, cell)
        }
        return cell
      },
      getLastRow() {
        let last = 0
        for (const [key, cell] of cells) {
          const value = cell.value
          if (value !== '' && value !== null && value !== undefined) {
            const row = Number(key.split(':')[0])
            if (row > last) last = row
          }
        }
        return last
      },
      getLastColumn() {
        let last = 0
        for (const [key, cell] of cells) {
          const value = cell.value
          if (value !== '' && value !== null && value !== undefined) {
            const column = Number(key.split(':')[1])
            if (column > last) last = column
          }
        }
        return last
      },
      getRange(a, b, c, d) {
        if (typeof a === 'string') {
          const parsed = parseA1Part(a)
          return makeRange(sheet, parsed.row, parsed.column, parsed.numRows, parsed.numColumns)
        }
        return makeRange(sheet, a, b, c === undefined ? 1 : c, d === undefined ? 1 : d)
      },
      getColumnWidth(i) {
        return widths.has(i) ? widths.get(i) : 100
      },
      setColumnWidth(i, w) {
        count('setColumnWidth')
        widths.set(i, w)
      },
      getRowHeight(i) {
        return heights.has(i) ? heights.get(i) : 21
      },
      setRowHeight(i, h) {
        count('setRowHeight')
        heights.set(i, h)
      },
      autoResizeColumn(i) {
        count('autoResizeColumn')
        widths.set(i, 123)
      },
      autoResizeColumnss(start, n) {
        count('autoResizeColumns')
        for (let k = 0; k < n; k++) widths.set(start + k, 123)
      },
      autoResizeRow(i) {
        count('autoResizeRow')
        heights.set(i, 33)
      },
      autoResizeRows(start, n) {
        count('autoResizeRows')
        for (let k = 0; k < n; k++) heights.set(start + k, 33)
      },
      getTabColor: () => sheet.tabColor,
      setTabColor(color) {
        count('setTabColor')
        sheet.tabColor = color
      },
      getFrozenRows: () => sheet.frozenRows,
      setFrozenRows(n) {
        count('setFrozenRows')
        sheet.frozenRows = n
      },
      getFrozenColumns: () => sheet.frozenColumns,
      setFrozenColumns(n) {
        count('setFrozenColumns')
        sheet.frozenColumns = n
      },
      hasHiddenGridlines: () => sheet.hiddenGridlines,
      setHiddenGridlines(value) {
        count('setHiddenGridlines')
        sheet.hiddenGridlines = !!value
      },
      showGridlines(value) {
        count('showGridlines')
        sheet.hiddenGridlines = !value
      },
      insertRowsAfter(after, n) {
        count('insertRowsAfter')
        maxRows += n
      },
      addMerge(rect) {
        if (rect.numRows * rect.numColumns <= 1) return
        if (sheet.merges.some((m) => sameRect(m, rect))) return
        sheet.merges.push(rect)
      },
    }
    return sheet
  }

  function makeRange(sheet, row, column, numRows, numColumns) {
    const readCells = (getter) => {
      const out = []
      for (let r = 0; r < numRows; r++) {
        const line = []
        for (let c = 0; c < numColumns; c++) line.push(getter(sheet.cell(row + r, column + c)))
        out.push(line)
      }
      return out
    }
    const writeCells = (setter) => {
      for (let r = 0; r < numRows; r++) {
        for (let c = 0; c < numColumns; c++) setter(sheet.cell(row + r, column + c))
      }
    }
    const range = {
      getSheet: () => sheet,
      getRow: () => row,
      getColumn: () => column,
      getNumRows: () => numRows,
      getNumColumns: () => numColumns,
      getA1Notation() {
        const start = numberToColumn(column) + row
        if (numRows === 1 && numColumns === 1) return start
        return start + ':' + numberToColumn(column + numColumns - 1) + (row + numRows - 1)
      },
      getValues: () => readCells((cell) => cell.value),
      setValues(matrix) {
        count('setValues')
        for (let r = 0; r < matrix.length; r++) {
          for (let c = 0; c < matrix[r].length; c++) {
            sheet.cell(row + r, column + c).value = matrix[r][c]
          }
        }
      },
      clearContent() {
        count('clearContent')
        writeCells((cell) => {
          cell.value = ''
        })
      },
      getBackgrounds: () => readCells((cell) => cell.background),
      getFontColors: () => readCells((cell) => cell.fontColor),
      getFontFamilies: () => readCells((cell) => cell.fontFamily),
      getFontSizes: () => readCells((cell) => cell.fontSize),
      getFontWeights: () => readCells((cell) => cell.fontWeight),
      getFontStyles: () => readCells((cell) => cell.fontStyle),
      getFontLines: () => readCells((cell) => cell.fontLine),
      getHorizontalAlignments: () => readCells((cell) => cell.hAlign),
      getVerticalAlignments: () => readCells((cell) => cell.vAlign),
      getNumberFormats: () => readCells((cell) => cell.numberFormat),
      getWrapStrategies() {
        if (state.wrapStrategiesThrow) throw new Error('getWrapStrategies недоступен в этой сборке')
        return readCells((cell) => ({ toString: () => cell.wrap.toUpperCase() }))
      },
      getWraps: () => readCells((cell) => cell.wrap),
      getWrap: () => readCells((cell) => cell.wrap === 'wrap'),
      setBackground(v) {
        count('setBackground')
        writeCells((cell) => {
          cell.background = v
        })
      },
      setFontColor(v) {
        count('setFontColor')
        writeCells((cell) => {
          cell.fontColor = v
        })
      },
      setFontFamily(v) {
        count('setFontFamily')
        writeCells((cell) => {
          cell.fontFamily = v
        })
      },
      setFontSize(v) {
        count('setFontSize')
        writeCells((cell) => {
          cell.fontSize = v
        })
      },
      setFontWeight(v) {
        count('setFontWeight')
        writeCells((cell) => {
          cell.fontWeight = v
        })
      },
      setFontStyle(v) {
        count('setFontStyle')
        writeCells((cell) => {
          cell.fontStyle = v
        })
      },
      setFontLine(v) {
        count('setFontLine')
        if (v === 'underline+line-through' && state.rejectCombinedLines) {
          throw new Error('неизвестное значение fontLine')
        }
        writeCells((cell) => {
          cell.fontLine = v
        })
      },
      setHorizontalAlignment(v) {
        count('setHorizontalAlignment')
        writeCells((cell) => {
          cell.hAlign = v
        })
      },
      setVerticalAlignment(v) {
        count('setVerticalAlignment')
        writeCells((cell) => {
          cell.vAlign = v
        })
      },
      setWrapStrategy(s) {
        count('setWrapStrategy')
        const text = String(s).toLowerCase()
        writeCells((cell) => {
          cell.wrap = text
        })
      },
      setWrap(v) {
        count('setWrap')
        writeCells((cell) => {
          cell.wrap = v ? 'wrap' : 'overflow'
        })
      },
      setNumberFormat(v) {
        count('setNumberFormat')
        writeCells((cell) => {
          cell.numberFormat = v
        })
      },
      setNote(v) {
        count('setNote')
        writeCells((cell) => {
          cell.note = v
        })
      },
      getNotes: () => readCells((cell) => cell.note),
      getMergedRanges() {
        const rect = { row, column, numRows, numColumns }
        const found = []
        for (const merged of sheet.merges) {
          const inside =
            merged.row >= rect.row &&
            merged.column >= rect.column &&
            merged.row + merged.numRows - 1 <= rect.row + rect.numRows - 1 &&
            merged.column + merged.numColumns - 1 <= rect.column + rect.numColumns - 1
          const contains =
            merged.row <= rect.row &&
            merged.column <= rect.column &&
            merged.row + merged.numRows - 1 >= rect.row + rect.numRows - 1 &&
            merged.column + merged.numColumns - 1 >= rect.column + rect.numColumns - 1
          if (inside || contains) found.push(makeRange(sheet, merged.row, merged.column, merged.numRows, merged.numColumns))
        }
        return found
      },
      merge() {
        count('merge')
        sheet.addMerge({ row, column, numRows, numColumns })
      },
      mergeAcross() {
        count('mergeAcross')
        for (let r = 0; r < numRows; r++) sheet.addMerge({ row: row + r, column, numRows: 1, numColumns })
      },
      mergeVertically() {
        count('mergeVertically')
        for (let c = 0; c < numColumns; c++) sheet.addMerge({ row, column: column + c, numRows, numColumns: 1 })
      },
      breakApart() {
        count('breakApart')
        const rect = { row, column, numRows, numColumns }
        sheet.merges = sheet.merges.filter((m) => !rectsOverlap(m, rect))
      },
      copyTo(destination, pasteType) {
        count('copyTo')
        assert.equal(pasteType, 'PASTE_FORMAT', 'ожидался PASTE_FORMAT')
        if (destination.getNumRows() !== numRows || destination.getNumColumns() !== numColumns) {
          throw new Error('copyTo: размеры не совпадают')
        }
        for (let r = 0; r < numRows; r++) {
          for (let c = 0; c < numColumns; c++) {
            const from = sheet.cell(row + r, column + c)
            const to = destination.getSheet().cell(destination.getRow() + r, destination.getColumn() + c)
            to.background = from.background
            to.fontColor = from.fontColor
            to.fontFamily = from.fontFamily
            to.fontSize = from.fontSize
            to.fontWeight = from.fontWeight
            to.fontStyle = from.fontStyle
            to.fontLine = from.fontLine
            to.hAlign = from.hAlign
            to.vAlign = from.vAlign
            to.wrap = from.wrap
            to.numberFormat = from.numberFormat
          }
        }
        const targetSheet = destination.getSheet()
        for (const merged of sheet.merges) {
          const inside =
            merged.row >= row &&
            merged.column >= column &&
            merged.row + merged.numRows - 1 <= row + numRows - 1 &&
            merged.column + merged.numColumns - 1 <= column + numColumns - 1
          if (!inside) continue
          targetSheet.addMerge({
            row: destination.getRow() + merged.row - row,
            column: destination.getColumn() + merged.column - column,
            numRows: merged.numRows,
            numColumns: merged.numColumns,
          })
        }
      },
    }
    return range
  }

  function makeSpreadsheet(id, name) {
    const spreadsheet = {
      id,
      name,
      sheets: [],
      getId: () => id,
      getName: () => name,
      getUrl: () => 'https://docs.google.com/spreadsheets/d/' + id,
      getSheets: () => spreadsheet.sheets,
      getSheetByName: (n) => spreadsheet.sheets.find((s) => s.getName() === n) || null,
      addSheetObject(sheetObject) {
        spreadsheet.sheets.push(sheetObject)
        return sheetObject
      },
      insertSheet(n) {
        count('insertSheet')
        const created = makeSheet(n)
        spreadsheet.sheets.push(created)
        return created
      },
      getRange(a1) {
        const text = String(a1)
        const bang = text.lastIndexOf('!')
        let targetSheet = null
        let part = text
        if (bang >= 0) {
          const rawName = text.slice(0, bang).replace(/^'|'$/g, '')
          targetSheet = spreadsheet.getSheetByName(rawName)
          part = text.slice(bang + 1)
        }
        if (!targetSheet) targetSheet = spreadsheet.sheets[0]
        const parsed = parseA1Part(part)
        return makeRange(targetSheet, parsed.row, parsed.column, parsed.numRows, parsed.numColumns)
      },
    }
    spreadsheets.set(id, spreadsheet)
    return spreadsheet
  }

  function makeBlob(bytes, mimeType, name) {
    const blob = {
      bytes: Array.from(bytes || []),
      name,
      getBytes: () => blob.bytes.slice(),
      getContentType: () => mimeType,
      getName: () => blob.name,
      setName(next) {
        blob.name = next
        return blob
      },
    }
    return blob
  }

  function makeFile(name, mimeType, options = {}) {
    const id = options.id || 'file' + fileIdCounter++
    const file = {
      id,
      name,
      mimeType,
      size: options.size === undefined ? 10 : options.size,
      bytes: options.bytes || [65, 66, 67],
      trashed: false,
      parent: options.parent || null,
      getId: () => id,
      getName: () => name,
      getMimeType: () => mimeType,
      getSize: () => file.size,
      getUrl: () => 'https://drive.google.com/file/d/' + id,
      getLastUpdated: () => new Date('2026-01-02T03:04:05Z'),
      getBlob: () => makeBlob(file.bytes, mimeType, name),
      moveTo(folder) {
        count('moveTo')
        file.parent = folder
        return file
      },
      setTrashed(value) {
        count('setTrashed')
        file.trashed = value
      },
    }
    files.set(id, file)
    return file
  }

  function makeFolder(name, parent) {
    const id = 'folder' + folderIdCounter++
    const children = { files: [], folders: [] }
    const folder = {
      id,
      name,
      children,
      getId: () => id,
      getName: () => name,
      getUrl: () => 'https://drive.google.com/drive/folders/' + id,
      getLastUpdated: () => new Date('2026-01-02T03:04:05Z'),
      getFiles: () => iteratorOf(children.files),
      getFolders: () => iteratorOf(children.folders),
      getFilesByName: (n) => iteratorOf(children.files.filter((f) => f.getName() === n)),
      getFoldersByName: (n) => iteratorOf(children.folders.filter((f) => f.getName() === n)),
      createFile(blob) {
        count('createFile')
        const created = makeFile(blob.getName(), blob.getContentType(), { bytes: blob.getBytes(), parent: folder })
        children.files.push(created)
        return created
      },
      createFolder(n) {
        count('createFolder')
        const created = makeFolder(n, folder)
        children.folders.push(created)
        return created
      },
    }
    folders.set(id, folder)
    if (parent) parent.children.folders.push(folder)
    return folder
  }

  function makeTextElement() {
    const text = { value: '' }
    const element = {
      getType: () => 'TEXT',
      getText: () => text.value,
      setText: (v) => {
        text.value = String(v)
      },
    }
    element.asText = () => element
    return element
  }

  function makeParagraph(content, kind) {
    const textElement = makeTextElement()
    textElement.setText(content === undefined || content === null ? '' : content)
    const element = {
      heading: null,
      glyph: null,
      getType: () => kind,
      getText: () => textElement.getText(),
      getNumChildren: () => 1,
      getChild: () => textElement,
      setHeading(heading) {
        count('setHeading')
        element.heading = heading
        return element
      },
      setGlyphType(glyph) {
        count('setGlyphType')
        element.glyph = glyph
        return element
      },
    }
    element.asParagraph = () => element
    element.asListItem = () => element
    return element
  }

  function makeTable(rows) {
    const table = {
      getType: () => 'TABLE',
      getNumRows: () => rows.length,
      getRow: (r) => ({
        getNumCells: () => rows[r].length,
        getCell: (c) => ({ getText: () => String(rows[r][c]) }),
      }),
      getNumChildren: () => 0,
      asTable: () => table,
    }
    return table
  }

  function makeBody() {
    const children = []
    return {
      children,
      getNumChildren: () => children.length,
      getChild: (i) => children[i],
      appendParagraph(text) {
        count('appendParagraph')
        const paragraph = makeParagraph(text, 'PARAGRAPH')
        children.push(paragraph)
        return paragraph
      },
      appendListItem(text) {
        count('appendListItem')
        const item = makeParagraph(text, 'LIST_ITEM')
        children.push(item)
        return item
      },
      appendTable(rows) {
        count('appendTable')
        const table = makeTable(rows)
        children.push(table)
        return table
      },
      appendPageBreak() {
        count('appendPageBreak')
        const pageBreak = { getType: () => 'PAGE_BREAK' }
        children.push(pageBreak)
        return pageBreak
      },
    }
  }

  function makeDocument(id, name) {
    const doc = {
      id,
      name,
      body: makeBody(),
      getId: () => id,
      getName: () => name,
      getUrl: () => 'https://docs.google.com/document/d/' + id,
      getBody: () => doc.body,
      getHeader: () => null,
      getFooter: () => null,
    }
    documents.set(id, doc)
    return doc
  }

  const root = makeFolder('My Drive', null)
  const reports = makeFolder('Reports', root)
  makeFolder('Архив', reports)

  const docFile = makeFile('Встреча', 'application/vnd.google-apps.document', { id: 'doc1' })
  root.children.files.push(docFile)
  const binaryFile = makeFile('data.bin', 'application/octet-stream', { id: 'bin1', bytes: [1, 2, 3, 4, 5] })
  root.children.files.push(binaryFile)

  const sheetFile = makeFile('Бюджет', 'application/vnd.google-apps.spreadsheet', { id: 'ss1' })
  root.children.files.push(sheetFile)

  const doc1 = makeDocument('doc1', 'Встреча')
  doc1.body.appendParagraph('Привет, {{client}}!')
  doc1.body.appendParagraph('Второй абзац со словом {{client}}.')
  doc1.body.appendTable([
    ['Имя', 'Сумма'],
    ['ACME', '100'],
  ])

  const DriveApp = {
    getRootFolder: () => root,
    getFolderById(id) {
      const folder = folders.get(id)
      if (!folder) throw new Error('папка не найдена: ' + id)
      return folder
    },
    getFileById(id) {
      const file = files.get(id)
      if (!file) throw new Error('нет элемента с id ' + id)
      return file
    },
    getFilesByType(mime) {
      return iteratorOf([...files.values()].filter((f) => f.mimeType === mime && !f.trashed))
    },
    searchFiles(query) {
      const matched = /"([^"]*)"/.exec(String(query))
      const needle = matched ? matched[1].toLowerCase() : ''
      return iteratorOf([...files.values()].filter((f) => !f.trashed && f.getName().toLowerCase().includes(needle)))
    },
  }

  const SpreadsheetApp = {
    WrapStrategy: {
      WRAP: { toString: () => 'WRAP' },
      OVERFLOW: { toString: () => 'OVERFLOW' },
      CLIP: { toString: () => 'CLIP' },
    },
    CopyPasteType: { PASTE_FORMAT: 'PASTE_FORMAT', PASTE_NORMAL: 'PASTE_NORMAL' },
    openById(id) {
      const ss = spreadsheets.get(id)
      if (!ss) throw new Error('таблица не найдена: ' + id)
      return ss
    },
    create(name) {
      createdCounter += 1
      const id = 'ssNew' + createdCounter
      const ss = makeSpreadsheet(id, name)
      ss.addSheetObject(makeSheet('Sheet1'))
      makeFile(name, 'application/vnd.google-apps.spreadsheet', { id })
      return ss
    },
  }

  const DocumentApp = {
    ElementType: {
      PARAGRAPH: 'PARAGRAPH',
      TEXT: 'TEXT',
      TABLE: 'TABLE',
      LIST_ITEM: 'LIST_ITEM',
      PAGE_BREAK: 'PAGE_BREAK',
      SECTION_BREAK: 'SECTION_BREAK',
    },
    GlyphType: { BULLET: 'BULLET', NUMBER: 'NUMBER' },
    ParagraphHeading: {
      HEADING1: 'HEADING1',
      HEADING2: 'HEADING2',
      HEADING3: 'HEADING3',
      HEADING4: 'HEADING4',
      HEADING5: 'HEADING5',
      HEADING6: 'HEADING6',
    },
    create(name) {
      createdCounter += 1
      const id = 'docNew' + createdCounter
      const doc = makeDocument(id, name)
      makeFile(name, 'application/vnd.google-apps.document', { id })
      return doc
    },
    openById(id) {
      const doc = documents.get(id)
      if (!doc) throw new Error('документ не найден: ' + id)
      return doc
    },
  }

  const UrlFetchApp = {
    fetch() {
      count('urlFetch')
      return {
        getResponseCode: () => 200,
        getContentText: () => '',
        getBlob: () =>
          makeBlob([1, 2, 3, 4, 5, 6, 7, 8], 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'export'),
      }
    },
  }

  const Session = {
    getEffectiveUser: () => ({ getEmail: () => 'me@example.com' }),
    getScriptTimeZone: () => 'Europe/Minsk',
  }

  const Utilities = {
    getUuid: () => '00000000-0000-4000-8000-000000000000',
    base64Encode: (bytes) => Buffer.from(bytes).toString('base64'),
    base64Decode: (text) => Array.from(Buffer.from(String(text), 'base64')),
    newBlob: (bytes, mimeType, name) => makeBlob(bytes, mimeType, name),
  }

  const LockService = {
    getScriptLock: () => ({ waitLock() {}, releaseLock() {} }),
  }

  const ContentService = {
    MimeType: { JSON: 'application/json' },
    createTextOutput(text) {
      const output = {
        text: String(text),
        mimeType: null,
        getContent: () => output.text,
        setMimeType(mime) {
          output.mimeType = mime
          return output
        },
      }
      return output
    },
  }

  const ScriptApp = { getOAuthToken: () => 'oauth-token' }

  const MimeType = {
    GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet',
    GOOGLE_DOCS: 'application/vnd.google-apps.document',
    GOOGLE_SLIDES: 'application/vnd.google-apps.presentation',
  }

  const sandbox = {
    SpreadsheetApp,
    DriveApp,
    DocumentApp,
    UrlFetchApp,
    Session,
    Utilities,
    LockService,
    ContentService,
    ScriptApp,
    MimeType,
    Logger: { log: (text) => logs.push(String(text)) },
  }
  const context = vm.createContext(sandbox)
  vm.runInContext(CODE, context, { filename: 'Code.gs' })
  vm.runInContext(SELFTEST, context, { filename: 'selftest.gs' })
  const handle = vm.runInContext('handle', context)
  const selftest = vm.runInContext('selftest', context)
  const doPost = vm.runInContext('doPost', context)

  const ss1 = makeSpreadsheet('ss1', 'Бюджет')
  ss1.addSheetObject(makeSheet('Sheet1'))
  ss1.addSheetObject(makeSheet('График 2026'))
  ss1.addSheetObject(makeSheet('Большой', 300, 60))

  const ss2 = makeSpreadsheet('ss2', 'Отчёт')
  ss2.addSheetObject(makeSheet('Данные'))
  ss2.addSheetObject(makeSheet('Большой', 300, 60))

  return {
    stats,
    state,
    logs,
    handle: (action, params) => handle(action, params),
    selftest: () => selftest(),
    doPost: (body) => doPost({ postData: { contents: typeof body === 'string' ? body : JSON.stringify(body) } }),
    ss1,
    ss2,
    sheet: (ss, name) => ss.getSheetByName(name),
    files,
    folders,
    root,
    doc: (id) => documents.get(id),
  }
}

function sheetOf(world, ss, name) {
  const sheet = ss.getSheetByName(name)
  assert.ok(sheet, 'лист не найден: ' + name)
  return sheet
}

function mark(world, ss, name, row, column, patch) {
  Object.assign(sheetOf(world, ss, name).cell(row, column), patch)
}

// ── проверки ────────────────────────────────────────────────────────────────

group('ping / конверт')
{
  const w = makeWorld()
  check('ping: version 3.0.0 и capabilities.format = true', () => {
    const data = plain(w.handle('ping', {}))
    assert.equal(data.version, '3.0.0')
    assert.deepEqual(data.capabilities, { drive: true, sheets: true, docs: true, format: true })
    assert.equal(data.account, 'me@example.com')
    assert.equal(data.timezone, 'Europe/Minsk')
  })
  check('doPost: корректный токен → ok:true', () => {
    const out = w.doPost({ token: TOKEN_VALUE, action: 'ping', params: {} })
    const payload = JSON.parse(out.getContent())
    assert.equal(payload.ok, true)
    assert.equal(payload.data.version, '3.0.0')
  })
  check('doPost: неверный токен → TOKEN', () => {
    const payload = JSON.parse(w.doPost({ token: 'wrong', action: 'ping' }).getContent())
    assert.equal(payload.ok, false)
    assert.equal(payload.error, 'invalid token')
    assert.equal(payload.code, 'TOKEN')
  })
  check('doPost: неизвестное действие → BAD_REQUEST', () => {
    const payload = JSON.parse(w.doPost({ token: TOKEN_VALUE, action: 'nope', params: {} }).getContent())
    assert.equal(payload.ok, false)
    assert.equal(payload.code, 'BAD_REQUEST')
    assert.match(payload.error, /неизвестное действие/)
  })
  check('doPost: пустое тело → BAD_REQUEST', () => {
    const payload = JSON.parse(w.doPost('').getContent())
    assert.equal(payload.ok, false)
    assert.equal(payload.code, 'BAD_REQUEST')
  })
}

group('прежние действия')
{
  const w = makeWorld()
  check('tree: корень, файлы и папки', () => {
    const data = plain(w.handle('tree', { depth: 2, limit: 50 }))
    assert.equal(data.root.name, 'My Drive')
    assert.equal(data.truncated, false)
    assert.ok(data.items.some((i) => i.kind === 'folder' && i.name === 'Reports'))
    assert.ok(data.items.some((i) => i.kind === 'file' && i.name === 'Бюджет'))
    const doc = data.items.find((i) => i.name === 'Встреча')
    assert.equal(doc.exportedAs, 'docx')
  })
  check('find: поиск по имени', () => {
    const data = plain(w.handle('find', { query: 'Бюдж', limit: 10 }))
    assert.equal(data.query, 'Бюдж')
    assert.equal(data.files.length, 1)
    assert.equal(data.files[0].mimeType, 'application/vnd.google-apps.spreadsheet')
  })
  check('download: обычный файл → base64', () => {
    const data = plain(w.handle('download', { fileId: 'bin1' }))
    assert.equal(data.name, 'data.bin')
    assert.equal(data.exportedAs, null)
    assert.equal(data.size, 5)
    assert.equal(data.base64, Buffer.from([1, 2, 3, 4, 5]).toString('base64'))
  })
  check('download: Google Таблица → xlsx через Drive export', () => {
    const data = plain(w.handle('download', { fileId: 'ss1' }))
    assert.equal(data.exportedAs, 'xlsx')
    assert.equal(data.size, 8)
  })
  check('exportFile: pdf для Документа', () => {
    const data = plain(w.handle('exportFile', { fileId: 'doc1', format: 'pdf' }))
    assert.equal(data.exportedAs, 'pdf')
  })
  check('exportFile: неподдерживаемый формат → EXPORT', () => {
    const err = expectFail(() => w.handle('exportFile', { fileId: 'ss1', format: 'docx' }), 'EXPORT')
    assert.match(err.message, /docx/)
  })
  check('upload: создаёт файл', () => {
    const data = plain(w.handle('upload', { name: 'new.bin', base64: Buffer.from([9, 8, 7]).toString('base64'), parentId: w.root.getId() }))
    assert.equal(data.name, 'new.bin')
    assert.equal(data.created, true)
    assert.equal(data.replaced, false)
    assert.equal(data.size, 3)
  })
  check('upload: overwrite уводит старый файл в корзину', () => {
    const data = plain(w.handle('upload', {
      name: 'new.bin',
      base64: Buffer.from([1]).toString('base64'),
      parentId: w.root.getId(),
      overwrite: true,
    }))
    assert.equal(data.replaced, true)
    assert.ok(data.replacedId)
    assert.equal(w.files.get(data.replacedId).trashed, true)
  })
  check('mkdir: идемпотентное создание папки', () => {
    const first = plain(w.handle('mkdir', { name: 'Итоги' }))
    assert.equal(first.created, true)
    const second = plain(w.handle('mkdir', { name: 'Итоги' }))
    assert.equal(second.created, false)
    assert.equal(second.id, first.id)
  })
  check('move: перенос файла в папку', () => {
    const target = plain(w.handle('mkdir', { name: 'Куда' }))
    const data = plain(w.handle('move', { fileId: 'bin1', folderId: target.id }))
    assert.equal(data.folderId, target.id)
    assert.equal(data.folderName, 'Куда')
  })
  check('trash: в корзину', () => {
    const data = plain(w.handle('trash', { fileId: 'bin1' }))
    assert.equal(data.trashed, true)
    assert.equal(w.files.get('bin1').trashed, true)
  })
  check('list: таблицы аккаунта', () => {
    const data = plain(w.handle('list', { limit: 10 }))
    assert.ok(data.files.some((f) => f.id === 'ss1'))
  })
  check('metadata: листы и размеры', () => {
    const data = plain(w.handle('metadata', { spreadsheetId: 'ss1' }))
    assert.equal(data.title, 'Бюджет')
    assert.equal(data.sheets.length, 3)
    assert.equal(data.sheets[0].title, 'Sheet1')
    assert.equal(data.sheets[0].rows, 1000)
    assert.equal(data.sheets[0].columns, 26)
  })
  check('get: значения диапазона', () => {
    w.ss1.getRange('Sheet1!A1:B2').setValues([[1, 2], ['x', 'y']])
    const data = plain(w.handle('get', { spreadsheetId: 'ss1', range: 'Sheet1!A1:B2' }))
    assert.deepEqual(data.values, [[1, 2], ['x', 'y']])
    assert.equal(data.rows, 2)
    assert.equal(data.columns, 2)
    assert.equal(data.truncated, false)
    assert.equal(data.range, 'A1:B2')
  })
  check('batchGet: массив ответов get', () => {
    const data = plain(w.handle('batchGet', { spreadsheetId: 'ss1', ranges: ['Sheet1!A1', 'Sheet1!B2'] }))
    assert.equal(data.length, 2)
    assert.equal(data[0].range, 'A1')
    assert.deepEqual(data[0].values, [[1]])
  })
  check('update: запись матрицы от якоря', () => {
    const data = plain(w.handle('update', { spreadsheetId: 'ss1', range: 'Sheet1!D4', values: [[1, 'a'], [2, 'b']] }))
    assert.equal(data.updatedRange, 'D4:E5')
    assert.equal(data.rows, 2)
    assert.equal(data.columns, 2)
  })
  check('append: дописывание после последней строки', () => {
    const data = plain(w.handle('append', { spreadsheetId: 'ss1', sheetName: 'Sheet1', values: [[7, 8]] }))
    assert.equal(data.sheet, 'Sheet1')
    assert.equal(data.appendedRows, 1)
    assert.ok(data.startRow >= 1)
  })
  check('clear: очистка содержимого', () => {
    const data = plain(w.handle('clear', { spreadsheetId: 'ss1', range: 'Sheet1!A1:B2' }))
    assert.equal(data.cleared, 'A1:B2')
    assert.equal(w.ss1.getRange('Sheet1!A1').getValues()[0][0], '')
  })
  check('create: новая таблица в папке', () => {
    const folder = plain(w.handle('mkdir', { name: 'Таблицы' }))
    const data = plain(w.handle('create', { name: 'Новая', folderId: folder.id }))
    assert.equal(data.title, 'Новая')
    assert.ok(data.spreadsheetId)
    assert.ok(data.url)
  })
  check('addSheet: новый лист', () => {
    const data = plain(w.handle('addSheet', { spreadsheetId: 'ss1', title: 'Q1' }))
    assert.equal(data.title, 'Q1')
    assert.equal(w.ss1.getSheetByName('Q1').getName(), 'Q1')
  })
  check('docInfo: структура документа', () => {
    const data = plain(w.handle('docInfo', { documentId: 'doc1' }))
    assert.equal(data.title, 'Встреча')
    assert.equal(data.paragraphs, 2)
    assert.equal(data.tables, 1)
    assert.ok(data.words > 3)
  })
  check('docRead: текст документа', () => {
    const data = plain(w.handle('docRead', { documentId: 'doc1', maxChars: 20 }))
    assert.ok(data.text.indexOf('Привет') === 0)
    assert.equal(data.truncated, true)
    assert.equal(data.chars, 20)
  })
  check('docEdit: замена по всему документу', () => {
    const data = plain(w.handle('docEdit', {
      documentId: 'doc1',
      replacements: [{ find: '{{client}}', replace: 'ACME', matchCase: true }],
    }))
    assert.equal(data.total, 2)
    assert.equal(data.results[0].replaced, 2)
    assert.match(w.doc('doc1').body.getChild(0).getText(), /ACME/)
  })
  check('docAppend: блоки в конец', () => {
    const data = plain(w.handle('docAppend', {
      documentId: 'doc1',
      blocks: [
        { type: 'heading', text: 'Итоги', level: 1 },
        { type: 'paragraph', text: 'Текст' },
        { type: 'bullet', items: ['a', 'b'] },
        { type: 'table', rows: [['1', '2']] },
        { type: 'pageBreak' },
      ],
    }))
    assert.equal(data.appended, 6)
  })
  check('docCreate: новый документ с блоками', () => {
    const data = plain(w.handle('docCreate', { name: 'Договор', blocks: [{ type: 'paragraph', text: 'Раз' }] }))
    assert.equal(data.title, 'Договор')
    assert.equal(data.appended, 1)
  })
}

group('styleRead')
{
  const w = makeWorld()
  const s1 = sheetOf(w, w.ss1, 'Sheet1')

  check('styleRead: spreadsheetId обязателен', () => {
    expectFail(() => w.handle('styleRead', {}), 'BAD_REQUEST', /spreadsheetId/)
  })
  check('styleRead: range обязателен', () => {
    expectFail(() => w.handle('styleRead', { spreadsheetId: 'ss1' }), 'BAD_REQUEST', /range/)
  })
  check('styleRead: форма ответа и порядок матриц', () => {
    const data = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: 'Sheet1!A1:C2' }))
    assert.deepEqual(Object.keys(data), ['range', 'truncated', 'sheet', 'merges', 'style'])
    assert.equal(data.range, 'A1:C2')
    assert.equal(data.truncated, false)
    assert.deepEqual(Object.keys(data.sheet), ['title', 'tabColor', 'freezeRows', 'freezeColumns', 'gridlinesHidden'])
    assert.equal(data.sheet.title, 'Sheet1')
    assert.deepEqual(Object.keys(data.style), [
      'backgrounds', 'fontColors', 'fontFamilies', 'fontSizes', 'fontBolds', 'fontItalics',
      'fontUnderlines', 'fontStrikethroughs', 'horizontalAlignments', 'verticalAlignments',
      'wraps', 'numberFormats',
    ])
    assert.equal(data.style.backgrounds.length, 2)
    assert.equal(data.style.backgrounds[0].length, 3)
    assert.equal(data.style.fontSizes[0][0], 10)
  })
  check('styleRead: нормализация весов, курсива, линий, переноса', () => {
    Object.assign(s1.cell(1, 1), {
      background: '#eeeeee',
      fontColor: '#ff0000',
      fontFamily: 'Arial',
      fontSize: 11,
      fontWeight: 'bold',
      fontStyle: 'italic',
      fontLine: 'underline+line-through',
      hAlign: 'center',
      vAlign: 'middle',
      wrap: 'clip',
      numberFormat: '#,##0.00',
    })
    Object.assign(s1.cell(1, 2), {
      fontWeight: 'normal',
      fontStyle: 'normal',
      fontLine: 'none',
      hAlign: 'general',
      wrap: 'overflow',
    })
    Object.assign(s1.cell(2, 1), { background: '', fontColor: '', fontFamily: '', hAlign: '', numberFormat: '' })
    const data = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: 'Sheet1!A1:B2' }))
    assert.deepEqual(data.style.fontBolds, [[true, false], [false, false]])
    assert.deepEqual(data.style.fontItalics, [[true, false], [false, false]])
    assert.deepEqual(data.style.fontUnderlines, [[true, false], [false, false]])
    assert.deepEqual(data.style.fontStrikethroughs, [[true, false], [false, false]])
    assert.deepEqual(data.style.wraps, [['clip', 'overflow'], ['overflow', 'overflow']])
    assert.equal(data.style.backgrounds[0][0], '#eeeeee')
    assert.equal(data.style.backgrounds[1][0], null)
    assert.equal(data.style.fontColors[1][0], null)
    assert.equal(data.style.fontFamilies[1][0], null)
    assert.equal(data.style.horizontalAlignments[0][0], 'center')
    assert.equal(data.style.horizontalAlignments[0][1], 'general')
    assert.equal(data.style.horizontalAlignments[1][0], null)
    assert.equal(data.style.numberFormats[1][0], null)
    assert.equal(data.style.numberFormats[0][0], '#,##0.00')
    assert.equal(data.style.verticalAlignments[0][0], 'middle')
  })
  check('styleRead: по умолчанию 100×20 и truncated', () => {
    const data = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: 'Sheet1!A1:Z150' }))
    assert.equal(data.truncated, true)
    assert.equal(data.style.backgrounds.length, 100)
    assert.equal(data.style.backgrounds[0].length, 20)
  })
  check('styleRead: явные лимиты maxRows/maxColumns', () => {
    const data = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: 'Sheet1!A1:E5', maxRows: 2, maxColumns: 3 }))
    assert.equal(data.truncated, true)
    assert.equal(data.style.backgrounds.length, 2)
    assert.equal(data.style.backgrounds[0].length, 3)
  })
  check('styleRead: лимиты зажимаются, а не падают', () => {
    const data = plain(w.handle('styleRead', {
      spreadsheetId: 'ss1', range: 'Sheet1!A1:Z150', maxRows: 5000, maxColumns: 100,
    }))
    assert.equal(data.truncated, false)
    assert.equal(data.style.backgrounds.length, 150)
    assert.equal(data.style.backgrounds[0].length, 26)
  })
  check('styleRead: мелочь не обрезается', () => {
    const data = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: 'Sheet1!A1:C3' }))
    assert.equal(data.truncated, false)
    assert.equal(data.style.fontSizes.length, 3)
    assert.equal(data.style.fontSizes[0].length, 3)
  })
  check('styleRead: merges в абсолютных координатах и только пересекающиеся', () => {
    const s2 = sheetOf(w, w.ss1, 'График 2026')
    s2.addMerge({ row: 2, column: 2, numRows: 2, numColumns: 3 })
    s2.addMerge({ row: 50, column: 1, numRows: 1, numColumns: 2 })
    const inside = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: "'График 2026'!A1:E5" }))
    assert.deepEqual(inside.merges, [{ row: 2, column: 2, numRows: 2, numColumns: 3 }])
    const partial = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: "'График 2026'!C3:D4" }))
    assert.deepEqual(partial.merges, [{ row: 2, column: 2, numRows: 2, numColumns: 3 }])
    const none = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: "'График 2026'!F1:G2" }))
    assert.deepEqual(none.merges, [])
  })
  check('styleRead: вид листа (tabColor, заморозки, сетка)', () => {
    const s3 = sheetOf(w, w.ss1, 'Большой')
    s3.setTabColor('#ff0000')
    s3.setFrozenRows(2)
    s3.setFrozenColumns(1)
    s3.setHiddenGridlines(true)
    const data = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: "'Большой'!A1:B2" }))
    assert.deepEqual(data.sheet, {
      title: 'Большой',
      tabColor: '#ff0000',
      freezeRows: 2,
      freezeColumns: 1,
      gridlinesHidden: true,
    })
  })
  check('styleRead: откат на getWraps, если getWrapStrategies недоступен', () => {
    w.state.wrapStrategiesThrow = true
    mark(w, w.ss1, 'Sheet1', 4, 1, { wrap: 'wrap' })
    mark(w, w.ss1, 'Sheet1', 4, 2, { wrap: 'clip' })
    const data = plain(w.handle('styleRead', { spreadsheetId: 'ss1', range: 'Sheet1!A4:B4' }))
    assert.deepEqual(data.style.wraps, [['wrap', 'clip']])
    w.state.wrapStrategiesThrow = false
  })
}

group('styleApply')
{
  const w = makeWorld()
  const s1 = sheetOf(w, w.ss1, 'Sheet1')

  check('styleApply: style обязателен', () => {
    expectFail(() => w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A1' }), 'BAD_REQUEST', /style/)
  })
  check('styleApply: пустой style → BAD_REQUEST', () => {
    expectFail(() => w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A1', style: {} }), 'BAD_REQUEST', /ни одного поля/)
  })
  check('styleApply: неизвестный ключ назван в ошибке', () => {
    const err = expectFail(
      () => w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A1', style: { bord: true } }),
      'BAD_REQUEST',
      /bord/
    )
    assert.match(err.message, /background/)
  })
  check('styleApply: applied в каноническом порядке', () => {
    const style = {
      note: 'Итоги',
      numberFormat: 'number',
      wrap: 'wrap',
      verticalAlignment: 'middle',
      horizontalAlignment: 'center',
      strikethrough: true,
      underline: true,
      italic: true,
      bold: true,
      fontSize: 12,
      fontFamily: 'Arial',
      fontColor: '#ffffff',
      background: '#1f4e78',
    }
    const data = plain(w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A1:C1', style }))
    assert.equal(data.updatedRange, 'A1:C1')
    assert.deepEqual(data.applied, [
      'background', 'fontColor', 'fontFamily', 'fontSize', 'bold', 'italic',
      'underline', 'strikethrough', 'horizontalAlignment', 'verticalAlignment',
      'wrap', 'numberFormat', 'note',
    ])
  })
  check('styleApply: значения действительно применились ко всему диапазону', () => {
    const cell = s1.cell(1, 3)
    assert.equal(cell.background, '#1f4e78')
    assert.equal(cell.fontColor, '#ffffff')
    assert.equal(cell.fontFamily, 'Arial')
    assert.equal(cell.fontSize, 12)
    assert.equal(cell.fontWeight, 'bold')
    assert.equal(cell.fontStyle, 'italic')
    assert.equal(cell.fontLine, 'underline+line-through')
    assert.equal(cell.hAlign, 'center')
    assert.equal(cell.vAlign, 'middle')
    assert.equal(cell.wrap, 'wrap')
    assert.equal(cell.numberFormat, '#,##0.00')
    assert.equal(cell.note, 'Итоги')
    // Конец диапазона A1:C1 тоже получил оформление.
    assert.equal(s1.cell(1, 1).fontWeight, 'bold')
  })
  check('styleApply: значения и формулы не тронуты', () => {
    w.ss1.getRange('Sheet1!H1').setValues([['=1+1']])
    const data = plain(w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!H1', style: { bold: true } }))
    assert.equal(data.updatedRange, 'H1')
    assert.equal(s1.cell(1, 8).value, '=1+1')
    assert.equal(s1.cell(1, 8).fontWeight, 'bold')
  })
  const aliases = [
    ['number', '#,##0.00'],
    ['integer', '0'],
    ['currency', '#,##0.00 [$₽-ru-RU]'],
    ['percent', '0.0%'],
    ['date', 'dd.mm.yyyy'],
    ['datetime', 'dd.mm.yyyy hh:mm'],
    ['time', 'hh:mm'],
    ['text', '@'],
  ]
  for (const [alias, expected] of aliases) {
    check('styleApply: псевдоним numberFormat ' + alias, () => {
      w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!J1', style: { numberFormat: alias } })
      assert.equal(s1.cell(1, 10).numberFormat, expected)
    })
  }
  check('styleApply: свой формат числа принимается как есть', () => {
    w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!J1', style: { numberFormat: '0.000' } })
    assert.equal(s1.cell(1, 10).numberFormat, '0.000')
  })
  check('styleApply: null очищает background/fontColor/note', () => {
    Object.assign(s1.cell(11, 1), { background: '#123456', fontColor: '#654321', note: 'старое' })
    const data = plain(w.handle('styleApply', {
      spreadsheetId: 'ss1', range: 'Sheet1!A11', style: { background: null, fontColor: null, note: null },
    }))
    assert.deepEqual(data.applied, ['background', 'fontColor', 'note'])
    const cell = s1.cell(11, 1)
    assert.equal(cell.background, null)
    assert.equal(cell.fontColor, null)
    assert.equal(cell.note, null)
  })
  check('styleApply: null для неочищаемого поля → BAD_REQUEST', () => {
    expectFail(
      () => w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A1', style: { fontFamily: null } }),
      'BAD_REQUEST',
      /fontFamily/
    )
  })
  check('styleApply: неверные значения → BAD_REQUEST', () => {
    const bad = [
      { wrap: 'nowrap' },
      { horizontalAlignment: 'justify' },
      { verticalAlignment: 'center' },
      { bold: 'yes' },
      { fontSize: -3 },
      { background: 'zzz' },
      { fontSize: 0 },
      { note: {} },
    ]
    for (const style of bad) {
      expectFail(
        () => w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A1', style }),
        'BAD_REQUEST'
      )
    }
    expectFail(
      () => w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A1', style: 'bold' }),
      'BAD_REQUEST',
      /style/
    )
  })
  check('styleApply: цвет без «#» нормализуется', () => {
    w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!B20', style: { background: 'ff0000' } })
    assert.equal(s1.cell(20, 2).background, '#ff0000')
  })
  check('styleApply: только underline не сбрасывает зачёркивание', () => {
    mark(w, w.ss1, 'Sheet1', 21, 1, { fontLine: 'line-through' })
    w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A21', style: { underline: true } })
    assert.equal(s1.cell(21, 1).fontLine, 'underline+line-through')
  })
  check('styleApply: только strikethrough не сбрасывает подчёркивание', () => {
    mark(w, w.ss1, 'Sheet1', 22, 1, { fontLine: 'underline' })
    w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A22', style: { strikethrough: true } })
    assert.equal(s1.cell(22, 1).fontLine, 'underline+line-through')
  })
  check('styleApply: underline+strikethrough через одно значение fontLine', () => {
    w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A23', style: { underline: true, strikethrough: true } })
    assert.equal(s1.cell(23, 1).fontLine, 'underline+line-through')
  })
  check('styleApply: откат на underline, если сборка не знает комбинации', () => {
    w.state.rejectCombinedLines = true
    w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A24', style: { underline: true, strikethrough: true } })
    assert.equal(s1.cell(24, 1).fontLine, 'underline')
    w.state.rejectCombinedLines = false
  })
  check('styleApply: снятие underline и strikethrough → fontLine none', () => {
    mark(w, w.ss1, 'Sheet1', 25, 1, { fontLine: 'underline+line-through' })
    w.handle('styleApply', { spreadsheetId: 'ss1', range: 'Sheet1!A25', style: { underline: false, strikethrough: false } })
    assert.equal(s1.cell(25, 1).fontLine, 'none')
  })
  check('styleApply: применяется ко всему диапазону, updatedRange без имени листа', () => {
    const data = plain(w.handle('styleApply', {
      spreadsheetId: 'ss1', range: "'График 2026'!B2:D3", style: { italic: true },
    }))
    assert.equal(data.updatedRange, 'B2:D3')
    const s2 = sheetOf(w, w.ss1, 'График 2026')
    assert.equal(s2.cell(3, 4).fontStyle, 'italic')
  })
}

group('merge')
{
  const w = makeWorld()
  const s1 = sheetOf(w, w.ss1, 'Sheet1')

  check('merge: all + changed и повторный вызов changed:false', () => {
    const first = plain(w.handle('merge', { spreadsheetId: 'ss1', range: 'Sheet1!B2:D3', mode: 'all' }))
    assert.deepEqual(first, { range: 'B2:D3', mode: 'all', changed: true })
    assert.ok(s1.merges.some((m) => m.row === 2 && m.column === 2 && m.numRows === 2 && m.numColumns === 3))
    const second = plain(w.handle('merge', { spreadsheetId: 'ss1', range: 'Sheet1!B2:D3', mode: 'all' }))
    assert.equal(second.changed, false)
  })
  check('merge: across — по строкам', () => {
    const data = plain(w.handle('merge', { spreadsheetId: 'ss1', range: 'Sheet1!A10:D11', mode: 'across' }))
    assert.equal(data.changed, true)
    assert.ok(s1.merges.some((m) => m.row === 10 && m.column === 1 && m.numRows === 1 && m.numColumns === 4))
    assert.ok(s1.merges.some((m) => m.row === 11 && m.column === 1 && m.numRows === 1 && m.numColumns === 4))
  })
  check('merge: vertically — по столбцам', () => {
    const data = plain(w.handle('merge', { spreadsheetId: 'ss1', range: 'Sheet1!A20:B22', mode: 'vertically' }))
    assert.equal(data.changed, true)
    assert.ok(s1.merges.some((m) => m.row === 20 && m.column === 1 && m.numRows === 3 && m.numColumns === 1))
    assert.ok(s1.merges.some((m) => m.row === 20 && m.column === 2 && m.numRows === 3 && m.numColumns === 1))
  })
  check('merge: none разъединяет и повтор не меняет ничего', () => {
    const first = plain(w.handle('merge', { spreadsheetId: 'ss1', range: 'Sheet1!A20:B22', mode: 'none' }))
    assert.equal(first.changed, true)
    const second = plain(w.handle('merge', { spreadsheetId: 'ss1', range: 'Sheet1!A20:B22', mode: 'none' }))
    assert.equal(second.changed, false)
  })
  check('merge: mode обязателен и проверяется', () => {
    expectFail(() => w.handle('merge', { spreadsheetId: 'ss1', range: 'Sheet1!A1' }), 'BAD_REQUEST', /mode/)
    expectFail(() => w.handle('merge', { spreadsheetId: 'ss1', range: 'Sheet1!A1', mode: 'sideways' }), 'BAD_REQUEST', /sideways/)
  })
  check('merge: одна ячейка не вызывает merge()', () => {
    const before = w.stats.calls.merge || 0
    const data = plain(w.handle('merge', { spreadsheetId: 'ss1', range: 'Sheet1!Z1', mode: 'all' }))
    assert.equal(data.changed, false)
    assert.equal((w.stats.calls.merge || 0) - before, 0)
  })
}

group('dimensions')
{
  const w = makeWorld()
  const s1 = sheetOf(w, w.ss1, 'Sheet1')

  check('dimensions: ширина столбца и fit:true', () => {
    const data = plain(w.handle('dimensions', {
      spreadsheetId: 'ss1',
      sheetName: 'Sheet1',
      columns: [{ index: 1, width: 140 }, { index: 2, fit: true }],
    }))
    assert.deepEqual(data, { sheet: 'Sheet1', columns: [{ index: 1, width: 140 }, { index: 2, width: 123 }], rows: [] })
    assert.equal(s1.getColumnWidth(1), 140)
    assert.equal(w.stats.calls.setColumnWidth >= 1, true)
    assert.equal(w.stats.calls.autoResizeColumn >= 1, true)
  })
  check('dimensions: высота строки и fit через autoResizeRows', () => {
    const data = plain(w.handle('dimensions', {
      spreadsheetId: 'ss1',
      columns: [],
      rows: [{ index: 1, height: 40 }, { index: 3, fit: true }],
    }))
    assert.deepEqual(data, { sheet: 'Sheet1', columns: [], rows: [{ index: 1, height: 40 }, { index: 3, height: 33 }] })
    assert.equal(w.stats.calls.autoResizeRows >= 1, true)
  })
  check('dimensions: sheetName по умолчанию — первый лист', () => {
    const data = plain(w.handle('dimensions', { spreadsheetId: 'ss2', columns: [{ index: 1, width: 90 }] }))
    assert.equal(data.sheet, 'Данные')
  })
  check('dimensions: имя листа с пробелом и кириллицей', () => {
    const data = plain(w.handle('dimensions', {
      spreadsheetId: 'ss1', sheetName: 'График 2026', columns: [{ index: 3, width: 55 }],
    }))
    assert.equal(data.sheet, 'График 2026')
    assert.equal(sheetOf(w, w.ss1, 'График 2026').getColumnWidth(3), 55)
  })
  check('dimensions: index вне листа → BAD_REQUEST', () => {
    expectFail(
      () => w.handle('dimensions', { spreadsheetId: 'ss1', columns: [{ index: 27, width: 10 }] }),
      'BAD_REQUEST',
      /27/
    )
    expectFail(
      () => w.handle('dimensions', { spreadsheetId: 'ss1', rows: [{ index: 0, height: 10 }] }),
      'BAD_REQUEST'
    )
  })
  check('dimensions: больше 200 записей → BAD_REQUEST', () => {
    const many = []
    for (let i = 0; i < 201; i++) many.push({ index: 1, width: 10 })
    expectFail(
      () => w.handle('dimensions', { spreadsheetId: 'ss1', columns: many }),
      'BAD_REQUEST',
      /200/
    )
  })
  check('dimensions: без width/fit → BAD_REQUEST', () => {
    expectFail(
      () => w.handle('dimensions', { spreadsheetId: 'ss1', columns: [{ index: 1 }] }),
      'BAD_REQUEST',
      /width/
    )
  })
  check('dimensions: пустой запрос → BAD_REQUEST', () => {
    expectFail(() => w.handle('dimensions', { spreadsheetId: 'ss1' }), 'BAD_REQUEST', /columns или rows/)
    expectFail(() => w.handle('dimensions', { spreadsheetId: 'ss1', columns: [] }), 'BAD_REQUEST')
  })
}

group('copyStyle')
{
  const w = makeWorld()
  const s1 = sheetOf(w, w.ss1, 'Sheet1')
  const s2 = sheetOf(w, w.ss2, 'Данные')

  Object.assign(s1.cell(1, 1), {
    background: '#1f4e78', fontColor: '#ffffff', fontWeight: 'bold', fontSize: 14,
    fontLine: 'underline', hAlign: 'center', numberFormat: '#,##0.00',
  })
  Object.assign(s1.cell(1, 2), { background: '#eeeeee', fontStyle: 'italic', wrap: 'wrap' })
  Object.assign(s1.cell(2, 1), { fontWeight: 'bold' })
  Object.assign(s1.cell(2, 2), { vAlign: 'top' })

  // Тот же образец кладём во вторую таблицу — источник для readAndApply.
  Object.assign(s2.cell(1, 1), {
    background: '#1f4e78', fontColor: '#ffffff', fontWeight: 'bold', fontSize: 14,
    fontLine: 'underline', hAlign: 'center', numberFormat: '#,##0.00',
  })
  Object.assign(s2.cell(1, 2), { background: '#eeeeee', fontStyle: 'italic', wrap: 'wrap' })
  Object.assign(s2.cell(2, 1), { fontWeight: 'bold' })
  Object.assign(s2.cell(2, 2), { vAlign: 'top' })

  check('copyStyle: copyTo внутри одной таблицы', () => {
    const data = plain(w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceRange: 'Sheet1!A1:B2',
      targetRange: 'Sheet1!D1:E2',
    }))
    assert.deepEqual(data, { mode: 'copyTo', sourceRange: 'A1:B2', targetRange: 'D1:E2', cells: 4 })
    assert.equal(s1.cell(1, 4).background, '#1f4e78')
    assert.equal(s1.cell(1, 5).background, '#eeeeee')
    assert.equal(s1.cell(2, 5).vAlign, 'top')
    assert.equal(w.stats.calls.copyTo >= 1, true)
  })
  check('copyStyle: несовпадение размеров в copyTo → BAD_REQUEST с обоими размерами', () => {
    const err = expectFail(
      () => w.handle('copyStyle', {
        spreadsheetId: 'ss1',
        sourceRange: 'Sheet1!A1:B2',
        targetRange: 'Sheet1!D1:F2',
      }),
      'BAD_REQUEST'
    )
    assert.match(err.message, /2×2/)
    assert.match(err.message, /2×3/)
    assert.match(err.message, /A1:B2/)
    assert.match(err.message, /D1:F2/)
  })
  check('copyStyle: sourceSpreadsheetId, равный spreadsheetId, — тоже copyTo', () => {
    const data = plain(w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceSpreadsheetId: 'ss1',
      sourceRange: 'Sheet1!A1:B2',
      targetRange: 'Sheet1!G1:H2',
    }))
    assert.equal(data.mode, 'copyTo')
  })
  check('copyStyle: разные таблицы → readAndApply', () => {
    const data = plain(w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceSpreadsheetId: 'ss2',
      sourceRange: 'Данные!A1:B2',
      targetRange: 'Sheet1!J1:K2',
    }))
    assert.deepEqual(data, { mode: 'readAndApply', sourceRange: 'A1:B2', targetRange: 'J1:K2', cells: 4 })
    assert.equal(s1.cell(1, 10).background, '#1f4e78')
    assert.equal(s1.cell(1, 11).background, '#eeeeee')
    assert.equal(s1.cell(1, 10).fontWeight, 'bold')
    assert.equal(s1.cell(2, 11).vAlign, 'top')
    assert.equal(s1.cell(1, 10).numberFormat, '#,##0.00')
  })
  check('copyStyle: readAndApply не переносит заметки', () => {
    mark(w, w.ss2, 'Данные', 5, 1, { note: 'заметка источника' })
    w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceSpreadsheetId: 'ss2',
      sourceRange: 'Данные!A5',
      targetRange: 'Sheet1!M20',
    })
    assert.equal(s1.cell(20, 13).note, null)
  })
  check('copyStyle: readAndApply переносит ширины столбцов', () => {
    const source = sheetOf(w, w.ss2, 'Данные')
    source.setColumnWidth(1, 140)
    source.setColumnWidth(2, 150)
    w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceSpreadsheetId: 'ss2',
      sourceRange: 'Данные!A1:B2',
      targetRange: 'Sheet1!P1:Q2',
    })
    assert.equal(s1.getColumnWidth(16), 140)
    assert.equal(s1.getColumnWidth(17), 150)
  })
  check('copyStyle: readAndApply переносит слияния со смещением', () => {
    const source = sheetOf(w, w.ss2, 'Данные')
    source.addMerge({ row: 2, column: 2, numRows: 1, numColumns: 2 })
    source.addMerge({ row: 3, column: 3, numRows: 1, numColumns: 2 })
    w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceSpreadsheetId: 'ss2',
      sourceRange: 'Данные!B2:D4',
      targetRange: 'Sheet1!B10:D12',
    })
    const merges = s1.merges.map(plain)
    assert.ok(
      merges.some((m) => m.row === 10 && m.column === 2 && m.numRows === 1 && m.numColumns === 2),
      JSON.stringify(merges)
    )
    assert.ok(
      merges.some((m) => m.row === 11 && m.column === 3 && m.numRows === 1 && m.numColumns === 2),
      JSON.stringify(merges)
    )
  })
  check('copyStyle: readAndApply тайлит источник при других размерах', () => {
    const source = sheetOf(w, w.ss2, 'Данные')
    Object.assign(source.cell(1, 1), { background: '#ff0000' })
    Object.assign(source.cell(1, 2), { background: '#00ff00' })
    w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceSpreadsheetId: 'ss2',
      sourceRange: 'Данные!A1:B1',
      targetRange: 'Sheet1!A30:B32',
    })
    assert.equal(s1.cell(30, 1).background, '#ff0000')
    assert.equal(s1.cell(30, 2).background, '#00ff00')
    assert.equal(s1.cell(31, 1).background, '#ff0000')
    assert.equal(s1.cell(32, 2).background, '#00ff00')
  })
  check('copyStyle: выравнивание general не выставляется на приёмнике', () => {
    Object.assign(s1.cell(40, 1), { hAlign: 'right' })
    Object.assign(sheetOf(w, w.ss2, 'Данные').cell(1, 1), { hAlign: 'general' })
    w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceSpreadsheetId: 'ss2',
      sourceRange: 'Данные!A1',
      targetRange: 'Sheet1!A40',
    })
    assert.equal(s1.cell(40, 1).hAlign, 'right')
  })
  check('copyStyle: однородные 200×50 — один блок, без десятков тысяч вызовов', () => {
    const bigSource = sheetOf(w, w.ss2, 'Большой')
    const bigTarget = sheetOf(w, w.ss1, 'Большой')
    for (let r = 1; r <= 200; r++) {
      for (let c = 1; c <= 50; c++) {
        Object.assign(bigSource.cell(r, c), { background: '#abcdef', fontWeight: 'bold' })
      }
    }
    const before = w.stats.total
    const beforeBackground = w.stats.calls.setBackground || 0
    const data = plain(w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceSpreadsheetId: 'ss2',
      sourceRange: "'Большой'!A1:AX200",
      targetRange: "'Большой'!B1:AY200",
    }))
    const used = w.stats.total - before
    assert.equal(data.mode, 'readAndApply')
    assert.equal(data.cells, 10000)
    assert.equal(bigTarget.cell(200, 51).background, '#abcdef')
    assert.equal(bigTarget.cell(200, 51).fontWeight, 'bold')
    assert.ok(used < 100, 'вызовов сеттеров: ' + used)
    assert.equal(
      (w.stats.calls.setBackground || 0) - beforeBackground,
      1,
      'setBackground должен быть один на блок'
    )
  })
  check('copyStyle: полосатый источник склеивается в блоки по столбцам', () => {
    const bigSource = sheetOf(w, w.ss2, 'Большой')
    for (let c = 1; c <= 10; c++) {
      bigSource.cell(250, c).background = c % 2 === 0 ? '#111111' : '#222222'
    }
    const before = w.stats.total
    w.handle('copyStyle', {
      spreadsheetId: 'ss1',
      sourceSpreadsheetId: 'ss2',
      sourceRange: "'Большой'!A250:J260",
      targetRange: "'Большой'!A250:J260",
    })
    const used = w.stats.total - before
    assert.ok(used < 200, 'вызовов сеттеров: ' + used)
  })
  check('copyStyle: сверхпёстрый источник → LIMIT', () => {
    const bigSource = sheetOf(w, w.ss2, 'Большой')
    for (let r = 1; r <= 60; r++) {
      for (let c = 1; c <= 60; c++) {
        bigSource.cell(r, c).background = (r + c) % 2 === 0 ? '#000001' : '#000002'
      }
    }
    expectFail(
      () => w.handle('copyStyle', {
        spreadsheetId: 'ss1',
        sourceSpreadsheetId: 'ss2',
        sourceRange: "'Большой'!A1:BH60",
        targetRange: "'Большой'!A1:BH60",
      }),
      'LIMIT'
    )
  })
}

group('sheetFormat')
{
  const w = makeWorld()
  const s1 = sheetOf(w, w.ss1, 'Sheet1')

  check('sheetFormat: без параметров — эхо текущих значений', () => {
    const data = plain(w.handle('sheetFormat', { spreadsheetId: 'ss1' }))
    assert.deepEqual(data, {
      sheet: 'Sheet1',
      tabColor: null,
      freezeRows: 0,
      freezeColumns: 0,
      gridlinesHidden: false,
    })
  })
  check('sheetFormat: tabColor ставится и снимается', () => {
    const set = plain(w.handle('sheetFormat', { spreadsheetId: 'ss1', tabColor: '#1f4e78' }))
    assert.equal(set.tabColor, '#1f4e78')
    assert.equal(s1.getTabColor(), '#1f4e78')
    const cleared = plain(w.handle('sheetFormat', { spreadsheetId: 'ss1', tabColor: null }))
    assert.equal(cleared.tabColor, null)
    assert.equal(s1.getTabColor(), null)
  })
  check('sheetFormat: заморозки ставятся и снимаются нулём', () => {
    const set = plain(w.handle('sheetFormat', { spreadsheetId: 'ss1', freezeRows: 2, freezeColumns: 1 }))
    assert.equal(set.freezeRows, 2)
    assert.equal(set.freezeColumns, 1)
    assert.equal(s1.getFrozenRows(), 2)
    assert.equal(s1.getFrozenColumns(), 1)
    const cleared = plain(w.handle('sheetFormat', { spreadsheetId: 'ss1', freezeRows: 0, freezeColumns: 0 }))
    assert.equal(cleared.freezeRows, 0)
    assert.equal(cleared.freezeColumns, 0)
  })
  check('sheetFormat: сетка скрывается и показывается', () => {
    const hidden = plain(w.handle('sheetFormat', { spreadsheetId: 'ss1', gridlinesHidden: true }))
    assert.equal(hidden.gridlinesHidden, true)
    assert.equal(s1.hasHiddenGridlines(), true)
    const shown = plain(w.handle('sheetFormat', { spreadsheetId: 'ss1', gridlinesHidden: false }))
    assert.equal(shown.gridlinesHidden, false)
  })
  check('sheetFormat: опущенные поля не меняются', () => {
    w.handle('sheetFormat', { spreadsheetId: 'ss1', tabColor: '#112233', freezeRows: 1 })
    const data = plain(w.handle('sheetFormat', { spreadsheetId: 'ss1', gridlinesHidden: true }))
    assert.equal(data.tabColor, '#112233')
    assert.equal(data.freezeRows, 1)
  })
  check('sheetFormat: имя листа и эхо его названия', () => {
    const data = plain(w.handle('sheetFormat', { spreadsheetId: 'ss1', sheetName: 'График 2026', tabColor: '#00ff00' }))
    assert.equal(data.sheet, 'График 2026')
    assert.equal(sheetOf(w, w.ss1, 'График 2026').getTabColor(), '#00ff00')
  })
  check('sheetFormat: неверный цвет и заморозка больше листа → BAD_REQUEST', () => {
    expectFail(() => w.handle('sheetFormat', { spreadsheetId: 'ss1', tabColor: 'not-a-color' }), 'BAD_REQUEST', /tabColor/)
    expectFail(() => w.handle('sheetFormat', { spreadsheetId: 'ss1', freezeRows: 1001 }), 'BAD_REQUEST', /freezeRows/)
    expectFail(() => w.handle('sheetFormat', { spreadsheetId: 'ss1', freezeColumns: 27 }), 'BAD_REQUEST', /freezeColumns/)
    expectFail(() => w.handle('sheetFormat', { spreadsheetId: 'ss1', tabColor: null, gridlinesHidden: 'yes' }), 'BAD_REQUEST', /gridlinesHidden/)
    expectFail(() => w.handle('sheetFormat', { spreadsheetId: 'ss1', freezeRows: -1 }), 'BAD_REQUEST', /freezeRows/)
  })
}

group('selftest.gs и сквозной вызов')
{
  const w = makeWorld()
  check('selftest: все проверки прошли, включая шесть действий оформления', () => {
    const report = w.selftest()
    assert.match(report, /ИТОГ: всё связано/)
    assert.equal((report.match(/ОШИБКА/g) || []).length, 0, report)
    for (const action of ['styleRead', 'styleApply', 'merge', 'dimensions', 'copyStyle', 'sheetFormat']) {
      assert.match(report, new RegExp(action + ': OK'))
    }
    assert.match(report, /drive\/sheets\/docs\/format = true\/true\/true\/true/)
  })
  check('doPost: styleRead проходит через конверт с токеном', () => {
    w.ss1.getRange('Sheet1!A1:B2').setValues([['x', 'y'], [1, 2]])
    const payload = JSON.parse(w.doPost({
      token: TOKEN_VALUE,
      action: 'styleRead',
      params: { spreadsheetId: 'ss1', range: 'Sheet1!A1:B2' },
    }).getContent())
    assert.equal(payload.ok, true)
    assert.equal(payload.data.range, 'A1:B2')
    assert.equal(payload.data.style.backgrounds.length, 2)
  })
  check('doPost: styleApply с опечаткой → ok:false BAD_REQUEST', () => {
    const payload = JSON.parse(w.doPost({
      token: TOKEN_VALUE,
      action: 'styleApply',
      params: { spreadsheetId: 'ss1', range: 'Sheet1!A1', style: { fontColour: '#fff' } },
    }).getContent())
    assert.equal(payload.ok, false)
    assert.equal(payload.code, 'BAD_REQUEST')
    assert.match(payload.error, /fontColour/)
  })
}

console.log('\n' + '─'.repeat(60))
console.log('Проверок: ' + checks + ', провалено: ' + failures.length)
if (failures.length) {
  console.log('\nПровалы:')
  for (const failure of failures) console.log(' • ' + failure.name + '\n   ' + String((failure.err && failure.err.stack) || failure.err))
  process.exit(1)
}
console.log('ВСЕ ПРОВЕРКИ ПРОЙДЕНЫ')
