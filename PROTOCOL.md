# Bridge protocol (v2)

The contract between the **DSH plugin** (client) and the **Google Apps Script
web app** (server). Any implementation that honours this document is
interchangeable: the client never parses Google responses directly.

```
DSH host process
  └── dsh-googledrive host plugin (index.js)
        └── HTTPS POST application/json
              └── Google Apps Script Web App (Code.gs)
                    └── DriveApp / SpreadsheetApp / DocumentApp
```

## Transport

- One endpoint: the deployed script URL, which always ends in `/exec`.
- Method: `POST`.
- Request body: `{"token": "<shared secret>", "action": "<name>", "params": {…}}`.
- Response body: `{"ok": true, "data": {…}}` or `{"ok": false, "error": "<message>"}`.
- Every response is JSON with `Content-Type: application/json`. A login page or
  HTML body instead of JSON means the deployment is private or the URL is not
  `/exec`; the client reports this explicitly.
- Apps Script always answers `HTTP 200` for handled requests; errors travel in
  the `ok:false` envelope, not in the status line. The client must therefore
  parse the body even on a nominal success status.
- Cold starts cost 1–3 s. The client uses a generous timeout (default 180 s).

## Envelope rules

| Field | Type | Notes |
|---|---|---|
| `token` | string | Compared byte-for-byte with the script constant. Mismatch → `ok:false, error:"invalid token"`. |
| `action` | string | One of the actions below. Unknown → `ok:false`. |
| `params` | object | Optional; defaults to `{}`. |
| `data` | any JSON | Action result, only when `ok:true`. |
| `error` | string | Human-readable, only when `ok:false`. |
| `code` | string | Optional machine code, e.g. `NOT_FOUND`, `TOKEN`, `LIMIT`. |

## Response limits

- A single response must stay under **20 MB** so the JSON envelope survives
  Apps Script's response cap. `download`/`exportFile` refuse larger payloads and
  report `code: "TOO_LARGE"` instead of truncating.
- Text reads are capped by the caller (`maxChars`), never silently dropped
  without the `truncated` flag.

## Actions

### `ping`

Connectivity and identity check. Reports `version` (the script's own version) and
`capabilities`, so a client can tell what the deployed half supports before calling
an action that may not exist there.

```jsonc
{} // params
// → data
{ "version": "3.0.0", "account": "me@example.com", "timezone": "Europe/Minsk",
  "time": "2026-01-01T00:00:00.000Z",
  "capabilities": { "drive": true, "sheets": true, "docs": true, "format": true, "manage": true } }
```

ormat means the formatting actions from «Sheets: оформление» are available; manage means tab and file renaming, tab deletion and duplication («Sheets: управление листами», «Drive: переименование»).
A script older than 3.0.0 reports `format: false` (or omits it); clients must treat
a missing flag as unsupported and say so instead of firing an unknown action.

### Drive: browsing

`tree` — folders and files below a folder.

```jsonc
{ "folderId": "…?", "depth": 2, "limit": 300 }
// → { "root": { "id": "…", "name": "…" },
//     "depth": 2, "truncated": false,
//     "items": [ { "kind": "file"|"folder", "id": "…", "name": "…",
//                  "path": "/My Drive/A/B", "mimeType": "…", "size": 0,
//                  "updated": "ISO", "exportedAs": "docx"|null, "url": "…" } ] }
```

`depth` is 1–5 (default 2), `limit` 1–1000 (default 300). Omitted `folderId`
means the account's My Drive root. `path` is a display convenience and may be
relative to the requested root rather than absolute.

`find` — search by title substring.

```jsonc
{ "query": "report", "limit": 30, "mimeType": "application/vnd.google-apps.document" }
// → { "query": "report", "files": [ …same item shape as tree… ] }
```

`limit` 1–100 (default 30). `mimeType` is optional and, when present, adds an
exact MIME filter. The query must be sanitised before it reaches
`DriveApp.searchFiles` (strip `'`, `"`, `\`).

### Drive: single file

`download` — fetch bytes, exporting Google-native files.

```jsonc
{ "fileId": "…", "maxBytes": 15728640 }
// → { "id": "…", "name": "…", "mimeType": "application/vnd…sheet",
//     "exportedAs": "xlsx"|null, "size": 12345, "updated": "ISO",
//     "base64": "…" }
```

Export map (Google MIME → format). Native files are exported through the Drive
REST endpoint — `File.getAs()` cannot produce OOXML at all, so it is not used:

| Source | `exportedAs` | MIME |
|---|---|---|
| `…google-apps.spreadsheet` | `xlsx` | `…spreadsheetml.sheet` |
| `…google-apps.document` | `docx` | `…wordprocessingml.document` |
| `…google-apps.presentation` | `pptx` | `…presentationml.presentation` |
| `…google-apps.drawing` | `png` | `image/png` |
| `…google-apps.script` | `json` | `application/vnd.google-apps.script+json` |

`maxBytes` 1..40 MiB, default 15 MiB. Exceeding it → `code:"TOO_LARGE"`.

`exportFile` — same envelope, explicit target format.

```jsonc
{ "fileId": "…", "format": "pdf", "maxBytes": 15728640 }
```

Allowed `format` **depends on the source type**; an unsupported pair returns
`code:"EXPORT"` listing what is allowed, without contacting Google:

| Source | allowed `format` |
|---|---|
| Google Docs | `pdf`, `docx`, `txt`, `md`, `html` |
| Google Sheets | `pdf`, `xlsx`, `csv` |
| Google Slides | `pdf`, `pptx`, `txt` |
| Google Drawings | `pdf` |
| ordinary binary file | any, if it already matches that format; otherwise `EXPORT` |

A non-native file already in the requested format is returned as-is with
`exportedAs: null`.

`upload` — write local bytes into Drive.

```jsonc
{ "name": "report.docx", "parentId": "…?", "mimeType": "…?",
  "base64": "…", "overwrite": true }
// → { "id": "…", "name": "…", "url": "…", "size": 12345,
//     "created": false, "replaced": true, "replacedId": "…" }
```

With `overwrite: true` an existing file with the same name in `parentId` is
**replaced by a new file and trashed**, so the returned `id` differs from
`replacedId`. This is deliberate: `DriveApp` cannot rewrite bytes in place
without the advanced Drive service, which needs a second manual setup step. The
consequence — links to the replaced file stop working and sharing is not
inherited — is a documented limitation, not a bug. Without `overwrite` a new
file is always created (`created: true`, `replaced: false`, `replacedId: null`).
`parentId` omitted → My Drive root.

`mkdir`, `move`, `trash`

```jsonc
{ "name": "Reports", "parentId": "…?" }        // mkdir → { id, name, parentId, created, url }
{ "fileId": "…", "folderId": "…" }             // move  → { id, name, folderId, folderName }
{ "fileId": "…" }                              // trash → { id, trashed: true }
```

`mkdir` is idempotent: an existing child folder with that name is returned with
`created: false`.

### Sheets

`list` — spreadsheets visible to the account.

```jsonc
{ "folderId": "…?", "limit": 50 }
// → { "files": [ { id, name, url, updated } ], "folder": { id, name }? }
```

`metadata`

```jsonc
{ "spreadsheetId": "…" }
// → { "spreadsheetId": "…", "title": "…", "url": "…",
//     "sheets": [ { "sheetId": 0, "title": "Sheet1", "index": 0,
//                   "rows": 1000, "columns": 26 } ] }
```

`get` / `batchGet` — read values.

```jsonc
{ "spreadsheetId": "…", "range": "Sheet1!A1:D20",
  "maxRows": 200, "maxColumns": 30 }
// → { "range": "Sheet1!A1:D20", "rows": 20, "columns": 4,
//     "truncated": false, "values": [[…]] }
```

`batchGet` takes `ranges: string[]` (1–20) and returns an **array** of the `get`
shape. Defaults: `maxRows` 200 (cap 5000), `maxColumns` 30 (cap 100).

`update` — write a matrix from an anchor cell.

```jsonc
{ "spreadsheetId": "…", "range": "Sheet1!B2", "values": [[1, "x"]] }
// → { "updatedRange": "Sheet1!B2:C3", "rows": 2, "columns": 2 }
```

Rows must be rectangular after normalisation: shorter rows are padded with `""`.
Strings beginning with `=` are written as formulas.

`append` — append after the last non-empty row.

```jsonc
{ "spreadsheetId": "…", "sheetName": "Sheet1", "values": [[1, 2]] }
// → { "sheet": "Sheet1", "appendedRows": 1, "startRow": 43 }
```

Rows are inserted when the sheet's grid is exhausted.

`clear` — clear contents, keep formatting.

```jsonc
{ "spreadsheetId": "…", "range": "Sheet1!A2:C100" }
// → { "cleared": "Sheet1!A2:C100" }
```

`create` — new spreadsheet, optionally filed.

```jsonc
{ "name": "Budget", "folderId": "…?" }
// → { "spreadsheetId": "…", "title": "Budget", "url": "…" }
```

`addSheet`

```jsonc
{ "spreadsheetId": "…", "title": "Q1" }
// → { "sheetId": 123, "title": "Q1" }
```

### Sheets: оформление (v3)

Formatting actions, added in script version 3.0.0. They never touch values or
formulas — applying formatting to a range leaves its contents intact.

All of them address a sheet through an A1 range, so `'График 2026'!B2:F40` works
where a tab name contains spaces or Cyrillic. Every colour is a hex string
`#rrggbb`; `null` clears the property.

#### `styleRead` — what the range looks like now

Read this before replicating a layout, and before applying formatting to a range
whose current look must be preserved.

```jsonc
{ "spreadsheetId": "…", "range": "Sheet1!A1:C10", "maxRows": 100, "maxColumns": 20 }
// → { "range": "A1:C10",
//     "truncated": false,
//     "sheet": { "title": "Sheet1", "tabColor": "#ffffff"|null,
//                "freezeRows": 1, "freezeColumns": 0, "gridlinesHidden": false },
//     "merges": [ { "row": 1, "column": 1, "numRows": 1, "numColumns": 3 } ],
//     "style": {
//       "backgrounds": [["#eeeeee", null, …], …],
//       "fontColors":  [[…]],
//       "fontFamilies":[[…]],
//       "fontSizes":   [[11, 11, …]],
//       "fontBolds":   [[true, false, …]],
//       "fontItalics": [[…]],
//       "fontUnderlines": [[…]],
//       "fontStrikethroughs": [[…]],
//       "horizontalAlignments": [["left", "center", …]],
//       "verticalAlignments":   [["top", "middle", "bottom", …]],
//       "wraps": [["overflow", "wrap", "clip", …]],
//       "numberFormats": [["#,##0.00", "dd.mm.yyyy", …]]
//     } }
```

Matrices are shaped like `values` from `get`. Caps: `maxRows` 1–1000 (default 100),
`maxColumns` 1–50 (default 20); exceeding them sets `truncated: true` rather than
failing. `merges` uses absolute 1-based sheet coordinates and lists only merges that
intersect the requested range.

Two honest notes about what Google actually reports, both verified against a live
account:

- **`horizontalAlignments` is `null` for automatic alignment.** Google returns
  `general`, `general-left` or `general-right` for cells whose alignment was never
  set explicitly. Those strings cannot be applied back through `styleApply`, so the
  bridge normalises them to `null`; a client copying formatting therefore does not
  try to "set general". Explicit values stay as `left`, `center`, `right`.
- **Defaults come back as real values.** A cell that was never formatted reports
  `backgrounds: "#ffffff"`, `fontFamilies: "arial,sans,sans-serif"`,
  `verticalAlignments: "bottom"`, `wraps: "overflow"` and
  `numberFormats: "0.###############"`. These are defaults, not styling decisions.
  Applying them back is harmless (the look does not change), but a caller that wants
  to know whether something *was* styled should compare against these values rather
  than expecting `null`. `null` appears only where Apps Script itself returns an
  empty value, such as an unset `tabColor`.

#### `styleApply` — set the look

```jsonc
{ "spreadsheetId": "…", "range": "Sheet1!A1:C1",
  "style": {
    "background": "#1f4e78", "fontColor": "#ffffff",
    "fontFamily": "Arial", "fontSize": 12,
    "bold": true, "italic": false, "underline": false, "strikethrough": false,
    "horizontalAlignment": "center", "verticalAlignment": "middle",
    "wrap": "wrap", "numberFormat": "#,##0.00", "note": "Итоги за квартал"
  } }
// → { "updatedRange": "A1:C1", "applied": ["background","fontColor","bold",…] }
```

Every field is optional and applies to the whole range. Accepted values:

| Field | Values |
|---|---|
| `horizontalAlignment` | `left`, `center`, `right` |
| `verticalAlignment` | `top`, `middle`, `bottom` |
| `wrap` | `wrap` (перенос), `clip` (обрезать), `overflow` (переполнение) |
| `numberFormat` | любой формат Sheets (`#,##0.00`, `dd.mm.yyyy`, `0.0%`) или псевдоним: `number`, `integer`, `currency`, `percent`, `date`, `datetime`, `time`, `text` |

`applied` lists the fields actually sent, so the caller can tell an ignored
mis-spelled key from an applied one.

#### `merge` — объединение ячеек

```jsonc
{ "spreadsheetId": "…", "range": "Sheet1!A1:C1", "mode": "all" }
// → { "range": "A1:C1", "mode": "all", "changed": true }
```

`mode`: `all` (все ячейки), `across` (по строкам), `vertically` (по столбцам),
`none` (разъединить). Merging keeps the top-left value, as Google does.

`changed` reports whether the merge state actually differs after the call: merging
a range that is already merged (or splitting one that is not) returns `false`. It
is not an error — it means the document already looked the way the caller asked.

#### `dimensions` — ширина столбцов и высота строк

```jsonc
{ "spreadsheetId": "…", "sheetName": "Sheet1",
  "columns": [ { "index": 1, "width": 140 }, { "index": 2, "fit": true } ],
  "rows":    [ { "index": 1, "height": 40 } ] }
// → { "sheet": "Sheet1",
//     "columns": [ { "index": 1, "width": 140 }, { "index": 2, "width": 96 } ],
//     "rows":    [ { "index": 1, "height": 40 } ] }
```

`index` is 1-based. `width`/`height` are pixels; `fit: true` подгоняет под
содержимое (для столбца — autoResizeColumn, для строки — autoResizeRows).
`sheetName` optional, defaults to the first tab. Max 200 entries per list.

#### `copyStyle` — оформление по образцу

The workflow this exists for: «сделай как в прошлом месяце».

```jsonc
{ "spreadsheetId": "…", "sourceRange": "Sheet1!B2:F40",
  "targetRange": "Sheet1!B42:F80",
  "sourceSpreadsheetId": "…?" }
// → { "mode": "copyTo", "sourceRange": "B2:F40", "targetRange": "B42:F80", "cells": 195 }
```

Two modes, and the response names which one ran:

- **`copyTo`** — both ranges are in the same spreadsheet (no
  `sourceSpreadsheetId`, or it equals `spreadsheetId`). Uses Google's own
  `copyTo(…, PASTE_FORMAT)`, so borders, merges, number formats, conditional
  formatting and data validation arrive exactly.
- **`readAndApply`** — the source lives in another spreadsheet. The server reads
  the style with the `styleRead` rules and re-applies it with `styleApply`,
  including merges and column widths. This is faithful for colours, fonts,
  alignment, number formats and merges; conditional formatting, data validation
  and notes are not carried across files.

The source and target ranges may differ in size: `copyTo` requires equal
dimensions and fails with `BAD_REQUEST` otherwise, while `readAndApply` applies
the source's law to the target's extent.

#### `sheetFormat` — оформление листа целиком

```jsonc
{ "spreadsheetId": "…", "sheetName": "Sheet1",
  "tabColor": "#1f4e78", "freezeRows": 1, "freezeColumns": 2, "gridlinesHidden": false }
// → { "sheet": "Sheet1", "tabColor": "#1f4e78",
//     "freezeRows": 1, "freezeColumns": 2, "gridlinesHidden": false }
```

`tabColor`: hex or `null` to clear. `freezeRows`/`freezeColumns`: 0 unfreezes.
Omitted fields are left unchanged and echoed back as they are.

### Sheets: управление листами (v3)

Added with `format` in script 3.0.0 and reported as `capabilities.manage`. Every
action addresses a tab either by `sheetName` or by `sheetId`; supplying both is
allowed and `sheetId` wins.

#### `renameSheet`

```jsonc
{ "spreadsheetId": "…", "sheetName": "Лист1", "newName": "Январь" }
// → { "sheetId": 0, "title": "Январь", "renamedFrom": "Лист1" }
```

A name already used by another tab is refused with `BAD_REQUEST` naming the clash —
Google itself allows silent duplicates in some clients, this bridge does not.

#### `deleteSheet`

```jsonc
{ "spreadsheetId": "…", "sheetId": 123, "confirm": true }
// → { "sheetId": 123, "title": "Черновик", "deleted": true }
```

Deleting is destructive and irreversible from the bridge, so it requires
`confirm: true`; without it the answer is `BAD_REQUEST` with the tab name, which
tells the model to ask the user first. Deleting the only remaining tab is refused.

#### `duplicateSheet` — копия листа целиком

```jsonc
{ "spreadsheetId": "…", "sheetName": "Январь", "newName": "Февраль", "insertIndex": 2 }
// → { "sheetId": 456, "title": "Февраль", "copiedFrom": "Январь" }
```

Copies the tab with **all** its formatting, column widths, merges, conditional
formatting and formulas — the natural way to start next month from the previous
one. `newName` defaults to `Копия <исходное имя>`. `insertIndex` is 1-based and
optional; without it the copy lands at the end.

### Drive: переименование

#### `rename`

```jsonc
{ "fileId": "…", "name": "Договор 2026 — финал.docx" }
// → { "id": "…", "name": "…", "previousName": "…", "kind": "file"|"folder" }
```

Works for files and folders (Drive gives both the same object). The id and
everything else — sharing, location, version history — stay untouched, which is
why renaming is safer than the `overwrite` upload path.

### Docs

`docInfo` — structure summary.

```jsonc
{ "documentId": "…" }
// → { "id": "…", "title": "…", "url": "…",
//     "paragraphs": 42, "tables": 1, "lists": 0, "words": 812 }
```

`docRead` — plain text.

```jsonc
{ "documentId": "…", "maxChars": 20000 }
// → { "id": "…", "title": "…", "text": "…", "chars": 1200,
//     "truncated": false }
```

`text` preserves paragraph boundaries as `\n`, tables as tab-separated rows.
`maxChars` 1..200000, default 20000; truncation sets `truncated: true`.

`docEdit` — find and replace across the document body, headers and footers.

```jsonc
{ "documentId": "…",
  "replacements": [ { "find": "{{client}}", "replace": "ACME", "matchCase": true } ] }
// → { "id": "…", "title": "…", "results": [ { "find": "…", "replaced": 3 } ],
//     "total": 3 }
```

Each replacement is applied to every occurrence (`DocumentApp` replaced all).
`matchCase` defaults to `true`. `find` must be non-empty; an empty `replace`
deletes the matches. Replacement is literal — no regex.

Matching happens inside a single text run. A phrase that Google itself split
across formatting boundaries (for example the first word bold and the rest not)
may not match; in that case edit the document or use a shorter anchor. `results`
is therefore truthful about what was actually replaced, and `total: 0` means
"nothing matched", not "nothing tried".

`docAppend` — append blocks to the end of the body.

```jsonc
{ "documentId": "…",
  "blocks": [
    { "type": "heading",   "text": "Summary", "level": 1 },
    { "type": "paragraph", "text": "Revenue grew 12%." },
    { "type": "bullet",    "items": ["one", "two"] },
    { "type": "table",     "rows": [["a", "b"], ["1", "2"]] },
    { "type": "pageBreak" }
  ] }
// → { "id": "…", "appended": 5 }
```

`level` is 1–6 (default 1). `appended` counts created top-level elements.
Appending always goes to the end of the body, never into a table or list.

`docCreate` — new document, optionally pre-filled.

```jsonc
{ "name": "Contract", "folderId": "…?", "blocks": [ …same as docAppend… ] }
// → { "id": "…", "title": "Contract", "url": "…", "appended": 2 }
```

## Error codes

| `code` | Meaning |
|---|---|
| `TOKEN` | shared token mismatch |
| `NOT_FOUND` | id does not resolve, or the account cannot see it |
| `BAD_REQUEST` | missing or malformed parameter |
| `TOO_LARGE` | payload would exceed the response limit |
| `LIMIT` | Google quota or script timeout |
| `EXPORT` | Google refused the requested export format for this file type |

`error` stays human-readable and is shown to the model verbatim; `code` lets the
client react without string matching.

## Compatibility

`version` in `ping` is the script's own version. The client requires
`version >= 2.0.0` for Docs actions and `capabilities.format === true`
(script `3.0.0`) for the formatting actions; against an older script it still
offers Drive, Sheets and Docs tools and refuses a formatting call with an
explanatory message instead of sending an action the server does not know.
