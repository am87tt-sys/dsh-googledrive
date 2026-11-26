---
name: dsh-googledrive
description: Use when the user asks about their Google Drive, Google Docs or Google Sheets — finding, reading, creating, editing or moving files — and for the .docx/.xlsx round trip (download, edit locally, upload back). Covers first-time setup when the connector is not configured yet.
whenToUse: The request mentions Диск, Drive, Google Docs, Документы, Таблицы, a docs.google.com or drive.google.com link, or asks to read/write a spreadsheet or document in the cloud.
---

# Google Drive, Docs and Sheets

The connector is a Host plugin named `dsh-googledrive`. It exposes `gdrive_*` tools that
talk to an Apps Script web app running inside the user's own Google account.

## 0. Check the connection first

Call `gdrive_status` before any multi-step Drive work:

- `configured: false` → the user has not connected the account yet. Go to **Setup**.
- `configured: true` but `script.reached: false` → the deployment is unreachable or
  the token rotated. Show the `script.reason` verbatim and suggest re-running
  `gdrive_setup`, or checking that the deployment is still `Anyone`.
- `script.version` starting with `1.` → an older script is deployed. Drive and Sheets
  work; `gdrive_doc_*` and `format:` on `gdrive_download` do not. Say so plainly
  instead of letting the call fail.

## Setup (only when not configured)

Two halves. Do not improvise alternatives — OAuth would need a Google Cloud project.

1. **Google half** — the user pastes `apps-script/Code.gs` from this repository into
   script.google.com, sets a token in the `TOKEN` constant, then Deploy → New
   deployment → Web app with `Execute as: Me` and `Who has access: Anyone`, and
   copies the URL ending in `/exec`. The full walkthrough is in
   `docs/SETUP-GOOGLE.md`; `apps-script/README.md` covers token rotation and
   redeploying a new version without changing the URL.
2. **This half** — `gdrive_setup(url="…/exec", token="…")`. It verifies with a live
   ping, reports the Google account it reached, and stores the pair as a credential
   record. Nothing is written to configuration files, and re-running it rotates the
   token.

If the user pasted a `/dev` URL or a URL without `/exec`, `gdrive_setup` names the
problem. Relay that message rather than guessing.

## Finding things

- `gdrive_ls(folderId?, depth?, limit?)` — Drive is a tree; start shallow
  (`depth: 1`) and go deeper only where the user pointed.
- `gdrive_find(query, limit?, mimeType?)` — name substring search. Useful MIME
  values: `application/vnd.google-apps.document`, `…spreadsheet`,
  `…presentation`, `application/pdf`.

Drive URLs map to ids like this — extract the id, never pass the whole URL:

| Link | Id |
|---|---|
| `docs.google.com/document/d/<ID>/edit` | `<ID>` |
| `docs.google.com/spreadsheets/d/<ID>/edit` | `<ID>` |
| `drive.google.com/drive/folders/<ID>` | `<ID>` |
| `drive.google.com/file/d/<ID>/view` | `<ID>` |

## Sheets

- Read `gdrive_sheet_meta` first: tab names are exact strings, may be Cyrillic, may
  contain spaces, and are case-sensitive. A range that names a missing tab fails.
- Quote such tab names in the range: `'График 2026'!A1:D20`.
- `gdrive_sheet_read` is capped at 200 rows × 30 columns by default — raise
  `maxRows`/`maxColumns` deliberately for big pulls, or read several ranges with
  `gdrive_sheet_batch_read` (one call, up to 20 ranges).
- Formulas come back as **computed values**; dates are ISO strings. Strings starting
  with `=` are written as formulas by `gdrive_sheet_write`/`append`.
- Prefer `gdrive_sheet_append` for adding records (it finds the last non-empty row);
  `gdrive_sheet_write` anchors at an explicit cell and overwrites what is under it.
- `gdrive_sheet_clear` keeps formatting. It does not delete rows.

### Renaming, copying and deleting tabs

- gdrive_sheet_rename renames a tab; it refuses a name another tab already uses,
  which is the behaviour you want — Google's own UI can create near-duplicates.
- gdrive_sheet_duplicate copies a tab **with** its formatting, column widths,
  merges, formulas and conditional formatting. For «сделай как в прошлом месяце»
  this is better than formatting an empty tab: copy, then replace the data.
- gdrive_sheet_delete is irreversible from the bridge and requires
  confirm: true. Never pass it on your own initiative: name the tab, say that it
  will be deleted, and wait for the user's explicit yes. The last remaining tab
  cannot be deleted.
- Tabs can be addressed by sheetName or sheetId (from gdrive_sheet_meta);
  sheetId wins when both are present and survives renames.
- gdrive_rename renames a Drive file or folder in place: the id, sharing, folder
  and version history stay intact. Prefer it over re-uploading under a new name.

### Formatting (script 3.0.0+)

Formatting is a separate action set; values are never touched by it.

- **«Сделай как здесь»** — read the sample first (`gdrive_sheet_style_read`), then
  apply (`gdrive_sheet_style_apply`). Reading also gives you the sheet's freeze
  state, tab colour and merges, which the style call alone does not set.
- **Copying a look** — `gdrive_sheet_copy_style(sourceRange, targetRange)` is
  shorter than read+apply when the sample is in the same spreadsheet: it uses
  Google's own format paste, so borders, merges, number formats and conditional
  formatting arrive exactly. Across files it reads and re-applies, which is
  faithful for colours/fonts/alignment/formats/merges/widths but does not carry
  conditional formatting, data validation or notes.
- Ranges may differ in size within one sheet only when using read+apply; the
  format paste requires equal dimensions and fails otherwise.
- Colours are `#rrggbb`; `null` clears a fill, font colour or note. Number formats
  accept Sheets syntax (`#,##0.00`, `dd.mm.yyyy`) or aliases (`number`,
  `currency`, `percent`, `date`, `datetime`, `text`).
- Not available at all: creating conditional formatting or data validation,
  charts, pivot tables, images, protected ranges, permissions. Say so instead of
  attempting it.
- If a formatting call answers «нет поддержки «format»», the deployment runs an
  older script — tell the user to redeploy `apps-script/Code.gs` as a new version;
  the URL and token stay the same. Do not retry the call.

## Docs

- `gdrive_doc_read` returns the body as plain text: paragraphs on separate lines,
  tables as tab-separated rows. It does not show formatting.
- `gdrive_doc_edit` is the safe way to change wording: literal find/replace, applied
  to body, headers and footers, reporting how many occurrences each pattern hit.
  No regex. `total: 0` means nothing matched — do not claim an edit happened.
- A phrase that Google split across formatting boundaries may not match; use a
  shorter anchor or read the text first and choose a substring that is intact.
- `gdrive_doc_append` adds to the end of the body: headings, paragraphs,
  bullet/numbered lists, tables, page breaks. It never disturbs existing content, so
  it is the right tool for "add a section".
- Creating: `gdrive_doc_create(name, folderId?, blocks?)`.
- Re-reading after an edit is cheap and confirms the result. Do it before reporting
  success on a document the user cares about.

## Round trip for .docx/.xlsx/.pptx

When the user wants real Word/Excel editing, work on the file, not the Google object:

1. `gdrive_download(fileId, format: "docx")` → local path in `_drive/` inside the
   workspace. Use `subdir` to keep a job's downloads together.
2. Edit the local file with the ordinary file and office tools.
3. `gdrive_upload(path, parentId?, overwrite: true)` → back to Drive.

Warn about the one sharp edge: **`overwrite: true` replaces the old file with a new
one and trashes the original, so the Drive id changes.** Links to the old file break
and sharing is not inherited. If the user cares about the link, upload under a new
name instead, or say the id changed.

## Downloads and uploads

- Downloads land in the connector's `downloadDir` — `_drive/` inside the session
  workspace by default, so the regular file tools can read them immediately.
- Google-native files are exported automatically (Docs→docx, Sheets→xlsx,
  Slides→pptx); pass `format:` to force pdf/txt/csv/md.
- Uploads are capped around 25 MB by the client and 40 MB by the script; larger
  files must be handled in the browser.

## Safety

- Never trash, move or overwrite something without a clear reason from the user; say
  which file id you are about to change when the action is destructive.
- `gdrive_trash` is recoverable for 30 days, but silently trashing a file the user
  did not name is still wrong.
- The token grants the script the full reach of the account. Never print it, never
  paste it into a file, never commit it. `gdrive_status` deliberately shows only the
  last four characters.
- Failures arrive as plain text (`invalid token`, `файл не найден`, `TOO_LARGE`).
  Report them as-is; do not invent a success.
