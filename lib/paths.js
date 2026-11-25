/**
 * Filesystem helpers: where downloads land, and how a Drive file name becomes
 * a safe local file name.
 *
 * Self-contained on purpose — the plugin declares no dependencies, and it must
 * behave the same inside a packaged harness and a source checkout.
 */
import { homedir } from 'node:os'
import path from 'node:path'

/** Harness home: `$DSH_HOME`, else `~/.dsh`. Mirrors the harness's own rule. */
export function dshHome() {
  const fromEnv = process.env.DSH_HOME
  if (typeof fromEnv === 'string' && fromEnv.trim().length > 0) return path.resolve(fromEnv.trim())
  return path.join(homedir(), '.dsh')
}

/**
 * Default download directory.
 *
 * Preference order: explicit setting, then `$DSH_DRIVE_DOWNLOAD_DIR`, then
 * `_drive` inside the harness process's working directory. The working
 * directory wins over the harness home because the agent's file tools are
 * scoped to the workspace: a file downloaded there is immediately readable by
 * the rest of the toolset.
 */
export function defaultDownloadDir(configured) {
  if (typeof configured === 'string' && configured.trim().length > 0) return path.resolve(configured.trim())
  const fromEnv = process.env.DSH_DRIVE_DOWNLOAD_DIR
  if (typeof fromEnv === 'string' && fromEnv.trim().length > 0) return path.resolve(fromEnv.trim())
  return path.resolve(process.cwd(), '_drive')
}

const ILLEGAL = /[\\/:*?"<>|]/g
const CONTROL = /[\u0000-\u001f\u007f]/g

/**
 * Turn any Drive name into a file name that is legal on Windows, macOS and
 * Linux at once, and never resolves outside its directory.
 *
 * @param {string} name - proposed file name.
 * @returns {string} safe base name (never empty, never `.`/`..`).
 */
export function safeFileName(name) {
  const cleaned = String(name ?? '')
    .replace(ILLEGAL, '-')
    .replace(CONTROL, ' ')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^\.+/, '')
    .replace(/\.+$/, '')
    .slice(0, 120)
    .trim()
  if (cleaned.length === 0) return 'file'
  if (cleaned === '.' || cleaned === '..') return 'file'
  return cleaned
}

/** MIME → extension for the formats the bridge can hand back. */
const MIME_EXT = {
  'application/pdf': 'pdf',
  'text/csv': 'csv',
  'text/plain': 'txt',
  'text/markdown': 'md',
  'text/html': 'html',
  'application/zip': 'zip',
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx',
  'application/vnd.ms-excel': 'xls',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
  'application/msword': 'doc',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx',
  'application/vnd.ms-powerpoint': 'ppt',
  'image/png': 'png',
  'image/jpeg': 'jpg',
  'image/webp': 'webp',
  'image/gif': 'gif',
  'image/svg+xml': 'svg',
  'application/json': 'json',
}

/**
 * Give a downloaded file the extension implied by its bytes when its name has
 * none. A name the user supplied is respected except for a forced export
 * format, which always wins so the file opens with the expected application.
 *
 * @param {string} proposed - file name proposed by the caller or Drive.
 * @param {{exportedAs?: string|null, mimeType?: string}} meta - bridge metadata.
 * @returns {string} safe file name with a matching extension.
 */
export function fileNameFor(proposed, meta = {}) {
  const base = safeFileName(proposed)
  const forced = typeof meta.exportedAs === 'string' && meta.exportedAs.length > 0 ? meta.exportedAs : null
  if (forced !== null) {
    const suffix = '.' + forced.replace(/^\./, '')
    return base.toLowerCase().endsWith(suffix.toLowerCase()) ? base : base.replace(/\.[A-Za-z0-9]{1,6}$/, '') + suffix
  }
  if (path.extname(base).length > 1) return base
  const ext = MIME_EXT[meta.mimeType]
  return ext === undefined ? base : `${base}.${ext}`
}

/**
 * Resolve a caller-supplied subdirectory inside the download root, refusing
 * anything that would escape it (`..`, an absolute path, a Windows device
 * path).
 *
 * @param {string} root - resolved download root.
 * @param {string} [subdir] - optional subdirectory.
 * @returns {string} absolute directory guaranteed to sit inside `root`.
 */
export function resolveDownloadTarget(root, subdir) {
  const base = path.resolve(root)
  if (typeof subdir !== 'string' || subdir.trim().length === 0) return base
  const candidate = path.resolve(base, subdir.trim())
  const inside = candidate === base || candidate.startsWith(base + path.sep)
  if (!inside) throw new Error(`подпапка должна быть внутри ${base}: получено "${subdir}"`)
  return candidate
}

/** Extension → MIME for local uploads; unknown extensions are guessed as binary. */
const EXT_MIME = {
  pdf: 'application/pdf',
  csv: 'text/csv',
  txt: 'text/plain',
  md: 'text/markdown',
  html: 'text/html',
  json: 'application/json',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  xls: 'application/vnd.ms-excel',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  doc: 'application/msword',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  webp: 'image/webp',
  gif: 'image/gif',
  svg: 'image/svg+xml',
  zip: 'application/zip',
}

/** Guess an upload MIME type from a file name. */
export function mimeForFile(fileName) {
  const ext = path.extname(safeFileName(fileName)).replace(/^\./, '').toLowerCase()
  return EXT_MIME[ext] ?? 'application/octet-stream'
}
