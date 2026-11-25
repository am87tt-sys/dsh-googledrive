/**
 * Transport to the Google Apps Script web app.
 *
 * The whole Google side is one HTTPS endpoint that accepts
 * `{token, action, params}` and answers `{ok, data|error}`. See PROTOCOL.md.
 *
 * This module owns nothing but transport: no Google knowledge, no tool
 * knowledge. It normalises the awkward parts (redirects, a login page instead
 * of JSON, Apps Script always answering 200, cancellation) into one error type.
 */

/** Failure carrying a machine-readable `code` from PROTOCOL.md. */
export class BridgeError extends Error {
  constructor(message, code = 'BRIDGE') {
    super(message)
    this.name = 'BridgeError'
    this.code = code
  }
}

const DEFAULT_TIMEOUT_MS = 180_000
/** Apps Script redirects POST to a googleusercontent echo host; follow it. */
const REDIRECT = 'follow'

/**
 * Recognise the HTML that Apps Script returns when the deployment is not
 * public: a login page, or the "you need permission" interstitial. Both mean
 * the same thing for the user, and the fix is the deployment setting.
 */
function looksLikeAuthPage(text) {
  return /accounts\.google\.com|ServiceLogin|signin\/v2|Nutzungsbedingungen|требуется разрешение/i.test(text)
}

function looksLikeHtml(text) {
  return /^\s*<(!doctype|html)/i.test(text)
}

/** Turn a fetch/abort failure into a message the model can act on. */
function describeFailure(error, timeoutMs) {
  if (error?.name === 'AbortError') {
    return new BridgeError(
      `Мост не ответил за ${Math.round(timeoutMs / 1000)} с. Apps Script мог уснуть (холодный старт) или превысить квоту — повторите вызов; если повторяется, проверьте квоты в панели исполнений скрипта.`,
      'TIMEOUT',
    )
  }
  const cause = error?.cause?.code ?? error?.cause?.message ?? error?.code
  const hint = cause === undefined ? '' : ` (${String(cause)})`
  return new BridgeError(`Сетевая ошибка при обращении к мосту: ${error?.message ?? String(error)}${hint}`, 'NETWORK')
}

/**
 * Call one bridge action.
 *
 * @param {object} settings - resolved connection settings `{url, token, timeoutMs}`.
 * @param {string} action - action name from PROTOCOL.md.
 * @param {object} [params] - action parameters.
 * @param {{signal?: AbortSignal}} [options] - caller cancellation.
 * @returns {Promise<any>} the `data` member of a successful envelope.
 */
export async function callBridge(settings, action, params = {}, options = {}) {
  const { url, token } = settings
  if (!url) {
    throw new BridgeError(
      'Мост Google ещё не настроен. Выполните инструмент gdrive_setup с URL развёрнутого Apps Script (заканчивается на /exec) и общим токеном.',
      'NOT_CONFIGURED',
    )
  }
  if (!token) {
    throw new BridgeError('Не задан токен моста. Выполните gdrive_setup ещё раз с токеном из скрипта.', 'NOT_CONFIGURED')
  }

  const timeoutMs = Number(settings.timeoutMs) > 0 ? Number(settings.timeoutMs) : DEFAULT_TIMEOUT_MS
  const controller = new AbortController()
  const timer = setTimeout(() => controller.abort(), timeoutMs)
  timer.unref?.()

  const external = options.signal
  const forwardAbort = () => controller.abort()
  if (external) {
    if (external.aborted) {
      clearTimeout(timer)
      throw new BridgeError('Вызов отменён до отправки.', 'ABORTED')
    }
    external.addEventListener('abort', forwardAbort, { once: true })
  }

  let response
  let text
  try {
    response = await fetch(url, {
      method: 'POST',
      headers: { 'content-type': 'application/json; charset=utf-8' },
      body: JSON.stringify({ token, action, params }),
      redirect: REDIRECT,
      signal: controller.signal,
    })
    text = await response.text()
  } catch (error) {
    throw describeFailure(error, timeoutMs)
  } finally {
    clearTimeout(timer)
    external?.removeEventListener('abort', forwardAbort)
  }

  if (!response.ok) {
    const preview = text.slice(0, 300).replace(/\s+/g, ' ')
    throw new BridgeError(`Apps Script ответил HTTP ${response.status}: ${preview}`, 'HTTP')
  }

  let payload
  try {
    payload = JSON.parse(text)
  } catch {
    if (looksLikeAuthPage(text)) {
      throw new BridgeError(
        'Apps Script вернул страницу входа вместо JSON. Откройте Deployment → Manage deployments и поставьте «Who has access: Anyone», затем пришлите заново URL, заканчивающийся на /exec.',
        'DEPLOYMENT_PRIVATE',
      )
    }
    if (looksLikeHtml(text)) {
      throw new BridgeError(
        'Apps Script вернул HTML вместо JSON. Проверьте, что URL заканчивается на /exec (не /dev) и что скрипт развёрнут как Web app.',
        'BAD_DEPLOYMENT',
      )
    }
    throw new BridgeError(`Apps Script вернул не JSON: ${text.slice(0, 300)}`, 'BAD_RESPONSE')
  }

  if (payload?.ok !== true) {
    const message = typeof payload?.error === 'string' && payload.error.length > 0 ? payload.error : 'Apps Script вернул ошибку без описания'
    throw new BridgeError(message, typeof payload?.code === 'string' ? payload.code : 'ERROR')
  }

  return payload.data
}

/**
 * Normalise a pasted deployment URL: trim, drop a trailing `?…`, and refuse a
 * `/dev` URL early so the user gets one clear message instead of a mysterious
 * login page later.
 *
 * @param {string} raw - user-supplied URL.
 * @returns {string} the URL to store.
 */
export function normaliseBridgeUrl(raw) {
  const trimmed = String(raw ?? '').trim()
  if (trimmed.length === 0) throw new BridgeError('URL пустой — скопируйте адрес Web app из Deploy → Manage deployments.', 'BAD_REQUEST')
  let parsed
  try {
    parsed = new URL(trimmed)
  } catch {
    throw new BridgeError(`Это не похоже на URL: ${trimmed.slice(0, 120)}. Нужен адрес вида https://script.google.com/macros/s/…/exec`, 'BAD_REQUEST')
  }
  if (!/^https?:$/.test(parsed.protocol)) throw new BridgeError('URL должен начинаться с https://', 'BAD_REQUEST')
  if (!/(^|\.)script\.google\.com$/.test(parsed.hostname) && parsed.hostname !== 'script.googleusercontent.com') {
    throw new BridgeError(`Неожиданный хост ${parsed.hostname}: нужен script.google.com/macros/s/…/exec`, 'BAD_REQUEST')
  }
  if (/\/dev\/?$/.test(parsed.pathname)) {
    throw new BridgeError(
      'Это URL тестового развёртывания (/dev) — он работает только под вашей сессией и вернёт страницу входа. Откройте Deploy → Manage deployments и скопируйте постоянный адрес, заканчивающийся на /exec.',
      'BAD_REQUEST',
    )
  }
  if (!/\/exec\/?$/.test(parsed.pathname)) {
    throw new BridgeError('URL должен заканчиваться на /exec — это адрес постоянного развёртывания Web app.', 'BAD_REQUEST')
  }
  parsed.search = ''
  parsed.hash = ''
  return parsed.toString()
}
