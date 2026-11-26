/**
 * Connection settings, their persistence, and the honest status report.
 *
 * Kept out of index.js so it can be tested without a Cordis context: the
 * credential store is injected as a plain accessor.
 *
 * Precedence for every setting: credential record (written by `gdrive_setup`),
 * then the bundle row's `config`, then an environment variable. The record wins
 * so a token rotation takes effect immediately without editing any file.
 */
import { callBridge } from './bridge.js'
import path from 'node:path'

/**
 * Credential record key: `<owner>/<id>`, owned by this plugin.
 *
 * Deliberately frozen at the package's original name: the key is the identity of
 * the stored deployment URL and token, so renaming the package (dsh-drive →
 * dsh-googledrive) must not orphan a credential a user already saved.
 */
export const RECORD_KEY = 'dsh-drive/bridge'

/** Default per-request timeout; Apps Script cold starts are slow. */
export const DEFAULT_TIMEOUT_MS = 180_000

/** First positive finite number among the candidates. */
function numberSetting(...candidates) {
  for (const candidate of candidates) {
    if (candidate === undefined || candidate === null) continue
    const value = Number(candidate)
    if (Number.isFinite(value) && value > 0) return value
  }
  return undefined
}

/** First non-empty trimmed string among the candidates. */
function stringSetting(...candidates) {
  for (const candidate of candidates) {
    if (typeof candidate !== 'string') continue
    const trimmed = candidate.trim()
    if (trimmed.length > 0) return trimmed
  }
  return undefined
}

/**
 * Build the runtime the tools talk to.
 *
 * @param {object} dependencies
 * @param {object} [dependencies.options] - the bundle row's `config`.
 * @param {() => (object|undefined)} dependencies.getCredentials - credential service accessor.
 * @param {(exec: object) => (Promise<string|undefined>|string|undefined)} [dependencies.getWorkingDirectory]
 *   Resolves the calling Session's working directory, so downloads land inside
 *   the workspace the agent can actually read instead of the process directory.
 * @param {{info?: Function, warn?: Function}} [dependencies.logger]
 * @returns {{settings: Function, store: Function, status: Function, downloadRoot: Function}}
 */
export function createRuntime({ options, getCredentials, getWorkingDirectory, logger }) {
  const config = options !== null && typeof options === 'object' ? options : {}

  /**
   * The calling Session's working directory, with a last-resort fallback to the
   * host process directory. Never throws: a failed lookup degrades the default
   * download location, it does not fail the tool call.
   */
  async function workspaceDirectory(exec) {
    if (typeof getWorkingDirectory === 'function') {
      try {
        const directory = await getWorkingDirectory(exec)
        if (typeof directory === 'string' && directory.trim().length > 0) return path.resolve(directory.trim())
      } catch (error) {
        logger?.warn?.(`dsh-googledrive: не удалось определить рабочий каталог: ${String(error)}`)
      }
    }
    return process.cwd()
  }

  /**
   * Where downloads go.
   *
   * An explicit setting wins. Otherwise `_drive` inside the Session workspace:
   * a file written there is immediately readable by the agent's own file tools,
   * which a path under the harness home would not be.
   */
  async function downloadRoot(exec) {
    const current = await settings()
    if (current.downloadDir.length > 0) return path.resolve(current.downloadDir)
    return path.join(await workspaceDirectory(exec), '_drive')
  }

  /** Payload of the stored credential record, or an empty object. */
  async function storedPayload() {
    const service = getCredentials()
    if (service === undefined) return {}
    try {
      const record = await service.readRecord(RECORD_KEY)
      const payload = record?.payload
      return payload !== null && typeof payload === 'object' ? payload : {}
    } catch (error) {
      logger?.warn?.(`dsh-googledrive: не удалось прочитать запись учётных данных: ${String(error)}`)
      return {}
    }
  }

  /** Current, fully resolved connection settings. */
  async function settings() {
    const payload = await storedPayload()
    return {
      url: stringSetting(payload.url, config.bridgeUrl, process.env.DSH_DRIVE_BRIDGE_URL) ?? '',
      token: stringSetting(payload.token, config.bridgeToken, process.env.DSH_DRIVE_BRIDGE_TOKEN) ?? '',
      timeoutMs:
        numberSetting(payload.timeoutMs, config.timeoutMs, process.env.DSH_DRIVE_TIMEOUT_MS) ?? DEFAULT_TIMEOUT_MS,
      downloadDir: stringSetting(payload.downloadDir, config.downloadDir, process.env.DSH_DRIVE_DOWNLOAD_DIR) ?? '',
    }
  }

  /**
   * Persist URL and token through `modifyRecord`, the only supported write path.
   * Reports honestly when no store is mounted instead of claiming success.
   *
   * @param {{url: string, token: string}} value
   * @returns {Promise<{persisted: boolean, reason?: string}>}
   */
  async function store(value) {
    const service = getCredentials()
    if (service === undefined) {
      return { persisted: false, reason: 'в этой сборке нет хранилища учётных данных' }
    }
    try {
      await service.modifyRecord(RECORD_KEY, async () => ({ kind: 'grant', payload: value }))
      // A new deployment may support more actions than the previous one.
      capabilityCache = { at: 0, value: undefined }
      return { persisted: true }
    } catch (error) {
      return { persisted: false, reason: String(error?.message ?? error) }
    }
  }

  /** Cached `ping` result; formatting tools ask it before firing a v3 action. */
  let capabilityCache = { at: 0, value: undefined }
  const CAPABILITY_TTL_MS = 60_000

  /**
   * Ask the deployed script what it supports.
   *
   * Cached for a minute so a formatting-heavy session does not ping for every
   * call; `gdrive_setup` clears the cache, and a redeployed script is picked up
   * after the TTL at the latest.
   *
   * @param {object} [exec] - tool execution, for cancellation only.
   * @returns {Promise<{version?: string, capabilities?: object}>}
   */
  async function capabilities(exec) {
    if (capabilityCache.value !== undefined && Date.now() - capabilityCache.at < CAPABILITY_TTL_MS) {
      return capabilityCache.value
    }
    const ping = await callBridge(await settings(), 'ping', {}, { signal: exec?.signal })
    capabilityCache = { at: Date.now(), value: ping ?? {} }
    return capabilityCache.value
  }

  /**
   * Refuse a v3-only action on an older deployment with an actionable message
   * instead of letting the bridge answer «неизвестное действие».
   *
   * @param {object} [exec] - tool execution.
   * @param {string} what - human name of the requested capability.
   */
  async function requireCapability(exec, what) {
    const ping = await capabilities(exec)
    if (ping?.capabilities?.[what] === true) return
    const version = typeof ping?.version === 'string' ? ping.version : 'неизвестна'
    throw new Error(
      `Ваше развёртывание Apps Script — версия ${version}, в нём нет поддержки «${what}». ` +
        'Переразверните apps-script/Code.gs (Deploy → Manage deployments → ✏️ → New version → Deploy) — URL и токен менять не нужно.',
    )
  }

  /** Describe the configuration without ever revealing the token. */
  async function status(exec) {
    const current = await settings()
    const service = getCredentials()

    let persistent = false
    let credentialSource
    if (service === undefined) {
      credentialSource = 'credential service not mounted'
    } else {
      try {
        const described = await service.describeRecord(RECORD_KEY)
        persistent = described?.configured === true
        credentialSource = persistent ? 'credential record' : 'not stored'
      } catch (error) {
        credentialSource = `unavailable: ${String(error?.message ?? error)}`
      }
    }

    let host = null
    if (current.url.length > 0) {
      try {
        host = new URL(current.url).host
      } catch {
        host = 'invalid url'
      }
    }

    return {
      configured: current.url.length > 0 && current.token.length > 0,
      urlHost: host,
      tokenPresent: current.token.length > 0,
      tokenHint: current.token.length > 4 ? `…${current.token.slice(-4)}` : null,
      persistent,
      credentialSource,
      otherSources: {
        config: stringSetting(config.bridgeUrl, config.bridgeToken) !== undefined,
        environment:
          stringSetting(process.env.DSH_DRIVE_BRIDGE_URL, process.env.DSH_DRIVE_BRIDGE_TOKEN) !== undefined,
      },
      timeoutMs: current.timeoutMs,
      downloadDir: await downloadRoot(exec),
      script: await probeVersion(current),
    }
  }

  /** Best-effort reachability probe used by `gdrive_status`; never throws. */
  async function probeVersion(current) {
    if (current.url.length === 0 || current.token.length === 0) {
      return { reached: false, reason: 'not configured' }
    }
    try {
      const ping = await callBridge(current, 'ping', {})
      return {
        reached: true,
        account: ping?.account ?? null,
        version: ping?.version ?? null,
        capabilities: ping?.capabilities ?? null,
      }
    } catch (error) {
      return { reached: false, reason: String(error?.message ?? error) }
    }
  }

  return { settings, store, status, downloadRoot, capabilities, requireCapability }
}
