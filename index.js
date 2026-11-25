/**
 * dsh-googledrive — Google Drive, Docs and Sheets for DeepSeek Harness.
 *
 * Registers `gdrive_*` tools straight into the agent's tool list. There is no
 * MCP subprocess and no absolute path anywhere: the plugin talks HTTPS to an
 * Apps Script web app that runs inside the user's own Google account, which is
 * why no Google Cloud project and no OAuth consent screen are involved.
 *
 * Connection settings live in a credential record (never in configuration), so
 * rotating the token is one tool call rather than an edit-and-restart.
 */
import { createRuntime } from './lib/runtime.js'
import { createToolDefinitions } from './lib/tools.js'

/** Cordis plugin name used by loader diagnostics. */
export const name = 'dsh-googledrive'

/** The tool registry must exist before tools can be registered. */
export const inject = ['tools']

/**
 * Plugin entry.
 *
 * @param {import('@deepseek-ai/cordis').Context} ctx - plugin context.
 * @param {{bridgeUrl?: string, bridgeToken?: string, downloadDir?: string, timeoutMs?: number}} [config]
 *   Fallback connection settings for headless deployments. Normally empty: the
 *   credential record written by `gdrive_setup` takes precedence.
 */
export function apply(ctx, config) {
  const runtime = createRuntime({
    options: config,
    getCredentials: () => ctx.get('credentials'),
    // Downloads must land where the agent's own file tools can read them: the
    // Session's working directory, not the host process directory.
    getWorkingDirectory: async (exec) => {
      const service = ctx.get('workingDirectory')
      if (service === undefined || exec?.agent === undefined) return undefined
      return service.ensure(exec.agent, exec.signal)
    },
    logger: ctx.logger,
  })

  const definitions = createToolDefinitions({
    ...runtime,
    log: (message) => ctx.logger?.info?.(`dsh-googledrive: ${message}`),
  })

  ctx.effect(() => {
    const disposers = definitions.map((definition) => ctx.tools.register(definition))
    ctx.logger?.info?.(`dsh-googledrive: зарегистрировано инструментов: ${disposers.length}`)
    return () => {
      for (const dispose of disposers) {
        try {
          dispose()
        } catch (error) {
          ctx.logger?.warn?.(`dsh-googledrive: ошибка при снятии инструмента: ${String(error)}`)
        }
      }
    }
  }, 'dsh-googledrive.tools')
}
