#!/usr/bin/env node
/**
 * Release helper: verify, then publish to npm.
 *
 *   node scripts/publish.mjs                 # checks, then publishes
 *   node scripts/publish.mjs --check         # checks only, never publishes
 *   node scripts/publish.mjs --dry-run       # checks, then `npm publish --dry-run`
 *   node scripts/publish.mjs --bump patch    # raise the version first, then publish
 *   node scripts/publish.mjs --tag beta      # publish under a dist-tag
 *   node scripts/publish.mjs --otp 123456    # non-interactive two-factor code
 *
 * The checks exist because a publishing mistake is expensive: the package name
 * is claimed forever after the first publish, and a leaked token in the tarball
 * is public before you can unpublish it. Every check fails closed.
 *
 * Node 20+, no dependencies.
 */
import { spawnSync } from 'node:child_process'
import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs'
import path from 'node:path'
import process from 'node:process'
import { fileURLToPath } from 'node:url'

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const REGISTRY = 'https://registry.npmjs.org'

/**
 * Windows consoles default to an OEM code page (866/1251), which renders the
 * Russian output as mojibake even though Node writes correct UTF-8. Switching
 * the attached console to UTF-8 fixes it for this and every later command.
 *
 * `chcp.com` is run directly, with inherited console attachment, because a
 * windowless (`windowsHide`) child or a `cmd /c` child has no console of its
 * own and its code-page change would not reach the parent.
 *
 * Purely cosmetic: any failure (restricted environment, no TTY) is ignored,
 * because it must never stop a release.
 */
function ensureUtf8Console() {
  if (process.platform !== 'win32' || !process.stdout.isTTY) return
  const chcp = path.join(process.env.SystemRoot ?? 'C:\\Windows', 'System32', 'chcp.com')
  if (!existsSync(chcp)) return
  try {
    const probe = spawnSync(chcp, [], { encoding: 'utf8' })
    const active = /(\d{3,5})/.exec(probe.stdout ?? '')?.[1]
    if (active === '65001') return
    spawnSync(chcp, ['65001'], { stdio: 'ignore' })
  } catch {
    /* cosmetic only */
  }
}

ensureUtf8Console()

/** Files a published tarball must contain, relative to the repository root. */
const REQUIRED_FILES = [
  'package.json',
  'index.js',
  'lib/bridge.js',
  'lib/tools.js',
  'lib/paths.js',
  'lib/runtime.js',
  'cordis.patch.yml',
  'locale/en.json',
  'locale/ru.json',
  'icon.svg',
  'README.md',
  'LICENSE',
  'PROTOCOL.md',
  'apps-script/Code.gs',
  'skills/dsh-googledrive/SKILL.md',
]

/** Everything scanned for secrets, relative to the repository root. */
const SCANNED_DIRECTORIES = ['lib', 'apps-script', 'docs', 'locale', 'skills', 'test', 'scripts']
const SCANNED_FILES = ['index.js', 'package.json', 'cordis.patch.yml', 'README.md', 'PROTOCOL.md', 'PUBLISHING.md']

/** Patterns that mean "a real credential is in the repository". */
const SECRET_PATTERNS = [
  [/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]{20,}\/exec/, 'a deployed Apps Script URL'],
  [/\bAKfycb[A-Za-z0-9_-]{20,}/, 'an Apps Script deployment id'],
  [/\bghp_[A-Za-z0-9]{36}\b/, 'a GitHub token'],
  [/\bnpm_[A-Za-z0-9]{36}\b/, 'an npm token'],
  [/\bsk-[A-Za-z0-9]{20,}\b/, 'an API key'],
  [/\bAKIA[0-9A-Z]{16}\b/, 'an AWS access key'],
  [/TOKEN\s*=\s*['"][0-9a-fA-F]{16,}['"]/, 'a hard-coded hex token'],
]

const argv = process.argv.slice(2)
const flags = {
  check: argv.includes('--check'),
  dryRun: argv.includes('--dry-run'),
  help: argv.includes('--help') || argv.includes('-h'),
  yes: argv.includes('--yes') || argv.includes('-y'),
  skipSpawnChecks: argv.includes('--skip-spawn-checks'),
}
const option = (name) => {
  const hit = argv.find((arg) => arg === `--${name}` || arg.startsWith(`--${name}=`))
  if (hit === undefined) return undefined
  if (hit.includes('=')) return hit.slice(hit.indexOf('=') + 1)
  const index = argv.indexOf(hit)
  const next = argv[index + 1]
  return next !== undefined && !next.startsWith('--') ? next : undefined
}
const bump = option('bump')
const tag = option('tag')
const otp = option('otp')

let failures = 0
let warnings = 0
let spawnBlocked = 0

/** Record a check that could not run because child processes are forbidden here. */
function noteUnavailable(what, error) {
  spawnBlocked += 1
  const code = error?.code ?? error?.message ?? error
  warn(`${what}: процесс не запускается (${String(code)})`)
}

const green = (text) => `\u001b[32m${text}\u001b[0m`
const red = (text) => `\u001b[31m${text}\u001b[0m`
const yellow = (text) => `\u001b[33m${text}\u001b[0m`
const dim = (text) => `\u001b[2m${text}\u001b[0m`

function pass(message) {
  console.log(`${green('  ✓')} ${message}`)
}
function warn(message) {
  warnings += 1
  console.log(`${yellow('  !')} ${message}`)
}
function fail(message, hint) {
  failures += 1
  console.log(`${red('  ✗')} ${message}`)
  if (hint !== undefined) console.log(`    ${dim(hint)}`)
}
function heading(title) {
  console.log(`\n${title}`)
}

/**
 * Locate npm's own CLI script so npm can be started as `node npm-cli.js …`.
 *
 * This avoids `shell: true` on Windows (needed for npm.cmd, but it concatenates
 * arguments unsafely and prints a deprecation warning). Falls back to the bare
 * command when the script is not where a stock Node installation puts it.
 */
function locateNpm() {
  // Inside `npm run …` npm points at its own CLI — use that exact copy, so the
  // nested call cannot pick a different Node or a stale global install.
  const fromEnvironment = process.env.npm_execpath
  if (typeof fromEnvironment === 'string' && fromEnvironment.endsWith('.js') && existsSync(fromEnvironment)) {
    return fromEnvironment
  }
  const cli = path.join(path.dirname(process.execPath), 'node_modules', 'npm', 'bin', 'npm-cli.js')
  return existsSync(cli) ? cli : undefined
}

const NPM_CLI = locateNpm()

/** Run npm, preferring the CLI script path over a shell-mediated .cmd. */
function runNpm(args, options = {}) {
  if (NPM_CLI !== undefined) return run(process.execPath, [NPM_CLI, ...args], options)
  return run('npm', args, options)
}

/**
 * Run a command, inheriting stdio; returns its exit status.
 *
 * A failure to *start* the process is returned as `spawnError` rather than
 * thrown: restricted environments (sandboxes, locked-down CI) can forbid child
 * processes, and in that case the caller must decide whether to skip the check
 * or refuse to continue — never silently treat it as success.
 */
function run(command, args, options = {}) {
  const isWindows = process.platform === 'win32'
  let executable = command
  let argv = args
  if (isWindows && command === 'npm') {
    // npm.cmd is a batch file, so it needs a command interpreter — but not
    // `shell: true`, which concatenates arguments (Node warns about it) and
    // mangles quoting. The interpreter is started explicitly instead.
    executable = process.env.ComSpec ?? 'cmd.exe'
    argv = ['/d', '/s', '/c', 'npm.cmd', ...args]
  }
  let result
  try {
    result = spawnSync(executable, argv, {
      cwd: ROOT,
      stdio: options.capture === true ? 'pipe' : 'inherit',
      encoding: 'utf8',
      env: process.env,
    })
  } catch (error) {
    return { status: -1, stdout: '', stderr: '', spawnError: error }
  }
  return {
    status: result.status ?? 1,
    stdout: typeof result.stdout === 'string' ? result.stdout : '',
    stderr: typeof result.stderr === 'string' ? result.stderr : '',
    spawnError: result.error,
  }
}

function walk(directory, out = []) {
  if (!existsSync(directory)) return out
  for (const entry of readdirSync(directory)) {
    const absolute = path.join(directory, entry)
    const info = statSync(absolute)
    if (info.isDirectory()) {
      if (entry === 'node_modules' || entry === '.git' || entry === '_drive') continue
      walk(absolute, out)
    } else {
      out.push(absolute)
    }
  }
  return out
}

function usage() {
  console.log(`Публикация dsh-googledrive в npm\n
  node scripts/publish.mjs [флаги]

  --check        только проверки, ничего не публикует
  --dry-run      проверки + \`npm publish --dry-run\` (собирает tarball, не отправляет)
  --bump <kind>  поднять версию: patch | minor | major, затем продолжить
  --tag <name>   dist-tag вместо latest (например beta)
  --otp <code>   код двухфакторной аутентификации для неинтерактивного запуска
  --yes          не спрашивать подтверждение перед публикацией
  -h, --help     эта справка`)
}

if (flags.help) {
  usage()
  process.exit(0)
}

console.log(`\n${dim('Репозиторий:')} ${ROOT}`)

// ── 1. Manifest ─────────────────────────────────────────────────────────────
heading('Манифест')

let manifest
try {
  manifest = JSON.parse(readFileSync(path.join(ROOT, 'package.json'), 'utf8'))
} catch (error) {
  fail('package.json не читается', String(error.message ?? error))
  process.exit(1)
}

const packageName = manifest.name
const version = manifest.version

if (typeof packageName !== 'string' || packageName.length === 0) fail('не задан name')
else pass(`name: ${packageName}`)

if (typeof version !== 'string' || !/^\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?$/.test(version)) {
  fail(`версия не похожа на semver: ${String(version)}`)
} else pass(`version: ${version}`)

if (manifest.license !== 'MIT') fail(`license: ожидался MIT, получено ${String(manifest.license)}`)
else pass('license: MIT')

if (manifest.type !== 'module') warn('type не "module" — плагин использует ESM')
if (manifest.dsh?.bundle?.patch === undefined) fail('нет dsh.bundle.patch — это не bundle')
else pass(`dsh.bundle.patch: ${manifest.dsh.bundle.patch}`)

const patchPath = path.join(ROOT, manifest.dsh?.bundle?.patch ?? '')
if (existsSync(patchPath)) {
  const patch = readFileSync(patchPath, 'utf8')
  if (patch.includes(`name: '${packageName}'`) || patch.includes(`name: "${packageName}"`)) {
    pass('патч ссылается на имя пакета')
  } else {
    fail(
      'патч не содержит имя пакета в поле name',
      `после переименования пакета строка в cordis.patch.yml должна стать: name: '${packageName}'`,
    )
  }
} else {
  fail(`файл патча не найден: ${path.relative(ROOT, patchPath)}`)
}

if (packageName === 'dsh-drive' || packageName === 'dsh-gdrive' || packageName === 'dsh-plugin-drive') {
  fail(
    `имя ${packageName} уже занято в npm другим владельцем`,
    'выберите свободное имя (проверка ниже это делает сама) и обновите package.json + cordis.patch.yml',
  )
}

// ── 2. Files ────────────────────────────────────────────────────────────────
heading('Файлы')

for (const relative of REQUIRED_FILES) {
  const absolute = path.join(ROOT, relative)
  if (existsSync(absolute)) pass(relative)
  else fail(`отсутствует обязательный файл: ${relative}`)
}

const listed = Array.isArray(manifest.files) ? manifest.files : []
if (listed.length === 0) fail('в package.json нет списка files — в tarball попадёт лишнее')
else {
  let missing = 0
  for (const pattern of listed) {
    if (pattern.includes('*')) continue
    if (!existsSync(path.join(ROOT, pattern))) {
      missing += 1
      fail(`files указывает на несуществующий путь: ${pattern}`)
    }
  }
  if (missing === 0) pass(`files: ${listed.length} записей, все пути существуют`)
}

// ── 3. Secrets ──────────────────────────────────────────────────────────────
heading('Секреты')

const scanned = [
  ...SCANNED_FILES.map((relative) => path.join(ROOT, relative)).filter((absolute) => existsSync(absolute)),
  ...SCANNED_DIRECTORIES.flatMap((directory) => walk(path.join(ROOT, directory))),
]

let findings = 0
for (const absolute of scanned) {
  const relative = path.relative(ROOT, absolute)
  if (/\.(png|jpg|jpeg|gif|webp|ico|zip|tgz)$/i.test(relative)) continue
  let content
  try {
    content = readFileSync(absolute, 'utf8')
  } catch {
    continue
  }
  if (content.includes('\u0000')) continue
  for (const [pattern, label] of SECRET_PATTERNS) {
    const match = pattern.exec(content)
    if (match !== null) {
      findings += 1
      fail(`${relative}: похоже на ${label}: ${match[0].slice(0, 40)}…`)
    }
  }
}
if (findings === 0) pass(`проверено файлов: ${scanned.length}, совпадений нет`)

// ── 4. Tests ────────────────────────────────────────────────────────────────
heading('Тесты')

if (!existsSync(path.join(ROOT, 'test/tools.test.mjs'))) {
  warn('test/tools.test.mjs отсутствует — тесты пропущены')
} else {
  const result = run('node', ['test/tools.test.mjs'], { capture: true })
  if (result.spawnError !== undefined) {
    noteUnavailable('тесты', result.spawnError)
  } else if (result.status === 0) {
    const summary = result.stdout.split('\n').find((line) => line.includes('# pass')) ?? 'ok'
    pass(`тесты прошли (${summary.trim()})`)
  } else {
    fail('тесты падают — публиковать нельзя')
    console.log(result.stdout.slice(-2000))
    console.log(result.stderr.slice(-1000))
  }
}

console.log(`${dim('  (node --check)')}`)
let syntaxFailures = 0
let syntaxChecked = 0
for (const relative of ['index.js', 'lib/bridge.js', 'lib/tools.js', 'lib/paths.js', 'lib/runtime.js']) {
  const result = run('node', ['--check', relative], { capture: true })
  if (result.spawnError !== undefined) {
    noteUnavailable(`node --check ${relative}`, result.spawnError)
    continue
  }
  syntaxChecked += 1
  if (result.status !== 0) {
    syntaxFailures += 1
    fail(`синтаксическая ошибка: ${relative}`)
    console.log(result.stderr.slice(-800))
  }
}
if (syntaxFailures === 0 && syntaxChecked > 0) pass(`синтаксис проверен: ${syntaxChecked} модулей`)
else if (syntaxFailures === 0) warn('синтаксис не проверялся: процессы недоступны')

// ── 5. Registry name ────────────────────────────────────────────────────────
heading('Имя в реестре')

let npmUser
let whoamiProblem
try {
  const whoami = runNpm(['whoami'], { capture: true })
  if (whoami.spawnError !== undefined) {
    whoamiProblem = `процесс не запускается: ${String(whoami.spawnError.code ?? whoami.spawnError.message)}`
  } else if (whoami.status === 0) {
    npmUser = whoami.stdout.trim()
  } else {
    // npm prints the useful line ("code ENEEDAUTH", "need auth …") early and a
    // debug-log path last, so the last line is the least informative one.
    const text = `${whoami.stderr}\n${whoami.stdout}`
    const code = /npm (?:error|ERR!) code ([A-Z0-9_]+)/.exec(text)?.[1]
    const message = text
      .split('\n')
      .map((line) => line.trim())
      .filter((line) => line.startsWith('npm error') && !/a complete log/i.test(line))
      .map((line) => line.replace(/^npm error\s*/, ''))
      .find((line) => line.length > 0 && !/^code [A-Z0-9_]+$/.test(line))
    whoamiProblem =
      code !== undefined
        ? `${code}${message === undefined ? '' : ' — ' + message}`
        : (message ?? `npm вернул код ${whoami.status}`)
  }
} catch (error) {
  whoamiProblem = String(error?.message ?? error)
}

if (npmUser === undefined || npmUser.length === 0) {
  warn(`npm не авторизован (${whoamiProblem ?? 'причина неизвестна'}): выполните \`npm login\` перед публикацией`)
} else {
  pass(`вошли как ${npmUser}`)
}

let existingOwners = null
try {
  // Scoped names are fetched as @scope%2Fname; npm expects the literal `@`.
  const registryUrl = packageName.startsWith('@')
    ? `${REGISTRY}/${packageName.replace('/', '%2F')}`
    : `${REGISTRY}/${encodeURIComponent(packageName)}`
  if (!packageName.startsWith('@')) {
    warn(
      'имя без scope: npm отклоняет новые имена, похожие на существующие (E403). При отказе перейдите на @логин/имя',
    )
  }
  const response = await fetch(registryUrl, {
    headers: { accept: 'application/json' },
  })
  if (response.status === 404) {
    pass(`имя свободно: ${packageName}`)
  } else if (response.ok) {
    const document = await response.json()
    existingOwners = (document.maintainers ?? []).map((entry) => entry.name)
    if (npmUser !== undefined && existingOwners.includes(npmUser)) {
      pass(`имя принадлежит вам: ${packageName} (обновится до ${version})`)
    } else if (npmUser === undefined) {
      fail(
        `имя ${packageName} уже опубликовано (${existingOwners.join(', ') || 'владелец неизвестен'}), но проверить, ваше ли оно, не удалось`,
        'вы не авторизованы в npm в этом терминале: выполните `npm login`. Если имя ваше — повторный запуск обновит пакет до новой версии',
      )
    } else {
      fail(
        `имя ${packageName} уже занято: ${existingOwners.join(', ') || 'другой владелец'}`,
        'выберите свободное имя в package.json и cordis.patch.yml',
      )
    }
  } else {
    warn(`реестр ответил HTTP ${response.status} — доступность имени не проверена`)
  }
} catch (error) {
  warn(`реестр недоступен: ${String(error.message ?? error)}`)
}

// ── 6. Tarball contents ─────────────────────────────────────────────────────
let tarballChecked = false
if (!flags.check) {
  heading('Состав tarball')
  const pack = run('npm', ['pack', '--dry-run', '--json'], { capture: true })
  if (pack.spawnError !== undefined) {
    noteUnavailable('состав tarball', pack.spawnError)
  } else if (pack.status !== 0) {
    warn('npm pack --dry-run не отработал — состав не проверен')
    console.log(pack.stderr.slice(-800))
  } else {
    try {
      const parsed = JSON.parse(pack.stdout)
      const entry = Array.isArray(parsed) ? parsed[0] : parsed
      const names = (entry?.files ?? []).map((file) => file.path)
      tarballChecked = true
      console.log(`  ${dim(`файлов в tarball: ${names.length}, ${entry?.size ?? '?'} байт, unpacked ${entry?.unpackedSize ?? '?'}`)}`)
      const missingInTarball = REQUIRED_FILES.filter((relative) => !names.includes(relative))
      if (missingInTarball.length > 0) fail(`в tarball нет: ${missingInTarball.join(', ')}`)
      else pass('все обязательные файлы попадают в tarball')

      const forbidden = names.filter(
        (name) =>
          name.startsWith('node_modules/') ||
          name.startsWith('test/') ||
          name.startsWith('scripts/') ||
          name.startsWith('_drive/') ||
          name.endsWith('.env') ||
          name.includes('.plugin-manager'),
      )
      if (forbidden.length > 0) fail(`в tarball лишнее: ${forbidden.slice(0, 10).join(', ')}`)
      else pass('ничего служебного в tarball нет')
    } catch (error) {
      warn(`не удалось разобрать вывод npm pack: ${String(error.message ?? error)}`)
    }
  }
}

// ── 7. Summary ──────────────────────────────────────────────────────────────
heading('Итог')
if (spawnBlocked > 0) {
  if (flags.skipSpawnChecks) {
    warn(`проверки с запуском процессов пропущены: ${spawnBlocked} (--skip-spawn-checks)`)
  } else {
    fail(
      `не удалось выполнить проверок, требующих запуска процессов: ${spawnBlocked}`,
      'запустите из обычного терминала; если процессы запрещены средой — добавьте --skip-spawn-checks, но прогоните `npm test` вручную',
    )
  }
}
if (failures > 0) {
  console.log(red(`  проверок провалено: ${failures}, предупреждений: ${warnings}`))
  console.log('  Публикация остановлена. Исправьте ошибки выше и запустите снова.\n')
  process.exit(1)
}
console.log(green(`  проверки пройдены (предупреждений: ${warnings})`))

if (flags.check) {
  console.log(`  ${dim('режим --check: публикация не выполнялась')}\n`)
  process.exit(0)
}

// ── 8. Publish ──────────────────────────────────────────────────────────────
if (bump !== undefined) {
  if (!['patch', 'minor', 'major'].includes(bump)) {
    fail(`--bump ожидает patch | minor | major, получено: ${bump}`)
    process.exit(1)
  }
  heading(`Поднятие версии (${bump})`)
  const result = run('npm', ['version', bump, '--no-git-tag-version'])
  if (result.spawnError !== undefined) {
    fail(`не удалось запустить npm version: ${String(result.spawnError.code ?? result.spawnError.message)}`)
    process.exit(1)
  }
  if (result.status !== 0) {
    fail('npm version не отработал')
    process.exit(1)
  }
  const raised = JSON.parse(readFileSync(path.join(ROOT, 'package.json'), 'utf8')).version
  pass(`новая версия: ${raised}`)
}

if (otp !== undefined && !/^\d{6,8}$/.test(otp)) {
  fail('--otp ожидает 6–8 цифр')
  process.exit(1)
}

const publishArgs = ['publish', '--access', 'public']
if (tag !== undefined) publishArgs.push('--tag', tag)
if (otp !== undefined) publishArgs.push('--otp', otp)
if (flags.dryRun) publishArgs.push('--dry-run')

if (!flags.yes && !flags.dryRun) {
  heading('Подтверждение')
  console.log(`  Будет опубликовано: ${packageName}@${JSON.parse(readFileSync(path.join(ROOT, 'package.json'), 'utf8')).version}`)
  console.log(`  Тег: ${tag ?? 'latest'}. Отменить можно только в течение 72 часов и только целиком.`)
  const accepted = ['y', 'yes', 'д', 'да', '1']
  let confirmed = false
  for (let attempt = 0; attempt < 3; attempt += 1) {
    const answer = await new Promise((resolve) => {
      process.stdout.write('  Продолжить? [y/N] ')
      const cleanup = () => {
        process.stdin.pause()
        process.stdin.removeListener('data', onData)
        process.stdin.removeListener('end', onEnd)
      }
      const onData = (chunk) => {
        cleanup()
        resolve(String(chunk).trim().toLowerCase())
      }
      // Closed stdin (piped input, CI) must not hang: that is a "no".
      const onEnd = () => {
        cleanup()
        resolve('')
      }
      process.stdin.resume()
      process.stdin.once('data', onData)
      process.stdin.once('end', onEnd)
    })
    if (accepted.includes(answer)) {
      confirmed = true
      break
    }
    if (answer === '' || answer === 'n' || answer === 'no' || answer === 'н' || answer === 'нет') break
    // Anything else is a typo, not a decision: say what is expected instead of
    // silently cancelling a release the user thought they confirmed.
    console.log(dim('  Нужен ответ y (да) или n (нет).'))
  }
  if (!confirmed) {
    console.log('  Отменено.\n')
    process.exit(0)
  }
}

heading(`npm ${publishArgs.join(' ')}`)
const published = run('npm', publishArgs)
if (published.spawnError !== undefined) {
  console.log(red(`\n  Не удалось запустить npm: ${String(published.spawnError.code ?? published.spawnError.message)}\n`))
  process.exit(1)
}
if (published.status !== 0) {
  console.log(
    red(
      '\n  Публикация не удалась. Частые причины: не выполнен `npm login`; нет прав на имя; неверный OTP;\n' +
        '  E403 — имя слишком похоже на существующий пакет (лечится scope: @логин/имя).\n',
    ),
  )
  process.exit(published.status === 0 ? 1 : published.status)
}

const publishedVersion = JSON.parse(readFileSync(path.join(ROOT, 'package.json'), 'utf8')).version
if (flags.dryRun) {
  console.log(green(`\n  Собрано (dry-run): ${packageName}@${publishedVersion} — в реестр НЕ отправлено`))
  console.log(dim('  Уберите --dry-run, чтобы опубликовать.\n'))
} else {
  // A zero exit code is not proof: npm can report success while the registry
  // rejects the version later, and a cancelled prompt returns quietly. Ask the
  // registry, which is the only source of truth, instead of guessing.
  const confirmed = await confirmPublished(packageName, publishedVersion)
  if (confirmed) {
    console.log(green(`\n  Опубликовано и подтверждено реестром: ${packageName}@${publishedVersion}`))
    console.log(`  https://www.npmjs.com/package/${packageName}`)
    console.log(`  Установка: dsh plugin --profile <профиль> install ${packageName}\n`)
  } else {
    console.log(yellow(`\n  npm завершился успешно, но реестр пока не отдаёт ${publishedVersion}.`))
    console.log(dim('  Обычно это задержка распространения: подождите минуту и проверьте'))
    console.log(dim(`    npm view ${packageName} version`))
    console.log(dim('  Если версии нет и через пять минут — публикация не прошла, смотрите вывод выше.\n'))
  }
}
if (!tarballChecked) console.log(yellow('  Замечание: состав tarball не проверялся.\n'))

/**
 * Poll the registry until it serves the version, or give up.
 *
 * @param {string} name - package name.
 * @param {string} version - version that should now exist.
 * @returns {Promise<boolean>} whether the registry confirmed the version.
 */
async function confirmPublished(name, version) {
  const encoded = name.startsWith('@') ? name.replace('/', '%2F') : encodeURIComponent(name)
  for (let attempt = 1; attempt <= 6; attempt += 1) {
    try {
      const response = await fetch(`${REGISTRY}/${encoded}/${version}`, { headers: { accept: 'application/json' } })
      if (response.ok) return true
    } catch {
      /* network hiccup: keep polling */
    }
    await new Promise((resolve) => setTimeout(resolve, 5000))
  }
  return false
}
