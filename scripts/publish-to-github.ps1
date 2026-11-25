<#
.SYNOPSIS
    Публикация репозитория dsh-googledrive на GitHub.

.DESCRIPTION
    Один запуск делает всё, что можно сделать без вашего участия:
      1. находит Git, а если его нет — предлагает установить через winget;
      2. создаёт локальный репозиторий и первый коммит (если их ещё нет);
      3. настраивает remote на GitHub;
      4. делает push (GitHub попросит войти в браузере).

    Часть, которую может сделать только человек:
      - подтвердить установку Git (окно UAC);
      - создать пустой репозиторий на github.com;
      - войти в GitHub, когда откроется браузер.

    Скрипт ничего не удаляет и не перезаписывает: повторный запуск безопасен.

.EXAMPLE
    .\scripts\publish-to-github.ps1
    .\scripts\publish-to-github.ps1 -Owner mylogin -Repo dsh-googledrive
#>
[CmdletBinding()]
param(
    [string]$Owner = 'am87tt-sys',
    [string]$Repo = 'dsh-googledrive',
    [string]$Branch = 'main'
)

$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
Set-Location $repoRoot

function Write-Step([string]$text) { Write-Host "`n== $text" -ForegroundColor Cyan }
function Write-Ok([string]$text) { Write-Host "  ok  $text" -ForegroundColor Green }
function Write-Warn([string]$text) { Write-Host "  !   $text" -ForegroundColor Yellow }
function Write-Bad([string]$text) { Write-Host "  x   $text" -ForegroundColor Red }

function Find-Git {
    $command = Get-Command git -ErrorAction SilentlyContinue
    if ($command) { return $command.Source }
    foreach ($candidate in @(
            "$env:ProgramFiles\Git\cmd\git.exe",
            "${env:ProgramFiles(x86)}\Git\cmd\git.exe",
            "$env:LOCALAPPDATA\Programs\Git\cmd\git.exe"
        )) {
        if (Test-Path $candidate) { return $candidate }
    }
    return $null
}

function Invoke-Git([string[]]$arguments) {
    $output = & $script:git @arguments 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw ("git " + ($arguments -join ' ') + " завершился с кодом $LASTEXITCODE`n" + ($output -join "`n"))
    }
    return $output
}

Write-Host "Репозиторий: $repoRoot" -ForegroundColor DarkGray

# ── 1. Git ──────────────────────────────────────────────────────────────────
Write-Step 'Git'
$script:git = Find-Git
if ($script:git) {
    Write-Ok "найден: $script:git"
} else {
    Write-Warn 'Git не установлен.'
    $winget = Get-Command winget -ErrorAction SilentlyContinue
    if (-not $winget) {
        Write-Bad 'winget недоступен. Установите Git вручную: https://git-scm.com/download/win'
        Write-Host 'После установки запустите этот скрипт снова.'
        exit 1
    }
    $answer = Read-Host 'Установить Git сейчас через winget? Появится окно UAC. [y/N]'
    if ($answer -notmatch '^(y|yes|д|да)$') {
        Write-Host 'Отменено. Установите Git и запустите скрипт снова.'
        exit 0
    }
    & winget install --id Git.Git -e --accept-package-agreements --accept-source-agreements
    $script:git = Find-Git
    if (-not $script:git) {
        Write-Bad 'Git не появился. Закройте окно, откройте заново и запустите скрипт повторно.'
        exit 1
    }
    Write-Ok "установлен: $script:git"
}

# ── 2. Локальный репозиторий и коммит ───────────────────────────────────────
Write-Step 'Локальный репозиторий'
if (Test-Path (Join-Path $repoRoot '.git')) {
    Write-Ok 'репозиторий уже инициализирован'
} else {
    Invoke-Git @('init', '-q') | Out-Null
    Invoke-Git @('branch', '-M', $Branch) | Out-Null
    Write-Ok "инициализирован, ветка $Branch"
}

$hasIdentity = $true
try { $null = Invoke-Git @('config', 'user.email') } catch { $hasIdentity = $false }
if (-not $hasIdentity) {
    Invoke-Git @('config', 'user.email', "$Owner@users.noreply.github.com") | Out-Null
    Invoke-Git @('config', 'user.name', $Owner) | Out-Null
    Write-Warn "имя и e-mail не были настроены — задал локально: $Owner <$Owner@users.noreply.github.com>"
}

$version = (Get-Content (Join-Path $repoRoot 'package.json') -Raw | ConvertFrom-Json).version
Invoke-Git @('add', '-A') | Out-Null
$pending = & $script:git status --porcelain
if ([string]::IsNullOrWhiteSpace(($pending -join ''))) {
    Write-Ok 'нечего коммитить — рабочее дерево чистое'
} else {
    Invoke-Git @('commit', '-q', '-m', "dsh-googledrive $($version): Google Drive, Docs and Sheets for DeepSeek Harness") | Out-Null
    Write-Ok "создан коммит версии $version"
}

# ── 3. Remote ───────────────────────────────────────────────────────────────
Write-Step 'Remote'
$remoteUrl = "https://github.com/$Owner/$Repo.git"
$remotes = & $script:git remote
if ($remotes -contains 'origin') {
    $current = (& $script:git remote get-url origin).Trim()
    if ($current -ne $remoteUrl) {
        Invoke-Git @('remote', 'set-url', 'origin', $remoteUrl) | Out-Null
        Write-Ok "origin указывал на $current — переключил на $remoteUrl"
    } else {
        Write-Ok "origin = $remoteUrl"
    }
} else {
    Invoke-Git @('remote', 'add', 'origin', $remoteUrl) | Out-Null
    Write-Ok "origin = $remoteUrl"
}

# ── 4. Push ─────────────────────────────────────────────────────────────────
Write-Step 'Push'
Write-Host @"
  Нужен пустой репозиторий на GitHub:
    https://github.com/new
    имя: $Repo   |   Public   |  без README, .gitignore и лицензии
"@ -ForegroundColor Yellow
$ready = Read-Host 'Репозиторий создан и пуст? [y/N]'
if ($ready -notmatch '^(y|yes|д|да)$') {
    Write-Host "`nЛокальный коммит готов. Когда создадите репозиторий, запустите:"
    Write-Host "  git push -u origin $Branch" -ForegroundColor Cyan
    Write-Host 'или этот скрипт ещё раз.'
    exit 0
}

Write-Host '  Сейчас GitHub откроет браузер для входа — подтвердите вход.' -ForegroundColor DarkGray
& $script:git push -u origin $Branch
if ($LASTEXITCODE -ne 0) {
    Write-Bad 'push не удался. Частые причины:'
    Write-Host '      - репозиторий не создан или назван иначе;'
    Write-Host '      - вход в GitHub не подтверждён в браузере;'
    Write-Host '      - в репозитории уже есть коммит (создали с README).'
    Write-Host "    Проверить вручную: git push -u origin $Branch"
    exit 1
}

Write-Step 'Готово'
Write-Ok "репозиторий: https://github.com/$Owner/$Repo"
Write-Host "`nУстановка для пользователей:"
Write-Host "  dsh plugin --profile <профиль> install github:$Owner/$Repo" -ForegroundColor Cyan
Write-Host "  dsh plugin --profile <профиль> install $((Get-Content (Join-Path $repoRoot 'package.json') -Raw | ConvertFrom-Json).name)" -ForegroundColor Cyan
