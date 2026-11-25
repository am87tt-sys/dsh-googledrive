# Публикация `dsh-googledrive`

Два канала, оба рабочие:

| Канал | Команда установки для пользователя | Нужен ли Git |
|---|---|---|
| **npm** (рекомендуется) | `dsh plugin install @amov87/dsh-googledrive` | нет |
| **GitHub** | `dsh plugin install github:am87tt-sys/dsh-googledrive` | да, на машине пользователя |

npm лучше тем, что снимает единственный реальный барьер: у обычного человека Git
не установлен, а `pnpm` без него git-зависимость не поставит.

## Имя пакета

Опубликованное имя — **`@amov87/dsh-googledrive`** (scope npm-аккаунта).

Почему со scope, а не просто `dsh-googledrive`: имя `dsh-googledrive` в реестре
свободно, но **npm отклоняет его публикацию** с кодом `E403`:

```
Package name too similar to existing package dsh-google-drive;
try renaming your package to '@amov87/dsh-googledrive'
```

Это защита npm от подделок под существующие пакеты: имена сравниваются после
удаления дефисов и подчёркиваний, и `dsh-googledrive` совпадает с
`dsh-google-drive`. Scoped-имена (`@логин/имя`) этой проверке не подвергаются —
npm сам предлагает такой вариант в тексте ошибки.

Побочное следствие: scoped-пакеты по умолчанию **приватные**, поэтому публикация
обязательно идёт с `--access public`. В `package.json` это зафиксировано в
`publishConfig`, а скрипт релиза всё равно передаёт флаг явно.

Занятые имена, чтобы не тратить на них время:

| Имя | Кто занял |
|---|---|
| `dsh-drive` | зарезервировано (driving toolkit) |
| `dsh-plugin-drive` | зарезервировано (тот же автор) |
| `dsh-gdrive` | зарезервировано (Google Drive bridge) |
| `dsh-google-drive` | **рабочий плагин** boldandigital: OAuth + сервисный аккаунт, боковая панель |

Последнее важно знать: у нас есть конкурент с похожей задачей и другим подходом.
Наше отличие — **не нужен Google Cloud и OAuth**, но нет и боковой панели. Это
стоит явно написать в README (уже написано в FAQ), а не делать вид, что мы первые.

Имя пакета задаётся в двух местах, менять нужно оба:

- `package.json` → `"name"`
- `cordis.patch.yml` → строка `name:` в секции `insert`

Скрипт публикации проверяет, что они совпадают, и падает, если нет. При смене
scope (например, на будущий `@dsh-community/dsh-googledrive`) меняются те же два
места — и всё.

## 1. Аккаунт npm

```powershell
npm login          # откроет браузер; включите 2FA, если ещё не включена
npm whoami         # должно вывести ваш логин
```

Без аккаунта можно прогнать все проверки локально: `npm run release:check`.

## 2. Проверка перед публикацией

```powershell
npm run release:check
```

> **Windows: если PowerShell не даёт запустить `npm`** с ошибкой
> «выполнение сценариев отключено в этой системе» — это политика выполнения
> PowerShell, а не проблема npm. В PowerShell команда `npm` — это `npm.ps1`,
> и по умолчанию Windows запрещает такие скрипты. Лечится одной командой
> (без прав администратора, только для вашей учётной записи):
>
> ```powershell
> Set-ExecutionPolicy -Scope CurrentUser -ExecutionPolicy RemoteSigned
> ```
>
> После этого перезапустите терминал. Если менять политику нельзя или не
> хочется — есть обходы: писать `npm.cmd run release:check` вместо `npm run …`,
> либо запускать скрипт напрямую, вообще без npm-обёртки:
>
> ```powershell
> node scripts\publish.mjs --check
> ```
>
> Второй способ работает всегда: `node.exe` — обычный исполняемый файл, а
> `scripts/publish.mjs` сам вызывает npm через его CLI-файл, минуя `.ps1`-обёртку.
>
> **Если вместо русского текста «кракозябры»** — это кодовая страница консоли
> (CP866), а не ошибка. Скрипт переключает её на UTF-8 сам; если этого не
> произошло, выполните в том же окне перед командой:
>
> ```powershell
> chcp 65001
> ```
>
> **PowerShell ISE (Интегрированная среда сценариев) не подходит вообще**: он
> декодирует вывод внешних программ как CP1251, поэтому русский текст
> превращается в `РџСЂРёРІРµС‚`, и `chcp` там бесполезен — у ISE нет настоящей
> консоли. Работайте в обычном окне PowerShell или в Windows Terminal. Если
> выйти из ISE нельзя, спасает строка перед командой:
>
> ```powershell
> [Console]::OutputEncoding = [System.Text.Encoding]::UTF8
> ```
>
> На саму публикацию кодировка не влияет — только на читаемость вывода.

Скрипт `scripts/publish.mjs` проверяет по порядку:

1. **Манифест** — `name`, semver-версия, MIT, `type: module`, наличие `dsh.bundle.patch`
   и совпадение имени в патче.
2. **Файлы** — все обязательные файлы на месте, `files` не ссылается на несуществующие пути.
3. **Секреты** — сканирует код и документы на URL развёрнутого Apps Script, id
   развёртывания, токены GitHub/npm/AWS и жёстко прописанные hex-токены.
   Настоящий токен в репозитории — единственная ошибка, которую нельзя исправить
   после публикации.
4. **Тесты** — запускает `test/tools.test.mjs` и `node --check` для всех модулей.
5. **Имя в реестре** — спрашивает npm, свободно ли имя; если занято, проверяет,
   ваш ли это пакет, и падает с понятным текстом, если чужой.
6. **Состав tarball** — `npm pack --dry-run --json`: обязательные файлы внутри,
   служебного (`node_modules`, `test/`, `scripts/`, `_drive/`, `.env`) — нет.

Выход с ошибкой означает, что публикация не начнётся. Это сделано специально.

## 3. Публикация

```powershell
npm run release:dry     # полный прогон + npm publish --dry-run, ничего не отправляет
npm run release         # реальная публикация (спросит подтверждение)
```

Полезные флаги (передаются после `--`):

```powershell
npm run release -- --bump patch      # 1.0.0 → 1.0.1, затем публикация
npm run release -- --tag beta        # dist-tag beta вместо latest
npm run release -- --otp 123456      # код 2FA для неинтерактивного запуска
npm run release -- --yes             # без вопроса-подтверждения (для CI)
```

После успеха скрипт печатает адрес пакета и готовую команду установки.

## 4. Проверка после публикации

```powershell
npm view @amov87/dsh-googledrive version dist.tarball
dsh plugin --profile <профиль> install @amov87/dsh-googledrive
```

Затем в чате: `gdrive_ping`. Если инструменты `gdrive_*` появились и отвечают —
опубликованная версия действительно работает, а не просто загрузилась.

> **⚠️ Перед установкой из реестра поверх локальной (`link:`) — сделайте бэкап.**
> Мы наступили на это на практике: pnpm, заменяя `link:`-зависимость на пакет из
> реестра, **опустошил связанный каталог**. Пропали `test/`, `scripts/` и
> `.gitignore` — всё, чего нет в опубликованном tarball (пакет содержит только
> файлы из `files`). Исходники удалось восстановить из журнала сессии, но это
> везение, а не процесс.
>
> Поэтому: `git commit` + `git push` **до** смены способа установки. Если Git ещё
> не настроен — хотя бы скопируйте каталог рядом.
>
> **Активация после смены источника требует перезапуска DSH.** Загрузчик кеширует
> разрешение пакета на всё время жизни процесса: после установки из реестра он
> может попытаться импортировать файл по старому пути и сообщить
> `failed to import: ENOENT …`. Это не дефект пакета — файлы на месте, манифест
> верный, в нашем случае 21 из 21 файла совпали с tarball побайтно. Перемонтирование
> строки (`set_plugin` off/on) кеш не сбрасывает, помогает только перезапуск.

## 5. Обновление версии

```powershell
npm run release -- --bump patch
```

`npm version` меняет версию без git-тега (`--no-git-tag-version`), поэтому тег
ставится отдельно, если он нужен:

```powershell
git tag v1.0.1; git push --tags
```

Нельзя переопубликовать ту же версию — npm отклонит. Отменить публикацию можно
только целиком и только 72 часа (`npm unpublish dsh-googledrive@1.0.1`), после
этого имя версии остаётся сожжённым. Поэтому и существует шаг проверок.

### Две версии — это не ошибка

| Где | Что означает | Сейчас |
|---|---|---|
| `version` в `package.json` | версия npm-пакета; растёт с каждым релизом | `1.0.0` |
| `SCRIPT_VERSION` в `apps-script/Code.gs` | версия протокола моста; растёт только при изменении контракта в [PROTOCOL.md](PROTOCOL.md) | `2.0.0` |

Их нельзя синхронизировать «для красоты»: клиент по `SCRIPT_VERSION` решает,
доступны ли действия с Документами и `format:` у `gdrive_download`. Если поднять
версию скрипта, не добавив действий, старые развёртывания начнут обещать
возможности, которых у них нет.

---

# Канал GitHub

Нужен, если хочется дать людям установку из репозитория, и просто как зеркало кода.

## Самый быстрый способ: один скрипт

```powershell
cd "D:\YandexDisk\AI project\dsh-googledrive"
.\scripts\publish-to-github.ps1
```

Он делает всё, что можно автоматизировать:

1. находит Git, а если его нет — предлагает установить через winget (появится UAC);
2. создаёт локальный репозиторий и первый коммит;
3. настраивает `origin` на `https://github.com/<логин>/dsh-googledrive.git`;
4. объясняет, какой репозиторий создать, и делает `push` — GitHub откроет браузер для входа.

От вас нужны только два действия, которые может сделать лишь человек: подтвердить
установку Git и создать пустой репозиторий на github.com. Повторный запуск
безопасен: скрипт ничего не удаляет и не перезаписывает.

Параметры, если логин отличается: `.\scripts\publish-to-github.ps1 -Owner mylogin`.
Если PowerShell блокирует запуск скриптов, см. врезку в разделе 2 (или запустите
`powershell -ExecutionPolicy Bypass -File .\scripts\publish-to-github.ps1`).

## Вручную

### Git на этой машине не установлен

```powershell
winget install --id Git.Git -e --source winget
```

Закройте и откройте терминал заново, проверьте `git --version`.

## Публикация репозитория

```powershell
cd "D:\YandexDisk\AI project\dsh-googledrive"

git init
git add .
git commit -m "dsh-googledrive 1.0.0: Google Drive, Docs and Sheets for DeepSeek Harness"

git branch -M main
git remote add origin https://github.com/<ВАШ-ЛОГИН>/dsh-googledrive.git
git push -u origin main
```

Репозиторий на GitHub создавайте **пустым** (без README, .gitignore и лицензии) и
называйте `dsh-googledrive`, чтобы имя совпадало с пакетом.

Пароль при первом `push` — не пароль от аккаунта, а Personal Access Token
(Settings → Developer settings → Tokens (classic), галочка `repo`). Или:

```powershell
gh auth login    # вход через браузер
gh repo create dsh-googledrive --public --source . --remote origin --push
```

## Без установки Git вообще

1. На GitHub: **New repository** → имя `dsh-googledrive` → **Public** → **Create
   repository** (без README).
2. **Add file → Upload files**, перетащите содержимое папки `dsh-googledrive`
   целиком (`index.js`, `lib`, `test`, `docs`, `locale`, `apps-script`, `scripts`,
   `skills`, `package.json`, `cordis.patch.yml`, `README.md`, `LICENSE`,
   `.gitignore`, `PROTOCOL.md`, `PUBLISHING.md`).
3. Commit message: `dsh-googledrive 1.0.0` → **Commit changes**.

Чего не загружать: `node_modules` (в проекте их нет — зависимостей ноль), `_drive/`,
`.env`.

## GitHub Actions + provenance (по желанию)

Сильные проекты публикуют из CI с подписью provenance — npm показывает, что
tarball собран из указанного коммита. Для этого:

1. На npmjs.com: **Settings → Publishing → Trusted Publisher → GitHub Actions**,
   указать репозиторий и имя workflow.
2. В репозитории создать `.github/workflows/release.yml`, который на тег делает
   `npm ci`, `npm run release:check`, `npm publish --provenance`.

Секреты в этом случае не нужны: npm доверяет OIDC-токену GitHub. Это следующий
шаг после первого ручного релиза, а не условие.

---

## Чек-лист перед публикацией

- [ ] `npm run release:check` — без ошибок.
- [ ] `npm run release:dry` — состав tarball верный.
- [ ] `package.json` и `cordis.patch.yml` содержат одно и то же имя.
- [ ] Настоящего токена и URL развёртывания в репозитории нет
      (скрипт проверяет, но глазами тоже стоит).
- [ ] `apps-script/Code.gs` содержит заглушку `CHANGE_ME_GENERATE_A_RANDOM_32_HEX`.
- [ ] README объясняет установку человеку, который не знает внутренностей.
- [ ] Тесты зелёные, версия поднята.

## Частые ошибки npm

| Ошибка | Причина и что делать |
|---|---|
| `403 You do not have permission to publish` | Имя занято чужим владельцем — меняйте `name` в двух местах. |
| `403 Package name too similar to existing package` | Защита от подделок: имя совпадает с существующим после удаления дефисов. Лечится scope: `@логин/имя`. |
| `401 Unauthorized` | Не выполнен `npm login` или истёк токен. |
| `EOTP` | Нужен код 2FA: `--otp 123456`. |
| `EPUBLISHCONFLICT` | Такая версия уже есть. Поднимите версию. |
| `Invalid name` | Имя должно быть в нижнем регистре, без пробелов и заглавных букв. |
| `npm ERR! code EJSONPARSE` | Сломан `package.json` — скрипт поймает это на первом шаге. |
| `Не удалось загрузить файл …npm.ps1, так как выполнение сценариев отключено` | Политика выполнения PowerShell, не ошибка npm. См. врезку в разделе 2: `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned`, либо `npm.cmd`, либо `node scripts\publish.mjs`. |
| `не удалось запустить node: spawnSync … EPERM` | Процессы запрещены средой (агент в песочнице, жёсткий CI). Запустите из обычного терминала или добавьте `--skip-spawn-checks`, но тогда прогоните `node test\tools.test.mjs` вручную. |

## Что дальше

Яндекс.Диск — второй провайдер по тому же протоколу, см.
`docs/ROADMAP-yandex.md`. Транспорт (`lib/bridge.js`) ничего не знает о Google, а
инструменты (`lib/tools.js`) — о HTTP, поэтому второй провайдер добавляется, не
трогая первый.
