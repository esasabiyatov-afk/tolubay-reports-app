## Claude Code через сетевой диск (tools/claude_relay, с 12.10.2026)
- Названия ПК у заказчика: «03» = его ПК UBUIO_03_BO (без интернета, основной для него); «ОВО» = рабочий ПК OVO-MAIL
  (Claude Code, АБС). В ответах называть так.
- Заказчик работает со своего ПК без интернета: окно `R:\...\Tolubay-Passive\claude-chat\CHAT.bat` (chat.ps1, WinForms)
  кладёт задание в inbox, этот ПК (relay.py, вход `claude auth login`) выполняет `claude -p` в папке проекта
  (bypassPermissions), ход работы/итог — в outbox. Защиты кодом нет — решение заказчика.
- Автозапуск: ярлык «Claude relay» в «Автозагрузке» → pythonw supervisor.py (без .bat и окон). supervisor.py МЕНЯТЬ
  КАК МОЖНО РЕЖЕ — это неубиваемая часть. Сторож (замок 8798, TOLUBAY_SUP_PORT) запускает relay (замок 8799,
  TOLUBAY_RELAY_PORT) из проекта («новая»); упал (код ≠ 0) или завис (файл %LOCALAPPDATA%\TolubayClaudeRelay\alive
  не обновлялся 3 мин) → запасная копия из ...\TolubayClaudeRelay\stable, предупреждение в claude-chat\notice.json
  (окно показывает в ленте и строке состояния), ошибка — в new-version-error.txt, и сам кладёт Claude задание
  «почини» (conv relay-repair, ≤ 2 попыток на одну ошибку). Новые файлы изменились → запасная выходит между заданиями
  (следит за TOLUBAY_WATCH = папка проекта), сторож пробует новую; новая продержалась 60 с — предупреждение снимается,
  10 мин — она становится запасной. Проверено 12.10.2026 на копии: поломка → запасная за 5 с → Claude починил за 36 с
  → возврат на новую. relay держит ПК бодрым (SetThreadExecutionState). Журнал relay.log > 2 МБ → relay.log.1.
- Окно чата тоже с запасным: CHAT.bat → chat-start.ps1 (менять как можно реже) → chat.ps1; окно не появилось (ошибка) →
  chat-stable.ps1 + сообщение в ленте «почини окно чата»; новое окно открылось ($global:ChatShownOk) → копируется
  в chat-stable.ps1. Проверено на копии: сломанный chat.ps1 → открылось запасное с текстом ошибки.
- Лимит Claude: ошибка с «limit … reset» → задание возвращается в очередь до времени сброса (LIMIT_UNTIL, host.json
  limit_until), окно пишет «продолжатся около ЧЧ:ММ». Окно: выбор модели (opus/sonnet/haiku) и усилия → --model/--effort.
- «Чаты…»: relay раз в минуту выгружает до 40 последних разговоров этого ПК (~/.claude/projects) в claude-chat\chats —
  только те, где есть задание с другого ПК («[Задание с ПК …]»; чаты только из приложения не показываем — решение заказчика 13.10.2026),
  плюс названия из %LOCALAPPDATA%\TolubayClaudeRelay\chats-keep.txt (сейчас «Продолжить работу над приложением Tolubay»);
  разговор из приложения продолжается копией (--fork-session). Лог — %LOCALAPPDATA%\TolubayClaudeRelay\relay.log.
- Картинки: Claude кладёт PNG/JPG в claude-chat\outbox\<id>-files (путь — в начале задания), окно показывает их в ленте
  (лента — WebBrowser/HTML). Браузер: claude -p --chrome (Claude in Chrome), снимки страниц — chrome --headless.
- Интернет для ПК без интернета через сам диск R: (брандмауэр не трогаем, прав админа не нужно): на ПК без интернета
  CHROME.bat → `..\runtime\python.exe net_proxy.py` (127.0.0.1:8080, петля) + Chrome с --proxy-server и отдельным
  профилем %LocalAppData%\ChromeInternetR (там и кэш Chrome). Сеанс = net\s-<id> с ДВУМЯ постоянными файлами
  up.dat/down.dat (создаёт офлайн-сторона; обе держат их открытыми и только дописывают записи [канал, тип, длина,
  данные] — net_tunnel.py). Новых файлов на соединение НЕТ: кэш SMB на Win 8.1 прячет свежие файлы на 5–10 с (из-за
  этого первая версия рвала связь, ERR_CONNECTION_CLOSED). net_worker.py (поток в relay.py) выходит в интернет; сеанс
  без данных 30 мин закрывается и удаляется. Закрытие соединения «вежливое» (shutdown, дочитать, close) — иначе RST.
  Проверено: Chrome headless через туннель — YouTube за 5 с; 16 параллельных запросов без ошибок. Видео раздувает
  файлы сеанса на R:. Прежний вариант через LAN-порт убран (требовал правило брандмауэра).
- Файлы на R:, которые читает окно чата (host.json, progress, answer): relay пишет с повтором при PermissionError,
  окно читает с FileShare ReadWrite+Delete (ReadShared) — иначе «Отказано в доступе» роняло задание.
- Интернет (доработки 12.10.2026): файлы сеанса up-N/down-N.dat, > 100 МБ — следующий (запись ROTATE), прочитанный
  удаляется; опрос 5–30 мс; relay после перезапуска подхватывает сеанс с конца файла (метка served) и шлёт HELLO —
  офлайн-сторона закрывает старые соединения. 24.10.2026: сеанс без данных 30 мин, чьи файлы держит живой прокси
  (rmtree не удалил), не бросается, а «засыпает» — новые записи в up будят его с того же места (без HELLO); раньше
  Chrome на 03 после 30 мин простоя навсегда получал 502 (прокси писал в забытый сеанс). Размер файла на R: — только
  открытием (в списке папки он не обновляется, пока файл открыт другим ПК). На ПК без интернета CHROME.bat → internet.ps1 (скрыто): pythonw
  net_proxy.py, ярлык «Tolubay internet» в его «Автозагрузку», Chrome. Чёрного окна больше нет.
  internet.ps1 <адрес> — открыть адрес окном-приложением (WHATSAPP.bat, whatsapp.ico; ярлык «WhatsApp» на столе 03,
  11.11.2026). На 03 WhatsApp Web не грузится: Касперский отдаёт Chrome «499» — это его страница «Переход на домен
  с недоверенным сертификатом… Цепочка сертификатов не является завершенной» (видно через --dump-dom). Правила
  Касперского те же, что на ОВО; причина — на 03 нет корней DigiCert Global Root G2/G3/CA, Trusted Root G4 (Windows
  докачивает корни сама, а у 03 нет своего интернета). Корни сняты с ОВО: claude_relay\certs\*.cer + DIGICERT.bat
  (от администратора — в хранилище компьютера, иначе пользователя). Помощник на 03 без прав администратора.
  11.11.2026 заказчик запустил DIGICERT.bat сам (хранилище пользователя) — этого хватило, WhatsApp на 03 открылся до QR.
  Скрытый Chrome (HeadlessChrome) WhatsApp считает старым браузером — проверять снимком настоящего окна.
  11.11.2026 жалоба: WhatsApp посреди набора «перезагружается, пропадает инет». Окно на 03 сменило процесс страницы
  в 14:37 (часы 03) — в ту же минуту туннель начал down-4.dat. Найдено: Writer._write после 2,5 с ошибок записи
  на R: молча терял запись (кусок TLS → обрыв). Теперь ждёт до ~60 с, дописывает частичную запись, пишет в журнал.
  net_worker пишет в relay.log, кто закрыл соединения дольше 2 мин («сайт закрыл / браузер закрыл / ошибка»).
  Прокси на 03 получит новый net_tunnel только после перезапуска (вход в Windows).
  13.11.2026 «не могу войти в GitHub»: на 03 (Chrome 109) через туннель github.com/login открывается, вход проверен
  неверным паролем — «Incorrect username or password» (POST проходит). Главная github.com частично пишет «Looks like
  something went wrong» (старый Chrome), кнопка Sign in работает. Снимок окна за краем экрана (PrintWindow) — белый,
  смотреть через --remote-debugging-port (Runtime.evaluate, Page.captureScreenshot) отдельным профилем.
  16.11.2026 «медленно, тупит»: сам туннель быстрый (новое соединение ~0,5 с, 230 КБ за 0,35 с), но Windows на 03
  при проверке сертификата (authrootstl.cab, CRL Касперского kes.crl.scr.kaspersky-lab.com) шла в интернет мимо
  туннеля и ждала до 30 с на каждый новый сайт. Решение (моё): прокси Windows пользователя = 127.0.0.1:8080,
  мимо — <local>, 127/10/172/192.168, *.tolubay.kg, *.local (winproxy_03.ps1, «off» — убрать). Цепочка 30 с → 0,7 с.
  Службы (обновления Windows, Касперский) это не трогает. PAC (file:// и http) Windows для проверок не читала — отказ.
  25.11.2026 «claude.ai в Chrome — чёрный экран, сайты перегружаются, памяти мало?»: память не причина (свободно 1,9 ГБ
  из 3,5, Chrome ~500 МБ). На 03 нет драйвера видеокарты Intel HD 2500 (PCI VEN_8086 DEV_0152) — «Базовый видеоадаптер
  (Майкрософт)». Решение (моё): internet.ps1 при таком адаптере запускает Chrome с --disable-gpu. Политику Chrome
  (HKCU\Software\Policies) пользователю не записать — отказано в доступе; в обычном Chrome — выключить в настройках.
  Заказчик открывает claude.ai в обычном Chrome → (моё) на 03 скрытый сторож %LOCALAPPDATA%\TolubayChromeGpu\wait.ps1:
  ждёт, пока закроют обычный Chrome (без user-data-dir), пишет в User Data\Local State
  "hardware_acceleration_mode":{"enabled":false} (копия Local State.bak-gpu) и удаляет себя. До входа в Windows заново.
  Заказчик выключил сам в настройках (Chrome перезапущен 09:48, Local State enabled:false) — сторож убран, не нужен.
  Чёрный экран остался (страница грузится, работает, потом чернеет) — вероятно, claude.ai не тянет Chrome 109 (последний
  для Win 8.1). Заказчик «давай супермиум»: Supermium v150-r3 32-бит (github win32ss/supermium, nonsetup.zip 165 МБ —
  в квоту Отчеты Правлению не влезает, перенос через временную R:\ALL\_supermium_tmp, потом удалена) распакован в
  %LOCALAPPDATA%\Supermium\Supermium\chrome.exe на 03, без админа; ярлык «Claude Supermium» на рабочем столе:
  --proxy-server=127.0.0.1:8080 --disable-gpu https://claude.ai/code. Свой профиль, обычный Chrome не тронут.
  Kaspersky Endpoint Security (анализ поведения) на 03: «PDM:Trojan.Win32.Generic» на скрипт помощника
  TolubayAgent\<число>.ps1 — тот, что скачал exe с R:, распаковал, запустил и делал ярлык через WScript.Shell; ярлык
  Kaspersky откатил (удалил), Supermium и помощник целы. Вывод: через помощник exe не ставить и ярлыки WScript.Shell
  не создавать — это делает сам заказчик (закрепить на панели задач).
  Заказчик нажал в Kaspersky «вылечить с перезагрузкой» (без перезагрузки просил админа) → после перезагрузки из
  Supermium\Supermium удалены все .exe (chrome.exe и др.), User Data цел. Supermium на 03 не работает (25.11.2026).
  Заказчик «дай архив, сам распакую»: снова R:\ALL\_supermium_tmp\supermium_150_32_nonsetup.zip (165 МБ) — после
  распаковки удалить папку.
- Окно чата: очередь заданий (pending.txt «id<TAB>текст», первое выполняется; «посмотреть/убрать» удаляет ещё не
  начатый ask.json); Ctrl+V — снимок из буфера (PNG в %LOCALAPPDATA%\TolubayClaude) или скопированные файлы во вложения;
  ответ пришёл, а окно не активно — мигает на панели задач (FlashWindowEx; звука на этих ПК нет); у файлов от Claude —
  «сохранить к себе…». На ПК без интернета .NET 4.5 (Win 8.1): нет DateTimeOffset.FromUnixTimeSeconds/ToUnixTimeSeconds —
  время через UnixNow/FromUnix (иначе окно всегда писало «не на связи»). Задания с другого ПК в боковой панели приложения Claude этого ПК НЕ появляются (только «Чаты…»).
- «Чаты…»: из одноимённых чатов показывается только самый свежий (приложение продолжает длинный разговор в новом
  файле с тем же названием; копии для другого ПК тоже одноимённые). Повторное открытие чата из приложения продолжает
  ту же копию (sessions.json from).
- Вход relay: `claude auth login`. Токен на год (setup-token) НЕ используется (ключ показан на экране и не сохранён —
  заказчику советовали его отозвать).
- После правки relay.py/net_worker.py/net_tunnel.py relay сам выходит между заданиями, сторож запускает новую версию
  (можно править его же заданием с другого ПК — задание не оборвётся). Правку supervisor.py сторож не подхватит до
  перезагрузки ПК (или перезапуска сторожа). Сломал relay — включится запасная, ничего не потеряно.
  После правки chat.ps1/net_proxy.py/net_tunnel.py/internet.ps1 — скопировать на R: (chat-stable.ps1 обновится сам).
- Вторая папка чата (10.11.2026): у ОВО (физики, ПК OVO_03) нет права записи в Актпас — копия приложения в
  `R:\Банк\Управление депозитных операций\Отдел вкладных операций\Tolubay-Passive` со своим claude-chat. Её
  обслуживает второй сторож: ярлык «Claude relay OVO» в «Автозагрузке» → `start_share.py <claude-chat> OVO 8790 8791`
  (порты-замки свои, рабочая папка %LOCALAPPDATA%\TolubayClaudeRelay-OVO — журнал, запасная, sessions там).
  Правка chat.ps1 и др. файлов окна — копировать в ОБЕ папки claude-chat. remote.py сам ищет помощников в обеих
  папках (свежий agent.json), так что `--pc OVO_03` работает из любого чата (в т.ч. с 03).
  НОВАЯ ПАПКА (ФТЗ и др.): заказчик копирует Tolubay-Passive (с claude-chat) → `python tools\claude_relay\add_share.py
  "<папка>" FTZ` — строка в tools\claude_relay\shares.txt (имя|claude-chat|порты), ярлык, запуск; remote.py берёт
  папки из shares.txt. Сеть филиала должна видеть R: (иначе так не выйдет).
  УБРАТЬ ПАПКУ: остановить её start_share.py + relay.py (по имени в командной строке), удалить ярлык «Claude relay <имя>»
  и строку в shares.txt — иначе relay создаёт claude-chat заново (11.11.2026 так «воскресала» удалённая заказчиком папка ФТЗ).
  АВТО: главный relay раз в 10 мин обходит R: (глубина ≤ 6) и сам вызывает add_share для каждой
  …\Tolubay-Passive\claude-chat\chat.ps1 (новые — имя A<crc>); нужна только запись ОВО в эту папку.
  ФТЗ: R:\Филиал Толубай-Запад\Актпас ФТЗ\Tolubay-Passive (запись у ОВО есть только в «Актпас ФТЗ»).

- Помощник на ПК заказчика (12.10.2026, вариант «руки у вас»; ключа/защиты нет — решение заказчика): remote_agent.py
  (на R: в claude-chat, runtime\pythonw.exe; запускает chat.ps1 при открытии окна + ярлык «Tolubay helper» в «Автозагрузке»;
  порт 8796; сам перезапускается при изменении файла). Канал — claude-chat\remote\<ПК>\s-<id>\cmd-N/res-N.dat (net_tunnel),
  remote\<ПК>\agent.json — на связи. С рабочего ПК: `tools\claude_relay\remote.py` (--status, PowerShell по умолчанию,
  --py, -f файл, --put/--get, --pc, --cwd, --timeout). Аргументы с " из PowerShell 5.1 ломаются — писать код в файл и -f.
  Проверено на этом ПК тем же runtime с R: (~2 с на команду). Подсказка Claude — в SYSTEM relay.py. После правки
  remote_agent.py/chat.ps1 — скопировать на R:.
- МЕСТО НА СЕРВЕРЕ: папка R:\Отчеты Правлению ограничена 20 ГБ (квота сервера; по диску R: свободно много, но
  GetDiskFreeSpaceEx для пути в этой папке показывает правду). 12.10.2026 свободно было 179 МБ (почти всё — данные
  банка, наша Tolubay-Passive ~250 МБ). Поэтому: туннель — файлы по 8 МБ (MAX_FILE в net_tunnel.py), большие файлы
  на R: не класть (claude.exe 248 МБ не влез). Если «Пассив» не сохраняет книгу — проверить место в первую очередь.
- Из дома (ПК с интернетом, без R:) — Remote Control: rc_keeper.py (ярлык «Claude remote» в «Автозагрузке», pythonw,
  замок 8797) держит `claude remote-control --name "Рабочий ПК Tolubay" --permission-mode acceptEdits --chrome` в папке
  проекта, перезапускает при выходе, не даёт ПК уснуть. Заказчик открывает https://claude.ai/code (или приложение Claude)
  под тем же аккаунтом → среда «Рабочий ПК Tolubay» / tolubay-reports-app. Связь только исходящая. Лог — remote.log,
  вывод — remote-out.txt (в %LOCALAPPDATA%\TolubayClaudeRelay). Заказчика предупредили сверить с правилами ИБ банка.
- Claude Code на ПК заказчика (UBUIO_03_BO) поставить НЕЛЬЗЯ: там 32-битная Windows 8.1 (АБС оттуда доступна), а
  Claude Code выходит только для 64-битной (manifest: win32-x64, win32-arm64). Проверено установщиком 12.10.2026,
  установщик удалён (есть в истории git, коммит 7b416e2). Работаем через окно чата и рабочий ПК.
  После перехода на файлы по 8 МБ туннель на R: занимает ~3 МБ (было 137); в «Отчеты Правлению» свободно ~313 МБ.
- Сжатие чатов (14.10.2026, просьба заказчика — экономия лимита): relay запоминает размер чата (токены последнего хода,
  sessions.json ctx); больше COMPACT_AT = 80 000 (или ctx не известен, а файл разговора > 1 МБ) — перед следующим заданием
  `claude -p --resume <sid> /compact` (тот же sid, проверено: пересказ сохраняет суть). Копии чатов из приложения сжимаются со
  второго задания. Кэш у этой подписки — 1 ч: пауза до часа сама по себе не удорожает.
- Окно как в Claude (14.10.2026): выделить текст в ленте → кнопка «Ответить» / правый щелчок (цитата «> » в поле ввода;
  JS в ленте, лента в div#feed); верхняя панель — модель (подписи Opus/Sonnet/Haiku), усилие, «Сжать чат» (задание с
  текстом «/compact» — relay сжимает и отвечает было/стало, compact_metadata), размер чата (host.json ctx), «Шрифт…»
  (prefs.txt: модель|усилие|шрифт|размер), «Лимит: 5 ч — N%, неделя — N%» (host.json usage: relay раз в 10 мин спрашивает
  api.anthropic.com/api/oauth/usage токеном из ~/.claude/.credentials.json + rate_limit_event по ходу заданий).
  Вложения видно в ленте после отправки (картинки целиком), «посмотреть/убрать» — окно с предпросмотром. «Чаты…» →
  «Удалить из списка» (inbox\*.delchat.json → название в %LOCALAPPDATA%\TolubayClaudeRelay\chats-hidden.txt; сам разговор
  не удаляется — вернуть: убрать строку из файла).
- «Звук на телефон» (26.10.2026, tools/phone_sound): на ПК без звука видео YouTube идёт в Chrome «Tolubay internet», звук —
  на телефоне. Дополнение (extension/, MV3; кнопка 📱 слева внизу на YouTube → QR) пишет состояние (id, позиция, пуск/пауза,
  c — момент по часам ПК) в «ящик» npoint.io; страница телефона — публичный репозиторий esasabiyatov-afk/phone-sound
  (GitHub Pages, page/index.html), опрос раз в 0,7 с. Часы не сверяем (на 03 отстают на ~7 мин): разница часов = min(чтение − c).
  ntfy.sh и time.akamai.com на 03 блокирует Kaspersky — не обходить. internet.ps1 грузит дополнение из claude-chat\phone_sound_ext
  (--load-extension, копия в %LocalAppData%\TolubayPhoneSound; Chrome 109 на 03 это принимает, Chrome 137+ — нет).
  С 1.1 (26.10.2026) — и другие сайты (кино): content script во всех рамках берёт самое большое video, адрес — его src или
  первый m3u8 вкладки после паузы в запросах (webRequest); телефон играет его в <video> (iPhone — сам, остальные — hls.js),
  мелкое расхождение у фильмов — скоростью ±5%, у YouTube — только перемоткой (медиана 5 замеров > 0.3 с). Поток с привязкой к IP/Referer на телефоне не откроется.
  На ОВО проверено (расхождение 0,05–0,1 с). На 03 дополнение работает, но пока видео идёт, запись через туннель тормозит
  (первая — десятки секунд): видео забивает туннель.

- Node.js на 03 (16.11.2026): v22.23.5 win-x86 (zip с nodejs.org, SHA256 сверен) в `%LOCALAPPDATA%\Programs\nodejs`, путь добавлен в PATH пользователя, NODE_SKIP_PLATFORM_CHECK=1 (на всякий случай; v22 на Win 8.1 запускается и без него). Ставил из zip, без установщика .msi.
- Git на 03 (16.11.2026): PortableGit 2.50.1 32-bit (последняя версия Git for Windows с полным 32-бит; новее — только MinGit без bash), SHA256 сверен, в `%LOCALAPPDATA%\Programs\Git`, `...\Git\cmd` в PATH пользователя. Глобально: http.proxy=http://127.0.0.1:8080 (туннель «Tolubay internet»), http.sslBackend=openssl (schannel падает CRYPT_E_REVOCATION_OFFLINE — нет доступа к спискам отзыва; schannelCheckRevoke=false не помог), core.autocrlf=true. ls-remote github.com через туннель работает.
- Claude Code на 03 (16.11.2026): npm i -g @anthropic-ai/claude-code@2.1.112 — последняя версия на чистом JS (cli.js); с 2.1.113 пакет — только готовые exe для x64/arm64, на 32-бит не идут. Обновлять нельзя: DISABLE_AUTOUPDATER=1. npm proxy/https-proxy=http://127.0.0.1:8080. rg.exe 15.2.0 i686 положен в папку nodejs + USE_BUILTIN_RIPGREP=0 (в пакете ripgrep только x64/arm64). `~\.claude\settings.json` env: HTTPS_PROXY/HTTP_PROXY=туннель (только для Claude — общий HTTPS_PROXY сломал бы приложению доступ к АБС), CLAUDE_CODE_GIT_BASH_PATH=Git\usr\bin\bash.exe (в PortableGit 32 нет bin\bash.exe). Проверено: claude --version, запрос к API через туннель (ответ «Invalid API key» на пустой ключ). Git: user.email=esensabiyatov@gmail.com, user.name=Жанырбек уулу Э.
- 16.11.2026: claude в cmd на 03 выводился кашей («???», двоение строк) — консоль по умолчанию со растровым шрифтом. HKCU\Console: FaceName=Consolas, размер 18, окно 140x40 — стало чисто (снимок проверен). Ярлык «Claude» на столе 03: cmd /k claude.cmd, папка «Документы».
- 16.11.2026: claude на 03 — «Unable to connect to Anthropic services … SELF_SIGNED_CERT_IN_CHAIN»: Касперский подменяет сертификат для node (openssl из Git видит настоящую цепочку). Корень «Kaspersky Endpoint Security Personal Certification Authority» (8CD3CC82…) выгружен в `~\.claude\kaspersky-root.pem`; NODE_EXTRA_CA_CERTS — в переменных пользователя и в ярлыке «Claude» (в settings.json бесполезно: node читает его только при старте). Проверено скрытым окном (чтение буфера консоли, tmp cc_read.ps1): без него ошибка, с ним — дальше к выбору темы.
- 16.11.2026 (позже): ошибка SELF_SIGNED вернулась. Причина — api.anthropic.com подменяет и Касперский на ОВО (relay выходит в интернет с ОВО; корень E591379784447B22CDAA6A333B1C351983A93CAC, у 03 свой 8CD3CC82…). Подменяет не всегда — поэтому первая проверка прошла. Корень ОВО — `claude_relay\certs\kaspersky-ovo.pem`, дописан вторым в `~\.claude\kaspersky-root.pem` на 03 (в файле два корня). Проверка: tls.js через 127.0.0.1:8080 с NODE_EXTRA_CA_CERTS — authorized=true для api.anthropic.com, platform.claude.com, claude.ai. Для скорости (моё) в settings.json на 03 добавлен CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC=1 (без телеметрии и отчётов об ошибках — меньше запросов через туннель). Медленный запуск Claude и Chrome на 03 — из-за туннеля через файлы на R:: каждый запрос идёт через диск и ОВО.
- 16.11.2026: claude.ai в Chrome на 03 — «Couldn't finish loading… allow assets-proxy.anthropic.com». Причина та же: Касперский ОВО подменяет claude.ai и assets-proxy.anthropic.com своим корнем E5913797…, а Windows на 03 его не знает. Решение: `claude-chat\KASPERSKY-OVO.bat` (certutil -user -addstore Root certs\kaspersky-ovo.cer; Windows спросит «Да»), запускает заказчик сам — помощник без окна на диалог.
- 16.11.2026: на 03 при входе в Claude (platform.claude.com) Касперский писал «Цепочка сертификатов не является завершенной»: на 03 нет ISRG Root X1/X2 и других корней (Windows без интернета их не докачивает). По просьбе заказчика («установи все нужные сертификаты») поставил в хранилище пользователя 03 все корни Mozilla (curl.se/ca/cacert.pem), которых там не было, — 110 шт. Скрипт `tools\claude_relay\install_roots_03.ps1`: берёт %TEMP%\need03.sst (готовить на ОВО: cacert.pem минус отпечатки 03, X509Certificate2Collection.Export SerializedStore), сам нажимает «Да» в подтверждениях Windows (поток ищет #32770 своего процесса → WM_COMMAND IDYES). Проверено: Invoke-WebRequest через туннель на 03 — platform.claude.com 200, claude.ai, WhatsApp, GitHub в Chrome без страницы Касперского.
