# Tolubay — приложение отчётов

## Что делает
Локальное веб-приложение для сотрудников банка: открывается в браузере, входит
в АБС Web через HTTP-запросы (без Chrome/Selenium), скачивает отчёты и по
желанию печатает их. Сейчас есть один отчёт: «Сводный мемориальный ордер».
Новые отчёты добавляем по одному.

## Файлы
- `tolubay_reports_app.py` — точка входа и интерфейс (порт 8765).
- `src/automation_hub/tolubay.py` — запросы к АБС (вход, задания, скачивание).
- `src/automation_hub/readonly.py` — разрешённые маршруты АБС (только чтение).
- `src/automation_hub/memorial_order_xls.py` + `.ps1` — подготовка ордера к печати.
- `specs/tolubay-report-forms.json` — формы и поля всех отчётов АБС.
- `START_*.bat`, `build_portable_reports.ps1` — запуск и сборка EXE.

## Запуск и проверка
`python tolubay_reports_app.py --insecure`. Проверка одна: войти и скачать
отчёт — файл реально появился. Тестов не пишем.

## Справочник по АБС
Репозиторий `esasabiyatov-afk/abs-automation-hub-private`, ветка
`codex/day-memorial-order` — снимок АБС, его не менять. Искать точечно (grep по названию), целиком не читать:
- маршруты и поля сайта: `specs/tolubay-observed.json`;
- проверенные на живой АБС данные: `specs/tolubay-live-validation-*.json`;
- поиск клиентов и анкета: `client_lookup.py`, `README_CLIENT_LOOKUP.md`;
- контекст и решения пользователя: `AI_HANDOFF.md`.

## Правила
- АБС только на чтение; новый маршрут сначала добавить в `readonly.py`.
- `--insecure` не менять, секреты в код и логи не писать.
- Простейшее рабочее решение, без лишних фич. После каждого шага — commit.
