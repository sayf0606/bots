# Каталог-бот (Telegram)

Телеграм-бот, который принимает **PDF-каталог товаров**, извлекает таблицу и
фотографии, даёт выбрать товары по номерам и присылает **Excel c фото в ячейках**.

## Как это работает

```
PDF ──► pdf_parser.py ──► таблица (pdfplumber) + фото (PyMuPDF)
                            │  сопоставление «фото ↔ строка» по координатам
                            ▼
        фильтр по номерам ──► excel_builder.py ──► .xlsx с миниатюрами ──► чат
```

| Файл               | Ответственность                                              |
|--------------------|--------------------------------------------------------------|
| `bot.py`           | Логика Telegram-бота (ConversationHandler / FSM), запуск     |
| `pdf_parser.py`    | Разбор PDF: таблицы, фото, привязка фото к строкам, фильтр    |
| `excel_builder.py` | Сборка `.xlsx` с картинками в ячейках                         |
| `config.py`        | Токен, папки, параметры, логирование                         |

## Установка

На этой машине уже всё настроено: установлен **Python 3.12.7**
(`%LOCALAPPDATA%\Programs\Python\Python312`) и создано виртуальное окружение
`.venv` с установленными зависимостями. Проверять/переустанавливать не нужно.

Заново (или на другой машине):

```powershell
# Python 3.10+ — скачать установщик с https://python.org (winget на этой ОС нет)
cd "C:\Users\mans-PK\Documents\cloude local\catalog-bot"
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

## Настройка токена

1. Получите токен у [@BotFather](https://t.me/BotFather) (`/newbot`).
2. Скопируйте `.env.example` → `.env` и впишите токен:

```
BOT_TOKEN=123456789:AA-ВАШ_ТОКЕН
```

Токен читается из `.env` (или из переменной окружения `BOT_TOKEN`) — в коде он
не хранится.

## Запуск

```powershell
cd "C:\Users\mans-PK\Documents\cloude local\catalog-bot"
.\.venv\Scripts\python.exe bot.py
```

В Telegram: `/start` → пришлите PDF → пришлите номера (`1, 4, 7` / `1-10, 15` / `все`).

## Деплой: автозапуск при входе в Windows

Уже настроено на этой машине. Бот стартует сам при входе пользователя, работает
в фоне без окна и перезапускается при сбое — сессия Claude Code для этого не
нужна.

**Как устроено (цепочка):**

```
Планировщик задач: задача "CatalogBot" (триггер — вход в систему)
   └─ wscript.exe deploy\run_bot_hidden.vbs      (запуск без окна консоли)
        └─ deploy\run_bot_loop.cmd               (цикл авто-перезапуска)
             └─ .venv\Scripts\python.exe bot.py  (сам бот, лог → tmp\bot.log)
```

- **Один экземпляр.** В `bot.py` есть защита (замок на порту `127.0.0.1:50517`):
  второй запущенный процесс сразу выходит — не будет ошибки Telegram 409 Conflict.
- **Авто-перезапуск.** `run_bot_loop.cmd` перезапускает бота через 10 c, если он
  завершился (сбой/сеть).
- **⚠️ Зависимость от прокси.** Запросы к Telegram идут через локальный прокси
  `http://127.0.0.1:10809` (переменные `HTTP(S)_PROXY`). Если прокси-клиент
  (V2Ray/Xray и т.п.) не запущен — бот не достучится до Telegram и будет в логе
  писать `NetworkError`, пока прокси не поднимется. **Прокси должен стартовать
  тоже (желательно раньше бота).**

**Управление (PowerShell):**

```powershell
# статус
Get-ScheduledTask -TaskName CatalogBot | Select-Object State
Get-ScheduledTaskInfo -TaskName CatalogBot | Select-Object LastRunTime, LastTaskResult

# запустить / остановить задачу
Start-ScheduledTask -TaskName CatalogBot
deploy\stop_bot.cmd            # корректно гасит цикл и сам бот (двойной клик тоже ок)

# отключить / включить автозапуск
Disable-ScheduledTask -TaskName CatalogBot
Enable-ScheduledTask  -TaskName CatalogBot

# удалить задачу полностью
Unregister-ScheduledTask -TaskName CatalogBot -Confirm:$false

# смотреть логи в реальном времени
Get-Content tmp\bot.log -Wait -Tail 20
```

**Создать задачу заново** (если её нет — напр. на другой машине):

```powershell
$proj = "C:\Users\mans-PK\Documents\cloude local\catalog-bot"
$action    = New-ScheduledTaskAction -Execute "wscript.exe" -Argument ('"' + "$proj\deploy\run_bot_hidden.vbs" + '"')
$trigger   = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
$settings  = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1)
$principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName "CatalogBot" -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Force
```

Права администратора не нужны — задача выполняется от текущего пользователя и
только когда он вошёл в систему. Если ПК выключен/пользователь не вошёл — бот не
работает (для режима 24/7 нужен сервер/VPS).

## Проверено на реальном каталоге

Парсер отлажен и проверен на `Ashab end.pdf` (проформа-инвойс, 6 страниц):
разобрано **87 позиций, у 100% подтянулось фото**; независимая сверка (текст OEM
против полосы строки) дала **0 расхождений** в привязке фото к строкам. Фильтр
корректно обрабатывает пропуски в нумерации (`6, 7` → «не найдено») и повторы
номеров (`NO. 1` встречается дважды → возвращаются обе позиции).

## Как выбираются номера

- Если в шапке таблицы есть колонка вроде `№ / Артикул / Код / SKU`, бот
  фильтрует по её значениям (см. `NUMBER_COLUMN_HINTS` в `config.py`).
- Иначе номера присваиваются по порядку строк (1..N).
- Ввод понимает и артикулы, и порядковые номера, и диапазоны (`1-10`), и `все`.

## Настройки (config.py)

- `THUMB_SIZE` — размер миниатюры фото в Excel (по умолчанию 120 px).
- `NUMBER_COLUMN_HINTS` — ключевые слова для поиска колонки-номера.
- `BOT_WORK_DIR` — папка для временных файлов.

## Ограничения / заметки

- Фото привязывается к строке по вертикальному положению на странице —
  рассчитано на «Excel-подобные» каталоги (одна фотография на строку). Для
  повёрнутых страниц привязка может сбоить (в логах будет предупреждение).
- Картинка в Excel — плавающий объект, закреплённый за ячейкой; размеры ячейки
  подгоняются под фото, поэтому визуально фото внутри ячейки.
- Лимит отправки файла ботом в Telegram — 50 МБ (для таких подборок с запасом).
```
