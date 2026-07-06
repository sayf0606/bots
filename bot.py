"""
Telegram-бот: PDF-каталог → анализ → выбор товаров → Excel с фотографиями.

Интерфейс построен на постоянной Reply-клавиатуре (главное меню всегда на
экране), а не на командах. Команды /start и /cancel оставлены как запасной
вход/сброс.

Поток:
  Меню ──[📤 Загрузить PDF]──► WAITING_PDF ──(PDF)──► анализ + inline-превью
        ──[✅ Всё верно]──► WAITING_NUMBERS ──(номера)──► Excel ──► Меню

Тяжёлый разбор PDF и сборка Excel выполняются в отдельном потоке
(asyncio.to_thread), таймауты HTTP подняты под медленную сеть.
"""
from __future__ import annotations

import asyncio
import html
import logging
import os
import socket
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
from uuid import uuid4

from telegram import (
    BotCommand,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
    Update,
)
from telegram.constants import ChatAction
from telegram.ext import (
    Application,
    CallbackQueryHandler,
    CommandHandler,
    ContextTypes,
    ConversationHandler,
    MessageHandler,
    filters,
)

import config
from excel_builder import build_excel
from pdf_parser import apply_number_column, filter_products, parse_catalog

config.setup_logging()
logger = logging.getLogger(__name__)

# Состояния диалога
WAITING_PDF, WAITING_CONFIRMATION, WAITING_NUMBERS = range(3)

# Подписи кнопок главного меню
BTN_UPLOAD = "📤 Загрузить PDF"
BTN_TEMPLATES = "📋 Мои шаблоны"
BTN_HELP = "❓ Помощь"
BTN_SETTINGS = "⚙️ Настройки"
BTN_CANCEL = "❌ Отмена"

# Маркер «это не кнопка меню» — чтобы вызывающий обработал текст по-своему.
NOT_A_BUTTON = object()

WELCOME = (
    "👋 Привет! Я собираю Excel-подборку товаров из PDF-каталога "
    "(с фото прямо в ячейках).\n\nВыбери действие на клавиатуре ниже 👇"
)
HELP_TEXT = (
    "📖 <b>Как пользоваться ботом:</b>\n\n"
    "1. Нажми <b>📤 Загрузить PDF</b> и отправь файл каталога\n"
    "2. Я проанализирую структуру и покажу превью\n"
    "3. Подтверди распознавание (или поправь колонки)\n"
    "4. Укажи номера товаров через запятую (напр. <code>1, 4, 8</code> или "
    "<code>1-10</code>, или <code>все</code>)\n"
    "5. Получи Excel с фото!\n\n"
    "⚠️ Открывай файл в Excel/LibreOffice — во встроенном предпросмотре Telegram "
    "картинки из xlsx не отображаются."
)
SETTINGS_TEXT = (
    "⚙️ <b>Настройки:</b>\n\n"
    "• Формат вывода: Excel с фото в ячейках\n"
    "• Распознавание: авто + ручная правка колонок\n\n"
    "Пока настраивать нечего 😊"
)

# Описание бота — показывается Telegram на стартовом экране под заголовком
# «Что умеет этот бот?» рядом с кнопкой «Старт» (setMyDescription, ≤512 симв.).
BOT_DESCRIPTION = (
    "Я собираю Excel-каталог с фотографиями товаров из вашего PDF 📦\n\n"
    "Как это работает:\n"
    "1️⃣ Пришлите PDF-каталог\n"
    "2️⃣ Выберите нужные товары по номерам\n"
    "3️⃣ Получите готовый Excel с фото прямо в ячейках\n\n"
    "Удобно для прайсов и коммерческих предложений.\n"
    "Нажмите «Старт», чтобы начать 👇"
)
# Короткое описание — в профиле бота и в списке чатов (≤120 симв.).
BOT_SHORT_DESCRIPTION = (
    "PDF-каталог → Excel с фото товаров. Пришлите PDF, выберите номера — "
    "получите готовую таблицу."
)


# --------------------------------------------------------------------------- #
# Клавиатуры
# --------------------------------------------------------------------------- #
def get_main_keyboard() -> ReplyKeyboardMarkup:
    """Главное меню — постоянная клавиатура, всегда на экране."""
    keyboard = [
        [KeyboardButton(BTN_UPLOAD), KeyboardButton(BTN_TEMPLATES)],
        [KeyboardButton(BTN_HELP), KeyboardButton(BTN_SETTINGS)],
    ]
    return ReplyKeyboardMarkup(
        keyboard,
        resize_keyboard=True,   # кнопки подстраиваются под экран
        is_persistent=True,     # клавиатура не прячется
    )


def get_cancel_keyboard() -> ReplyKeyboardMarkup:
    """Клавиатура во время операции — только отмена."""
    return ReplyKeyboardMarkup(
        [[KeyboardButton(BTN_CANCEL)]],
        resize_keyboard=True,
        is_persistent=True,
    )


def get_preview_keyboard() -> InlineKeyboardMarkup:
    """Inline-кнопки под сообщением с анализом каталога."""
    return InlineKeyboardMarkup(
        [
            [
                InlineKeyboardButton("✅ Всё верно", callback_data="confirm"),
                InlineKeyboardButton("✏️ Изменить колонки", callback_data="edit_cols"),
            ],
            [
                InlineKeyboardButton("🖼 Проверить фото", callback_data="check_photos"),
                InlineKeyboardButton("❌ Отмена", callback_data="cancel"),
            ],
        ]
    )


def _columns_keyboard(catalog) -> InlineKeyboardMarkup:
    """Inline-список колонок для выбора колонки-номера."""
    rows = []
    for i, col in enumerate(catalog.columns):
        label = (col[:26] + "…") if len(col) > 26 else col
        mark = "✅ " if col == catalog.number_column else ""
        rows.append([InlineKeyboardButton(f"{mark}{label}", callback_data=f"setnum:{i}")])
    rows.append([InlineKeyboardButton("⬅️ Назад", callback_data="back_preview")])
    return InlineKeyboardMarkup(rows)


# --------------------------------------------------------------------------- #
# Тексты
# --------------------------------------------------------------------------- #
def _preview_text(catalog) -> str:
    with_photos = sum(1 for p in catalog.products if p.image)
    cols = ", ".join(html.escape(c) for c in catalog.columns)
    numcol = html.escape(catalog.number_column) if catalog.number_column else "по порядку (1..N)"
    sample = ", ".join(html.escape(p.number) for p in catalog.products[:12])
    if len(catalog.products) > 12:
        sample += " …"
    return (
        "🔎 <b>Анализ каталога</b>\n\n"
        f"Товаров: <b>{len(catalog.products)}</b> (с фото: {with_photos})\n"
        f"Колонка с номером: <b>{numcol}</b>\n"
        f"Колонки: {cols}\n\n"
        f"Доступные номера: {sample}\n\n"
        "Проверьте распознавание и подтвердите ⬇️"
    )


# --------------------------------------------------------------------------- #
# Центральный обработчик кнопок меню
# --------------------------------------------------------------------------- #
async def handle_text_buttons(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Обрабатывает нажатия кнопок главного меню и «Отмена».

    Возвращает:
      * состояние (WAITING_PDF) или ConversationHandler.END — для перехода;
      * None — кнопка обработана, состояние менять не нужно;
      * NOT_A_BUTTON — текст не является кнопкой (обработает вызывающий)."""
    text = (update.message.text or "").strip()

    if text == BTN_UPLOAD:
        await update.message.reply_text(
            "📄 Отправь мне PDF-файл с каталогом товаров.",
            reply_markup=get_cancel_keyboard(),
        )
        return WAITING_PDF

    if text == BTN_TEMPLATES:
        templates = context.user_data.get("templates", {})
        if not templates:
            await update.message.reply_text(
                "У тебя пока нет сохранённых шаблонов.\n"
                "Загрузи PDF — после обработки я запомню его структуру."
            )
        else:
            msg = "📋 <b>Сохранённые шаблоны:</b>\n\n"
            for name, data in templates.items():
                msg += (f"• {html.escape(name)} — {data.get('product_count', '?')} тов., "
                        f"колонка-номер: {html.escape(str(data.get('number_column') or '—'))}\n")
            await update.message.reply_text(msg, parse_mode="HTML")
        return None

    if text == BTN_HELP:
        await update.message.reply_text(HELP_TEXT, parse_mode="HTML")
        return None

    if text == BTN_SETTINGS:
        await update.message.reply_text(SETTINGS_TEXT, parse_mode="HTML")
        return None

    if text == BTN_CANCEL:
        context.user_data.pop("catalog", None)
        await update.message.reply_text("Операция отменена.", reply_markup=get_main_keyboard())
        return ConversationHandler.END

    return NOT_A_BUTTON


# --------------------------------------------------------------------------- #
# Команды (запасной вход/сброс)
# --------------------------------------------------------------------------- #
async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data.pop("catalog", None)
    await update.message.reply_text(WELCOME, reply_markup=get_main_keyboard())
    return ConversationHandler.END


async def cmd_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data.pop("catalog", None)
    await update.message.reply_text("Отменено. Возврат в меню.", reply_markup=get_main_keyboard())
    return ConversationHandler.END


# --------------------------------------------------------------------------- #
# Приём текста в состояниях (кнопка меню либо «жду другое»)
# --------------------------------------------------------------------------- #
async def on_menu_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Вход из меню: реагируем на кнопки, иначе подсказываем."""
    result = await handle_text_buttons(update, context)
    if result is NOT_A_BUTTON:
        await update.message.reply_text(
            "Выбери действие на клавиатуре 👇", reply_markup=get_main_keyboard()
        )
        return None
    return result


async def pdf_state_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Текст в ожидании PDF: кнопки — обрабатываем, прочее — просим PDF."""
    result = await handle_text_buttons(update, context)
    if result is NOT_A_BUTTON:
        await update.message.reply_text(
            "Жду PDF-файл каталога 📄 (или «❌ Отмена»).",
            reply_markup=get_cancel_keyboard(),
        )
        return WAITING_PDF
    return WAITING_PDF if result is None else result


async def confirmation_state_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Текст на этапе подтверждения. Кнопка меню — обрабатываем её; иначе считаем,
    что пользователь сразу ввёл номера товаров, и собираем Excel (кнопка
    «✅ Всё верно» остаётся необязательной)."""
    result = await handle_text_buttons(update, context)
    if result is not NOT_A_BUTTON:
        return WAITING_CONFIRMATION if result is None else result
    return await _process_numbers(update, context)


# --------------------------------------------------------------------------- #
# Приём PDF и анализ
# --------------------------------------------------------------------------- #
async def receive_pdf(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    doc = update.message.document
    name = (doc.file_name or "") if doc else ""
    is_pdf = doc and (doc.mime_type == "application/pdf" or name.lower().endswith(".pdf"))
    if not is_pdf:
        await update.message.reply_text(
            "Это не похоже на PDF 📄 Пришлите каталог в формате PDF.",
            reply_markup=get_cancel_keyboard(),
        )
        return WAITING_PDF

    await update.message.chat.send_action(ChatAction.TYPING)
    work = config.WORK_DIR / f"{update.effective_user.id}_{uuid4().hex}"
    work.mkdir(parents=True, exist_ok=True)
    pdf_path = work / (name or "catalog.pdf")
    tg_file = await doc.get_file()
    await tg_file.download_to_drive(str(pdf_path))
    logger.info("Пользователь %s загрузил %s", update.effective_user.id, pdf_path.name)

    await update.message.reply_text("⏳ Анализирую каталог…", reply_markup=get_cancel_keyboard())
    try:
        catalog = await asyncio.to_thread(parse_catalog, str(pdf_path))
    except Exception as e:  # noqa: BLE001
        logger.exception("Ошибка разбора PDF")
        await update.message.reply_text(
            "❌ Не удалось разобрать PDF. Убедитесь, что в файле есть таблица товаров.\n"
            f"Причина: {e}",
            reply_markup=get_cancel_keyboard(),
        )
        return WAITING_PDF
    finally:
        pdf_path.unlink(missing_ok=True)

    if not catalog.products:
        await update.message.reply_text(
            "В каталоге не найдено товаров 🤔 Пришлите другой PDF.",
            reply_markup=get_cancel_keyboard(),
        )
        return WAITING_PDF

    context.user_data["catalog"] = catalog
    context.user_data["work"] = str(work)
    context.user_data["pdf_name"] = name or "catalog.pdf"

    await update.message.reply_text(
        _preview_text(catalog), reply_markup=get_preview_keyboard(), parse_mode="HTML"
    )
    return WAITING_CONFIRMATION


# --------------------------------------------------------------------------- #
# Inline-кнопки на этапе подтверждения
# --------------------------------------------------------------------------- #
async def on_preview_callback(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    query = update.callback_query
    await query.answer()
    data = query.data
    catalog = context.user_data.get("catalog")
    if catalog is None:
        await query.edit_message_text("Сессия сброшена. Нажмите «📤 Загрузить PDF».")
        return ConversationHandler.END

    if data == "confirm":
        await query.edit_message_reply_markup(reply_markup=None)
        await query.message.reply_text(
            "Пришлите номера нужных товаров через запятую.\n"
            "Примеры: 1, 4, 8   •   1-10, 15   •   все",
            reply_markup=get_cancel_keyboard(),
        )
        return WAITING_NUMBERS

    if data == "edit_cols":
        await query.edit_message_text(
            "Выберите колонку, которая содержит <b>номер товара</b> "
            "(по нему вы будете отбирать позиции):",
            reply_markup=_columns_keyboard(catalog),
            parse_mode="HTML",
        )
        return WAITING_CONFIRMATION

    if data.startswith("setnum:"):
        i = int(data.split(":", 1)[1])
        if 0 <= i < len(catalog.columns):
            apply_number_column(catalog, catalog.columns[i])
        await query.edit_message_text(
            _preview_text(catalog), reply_markup=get_preview_keyboard(), parse_mode="HTML"
        )
        return WAITING_CONFIRMATION

    if data == "back_preview":
        await query.edit_message_text(
            _preview_text(catalog), reply_markup=get_preview_keyboard(), parse_mode="HTML"
        )
        return WAITING_CONFIRMATION

    if data == "check_photos":
        await query.edit_message_reply_markup(reply_markup=None)
        await _send_sample_photos(query, catalog)
        await query.message.reply_text(
            _preview_text(catalog), reply_markup=get_preview_keyboard(), parse_mode="HTML"
        )
        return WAITING_CONFIRMATION

    if data == "cancel":
        context.user_data.pop("catalog", None)
        await query.edit_message_reply_markup(reply_markup=None)
        await query.message.reply_text("Отменено. Возврат в меню.", reply_markup=get_main_keyboard())
        return ConversationHandler.END

    return WAITING_CONFIRMATION


async def _send_sample_photos(query, catalog, limit: int = 3) -> None:
    """Отправляет несколько извлечённых фото, чтобы пользователь проверил
    качество распознавания изображений."""
    sent = 0
    for p in catalog.products:
        if not p.image:
            continue
        # имя товара: первое непустое значение, кроме номера/кода
        name = ""
        for col, val in p.values.items():
            if col in (catalog.number_column, catalog.code_column):
                continue
            if val:
                name = val
                break
        caption = f"№ {p.number}" + (f" — {name[:40]}" if name else "")
        try:
            await query.message.reply_photo(photo=BytesIO(p.image), caption=caption)
            sent += 1
        except Exception as e:  # noqa: BLE001
            logger.warning("Не удалось отправить фото товара %s: %s", p.number, e)
        if sent >= limit:
            break
    if sent == 0:
        await query.message.reply_text("В каталоге не нашлось фотографий для показа.")


# --------------------------------------------------------------------------- #
# Приём номеров и сборка Excel
# --------------------------------------------------------------------------- #
async def receive_numbers(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    # Сначала проверяем — не кнопка ли это меню/отмена.
    result = await handle_text_buttons(update, context)
    if result is not NOT_A_BUTTON:
        return WAITING_NUMBERS if result is None else result
    return await _process_numbers(update, context)


async def _process_numbers(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    """Фильтрует товары по введённым номерам, собирает Excel и отправляет файл."""
    catalog = context.user_data.get("catalog")
    if catalog is None:
        await update.message.reply_text(
            "Сессия сброшена. Нажмите «📤 Загрузить PDF».", reply_markup=get_main_keyboard()
        )
        return ConversationHandler.END

    selected, missing = filter_products(catalog, update.message.text or "")
    if not selected:
        await update.message.reply_text(
            "Не нашёл товаров по этим номерам. Проверьте список и пришлите ещё раз "
            "(или «❌ Отмена»).",
            reply_markup=get_cancel_keyboard(),
        )
        return WAITING_NUMBERS

    await update.message.chat.send_action(ChatAction.UPLOAD_DOCUMENT)
    work = Path(context.user_data.get("work", config.WORK_DIR))
    work.mkdir(parents=True, exist_ok=True)
    out_path = work / f"podborka_{uuid4().hex[:8]}.xlsx"
    try:
        await asyncio.to_thread(build_excel, selected, catalog.columns, str(out_path))
    except Exception as e:  # noqa: BLE001
        logger.exception("Ошибка сборки Excel")
        await update.message.reply_text(
            f"❌ Не удалось собрать Excel: {e}", reply_markup=get_cancel_keyboard()
        )
        return WAITING_NUMBERS

    caption = f"Готово ✅ Товаров в подборке: {len(selected)}."
    if missing:
        caption += f"\n⚠️ Не найдены номера: {', '.join(sorted(missing))}"
    caption += "\n\n📥 Скачайте и откройте файл в Excel — в предпросмотре Telegram фото не отображаются."

    try:
        with open(out_path, "rb") as f:
            await update.message.reply_document(document=f, filename=out_path.name, caption=caption)
    finally:
        out_path.unlink(missing_ok=True)

    _save_template(context, catalog)
    await update.message.reply_text(
        "Готово! Возврат в главное меню 👇", reply_markup=get_main_keyboard()
    )
    return ConversationHandler.END


def _save_template(context: ContextTypes.DEFAULT_TYPE, catalog) -> None:
    """Запоминает структуру обработанного каталога (в рамках сессии)."""
    name = context.user_data.get("pdf_name", "catalog.pdf")
    context.user_data.setdefault("templates", {})[name] = {
        "product_count": len(catalog.products),
        "columns": list(catalog.columns),
        "number_column": catalog.number_column,
    }


# --------------------------------------------------------------------------- #
# Ошибки
# --------------------------------------------------------------------------- #
async def on_error(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    logger.exception("Необработанная ошибка", exc_info=context.error)
    if isinstance(update, Update) and update.effective_message:
        try:
            await update.effective_message.reply_text(
                "😔 Что-то пошло не так. Попробуйте ещё раз.",
                reply_markup=get_main_keyboard(),
            )
        except Exception:  # noqa: BLE001
            pass


# --------------------------------------------------------------------------- #
# Сборка и запуск
# --------------------------------------------------------------------------- #
async def _post_init(app: Application) -> None:
    """Один раз при запуске задаёт профиль бота в Telegram: описание (текст на
    стартовом экране с кнопкой «Старт»), короткое описание и меню команд.
    Кнопку «Старт» Telegram показывает новым пользователям автоматически."""
    bot = app.bot
    try:
        await bot.set_my_description(BOT_DESCRIPTION)
        await bot.set_my_short_description(BOT_SHORT_DESCRIPTION)
        await bot.set_my_commands([
            BotCommand("start", "Запустить бота и открыть меню"),
            BotCommand("cancel", "Отменить и вернуться в меню"),
        ])
        logger.info("Профиль бота обновлён (описание, команды).")
    except Exception as e:  # noqa: BLE001 — не критично для работы бота
        logger.warning("Не удалось обновить профиль бота: %s", e)


def build_application(token: str) -> Application:
    """Собирает Application со всеми хендлерами (без запуска polling).

    Таймауты подняты намеренно: соединение с api.telegram.org на этой сети
    медленное/нестабильное, дефолтных 5 секунд не хватало (telegram.error.TimedOut)."""
    app = (
        Application.builder()
        .token(token)
        .post_init(_post_init)
        .connect_timeout(30.0)
        .read_timeout(30.0)
        .write_timeout(120.0)
        .pool_timeout(30.0)
        .get_updates_connect_timeout(30.0)
        .get_updates_read_timeout(40.0)
        .build()
    )

    conv = ConversationHandler(
        entry_points=[
            CommandHandler("start", cmd_start),
            MessageHandler(filters.Document.ALL, receive_pdf),           # PDF без кнопки тоже запускает
            MessageHandler(filters.TEXT & ~filters.COMMAND, on_menu_text),
        ],
        states={
            WAITING_PDF: [
                MessageHandler(filters.Document.ALL, receive_pdf),
                MessageHandler(filters.TEXT & ~filters.COMMAND, pdf_state_text),
            ],
            WAITING_CONFIRMATION: [
                CallbackQueryHandler(on_preview_callback),
                MessageHandler(filters.Document.ALL, receive_pdf),       # прислали новый PDF
                MessageHandler(filters.TEXT & ~filters.COMMAND, confirmation_state_text),
            ],
            WAITING_NUMBERS: [
                MessageHandler(filters.Document.ALL, receive_pdf),       # прислали новый PDF
                MessageHandler(filters.TEXT & ~filters.COMMAND, receive_numbers),
            ],
        },
        fallbacks=[
            CommandHandler("cancel", cmd_cancel),
            CommandHandler("start", cmd_start),
        ],
        # ВАЖНО: allow_reentry=False. При True точки входа проверяются РАНЬШЕ
        # обработчиков состояния, и entry-point MessageHandler(TEXT, on_menu_text)
        # перехватывал бы введённые номера товаров вместо receive_numbers —
        # из-за чего Excel не отправлялся. Меню-кнопки в процессе всё равно
        # работают: их ловит handle_text_buttons внутри каждого состояния.
        allow_reentry=False,
    )

    app.add_handler(conv)
    app.add_error_handler(on_error)
    return app


class _HealthHandler(BaseHTTPRequestHandler):
    """Отвечает 200 OK на любой GET/HEAD — нужно бесплатному Web Service на
    Render (он обязан слушать HTTP-порт) и внешнему пингу против «засыпания»."""

    def do_GET(self):  # noqa: N802
        self.send_response(200)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.end_headers()
        self.wfile.write("OK: catalog-bot is running".encode("utf-8"))

    def do_HEAD(self):  # noqa: N802
        self.send_response(200)
        self.end_headers()

    def log_message(self, *args):  # глушим шумный лог http.server
        pass


def _start_health_server() -> None:
    """Поднимает health-сервер на $PORT в фоновом потоке. Запускается только на
    Render (где задан PORT); локально — пропускается, polling не затрагивается."""
    port = os.environ.get("PORT")
    if not port:
        return
    try:
        srv = ThreadingHTTPServer(("0.0.0.0", int(port)), _HealthHandler)
    except OSError as e:
        logger.warning("Не удалось поднять health-сервер на порту %s: %s", port, e)
        return
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    logger.info("Health-сервер слушает 0.0.0.0:%s", port)


_SINGLE_INSTANCE_SOCKET: socket.socket | None = None


def _acquire_single_instance_lock(port: int = 50517) -> bool:
    """Защита от второго экземпляра: два поллера на один токен → Telegram 409
    Conflict. Держим localhost-порт занятым до конца работы процесса (ОС сама
    освободит его при выходе). SO_REUSEADDR НЕ ставим — bind должен падать,
    если порт уже занят другим экземпляром."""
    global _SINGLE_INSTANCE_SOCKET
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        s.bind(("127.0.0.1", port))
    except OSError:
        s.close()
        return False
    s.listen(1)
    _SINGLE_INSTANCE_SOCKET = s
    return True


def main() -> None:
    if not config.BOT_TOKEN:
        raise SystemExit(
            "BOT_TOKEN не задан. Скопируйте .env.example в .env и укажите токен "
            "от @BotFather (или задайте переменную окружения BOT_TOKEN)."
        )
    if not _acquire_single_instance_lock():
        logger.warning("Другой экземпляр бота уже запущен на этом ПК — выхожу.")
        return
    _start_health_server()  # нужно для Render Web Service (слушаем $PORT)
    app = build_application(config.BOT_TOKEN)
    logger.info("Бот запущен. Ожидаю сообщения…")
    app.run_polling(allowed_updates=Update.ALL_TYPES, drop_pending_updates=True)


if __name__ == "__main__":
    main()
