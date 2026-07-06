"""
Конфигурация бота: токен, рабочие папки, параметры обработки и логирование.

Токен и настройки читаются из переменных окружения (или из файла .env, если
установлен python-dotenv). Секреты НЕ хранятся в коде.
"""
from __future__ import annotations

import logging
import os
from pathlib import Path

# Подхватываем .env, если библиотека доступна (не обязательна для работы).
try:
    from dotenv import load_dotenv

    load_dotenv()
except ImportError:  # без python-dotenv просто читаем реальные переменные окружения
    pass

# --- Токен ---------------------------------------------------------------
BOT_TOKEN: str = os.environ.get("BOT_TOKEN", "").strip()

# --- Папка для временных файлов (скачанные PDF, готовые Excel) ------------
WORK_DIR: Path = Path(os.environ.get("BOT_WORK_DIR", Path(__file__).parent / "tmp"))
WORK_DIR.mkdir(parents=True, exist_ok=True)

# --- Размер миниатюры фото, вставляемого в ячейку Excel (px) -------------
THUMB_SIZE: int = int(os.environ.get("BOT_THUMB_SIZE", "120"))

# --- Автоопределение структуры таблицы -----------------------------------
# Ключевые слова, по которым в таблице ищется СТРОКА-ЗАГОЛОВОК (в PDF-каталоге
# перед таблицей часто идут шапка/адрес/«Proforma Invoice», а сам заголовок —
# где-то в середине). Строка с наибольшим числом совпадений считается шапкой.
HEADER_KEYWORDS = [
    "no", "№", "номер", "oem", "item", "name", "наимен", "model", "модель",
    "qty", "кол-", "кол.", "количество", "price", "цена", "amount", "сумма",
    "picture", "photo", "фото", "артикул", "код", "руб", "rmb",
]

# Колонка «номер товара» (то, что пользователь вводит через запятую):
# сначала ищем колонку-порядковый-номер, при неудаче — колонку-код/артикул.
NUMBER_COLUMN_HINTS = ["№", "no.", "no ", "no", "номер", "поз", "п/п", "#"]

# Колонка кода/артикула (OEM). Используется как дополнительный ключ фильтрации,
# чтобы можно было выбирать товар и по артикулу.
CODE_COLUMN_HINTS = ["oem", "артикул", "sku", "part", "article", "код"]

# Строки-итоги, которые нужно исключить из списка товаров.
TOTAL_ROW_MARKERS = ["итого", "итог", "всего", "total", "subtotal", "сумма", "grand"]


def setup_logging() -> None:
    """Единая настройка логов для всех модулей."""
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s | %(levelname)-8s | %(name)s | %(message)s",
    )
    # Приглушаем болтливые сетевые библиотеки.
    logging.getLogger("httpx").setLevel(logging.WARNING)
    logging.getLogger("httpcore").setLevel(logging.WARNING)
    logging.getLogger("pdfminer").setLevel(logging.ERROR)
