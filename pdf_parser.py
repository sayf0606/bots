"""
Разбор PDF-каталога (проформа-инвойс / прайс с фотографиями).

Логика построена под реальную структуру каталога «Ashab»:
  * Таблица извлекается pdfplumber. Перед таблицей могут идти строки-преамбула
    (логотип, адрес, «Proforma Invoice»), а НАСТОЯЩАЯ строка-заголовок
    (`NO. | OEM | ITEM NAME | ... | PICTURE | PRICE`) находится не первой —
    её ищем по ключевым словам (config.HEADER_KEYWORDS).
  * Данные — все строки ПОСЛЕ заголовка (включая следующие страницы, где
    заголовок не повторяется), кроме повторов шапки и строки ИТОГО.
  * Колонка-номер (`NO.`) — то, что пользователь вводит через запятую. У неё
    бывают пропуски и повторы, поэтому фильтр возвращает ВСЕ совпадения и
    сообщает о ненайденных номерах. Дополнительно можно фильтровать по OEM.
  * Фотографии (PyMuPDF) привязываются к строкам по вертикали. У pdfplumber
    нижние границы строк ненадёжны (иногда одна «строка» перекрывает соседей),
    зато ВЕРХНИЕ границы идут ровным шагом ~40pt — поэтому строим «полосы»
    [top_i, top_{i+1}) и кладём картинку в ту строку, в чью полосу попал её центр.
    Логотип каталога оказывается выше первой товарной строки и отсекается сам.
"""
from __future__ import annotations

import logging
import re
from dataclasses import dataclass, field

import fitz  # PyMuPDF
import pdfplumber

from config import (
    CODE_COLUMN_HINTS,
    HEADER_KEYWORDS,
    NUMBER_COLUMN_HINTS,
    TOTAL_ROW_MARKERS,
)

logger = logging.getLogger(__name__)

# Порог по числу совпадений ключевых слов, чтобы считать строку заголовком.
_HEADER_MIN_SCORE = 3
# Минимальный размер картинки в пикселях (отсекает тонкие полоски-артефакты).
_IMAGE_MIN_PX = 8


# --------------------------------------------------------------------------- #
# Структуры данных
# --------------------------------------------------------------------------- #
@dataclass
class Product:
    seq: int                        # порядковый номер товарной строки (1..N)
    number: str                     # значение колонки-номера (NO.) или str(seq)
    code: str | None                # значение колонки-кода/артикула (OEM), если есть
    values: dict                    # {заголовок_колонки: текст_ячейки}
    page: int                       # индекс страницы (0-based)
    # bbox строки таблицы из pdfplumber (система координат: начало сверху-слева,
    # ось Y вниз, пункты). Верх строки надёжен, низ бывает «раздутым» — реальный
    # низ доопределяем при привязке фото как верх следующей строки.
    top: float                      # верхняя граница строки
    x0: float | None = None         # левая граница строки
    x1: float | None = None         # правая граница строки
    image: bytes | None = None      # байты фото (если удалось сопоставить)
    image_ext: str | None = None    # расширение картинки, напр. 'jpeg' / 'png'


@dataclass
class CatalogData:
    columns: list = field(default_factory=list)
    products: list = field(default_factory=list)
    number_column: str | None = None
    code_column: str | None = None


# --------------------------------------------------------------------------- #
# Утилиты
# --------------------------------------------------------------------------- #
def _norm(s) -> str:
    return re.sub(r"\s+", " ", str(s or "").strip())


def _norm_num(s) -> str:
    """Ключ для сравнения номеров/артикулов: без пробелов, нижний регистр,
    без ведущих № и #."""
    return re.sub(r"\s+", "", str(s or "")).lower().lstrip("№#")


def _make_columns(row) -> list:
    """Уникальные заголовки колонок из строки-заголовка."""
    cols, seen = [], {}
    for i, c in enumerate(row):
        name = _norm(c) or f"col_{i + 1}"
        if name in seen:
            seen[name] += 1
            name = f"{name}_{seen[name]}"
        else:
            seen[name] = 0
        cols.append(name)
    return cols


def _header_score(cells) -> int:
    """Сколько ячеек строки похожи на заголовок таблицы."""
    score = 0
    for c in cells:
        low = _norm(c).lower()
        if low and any(kw in low for kw in HEADER_KEYWORDS):
            score += 1
    return score


def _is_total_row(cells) -> bool:
    first = next((_norm(c).lower() for c in cells if _norm(c)), "")
    return any(first.startswith(m) for m in TOTAL_ROW_MARKERS)


def _hint_matches(header_low: str, hint: str) -> bool:
    """Совпадение заголовка с подсказкой. Для коротких буквенно-цифровых
    ключей («no», «id», «poz») требуем границу слова, чтобы «no» не срабатывал
    внутри «kavaNOz», «iNOx» и т.п. Символьные ключи («№», «#») ищем подстрокой."""
    h = hint.strip().lower()
    if not h:
        return False
    if h.isalnum():
        return re.search(r"(?<![0-9a-zа-яё])" + re.escape(h) + r"(?![0-9a-zа-яё])",
                         header_low) is not None
    return h in header_low


def _detect_number_column(columns) -> str | None:
    for hints in (NUMBER_COLUMN_HINTS, CODE_COLUMN_HINTS):
        for col in columns:
            low = col.lower()
            if any(_hint_matches(low, h) for h in hints):
                return col
    return None


def _detect_code_column(columns, number_column) -> str | None:
    for col in columns:
        if col == number_column:
            continue
        low = col.lower()
        if any(_hint_matches(low, h) for h in CODE_COLUMN_HINTS):
            return col
    return None


# --------------------------------------------------------------------------- #
# Извлечение строк таблицы
# --------------------------------------------------------------------------- #
def _extract_all_rows(pdf_path):
    """Плоский список всех строк всех таблиц: [{'cells', 'page', 'bbox'}],
    где bbox = (x0, top, x1, bottom) из pdfplumber (или None)."""
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        for pno, page in enumerate(pdf.pages):
            for table in page.find_tables():
                extracted = table.extract()
                if not extracted:
                    continue
                for ri, cells in enumerate(extracted):
                    bbox = table.rows[ri].bbox if ri < len(table.rows) else None
                    rows.append({"cells": cells, "page": pno, "bbox": bbox})
    return rows


# --------------------------------------------------------------------------- #
# Привязка фотографий к строкам по пересечению bounding box'ов
# --------------------------------------------------------------------------- #
def _median_step(sorted_tops) -> float:
    steps = [b - a for a, b in zip(sorted_tops, sorted_tops[1:]) if b > a]
    if not steps:
        return 40.0
    return sorted(steps)[len(steps) // 2]


def _overlap_1d(a0, a1, b0, b1) -> float:
    """Длина пересечения двух отрезков [a0,a1] и [b0,b1] (0, если не пересекаются)."""
    return max(0.0, min(a1, b1) - max(a0, b0))


def _build_row_rects(items):
    """items: список (top, x0, x1, idx), отсортированный по top.
    Возвращает список (idx, rx0, rtop, rx1, rbottom) — прямоугольники строк.
    Реальный низ строки = верх следующей строки (нижние границы pdfplumber
    ненадёжны и могут «наезжать» на соседей); для последней строки берём
    медианный шаг."""
    tops = [it[0] for it in items]
    step = _median_step(tops)
    rects = []
    for k, (top, x0, x1, idx) in enumerate(items):
        bottom = tops[k + 1] if k + 1 < len(tops) else top + step
        rx0 = x0 if x0 is not None else -1e9
        rx1 = x1 if x1 is not None else 1e9
        rects.append((idx, rx0, top, rx1, bottom))
    return rects


def _attach_images(pdf_path, products) -> None:
    """Связывает каждое фото с конкретной строкой товара по пересечению
    прямоугольников (bbox из pdfplumber для строки и из PyMuPDF для картинки).

    Для каждого изображения выбираем строку с наибольшим ВЕРТИКАЛЬНЫМ
    перекрытием при условии ненулевого ГОРИЗОНТАЛЬНОГО (картинка должна попадать
    в диапазон колонок таблицы). Если строк с перекрытием нет — запасной вариант
    по ближайшему центру. В одну строку кладём самое КРУПНОЕ из подошедших фото."""
    by_page: dict[int, list] = {}
    for idx, p in enumerate(products):
        if p.top is not None:
            by_page.setdefault(p.page, []).append((p.top, p.x0, p.x1, idx))

    best: dict[int, tuple] = {}  # индекс_товара -> (площадь_фото, xref)
    doc = fitz.open(pdf_path)
    try:
        for pno, items in by_page.items():
            items.sort()  # по верхней границе строки
            rects = _build_row_rects(items)
            page = doc[pno]
            if page.rotation:
                logger.warning("Страница %d повёрнута (%d°) — привязка фото может "
                               "быть неточной.", pno, page.rotation)

            for info in page.get_image_info(xrefs=True):
                b = info.get("bbox")
                xref = info.get("xref", 0)
                w = info.get("width") or 0
                h = info.get("height") or 0
                if not b or not xref or w < _IMAGE_MIN_PX or h < _IMAGE_MIN_PX:
                    continue
                ix0, iy0, ix1, iy1 = b[0], b[1], b[2], b[3]

                # 1) строка с максимальным вертикальным перекрытием (и ненулевым
                #    горизонтальным — чтобы не цеплять картинки вне таблицы)
                row_idx, best_v = None, 0.0
                for idx, rx0, rtop, rx1, rbottom in rects:
                    if _overlap_1d(ix0, ix1, rx0, rx1) <= 0:
                        continue
                    vov = _overlap_1d(iy0, iy1, rtop, rbottom)
                    if vov > best_v:
                        best_v, row_idx = vov, idx

                # 2) запасной вариант: ближайшая по вертикальному центру строка
                if row_idx is None:
                    icy = (iy0 + iy1) / 2.0
                    nearest, nd = None, None
                    for idx, rx0, rtop, rx1, rbottom in rects:
                        d = abs((rtop + rbottom) / 2.0 - icy)
                        if nd is None or d < nd:
                            nd, nearest = d, idx
                    row_idx = nearest
                    if row_idx is None:
                        continue

                area = (ix1 - ix0) * (iy1 - iy0)
                prev = best.get(row_idx)
                if prev is None or area > prev[0]:
                    best[row_idx] = (area, xref)

        for idx, (_area, xref) in best.items():
            try:
                ex = doc.extract_image(xref)
            except Exception as e:  # noqa: BLE001
                logger.warning("Не удалось извлечь изображение xref=%s: %s", xref, e)
                continue
            products[idx].image = ex.get("image")
            products[idx].image_ext = ex.get("ext", "png")
    finally:
        doc.close()


# --------------------------------------------------------------------------- #
# Публичное API
# --------------------------------------------------------------------------- #
def parse_catalog(pdf_path: str) -> CatalogData:
    """Полный разбор каталога: таблица + фото. Блокирующая операция —
    в боте вызывать через asyncio.to_thread."""
    logger.info("Разбираю PDF: %s", pdf_path)
    rows = _extract_all_rows(pdf_path)
    if not rows:
        raise ValueError("В PDF не найдено ни одной таблицы (pdfplumber).")

    # 1. Ищем строку-заголовок по ключевым словам.
    scored = [(i, _header_score(r["cells"])) for i, r in enumerate(rows)]
    header_idx, header_score = max(scored, key=lambda t: t[1])
    if header_score < _HEADER_MIN_SCORE:
        header_idx = 0  # fallback: считаем заголовком самую первую строку
        logger.warning("Заголовок не распознан по ключевым словам — беру первую строку.")

    columns = _make_columns(rows[header_idx]["cells"])
    number_column = _detect_number_column(columns)
    code_column = _detect_code_column(columns, number_column)

    # 2. Данные — строки после заголовка, без повторов шапки, итогов и пустых.
    header_cells_norm = [_norm(c).lower() for c in rows[header_idx]["cells"]]
    products = []
    for r in rows[header_idx + 1:]:
        cells = r["cells"]
        if not any(_norm(c) for c in cells):
            continue
        if [_norm(c).lower() for c in cells] == header_cells_norm:
            continue  # повтор шапки на новой странице
        if _is_total_row(cells):
            continue
        values = {
            col: (_norm(cells[i]) if i < len(cells) else "")
            for i, col in enumerate(columns)
        }
        seq = len(products) + 1
        number = (values.get(number_column) if number_column else "") or str(seq)
        code = values.get(code_column) if code_column else None
        bbox = r["bbox"]  # (x0, top, x1, bottom) или None
        top = bbox[1] if bbox else None
        x0 = bbox[0] if bbox else None
        x1 = bbox[2] if bbox else None
        products.append(
            Product(seq=seq, number=number, code=(code or None), values=values,
                    page=r["page"], top=top, x0=x0, x1=x1)
        )

    if not products:
        raise ValueError("После заголовка не найдено ни одной строки товара.")

    # 3. Убираем колонки, пустые во всех товарах (напр. текстовый столбец PICTURE).
    non_empty = [c for c in columns if any(p.values.get(c) for p in products)]
    if len(non_empty) != len(columns):
        columns = non_empty
        for p in products:
            p.values = {c: p.values.get(c, "") for c in columns}

    # 4. Привязываем фотографии.
    _attach_images(pdf_path, products)

    with_photos = sum(1 for p in products if p.image)
    logger.info(
        "Товаров: %d (с фото: %d); колонка-номер: %s; колонка-код: %s",
        len(products), with_photos, number_column or "— (по порядку)",
        code_column or "—",
    )
    return CatalogData(columns=columns, products=products,
                       number_column=number_column, code_column=code_column)


def apply_number_column(catalog: CatalogData, column: str | None) -> None:
    """Переназначает колонку-номер и пересчитывает Product.number у всех товаров.
    Используется, когда пользователь вручную правит распознанную структуру."""
    catalog.number_column = column
    for p in catalog.products:
        val = _norm(p.values.get(column)) if column else ""
        p.number = val or str(p.seq)


# --------------------------------------------------------------------------- #
# Фильтрация по вводу пользователя
# --------------------------------------------------------------------------- #
_SPLIT_RE = re.compile(r"[,\s;]+")


def parse_tokens(raw: str):
    """Разбирает ввод в множество искомых номеров. Поддержка диапазонов «1-5»
    и слова «все». None означает «выбрать всё»."""
    text = (raw or "").strip().lower()
    if text in ("все", "всё", "all", "*"):
        return None
    wanted = set()
    for tok in _SPLIT_RE.split(text):
        if not tok:
            continue
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", tok)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                a, b = b, a
            wanted.update(str(n) for n in range(a, b + 1))
        else:
            wanted.add(_norm_num(tok))
    return wanted


def _product_ids(p: Product) -> set:
    # Только номер (NO.) и код (OEM). НЕ добавляем seq отдельно: если колонки
    # номера нет, number уже равен str(seq); а если есть — примешивание seq
    # давало бы ложные совпадения и маскировало пропуски в нумерации.
    ids = {_norm_num(p.number)}
    if p.code:
        ids.add(_norm_num(p.code))
    return ids


def filter_products(catalog: CatalogData, raw_text: str):
    """Возвращает (selected, missing):
      selected — список Product в порядке каталога (все совпадения, включая
                 повторяющиеся номера);
      missing  — множество запрошенных номеров, которых не нашлось (или None)."""
    wanted = parse_tokens(raw_text)
    if wanted is None:  # «все»
        return list(catalog.products), None

    selected, matched = [], set()
    for p in catalog.products:
        hit = _product_ids(p) & wanted
        if hit:
            selected.append(p)
            matched |= hit
    return selected, (wanted - matched)
