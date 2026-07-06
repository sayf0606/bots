"""
Сборка Excel-файла из отобранных товаров.

Первая колонка «Фото» — миниатюра товара, вставленная в ячейку; далее идут все
колонки исходной таблицы. Ширина колонки и высота строки подгоняются под фото.

Замечание про «фото в ячейке»: openpyxl размещает картинку как плавающий объект,
привязанный к левому-верхнему углу ячейки (OneCellAnchor). Мы подгоняем размеры
ячейки под миниатюру, поэтому визуально фото находится внутри ячейки — это
стандартный и переносимый способ (истинные in-cell картинки Excel через openpyxl
пока недоступны).
"""
from __future__ import annotations

import io
import logging

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage

from config import THUMB_SIZE

logger = logging.getLogger(__name__)

PHOTO_HEADER = "Фото"

# Пересчёт px -> ширина колонки Excel и px -> высота строки (пункты).
_PX_TO_COL_WIDTH = lambda px: px / 7.0 + 2      # ~7 px на «символ» ширины
_PX_TO_ROW_POINTS = lambda px: px * 0.75 + 6    # 1 px ≈ 0.75 pt


def build_excel(products, columns, out_path: str) -> str:
    """Создаёт .xlsx с таблицей и фото. Блокирующая операция —
    в боте вызывать через asyncio.to_thread. Возвращает путь к файлу."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Каталог"

    headers = [PHOTO_HEADER] + list(columns)

    # --- стили ---
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4F81BD")
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # --- шапка ---
    for ci, title in enumerate(headers, start=1):
        c = ws.cell(row=1, column=ci, value=title)
        c.font, c.fill, c.alignment, c.border = header_font, header_fill, center, border
    ws.row_dimensions[1].height = 24

    # ширины колонок по умолчанию
    photo_col_width = _PX_TO_COL_WIDTH(THUMB_SIZE)
    ws.column_dimensions["A"].width = photo_col_width
    for ci in range(2, len(headers) + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 22

    # --- строки товаров ---
    for ri, p in enumerate(products, start=2):
        for ci, col in enumerate(columns, start=2):
            c = ws.cell(row=ri, column=ci, value=p.values.get(col, ""))
            c.alignment, c.border = center, border
        ws.cell(row=ri, column=1).border = border  # рамка ячейки под фото

        row_points = _PX_TO_ROW_POINTS(24)  # базовая высота, если фото нет
        if p.image:
            try:
                pil = PILImage.open(io.BytesIO(p.image))
                pil.load()
                if pil.mode not in ("RGB", "RGBA"):
                    pil = pil.convert("RGB")
                pil.thumbnail((THUMB_SIZE, THUMB_SIZE))  # сохраняет пропорции

                buf = io.BytesIO()
                pil.save(buf, format="PNG")
                buf.seek(0)

                ximg = XLImage(buf)
                ximg.width, ximg.height = pil.width, pil.height  # размер отображения, px
                ws.add_image(ximg, f"A{ri}")

                row_points = _PX_TO_ROW_POINTS(pil.height)
                photo_col_width = max(photo_col_width, _PX_TO_COL_WIDTH(pil.width))
            except Exception as e:  # noqa: BLE001 — одно битое фото не должно ронять весь файл
                logger.warning("Фото товара %s не вставлено: %s", p.number, e)

        ws.row_dimensions[ri].height = row_points

    ws.column_dimensions["A"].width = photo_col_width
    ws.freeze_panes = "A2"  # закрепляем шапку

    wb.save(out_path)
    logger.info("Excel сохранён: %s (строк: %d)", out_path, len(products))
    return out_path
