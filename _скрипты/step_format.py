# -*- coding: utf-8 -*-
"""
Шаг 2. Оформление таблицы:
  - столбцы E (Наименование спектакля) и F (Заведение) — перенос текста;
  - строки с мероприятиями — высота 40 px, чтобы перенесённый текст был виден;
  - вся таблица (от заголовка до «Общий итог») — все границы.
Шаг можно запускать повторно — результат не меняется.
"""

from xl_utils import col_letter, find_title_row, table_last_col

EVENT_ROW_HEIGHT = 30           # 40 px = 30 pt
XL_CONTINUOUS = 1
XL_THIN = 2
# края и внутренние линии: слева, сверху, снизу, справа, внутр. вертикальные, внутр. горизонтальные
BORDER_IDS = (7, 8, 9, 10, 11, 12)


def run(ws, path, params):
    title_row = find_title_row(ws)
    if not title_row:
        return "оформление: ОШИБКА — не найден заголовок таблицы"
    last = col_letter(table_last_col(ws, title_row))

    # Шапка столбцов ("№" объединён на несколько строк) — данные начинаются после неё
    header = ws.Cells(title_row + 1, 1).MergeArea
    data_start = header.Row + header.Rows.Count

    # Строка «Общий итог» — конец таблицы
    total_row = None
    last_used = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    for r in range(data_start, last_used + 1):
        if str(ws.Cells(r, 1).Value or "").strip() == "Общий итог":
            total_row = r
            break
    if not total_row:
        return "оформление: ОШИБКА — не найдена строка «Общий итог»"

    # Перенос текста в E и F
    ws.Range(f"E{data_start}:F{total_row}").WrapText = True

    # Высота мероприятий: блок, где в столбце A (с учётом объединения) стоит номер.
    # Мероприятие на одну строку — 40 px; на несколько строк — не меньше 40 px на весь блок.
    events = 0
    r = data_start
    while r < total_row:
        block = ws.Cells(r, 1).MergeArea
        n = block.Rows.Count
        if isinstance(block.Cells(1, 1).Value, (int, float)):
            events += 1
            rows = ws.Range(f"A{block.Row}:A{block.Row + n - 1}").EntireRow
            if rows.Height < EVENT_ROW_HEIGHT:
                rows.RowHeight = EVENT_ROW_HEIGHT / n
        r = block.Row + n

    # Все границы
    rng = ws.Range(f"A{title_row}:{last}{total_row}")
    for b in BORDER_IDS:
        rng.Borders(b).LineStyle = XL_CONTINUOUS
        rng.Borders(b).Weight = XL_THIN

    return f"оформление: готово (мероприятий: {events}, границы A{title_row}:{last}{total_row})"
