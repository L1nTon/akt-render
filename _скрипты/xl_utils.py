# -*- coding: utf-8 -*-
"""Общие помощники для шагов обработки таблиц."""

XL_CENTER = -4108
TITLE_PREFIX = "Сводный отчет"


def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def find_title_row(ws, max_row=30):
    """Строка с заголовком «Сводный отчет о продаже билетов ...» (до шапки — 2, после — 8)."""
    for r in range(1, max_row + 1):
        if str(ws.Cells(r, 1).Value or "").startswith(TITLE_PREFIX):
            return r
    return None


def table_last_col(ws, title_row):
    """Последний столбец таблицы = конец объединённого заголовка (A2:AE2 и т.п.)."""
    area = ws.Cells(title_row, 1).MergeArea
    return area.Column + area.Columns.Count - 1
