# -*- coding: utf-8 -*-
"""
Шаг 1. Шапка над таблицей:
  - вставляет 6 строк сверху (таблица со 2-й строки переходит на 8-ю);
  - строка 3: высота 100 px, последние 3 ячейки объединены — приложение к акту;
  - строка 6: объединена по ширине таблицы — "Emitentning ... hisoboti."
"""

from datetime import datetime

from xl_utils import XL_CENTER, col_letter, find_title_row, table_last_col

ROWS_TO_INSERT = 6
MARKER = "Emitentning"          # по нему узнаём уже обработанный файл


def ask_params(ask):
    """Спрашивает у пользователя данные для шапки (один раз на все файлы)."""
    year = datetime.now().year
    act_day_month = ask("Дата акта, например 2-dekabr", "2-dekabr")
    act_suffix = "D-" + ask("Номер акта D-...", "1")
    period = ask("Период, например 01.11.2026 - 30.11.2026", "01.11.2026 - 30.11.2026")

    # "01.11.2026 - 30.11.2026" -> "01.11.2026- 30.11.2026"
    start, end = [p.strip() for p in period.split("-", 1)] if "-" in period else (period, "")
    period_text = f"{start}- {end}" if end else start
    params = {
        "title_text": f"Emitentning {period_text}-yil o‘tkazilgan tadbirlari uchun sotgan chiptalari hisoboti.",
        "act_date": f"{year}-yil {act_day_month}dagi",
        "act_suffix": act_suffix,
    }
    print(f"\nСтрока 6: {params['title_text']}")
    print(f"Строка 3: {params['act_date']} / <номер>/{act_suffix}-sonli DALOLATNOMAga / ILOVA\n")
    return params


def run(ws, path, params):
    if str(ws.Range("A6").Value or "").startswith(MARKER):
        return "шапка: уже есть"

    title_row = find_title_row(ws)
    if title_row != 2:
        return f"шапка: ОШИБКА — заголовок таблицы в строке {title_row}, ожидалась 2"

    act_number = path.parent.name.split("_")[0]          # 26-02_D-6_... -> 26-02
    last_col = table_last_col(ws, title_row)
    last = col_letter(last_col)
    last3 = col_letter(last_col - 2)

    # Вставка 6 строк сверху
    ws.Rows(f"1:{ROWS_TO_INSERT}").Insert()
    ws.Range(f"A1:{last}{ROWS_TO_INSERT}").ClearFormats()

    # Строка 3: высота 100 px (= 75 pt), последние 3 ячейки — приложение к акту
    ws.Rows(3).RowHeight = 75
    r3 = ws.Range(f"{last3}3:{last}3")
    r3.Merge()
    r3.Value = f"{params['act_date']}\n{act_number}/{params['act_suffix']}-sonli DALOLATNOMAga\nILOVA"
    r3.Font.Name = "Calibri"
    r3.Font.Size = 14
    r3.HorizontalAlignment = XL_CENTER
    r3.VerticalAlignment = XL_CENTER
    r3.WrapText = True

    # Строка 6: заголовок по ширине таблицы
    r6 = ws.Range(f"A6:{last}6")
    r6.Merge()
    r6.Value = params["title_text"]
    r6.Font.Name = "Calibri"
    r6.Font.Size = 16
    r6.Font.Bold = True
    r6.HorizontalAlignment = XL_CENTER
    r6.VerticalAlignment = XL_CENTER

    return f"шапка: готово (номер {act_number}/{params['act_suffix']})"
