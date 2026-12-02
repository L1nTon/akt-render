# -*- coding: utf-8 -*-
"""
Основной скрипт. Лежит в папке _скрипты внутри папки с театрами:
    Театры_.../
        _скрипты/main.py, step_*.py
        26-01K_D-6_.../...xlsx
        26-02_D-6_.../...xlsx
Обходит все .xlsx в папках театров и по очереди применяет к каждому файлу шаги из STEPS.
Работает через Microsoft Excel, поэтому формулы и объединения не ломаются.

Чтобы добавить новый шаг: создать step_xxx.py с функцией run(ws, path, params)
(и при необходимости ask_params(ask)) и дописать его в STEPS.
"""

import sys

sys.dont_write_bytecode = True           # не создавать папку __pycache__

from pathlib import Path

import win32com.client as win32

import step_header
import step_format
import step_pdf

STEPS = [step_header, step_format, step_pdf]
SCRIPTS_DIR = Path(__file__).resolve().parent

sys.stdout.reconfigure(encoding="utf-8", errors="replace")


def ask(prompt, default):
    value = input(f"{prompt} [{default}]: ").replace("﻿", "").strip()
    return value or default


def main():
    root = SCRIPTS_DIR.parent
    files = sorted(
        p for p in root.rglob("*.xlsx")
        if not p.name.startswith("~$") and SCRIPTS_DIR not in p.parents
    )
    print(f"Папка: {root}")
    if not files:
        print("Не найдено .xlsx файлов.")
        return
    print(f"Найдено {len(files)} файл(ов) .xlsx\n")

    params = {}
    for step in STEPS:
        if hasattr(step, "ask_params"):
            params.update(step.ask_params(ask))

    excel = win32.DispatchEx("Excel.Application")   # отдельный экземпляр Excel
    excel.Visible = False
    excel.DisplayAlerts = False
    errors = []
    try:
        for i, path in enumerate(files, 1):
            rel = path.relative_to(root)
            print(f"[{i}/{len(files)}] {rel}")
            if (path.parent / ("~$" + path.name)).exists():
                msgs = ["ОШИБКА: файл открыт в Excel, закройте его"]
            elif len(str(path)) > 218:
                msgs = [f"ОШИБКА: путь длиннее 218 символов ({len(str(path))}), Excel его не откроет"]
            else:
                msgs = []
                wb = None
                try:
                    wb = excel.Workbooks.Open(str(path))
                    ws = wb.Worksheets(1)
                    for step in STEPS:
                        msg = step.run(ws, path, params)
                        msgs.append(msg)
                        if "ОШИБКА" in msg:
                            break
                    else:
                        wb.Save()
                except Exception as e:
                    msgs.append(f"ОШИБКА: {e}")
                finally:
                    if wb is not None:
                        wb.Close(SaveChanges=False)
            for m in msgs:
                print(f"  {m}")
            if any("ОШИБКА" in m for m in msgs):
                errors.append((str(rel), "; ".join(msgs)))
    finally:
        excel.Quit()

    print(f"\n{'=' * 60}")
    print(f"Обработано без ошибок: {len(files) - len(errors)}/{len(files)}")
    if errors:
        print("Файлы с ошибками не сохранены:")
        for name, msg in errors:
            print(f"  - {name}: {msg}")


if __name__ == "__main__":
    main()
