# -*- coding: utf-8 -*-
"""
Скрипт для конвертации всех .docx файлов в PDF.
PDF файлы сохраняются рядом с оригиналами с тем же именем.
"""

import os
import sys
from pathlib import Path
from docx2pdf import convert

# Фикс кодировки для Windows-консоли
sys.stdout.reconfigure(encoding='utf-8', errors='replace')
sys.stderr.reconfigure(encoding='utf-8', errors='replace')


def main():
    # Корневая папка — та, в которой лежит скрипт
    root = Path(__file__).resolve().parent

    # Собираем все .docx файлы рекурсивно (без временных файлов Word вида ~$имя.docx)
    docx_files = sorted(p for p in root.rglob("*.docx") if not p.name.startswith("~$"))

    if not docx_files:
        print("Не найдено .docx файлов.")
        return

    print(f"Найдено {len(docx_files)} файл(ов) .docx\n")

    success = 0
    errors = []

    for i, docx_path in enumerate(docx_files, 1):
        pdf_path = docx_path.with_suffix(".pdf")
        rel = docx_path.relative_to(root)
        print(f"[{i}/{len(docx_files)}] {rel}")

        if pdf_path.exists():
            print(f"  -- Пропуск (PDF уже существует)")
            success += 1
            continue

        try:
            convert(str(docx_path), str(pdf_path))
            print(f"  ✓ Готово: {pdf_path.name}")
            success += 1
        except Exception as e:
            print(f"  ✗ Ошибка: {e}")
            errors.append((str(rel), str(e)))

    print(f"\n{'='*60}")
    print(f"Конвертировано: {success}/{len(docx_files)}")
    if errors:
        print(f"Ошибки ({len(errors)}):")
        for name, err in errors:
            print(f"  - {name}: {err}")


if __name__ == "__main__":
    main()
