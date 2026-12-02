import os
import sys
import pymupdf

# Метка в метаданных PDF: акт уже объединён с отчётом (защита от повторного склеивания)
MERGED_MARK = "merged-with-report"


def find_report_pdf(folder_path, files, act_name):
    """
    Отчёт = PDF, имя которого начинается на 'Report' (step_pdf.py сохраняет его
    как Report_<код папки>.pdf, например Report_26-02.pdf; подходит и Reports*.pdf).
    """
    for f in sorted(files):
        if f.lower().startswith("report") and f.lower().endswith(".pdf"):
            return f
    return None


def find_act_pdf(folder_name, files):
    """Акт = PDF с именем папки (так его делает convert_to_pdf.py из .docx), иначе любой 26-*.pdf."""
    exact = folder_name + ".pdf"
    if exact in files:
        return exact
    acts = sorted(f for f in files if f.startswith("26-") and f.lower().endswith(".pdf"))
    return acts[0] if acts else None


def merge_pdfs_in_folders(base_dir=None):
    if base_dir is None:
        base_dir = os.path.dirname(os.path.abspath(__file__))

    sys.stdout.reconfigure(encoding="utf-8")
    print(f"Обработка папок в директории: {base_dir}\n")

    dirs = [d for d in os.listdir(base_dir)
            if os.path.isdir(os.path.join(base_dir, d)) and not d.startswith("_")]
    dirs.sort()

    success_count = 0
    skipped_count = 0
    errors = []

    for idx, d in enumerate(dirs, 1):
        folder_path = os.path.join(base_dir, d)
        files = os.listdir(folder_path)

        act_name = find_act_pdf(d, files)
        report_name = find_report_pdf(folder_path, files, act_name)

        if not act_name or not report_name:
            print(f"[{idx}/{len(dirs)}] ПРОПУСК: {d} (не найдены нужные файлы: акт={act_name}, отчет={report_name})")
            skipped_count += 1
            continue

        act_path = os.path.join(folder_path, act_name)
        report_path = os.path.join(folder_path, report_name)
        temp_merged_path = os.path.join(folder_path, "__temp_merged.pdf")

        try:
            doc_act = pymupdf.open(act_path)
            if MERGED_MARK in (doc_act.metadata.get("keywords") or ""):
                doc_act.close()
                print(f"[{idx}/{len(dirs)}] ПРОПУСК: {d} (акт уже объединён с отчётом)")
                skipped_count += 1
                continue

            doc_report = pymupdf.open(report_path)

            pages_act = len(doc_act)
            pages_report = len(doc_report)
            expected_total = pages_act + pages_report

            merged = pymupdf.open()
            merged.insert_pdf(doc_act)
            merged.insert_pdf(doc_report)

            meta = dict(doc_act.metadata or {})
            keywords = (meta.get("keywords") or "").strip()
            meta["keywords"] = f"{keywords} {MERGED_MARK}".strip()
            merged.set_metadata({k: v for k, v in meta.items() if k in (
                "author", "producer", "creator", "title", "subject", "keywords",
                "creationDate", "modDate", "trapped")})

            # Сохраняем во временный файл
            merged.save(temp_merged_path, garbage=3, deflate=True)

            # Закрываем все документы
            doc_act.close()
            doc_report.close()
            merged.close()

            # Заменяем исходный файл акта
            os.replace(temp_merged_path, act_path)

            # Проверяем итоговый файл
            verify_doc = pymupdf.open(act_path)
            actual_total = len(verify_doc)
            verify_doc.close()

            if actual_total != expected_total:
                raise ValueError(f"Количество страниц не совпадает: ожидалось {expected_total}, получено {actual_total}")

            print(f"[{idx}/{len(dirs)}] УСПЕШНО: {d}")
            print(f"   Файл акта: {act_name} ({pages_act} стр.) + {report_name} ({pages_report} стр.) = {actual_total} стр.")
            success_count += 1

        except Exception as e:
            if os.path.exists(temp_merged_path):
                try:
                    os.remove(temp_merged_path)
                except Exception:
                    pass
            print(f"[{idx}/{len(dirs)}] ОШИБКА в {d}: {e}")
            errors.append((d, str(e)))

    print("\n" + "=" * 50)
    print(f"Итоги обработки:")
    print(f"  Успешно объединено: {success_count}")
    print(f"  Пропущено папок: {skipped_count}")
    print(f"  Ошибок: {len(errors)}")
    if errors:
        for folder, err in errors:
            print(f"   - {folder}: {err}")
    print("=" * 50)


if __name__ == "__main__":
    merge_pdfs_in_folders()
