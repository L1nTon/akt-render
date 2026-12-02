# -*- coding: utf-8 -*-
"""
Шаг 3. Параметры печати и экспорт в PDF:
  - альбомная ориентация, A4;
  - поля: верхнее 0,6 / нижнее 0,6 / левое 1 / правое 0,6 / колонтитулы 1,3 см;
  - вписать все столбцы на одну страницу;
  - PDF сохраняется рядом с Excel-файлом под именем Report_<код папки>.pdf,
    например Report_26-02.pdf (старый PDF перезаписывается).
"""

XL_LANDSCAPE = 2
XL_PAPER_A4 = 9
XL_TYPE_PDF = 0


def run(ws, path, params):
    app = ws.Application
    cm = app.CentimetersToPoints

    app.PrintCommunication = False       # ускоряет установку параметров страницы
    try:
        ps = ws.PageSetup
        ps.Orientation = XL_LANDSCAPE
        ps.PaperSize = XL_PAPER_A4
        ps.TopMargin = cm(0.6)
        ps.BottomMargin = cm(0.6)
        ps.LeftMargin = cm(1)
        ps.RightMargin = cm(0.6)
        ps.HeaderMargin = cm(1.3)
        ps.FooterMargin = cm(1.3)
    finally:
        app.PrintCommunication = True

    # Масштаб "вписать все столбцы на одну страницу": по ширине 1, по высоте — сколько нужно
    ps.Zoom = False
    ps.FitToPagesWide = 1
    ps.FitToPagesTall = False

    # Имя PDF: Report_<код папки>.pdf, напр. "26-02_D-6_ГАБТ..." -> "Report_26-02.pdf"
    code = path.parent.name.split("_")[0]
    pdf_path = path.parent / (f"Report_{code}.pdf" if code.startswith("26-") else "Report.pdf")
    ws.ExportAsFixedFormat(XL_TYPE_PDF, str(pdf_path))
    return f"PDF: готово ({pdf_path.name}, страниц: {ws.PageSetup.Pages.Count})"
