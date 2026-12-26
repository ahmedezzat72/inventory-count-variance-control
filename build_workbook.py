#!/usr/bin/env python3
"""Build the inventory count variance control workbook (SAMPLE data only).

Usage:
    python3 build_workbook.py [output_path]

Default output: inventory-count-variance-control.xlsx next to this script.
Only dependency: openpyxl.
"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

PLUM = "3B1145"
PLUM_DEEP = "24082E"
VIOLET = "6D28A8"
GOLD = "C9A227"
GOLD_SOFT = "FBF3D9"
YELLOW_INPUT = "FFF2CC"   # input cells
BLUE_FORMULA = "DDEBF7"   # formula cells
LILAC = "F3EAFD"
WHITE = "FFFFFF"
RED_SOFT = "FDECEF"
GREEN_SOFT = "E6F5EC"

THIN = Side(style="thin", color="D9C6EC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=WHITE)
HEAD_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
BOLD_PLUM = Font(name="Calibri", size=11, bold=True, color=PLUM)
NORMAL = Font(name="Calibri", size=11, color="24162E")
SMALL_GREY = Font(name="Calibri", size=10, color="6B5A78")
KPI_VALUE_FONT = Font(name="Calibri", size=16, bold=True, color=PLUM_DEEP)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

# code, name, category, unit, location, bookQty, countedQty, unitCost (SAMPLE)
SAMPLE_ITEMS = [
    ("INV-001", "أرز بسمتي (SAMPLE)", "مواد غذائية", "كجم", "المخزن الرئيسي", 120, 114, 68),
    ("INV-002", "زيت قلي (SAMPLE)", "مواد غذائية", "لتر", "المخزن الرئيسي", 80, 82, 95),
    ("INV-003", "دجاج مجمد (SAMPLE)", "مواد غذائية", "كجم", "الفريزر", 200, 188, 145),
    ("INV-004", "بن قهوة (SAMPLE)", "مشروبات", "كجم", "البار", 25, 24.5, 620),
    ("INV-005", "حليب طازج (SAMPLE)", "مشروبات", "لتر", "الثلاجة", 60, 60, 42),
    ("INV-006", "أكواب ورقية (SAMPLE)", "مستلزمات تشغيل", "علبة", "المخزن الرئيسي", 40, 35, 110),
    ("INV-007", "مناديل ورقية (SAMPLE)", "مستلزمات تشغيل", "علبة", "المخزن الرئيسي", 90, 93, 35),
    ("INV-008", "ورق طباعة A4 (SAMPLE)", "أدوات مكتبية", "رزمة", "المكتب", 30, 29, 180),
    ("INV-009", "سكر أبيض (SAMPLE)", "مواد غذائية", "كجم", "المخزن الرئيسي", 50, 47, 38),
    ("INV-010", "جبن موزاريلا (SAMPLE)", "مواد غذائية", "كجم", "الثلاجة", 45, 41, 260),
]
CATEGORIES = ["مواد غذائية", "مشروبات", "مستلزمات تشغيل", "أدوات مكتبية"]

FIRST_ROW = 7
LAST_ROW = 36  # 10 SAMPLE rows + spare rows with formulas ready


def style_title(ws, cell_range, text):
    ws.merge_cells(cell_range)
    c = ws[cell_range.split(":")[0]]
    c.value = text
    c.font = TITLE_FONT
    c.fill = PatternFill("solid", fgColor=PLUM)
    c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[c.row].height = 32


def setup_sheet(ws, title, widths, landscape=True):
    ws.title = title
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.oddHeader.center.text = "التحكم في فروق جرد المخزون — SAMPLE"
    ws.oddFooter.center.text = "صفحة &P من &N"
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def header_row(ws, row, headers):
    for col, text in enumerate(headers, start=1):
        c = ws.cell(row=row, column=col, value=text)
        c.font = HEAD_FONT
        c.fill = PatternFill("solid", fgColor=VIOLET)
        c.alignment = CENTER
        c.border = BORDER
    ws.row_dimensions[row].height = 30


def build_guide(ws):
    setup_sheet(ws, "شرح", [28, 95], landscape=False)
    style_title(ws, "A1:B1", "◆ التحكم في فروق جرد المخزون — شرح الاستخدام (SAMPLE)")
    rows = [
        ("الهدف", "مقارنة الكمية الدفترية بالكمية المعدودة فعليًا لكل صنف، وحساب فرق الكمية وقيمته ونسبته، وتحديد الأصناف التي تحتاج إعادة عدّ."),
        ("بيانات SAMPLE", "كل البيانات في هذا الملف خيالية ومُعلَّمة بكلمة SAMPLE، لأغراض العرض والتعلّم فقط — ليست بيانات شركة حقيقية."),
        ("الخلايا الصفراء", "خلايا إدخال: اكتب فيها فقط (بيانات الأصناف وحدود إعادة العدّ في شيت «إدخال»)."),
        ("الخلايا الزرقاء", "خلايا معادلات: لا تكتب فوقها، فهي تحسب فرق الكمية وقيمة الفرق والنسبة وعلم إعادة العدّ تلقائيًا."),
        ("حدود إعادة العدّ", "يُعلَّم الصنف «نعم» إذا بلغت نسبة فرقه المطلقة حد النسبة أو بلغت قيمة فرقه المطلقة حد القيمة (الخليتان B3 وB4 في شيت «إدخال»)."),
        ("نسبة الفرق", "فرق الكمية ÷ الكمية الدفترية. إذا كانت الكمية الدفترية صفرًا تظهر النسبة صفرًا حمايةً من القسمة على صفر."),
        ("لوحة المتابعة", "شيت «لوحة المتابعة» يعرض المؤشرات الرئيسية ورسمًا لقيمة الفرق حسب الفئة، ويتحدث تلقائيًا من شيت «إدخال»."),
        ("التقرير", "شيت «تقرير» يلخّص قيمة الفرق وعدد الأصناف وإعادات العدّ لكل فئة."),
        ("الفحوصات", "شيت «فحوصات» يقارن الإجماليات من أكثر من مصدر؛ يجب أن تكون كل الفروق صفرًا والحالة «✓ صفر»."),
        ("إضافة أصناف", "توجد صفوف احتياطية بمعادلات جاهزة حتى الصف 36 في شيت «إدخال» — املأ الخلايا الصفراء فقط."),
        ("الطباعة", "كل شيت مضبوط للطباعة على A4 أفقيًا (عدا الشرح عمودي) مع ملاءمة العرض لصفحة واحدة."),
    ]
    r = 3
    for label, text in rows:
        a = ws.cell(row=r, column=1, value=label)
        a.font = BOLD_PLUM
        a.fill = PatternFill("solid", fgColor=GOLD_SOFT)
        a.alignment = RIGHT
        a.border = BORDER
        b = ws.cell(row=r, column=2, value=text)
        b.font = NORMAL
        b.alignment = RIGHT
        b.border = BORDER
        ws.row_dimensions[r].height = 34
        r += 1
    ws.sheet_properties.tabColor = GOLD


def build_input(ws):
    setup_sheet(ws, "إدخال", [13, 26, 17, 10, 17, 13, 13, 14, 13, 15, 13, 14])
    style_title(ws, "A1:L1", "◆ إدخال نتائج الجرد — أصفر = إدخال / أزرق = معادلة (SAMPLE)")

    ws["A3"] = "حد نسبة الفرق المطلق لإعادة العدّ"
    ws["A3"].font = BOLD_PLUM
    ws.merge_cells("A3:A3")
    ws["B3"] = 0.05
    ws["B3"].number_format = "0.0%"
    ws["A4"] = "حد قيمة الفرق المطلق لإعادة العدّ (جنيه)"
    ws["A4"].font = BOLD_PLUM
    ws["B4"] = 500
    ws["B4"].number_format = '#,##0'
    for cell in ("B3", "B4"):
        ws[cell].fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        ws[cell].font = Font(name="Calibri", size=12, bold=True, color=PLUM_DEEP)
        ws[cell].alignment = CENTER
        ws[cell].border = BORDER
    ws.column_dimensions["A"].width = 13
    ws.merge_cells("C3:L3")
    ws["C3"] = "عدّل الحدين في الخليتين الصفراوين B3 وB4 وسيتحدث علم «إعادة عدّ؟» فورًا."
    ws["C3"].font = SMALL_GREY
    ws["C3"].alignment = RIGHT

    headers = ["كود الصنف", "اسم الصنف", "الفئة", "الوحدة", "الموقع",
               "الكمية الدفترية", "الكمية المعدودة", "تكلفة الوحدة (جنيه)",
               "فرق الكمية", "قيمة الفرق (جنيه)", "نسبة الفرق", "إعادة عدّ؟"]
    header_row(ws, 6, headers)

    for offset in range(LAST_ROW - FIRST_ROW + 1):
        r = FIRST_ROW + offset
        item = SAMPLE_ITEMS[offset] if offset < len(SAMPLE_ITEMS) else None
        for col in range(1, 9):
            c = ws.cell(row=r, column=col, value=item[col - 1] if item else None)
            c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
            c.font = NORMAL
            c.alignment = CENTER if col != 2 else RIGHT
            c.border = BORDER
        ws.cell(row=r, column=6).number_format = '#,##0.00'
        ws.cell(row=r, column=7).number_format = '#,##0.00'
        ws.cell(row=r, column=8).number_format = '#,##0.00'
        formulas = {
            9:  f'=IF($A{r}="","",G{r}-F{r})',
            10: f'=IF($A{r}="","",I{r}*H{r})',
            11: f'=IF($A{r}="","",IF(F{r}=0,0,I{r}/F{r}))',
            12: f'=IF($A{r}="","",IF(AND(I{r}<>0,OR(ABS(K{r})>=$B$3,ABS(J{r})>=$B$4)),"نعم","لا"))',
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = Font(name="Calibri", size=11, bold=(col == 12), color=PLUM_DEEP)
            c.alignment = CENTER
            c.border = BORDER
        ws.cell(row=r, column=9).number_format = '#,##0.00;[Red]-#,##0.00'
        ws.cell(row=r, column=10).number_format = '#,##0.00;[Red]-#,##0.00'
        ws.cell(row=r, column=11).number_format = '0.0%;[Red]-0.0%'

    ws.auto_filter.ref = f"A6:L{LAST_ROW}"
    ws.freeze_panes = "A7"
    ws.print_title_rows = "1:6"
    ws.sheet_properties.tabColor = VIOLET


def build_report(ws):
    setup_sheet(ws, "تقرير", [24, 16, 20, 18, 20])
    style_title(ws, "A1:E1", "◆ تقرير فروق الجرد حسب الفئة (SAMPLE)")
    header_row(ws, 3, ["الفئة", "عدد الأصناف", "قيمة الفرق (جنيه)", "تحتاج إعادة عدّ", "ملاحظة"])
    first, last = FIRST_ROW, LAST_ROW
    r = 4
    for cat in CATEGORIES:
        ws.cell(row=r, column=1, value=cat).font = BOLD_PLUM
        ws.cell(row=r, column=2, value=f"=COUNTIF('إدخال'!$C${first}:$C${last},$A{r})")
        ws.cell(row=r, column=3, value=f"=SUMIF('إدخال'!$C${first}:$C${last},$A{r},'إدخال'!$J${first}:$J${last})")
        ws.cell(row=r, column=4, value=f"=COUNTIFS('إدخال'!$C${first}:$C${last},$A{r},'إدخال'!$L${first}:$L${last},\"نعم\")")
        ws.cell(row=r, column=5, value=f'=IF(C{r}<0,"عجز صافٍ في الفئة",IF(C{r}>0,"زيادة صافية في الفئة","لا فرق"))')
        for col in range(1, 6):
            c = ws.cell(row=r, column=col)
            c.border = BORDER
            c.alignment = CENTER if col > 1 else RIGHT
            if col > 1:
                c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
                c.font = NORMAL
        ws.cell(row=r, column=3).number_format = '#,##0.00;[Red]-#,##0.00'
        r += 1
    total_row = r
    ws.cell(row=total_row, column=1, value="الإجمالي").font = Font(
        name="Calibri", size=12, bold=True, color=WHITE)
    for col in range(1, 6):
        c = ws.cell(row=total_row, column=col)
        c.fill = PatternFill("solid", fgColor=PLUM)
        c.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
        c.alignment = CENTER if col > 1 else RIGHT
        c.border = BORDER
    for col in (2, 3, 4):
        letter = get_column_letter(col)
        ws.cell(row=total_row, column=col, value=f"=SUM({letter}4:{letter}{total_row - 1})")
    ws.cell(row=total_row, column=3).number_format = '#,##0.00;[Red]-#,##0.00'
    ws.cell(row=total_row, column=5, value="—")
    ws.freeze_panes = "A4"
    ws.print_title_rows = "1:3"
    ws.sheet_properties.tabColor = GOLD
    return total_row


def build_dashboard(ws, report_total_row):
    setup_sheet(ws, "لوحة المتابعة", [24, 22, 24, 22, 24, 22])
    style_title(ws, "A1:F1", "◆ لوحة متابعة فروق الجرد (SAMPLE)")
    first, last = FIRST_ROW, LAST_ROW
    kpis = [
        ("أصناف تم عدّها", f"=COUNTA('إدخال'!$A${first}:$A${last})", '#,##0'),
        ("إجمالي قيمة الفرق (جنيه)", f"=SUM('إدخال'!$J${first}:$J${last})", '#,##0.00;[Red]-#,##0.00'),
        ("قيمة العجز (جنيه)", f"=SUMIF('إدخال'!$J${first}:$J${last},\"<0\")", '#,##0.00;[Red]-#,##0.00'),
        ("قيمة الزيادة (جنيه)", f"=SUMIF('إدخال'!$J${first}:$J${last},\">0\")", '#,##0.00'),
        ("تحتاج إعادة عدّ", f"=COUNTIF('إدخال'!$L${first}:$L${last},\"نعم\")", '#,##0'),
        ("دقة الجرد — أصناف بلا فرق",
         f"=IF(COUNTA('إدخال'!$A${first}:$A${last})=0,0,"
         f"COUNTIFS('إدخال'!$I${first}:$I${last},0,'إدخال'!$A${first}:$A${last},\"?*\")"
         f"/COUNTA('إدخال'!$A${first}:$A${last}))", '0.0%'),
    ]
    # KPI cards: label row 3 / value row 4, each spanning two columns, 3 per row-band
    positions = [(3, 1), (3, 3), (3, 5), (6, 1), (6, 3), (6, 5)]
    for (label, formula, fmt), (row, col) in zip(kpis, positions):
        ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + 1)
        lab = ws.cell(row=row, column=col, value=label)
        lab.font = Font(name="Calibri", size=11, bold=True, color=WHITE)
        lab.fill = PatternFill("solid", fgColor=VIOLET)
        lab.alignment = CENTER
        lab.border = BORDER
        ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + 1)
        val = ws.cell(row=row + 1, column=col, value=formula)
        val.font = KPI_VALUE_FONT
        val.fill = PatternFill("solid", fgColor=GOLD_SOFT)
        val.alignment = CENTER
        val.border = BORDER
        val.number_format = fmt
        ws.row_dimensions[row + 1].height = 30

    ws.merge_cells("A10:F10")
    note = ws["A10"]
    note.value = "كل المؤشرات أعلاه معادلات حية من شيت «إدخال» — عدّل البيانات أو حدود إعادة العدّ وستتحدث اللوحة فورًا."
    note.font = SMALL_GREY
    note.alignment = RIGHT

    chart = BarChart()
    chart.type = "col"
    chart.title = "قيمة فرق الجرد حسب الفئة (جنيه) — SAMPLE"
    chart.y_axis.title = "جنيه"
    chart.x_axis.title = "الفئة"
    chart.style = 10
    chart.height = 8.5
    chart.width = 17
    data = Reference(ws.parent["تقرير"], min_col=3, min_row=3, max_row=report_total_row - 1)
    cats = Reference(ws.parent["تقرير"], min_col=1, min_row=4, max_row=report_total_row - 1)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.legend = None
    ws.add_chart(chart, "A12")
    ws.sheet_properties.tabColor = PLUM
    ws.freeze_panes = "A2"


def build_checks(ws, report_total_row):
    setup_sheet(ws, "فحوصات", [52, 22, 22, 16], landscape=False)
    style_title(ws, "A1:D1", "◆ فحوصات المطابقة — يجب أن تكون كل الفروق صفرًا")
    header_row(ws, 3, ["الفحص", "القيمة الأولى", "القيمة الثانية", "الفرق / الحالة"])
    first, last = FIRST_ROW, LAST_ROW
    checks = [
        ("إجمالي قيمة الفرق: التقرير مقابل الإدخال",
         f"='تقرير'!C{report_total_row}", f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("عدد الأصناف: التقرير مقابل الإدخال",
         f"='تقرير'!B{report_total_row}", f"=COUNTA('إدخال'!$A${first}:$A${last})"),
        ("إعادات العدّ: التقرير مقابل الإدخال",
         f"='تقرير'!D{report_total_row}", f"=COUNTIF('إدخال'!$L${first}:$L${last},\"نعم\")"),
        ("العجز + الزيادة مقابل إجمالي قيمة الفرق",
         f"=SUMIF('إدخال'!$J${first}:$J${last},\"<0\")+SUMIF('إدخال'!$J${first}:$J${last},\">0\")",
         f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("إجمالي اللوحة مقابل إجمالي التقرير",
         "='لوحة المتابعة'!C4", f"='تقرير'!C{report_total_row}"),
    ]
    r = 4
    for label, first_f, second_f in checks:
        ws.cell(row=r, column=1, value=label).font = NORMAL
        ws.cell(row=r, column=1).alignment = RIGHT
        ws.cell(row=r, column=2, value=first_f)
        ws.cell(row=r, column=3, value=second_f)
        ws.cell(row=r, column=4, value=f"=B{r}-C{r}")
        for col in range(1, 5):
            c = ws.cell(row=r, column=col)
            c.border = BORDER
            if col > 1:
                c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
                c.alignment = CENTER
                c.number_format = '#,##0.00;[Red]-#,##0.00'
        r += 1
    ws.merge_cells(f"A{r + 1}:C{r + 1}")
    ws.cell(row=r + 1, column=1, value="النتيجة العامة").font = BOLD_PLUM
    ws.cell(row=r + 1, column=1).alignment = RIGHT
    status = ws.cell(row=r + 1, column=4,
                     value=f'=IF(SUMPRODUCT(ABS(D4:D{r - 1}))<0.01,"✓ صفر — مطابق","✗ راجع الفروق")')
    status.font = Font(name="Calibri", size=13, bold=True, color=PLUM_DEEP)
    status.fill = PatternFill("solid", fgColor=GREEN_SOFT)
    status.alignment = CENTER
    status.border = BORDER
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = "16794C"


def build(output_path):
    wb = Workbook()
    guide = wb.active
    dashboard = wb.create_sheet()
    entry = wb.create_sheet()
    report = wb.create_sheet()
    checks = wb.create_sheet()

    build_guide(guide)
    build_input(entry)
    report_total_row = build_report(report)
    build_dashboard(dashboard, report_total_row)
    build_checks(checks, report_total_row)

    wb.active = wb["لوحة المتابعة"]
    wb.properties.creator = "Ahmed Ezzat Ahmed — portfolio/learning project (SAMPLE data)"
    wb.properties.title = "التحكم في فروق جرد المخزون — SAMPLE"
    wb.save(output_path)
    return output_path


def main(argv):
    default = Path(__file__).resolve().parent / "inventory-count-variance-control.xlsx"
    output = Path(argv[1]) if len(argv) > 1 else default
    build(output)
    print(f"Wrote {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
