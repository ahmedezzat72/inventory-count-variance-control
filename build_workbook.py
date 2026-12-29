#!/usr/bin/env python3
"""Build the inventory count variance control workbook v4 (SAMPLE data only).

Version 4, 2026-12-29, real use companion: Home sheet first, guide last.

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
    ws.oddHeader.center.text = "التحكم في فروق جرد المخزون: SAMPLE"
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


def back_link(ws):
    c = ws["A2"]
    c.value = "رجوع الى Home"
    c.hyperlink = "#Home!A1"
    c.font = Font(name="Calibri", size=11, bold=True, color=VIOLET, underline="single")
    c.alignment = RIGHT


def build_home(ws):
    setup_sheet(ws, "Home", [34, 80], landscape=False)
    style_title(ws, "A1:B1", "التحكم في فروق جرد المخزون")
    ws["A2"] = "الاصدار 4، 2026-12-29، للاستخدام الحقيقي"
    ws["A2"].font = BOLD_PLUM
    ws["A2"].alignment = RIGHT
    ws.merge_cells("A3:B3")
    ws["A3"] = "بيانات الاصناف في هذا الملف خيالية وعليها كلمة SAMPLE للتعلم فقط. استبدلها ببياناتك قبل الاستخدام الفعلي."
    ws["A3"].font = NORMAL
    ws["A3"].alignment = RIGHT
    ws.row_dimensions[3].height = 34
    links = [
        ("لوحة المتابعة", "المؤشرات الرئيسية ورسم قيمة الفرق حسب الفئة."),
        ("إدخال", "بيانات الاصناف وحدود اعادة العد والحالة وسبب الفرق والاعتماد."),
        ("تقرير", "ملخص قيمة الفرق وعدد الاصناف واعادات العد لكل فئة."),
        ("قيد التسوية", "معاينة قيد تسوية الفروق فقط، من غير ترحيل."),
        ("جدول الجرد الدوري", "تصنيف ABC وموعد الجرد التالي والمتاخر."),
        ("قائمة العد اليومية", "ورقة عد اعمى بالموقع والخانة وسبب الاستحقاق، من غير كمية دفترية."),
        ("Pareto الاسباب", "اسباب الفروق بالعدد والقيمة والحصة التراكمية."),
        ("خطة الجرد الدوري", "جدول عد من 4 الى 8 اسابيع حسب ABC بسعة يومية وعبء كل اسبوع، المتاخر اولا."),
        ("قائمة اعادة العد", "المتجاوزون للحد بالاولوية والحالة والعمر وقرار التصعيد."),
        ("اتجاه العجز", "العجز والزيادة والصافي ونسبة العجز ودقة الجرد حسب الشهر وفئة ABC."),
        ("فحوصات", "مطابقات يجب ان تكون فروقها صفرا."),
        ("شرح", "طريقة الاستخدام خطوة بخطوة."),
    ]
    r = 5
    for name, desc in links:
        a = ws.cell(row=r, column=1, value=name)
        a.hyperlink = f"#'{name}'!A1"
        a.font = Font(name="Calibri", size=12, bold=True, color=VIOLET, underline="single")
        a.fill = PatternFill("solid", fgColor=GOLD_SOFT)
        a.alignment = RIGHT
        a.border = BORDER
        b = ws.cell(row=r, column=2, value=desc)
        b.font = NORMAL
        b.alignment = RIGHT
        b.border = BORDER
        ws.row_dimensions[r].height = 28
        r += 1
    r += 1
    notes = [
        "الخلايا الصفراء للادخال والزرقاء للمعادلات، لا تكتب فوق الزرقاء.",
        "قفل الشهر: تطبيق الويب يقفل شهر الجرد ويمنع تعديله، وفك القفل عنده بسبب مسجل. في ملف Excel اكتب شهر الجرد في عمود شهر الجرد، وبعد اعتماد الشهر احفظ نسخة من الملف ولا تعدل ارقام الشهر المقفول.",
        "الصنف المعتمد في تطبيق الويب يقفل من التعديل. في هذا الملف سجل الحالة والمعتمد وتاريخ الاعتماد في شيت ادخال.",
        "اذا تجاوز الفرق الحد فاكتب سبب الفرق قبل الاعتماد.",
    ]
    for note in notes:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        c = ws.cell(row=r, column=1, value=note)
        c.font = NORMAL
        c.alignment = RIGHT
        ws.row_dimensions[r].height = 36
        r += 1
    ws.sheet_properties.tabColor = GOLD


def build_guide(ws):
    setup_sheet(ws, "شرح", [28, 95], landscape=False)
    style_title(ws, "A1:B1", "شرح الاستخدام (SAMPLE)")
    back_link(ws)
    rows = [
        ("الهدف", "مقارنة الكمية الدفترية بالكمية المعدودة فعليًا لكل صنف، وحساب فرق الكمية وقيمته ونسبته، وتحديد الأصناف التي تحتاج إعادة عد."),
        ("بيانات SAMPLE", "كل البيانات في هذا الملف خيالية ومُعلَمة بكلمة SAMPLE، لأغراض العرض والتعلم فقط: ليست بيانات شركة حقيقية."),
        ("الخلايا الصفراء", "خلايا إدخال: اكتب فيها فقط (بيانات الأصناف وحدود إعادة العد في شيت «إدخال»)."),
        ("الخلايا الزرقاء", "خلايا معادلات: لا تكتب فوقها، فهي تحسب فرق الكمية وقيمة الفرق والنسبة وعلم إعادة العد تلقائيًا."),
        ("حدود إعادة العد", "يُعلَم الصنف «نعم» إذا بلغت نسبة فرقه المطلقة حد النسبة أو بلغت قيمة فرقه المطلقة حد القيمة (الخليتان B3 وB4 في شيت «إدخال»)."),
        ("نسبة الفرق", "فرق الكمية ÷ الكمية الدفترية. إذا كانت الكمية الدفترية صفرًا تظهر النسبة صفرًا حمايةً من القسمة على صفر."),
        ("لوحة المتابعة", "شيت «لوحة المتابعة» يعرض المؤشرات الرئيسية ورسمًا لقيمة الفرق حسب الفئة، ويتحدث تلقائيًا من شيت «إدخال»."),
        ("التقرير", "شيت «تقرير» يلخص قيمة الفرق وعدد الأصناف وإعادات العد لكل فئة."),
        ("الفحوصات", "شيت «فحوصات» يقارن الإجماليات من أكثر من مصدر؛ يجب أن تكون كل الفروق صفرًا والحالة «✓ صفر»."),
        ("إضافة أصناف", "توجد صفوف احتياطية بمعادلات جاهزة حتى الصف 36 في شيت «إدخال»: املأ الخلايا الصفراء فقط."),
        ("الحالة وسبب الفرق", "في شيت ادخال سجل حالة كل صنف: قيد العد او تمت اعادة العد او معتمد، وسبب الفرق والقائم بالعد وكمية اعادة العد والمعتمد وتاريخ الاعتماد وشهر الجرد. كمية اعادة العد ان وجدت هي الكمية النهائية في حساب الفرق."),
        ("تصنيف ABC", "يحسب من القيمة الدفترية للصنف في شيت ادخال، ويعرض شيت جدول الجرد الدوري الدورية وموعد الجرد التالي والمتاخر."),
        ("قيد التسوية", "شيت قيد التسوية معاينة فقط لمدين ودائن العجز والزيادة بحسابات قابلة للتعديل، ولا يرحل اي قيد."),
        ("قائمة العد اليومية", "شيت قائمة العد اليومية ورقة عد اعمى: كود واسم وموقع وخانة رف ووحدة وسبب استحقاق وخانة فارغة للكمية، من غير دفتري. المحفزات: رصيد صفر او شكوى نفاد او استلام كبير او عينة عشوائية او راكد فوق 180 يوم."),
        ("Pareto الاسباب", "شيت Pareto الاسباب يجمع كل سبب بعدد اصنافه وقيمة فرقه المطلقة وحصته والتراكمي بصيغ تجميع شرطية، وفحوصاته في شيت فحوصات لازم صفر."),
        ("فصل الادوار", "اعادة العد بشخص غير القائم بالعد الاول، والمعتمد غير الاتنين. سجل القائم باعادة العد في عمودها، وحركة اثناء العد توقف الاعتماد في تطبيق الويب لحد اعادة عد او توثيق."),
        ("قفل الشهر", "قفل شهر الجرد وفك القفل بسبب مسجل يكونان في تطبيق الويب. في ملف Excel احفظ نسخة بعد اعتماد الشهر ولا تعدل ارقامه."),
        ("خطة الجرد الدوري", "شيت خطة الجرد الدوري يبني جدول عد من دورية ABC وتاريخ اخر عد في جدول الجرد الدوري: عدل السعة اليومية وافق الاسابيع وتاريخ البداية في الخلايا الصفراء، والمتاخر له اولوية اعلى، وعبء كل اسبوع وحسب الفئة اعلى الشيت. الايام متتالية فعدل السعة حسب ايام شغلك."),
        ("قائمة اعادة العد", "شيت قائمة اعادة العد يعرض المتجاوزين للحد مرتبين باولوية قيمة الفرق المطلقة مع الحالة: بانتظار اعادة العد او تمت اعادة العد وحل الفرق او مصعد او محلول، والعمر من تاريخ بدء اعادة العد في شيت ادخال. لو فضل الفرق فوق الحد بعد اعادة العد سجل قرار المعتمد وملاحظة التصعيد في شيت ادخال: قبول الفرق او عد ثالث."),
        ("اتجاه العجز", "شيت اتجاه العجز يجمع حسب شهر الجرد في شيت ادخال: العجز والزيادة والصافي والقيمة الدفترية ونسبة العجز منها ودقة الجرد، مع تفصيل حسب فئة ABC. الشهور في العمود الاول صفراء قابلة للتعديل، والتقرير من بياناتك المسجلة فقط."),
        ("الطباعة", "كل شيت مضبوط للطباعة على A4 أفقيًا (عدا الشرح عمودي) مع ملاءمة العرض لصفحة واحدة."),
    ]
    r = 4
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
    setup_sheet(ws, "إدخال", [13, 26, 17, 10, 17, 13, 13, 14, 13, 15, 13, 14,
                             16, 18, 18, 14, 18, 14, 12, 16, 12, 13, 18, 15, 18, 15,
                             16, 15, 16, 24, 16, 18, 15, 18])
    style_title(ws, "A1:AH1", "ادخال نتائج الجرد، اصفر للادخال وازرق للمعادلات (SAMPLE)")
    back_link(ws)

    ws["A3"] = "حد نسبة الفرق المطلق لإعادة العد"
    ws["A3"].font = BOLD_PLUM
    ws.merge_cells("A3:A3")
    ws["B3"] = 0.05
    ws["B3"].number_format = "0.0%"
    ws["A4"] = "حد قيمة الفرق المطلق لإعادة العد (جنيه)"
    ws["A4"].font = BOLD_PLUM
    ws["B4"] = 500
    ws["B4"].number_format = '#,##0'
    for cell in ("B3", "B4"):
        ws[cell].fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        ws[cell].font = Font(name="Calibri", size=12, bold=True, color=PLUM_DEEP)
        ws[cell].alignment = CENTER
        ws[cell].border = BORDER
    ws.column_dimensions["A"].width = 13
    ws.merge_cells("C3:AH3")
    ws["C3"] = "عدل الحدين في الخليتين الصفراوين B3 وB4 وسيتحدث علم «إعادة عد؟» فورًا."
    ws["C3"].font = SMALL_GREY
    ws["C3"].alignment = RIGHT
    ws.merge_cells("C4:AH4")
    ws["C4"] = "شهر الجرد في العمود S. قفل الشهر يكون في تطبيق الويب، وبعد الاعتماد لا تعدل ارقام الشهر المقفول."
    ws["C4"].font = SMALL_GREY
    ws["C4"].alignment = RIGHT

    headers = ["كود الصنف", "اسم الصنف", "الفئة", "الوحدة", "الموقع",
               "الكمية الدفترية", "الكمية المعدودة", "تكلفة الوحدة (جنيه)",
               "فرق الكمية", "قيمة الفرق (جنيه)", "نسبة الفرق", "إعادة عد؟",
               "الحالة", "سبب الفرق", "القائم بالعد", "كمية اعادة العد",
               "المعتمد", "تاريخ الاعتماد", "شهر الجرد", "القيمة الدفترية",
               "تصنيف ABC", "خانة الرف", "القائم باعادة العد", "تاريخ اخر حركة",
               "محفز عد اضافي", "حركة اثناء العد", "تاريخ بدء اعادة العد",
               "تاريخ اعادة العد", "قرار التصعيد", "ملاحظة التصعيد",
               "كمية العد الثالث", "القائم بالعد الثالث", "صاحب قرار التصعيد",
               "تاريخ التصعيد"]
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
        reasons = {0: "صرف بلا اذن", 2: "خطا وحدة قياس", 5: "خلط اصناف متشابهة", 8: "استلام غير مسجل", 9: "تلف"}
        extra = [("قيد العد" if item else None),
                 (reasons.get(offset) if item else None),
                 ("قائم بالعد (SAMPLE)" if item else None),
                 None, None, None,
                 ("2026-12" if item else None)]
        for j, value in enumerate(extra, start=13):
            c = ws.cell(row=r, column=j, value=value)
            c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
            c.font = NORMAL
            c.alignment = CENTER
            c.border = BORDER
        ws.cell(row=r, column=16).number_format = '#,##0.00'
        bins = {0:"A-1-2",2:"F-2-1",5:"B-3-2",8:"A-2-1",9:"C-1-3"}
        last_move = {0:"2026-12-20",2:"2026-12-26",5:"2026-05-10",8:"2026-12-18",9:"2026-12-25"}
        v3extra = [bins.get(offset) if item else None, None,
                   last_move.get(offset) if item else None,
                   ("راكد يحتاج قرار" if offset == 5 and item else None),
                   ("نعم" if offset == 2 and item else None)]
        for j, value in enumerate(v3extra, start=22):
            c = ws.cell(row=r, column=j, value=value)
            c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
            c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        flagged = {0:"2026-12-27",2:"2026-12-27",5:"2026-12-27",8:"2026-12-27",9:"2026-12-27"}
        v4extra = [flagged.get(offset) if item else None, None, None, None, None, None, None, None]
        for j, value in enumerate(v4extra, start=27):
            c = ws.cell(row=r, column=j, value=value)
            c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
            c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        ws.cell(row=r, column=31).number_format = '#,##0.00'
        formulas = {
            9:  f'=IF($A{r}="","",IF(AE{r}<>"",AE{r},IF(P{r}="",G{r},P{r}))-F{r})',
            10: f'=IF($A{r}="","",I{r}*H{r})',
            11: f'=IF($A{r}="","",IF(F{r}=0,0,I{r}/F{r}))',
            12: f'=IF($A{r}="","",IF(AND(I{r}<>0,OR(ABS(K{r})>=$B$3,ABS(J{r})>=$B$4)),"نعم","لا"))',
            20: f'=IF($A{r}="","",F{r}*H{r})',
            21: (f'=IF($A{r}="","",IF(SUM($T${FIRST_ROW}:$T${LAST_ROW})=0,"C",'
                 f'IF((SUMIF($T${FIRST_ROW}:$T${LAST_ROW},">"&T{r}))/SUM($T${FIRST_ROW}:$T${LAST_ROW})<0.7,"A",'
                 f'IF((SUMIF($T${FIRST_ROW}:$T${LAST_ROW},">"&T{r}))/SUM($T${FIRST_ROW}:$T${LAST_ROW})<0.9,"B","C"))))'),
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
        ws.cell(row=r, column=20).number_format = '#,##0.00'

    ws.auto_filter.ref = f"A6:AH{LAST_ROW}"
    ws.freeze_panes = "A7"
    ws.print_title_rows = "1:6"
    ws.sheet_properties.tabColor = VIOLET


def build_report(ws):
    setup_sheet(ws, "تقرير", [24, 16, 20, 18, 20])
    style_title(ws, "A1:E1", "تقرير فروق الجرد حسب الفئة (SAMPLE)")
    back_link(ws)
    header_row(ws, 3, ["الفئة", "عدد الأصناف", "قيمة الفرق (جنيه)", "تحتاج إعادة عد", "ملاحظة"])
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
    ws.cell(row=total_row, column=5, value="")
    ws.freeze_panes = "A4"
    ws.print_title_rows = "1:3"
    ws.sheet_properties.tabColor = GOLD
    return total_row


def build_dashboard(ws, report_total_row):
    setup_sheet(ws, "لوحة المتابعة", [24, 22, 24, 22, 24, 22])
    style_title(ws, "A1:F1", "لوحة متابعة فروق الجرد (SAMPLE)")
    back_link(ws)
    first, last = FIRST_ROW, LAST_ROW
    kpis = [
        ("أصناف تم عدها", f"=COUNTA('إدخال'!$A${first}:$A${last})", '#,##0'),
        ("إجمالي قيمة الفرق (جنيه)", f"=SUM('إدخال'!$J${first}:$J${last})", '#,##0.00;[Red]-#,##0.00'),
        ("قيمة العجز (جنيه)", f"=SUMIF('إدخال'!$J${first}:$J${last},\"<0\")", '#,##0.00;[Red]-#,##0.00'),
        ("قيمة الزيادة (جنيه)", f"=SUMIF('إدخال'!$J${first}:$J${last},\">0\")", '#,##0.00'),
        ("تحتاج إعادة عد", f"=COUNTIF('إدخال'!$L${first}:$L${last},\"نعم\")", '#,##0'),
        ("دقة الجرد: أصناف بلا فرق",
         f"=IF(COUNTA('إدخال'!$A${first}:$A${last})=0,0,"
         f"COUNTIFS('إدخال'!$A${first}:$A${last},\"<>\",'إدخال'!$I${first}:$I${last},0)"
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
    note.value = "كل المؤشرات أعلاه معادلات حية من شيت «إدخال»: عدل البيانات أو حدود إعادة العد وستتحدث اللوحة فورًا."
    note.font = SMALL_GREY
    note.alignment = RIGHT

    chart = BarChart()
    chart.type = "col"
    chart.title = "قيمة فرق الجرد حسب الفئة (جنيه): SAMPLE"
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


def build_journal(ws):
    setup_sheet(ws, "قيد التسوية", [34, 20, 20, 44])
    style_title(ws, "A1:D1", "معاينة قيد تسوية فروق الجرد، معاينة فقط")
    back_link(ws)
    accounts = [("حساب فروق العجز", "فروق جرد، عجز"),
                ("حساب فروق الزيادة", "فروق جرد، زيادة"),
                ("حساب المخزون", "المخزون")]
    for i, (label, value) in enumerate(accounts, start=3):
        ws.cell(row=i, column=1, value=label).font = BOLD_PLUM
        ws.cell(row=i, column=1).alignment = RIGHT
        c = ws.cell(row=i, column=2, value=value)
        c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        c.font = NORMAL
        c.alignment = CENTER
        c.border = BORDER
    ws.merge_cells("A6:D6")
    ws["A6"] = "عدل اسماء الحسابات في الخلايا الصفراء. هذه معاينة للمراجعة فقط ولا ترحل اي قيد."
    ws["A6"].font = SMALL_GREY
    ws["A6"].alignment = RIGHT
    header_row(ws, 7, ["الحساب", "مدين", "دائن", "البيان"])
    first, last = FIRST_ROW, LAST_ROW
    shortage = f"ABS(SUMIF('إدخال'!$J${first}:$J${last},\"<0\"))"
    surplus = f"SUMIF('إدخال'!$J${first}:$J${last},\">0\")"
    lines = [
        ("=$B$3", f"={shortage}", 0, "عجز جرد"),
        ("=$B$5", 0, f"={shortage}", "تخفيض المخزون بقيمة العجز"),
        ("=$B$5", f"={surplus}", 0, "زيادة المخزون بقيمة الزيادة"),
        ("=$B$4", 0, f"={surplus}", "زيادة جرد"),
    ]
    for i, (account, debit, credit, note) in enumerate(lines, start=8):
        ws.cell(row=i, column=1, value=account)
        ws.cell(row=i, column=2, value=debit)
        ws.cell(row=i, column=3, value=credit)
        ws.cell(row=i, column=4, value=note)
        for col in range(1, 5):
            c = ws.cell(row=i, column=col)
            c.border = BORDER
            c.alignment = CENTER if col > 1 else RIGHT
            c.font = NORMAL
            if col > 1:
                c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            if col in (2, 3):
                c.number_format = '#,##0.00'
    ws.cell(row=12, column=1, value="الاجمالي")
    ws.cell(row=12, column=2, value="=SUM(B8:B11)")
    ws.cell(row=12, column=3, value="=SUM(C8:C11)")
    ws.cell(row=12, column=4, value='=IF(ROUND(B12-C12,2)=0,"متوازن، الفرق صفر","غير متوازن")')
    for col in range(1, 5):
        c = ws.cell(row=12, column=col)
        c.fill = PatternFill("solid", fgColor=PLUM)
        c.font = Font(name="Calibri", size=12, bold=True, color=WHITE)
        c.alignment = CENTER if col > 1 else RIGHT
        c.border = BORDER
        if col in (2, 3):
            c.number_format = '#,##0.00'
    ws.freeze_panes = "A8"
    ws.sheet_properties.tabColor = GOLD


def build_abc_schedule(ws):
    setup_sheet(ws, "جدول الجرد الدوري", [13, 26, 12, 18, 20, 14, 16, 16])
    style_title(ws, "A1:H1", "تصنيف ABC وجدول الجرد الدوري (SAMPLE)")
    back_link(ws)
    ws.merge_cells("A3:H3")
    ws["A3"] = "A يجرد شهريا وB كل ثلاثة اشهر وC كل ستة اشهر. تاريخ اخر عد في العمود F اصفر للادخال."
    ws["A3"].font = SMALL_GREY
    ws["A3"].alignment = RIGHT
    header_row(ws, 5, ["كود الصنف", "اسم الصنف", "تصنيف ABC", "القيمة الدفترية",
                       "الدورية", "تاريخ اخر عد", "الاستحقاق التالي", "الحالة"])
    from datetime import date
    for offset in range(LAST_ROW - FIRST_ROW + 1):
        r = 6 + offset
        src = FIRST_ROW + offset
        formulas = {
            1: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$A{src})",
            2: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$B{src})",
            3: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$U{src})",
            4: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$T{src})",
            5: f'=IF($A{r}="","",IF($C{r}="A","شهري",IF($C{r}="B","كل ثلاثة اشهر","كل ستة اشهر")))',
            7: f'=IF(OR($A{r}="",$F{r}=""),"",EDATE($F{r},IF($C{r}="A",1,IF($C{r}="B",3,6))))',
            8: f'=IF($G{r}="","",IF($G{r}<TODAY(),"متاخر عن الجرد","في الموعد"))',
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL
            c.alignment = CENTER if col != 2 else RIGHT
            c.border = BORDER
        c = ws.cell(row=r, column=6,
                    value=date(2026, 12, 27) if offset < len(SAMPLE_ITEMS) else None)
        c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        c.font = NORMAL
        c.alignment = CENTER
        c.border = BORDER
        c.number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=4).number_format = '#,##0.00'
        ws.cell(row=r, column=7).number_format = "yyyy-mm-dd"
    ws.auto_filter.ref = f"A5:H{5 + LAST_ROW - FIRST_ROW + 1}"
    ws.freeze_panes = "A6"
    ws.print_title_rows = "1:5"
    ws.sheet_properties.tabColor = VIOLET


def build_daily_queue(ws):
    setup_sheet(ws, "قائمة العد اليومية", [13, 26, 18, 13, 10, 44, 20])
    style_title(ws, "A1:G1", "قائمة العد اليومية، ورقة عد اعمى من غير كمية دفترية (SAMPLE)")
    back_link(ws)
    header_row(ws, 3, ["الكود", "الصنف", "الموقع", "خانة الرف", "الوحدة",
                       "ليه يعد اليوم؟", "الكمية المعدودة (يدويا)"])
    for offset in range(LAST_ROW - FIRST_ROW + 1):
        r_in = FIRST_ROW + offset
        r = 4 + offset
        def pull(col_letter):
            return f"=IF('إدخال'!A{r_in}=\"\",\"\",'إدخال'!{col_letter}{r_in}&\"\")"
        queue_reason = (
            f"=IF('إدخال'!A{r_in}=\"\",\"\","
            f"IF('إدخال'!Y{r_in}<>\"\",'إدخال'!Y{r_in}&\"؛ \",\"\")&"
            f"IF('إدخال'!F{r_in}=0,\"رصيد دفتري صفر؛ \",\"\")&"
            f"IF('إدخال'!X{r_in}=\"\",\"\",IF(AND('إدخال'!F{r_in}>0,TODAY()-DATEVALUE('إدخال'!X{r_in})>180),\"راكد فوق 180 يوم؛ \",\"\"))&"
            f"IF('إدخال'!Z{r_in}=\"نعم\",\"حركة اثناء العد تحتاج اعادة عد؛ \",\"\")&"
            f"IF('إدخال'!L{r_in}=\"نعم\",\"تجاوز حد اعادة العد\",\"\"))")
        pulls = {1: pull("A"), 2: pull("B"), 3: pull("E"), 4: pull("V"),
                 5: pull("D"), 6: queue_reason}
        for col, formula in pulls.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL; c.alignment = RIGHT if col in (2, 6) else CENTER; c.border = BORDER
        c = ws.cell(row=r, column=7, value=None)
        c.fill = PatternFill("solid", fgColor=YELLOW_INPUT); c.border = BORDER
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = GOLD


def build_pareto(ws):
    setup_sheet(ws, "Pareto الاسباب", [28, 16, 22, 16, 16, 18])
    style_title(ws, "A1:F1", "Pareto اسباب فروق الجرد بالعدد والقيمة (SAMPLE)")
    back_link(ws)
    header_row(ws, 3, ["السبب", "عدد الاصناف", "قيمة الفرق المطلقة",
                       "حصة القيمة", "التراكمي", "حيوي لحد 80%؟"])
    reasons = ["خطا وحدة قياس", "تلف", "سبب غير مسجل", "خلط اصناف متشابهة",
               "صرف بلا اذن", "استلام غير مسجل", "فقد او سرقة", "خطا ادخال",
               "خطا عد", "تحويل غير مسجل", "انتهاء صلاحية", "مرتجع غير مسجل", "اخرى"]
    first, last = FIRST_ROW, LAST_ROW
    for i, reason in enumerate(reasons):
        r = 4 + i
        ws.cell(row=r, column=1, value=reason).font = NORMAL
        ws.cell(row=r, column=1).alignment = RIGHT
        if reason == "سبب غير مسجل":
            count_f = f"=SUMPRODUCT(('إدخال'!$N${first}:$N${last}=\"\")*('إدخال'!$I${first}:$I${last}<>0)*('إدخال'!$A${first}:$A${last}<>\"\"))"
            value_f = (f"=SUMIFS('إدخال'!$J${first}:$J${last},'إدخال'!$N${first}:$N${last},\"\",'إدخال'!$J${first}:$J${last},\">0\")"
                       f"-SUMIFS('إدخال'!$J${first}:$J${last},'إدخال'!$N${first}:$N${last},\"\",'إدخال'!$J${first}:$J${last},\"<0\")")
        else:
            count_f = f"=COUNTIFS('إدخال'!$N${first}:$N${last},$A{r},'إدخال'!$I${first}:$I${last},\"<>0\")"
            value_f = (f"=SUMIFS('إدخال'!$J${first}:$J${last},'إدخال'!$N${first}:$N${last},$A{r},'إدخال'!$J${first}:$J${last},\">0\")"
                       f"-SUMIFS('إدخال'!$J${first}:$J${last},'إدخال'!$N${first}:$N${last},$A{r},'إدخال'!$J${first}:$J${last},\"<0\")")
        ws.cell(row=r, column=2, value=count_f)
        ws.cell(row=r, column=3, value=value_f)
        ws.cell(row=r, column=4, value=f"=IF(SUM($C$4:$C$16)=0,0,C{r}/SUM($C$4:$C$16))")
        ws.cell(row=r, column=5, value=f"=SUM($D$4:D{r})")
        ws.cell(row=r, column=6, value=f"=IF(C{r}=0,\"\",IF(E{r}-D{r}<0.8,\"حيوي، عالجه اولا\",\"بعد الحيوي\"))")
        for col in range(1, 7):
            c = ws.cell(row=r, column=col)
            c.border = BORDER
            if col > 1:
                c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
                c.alignment = CENTER
        ws.cell(row=r, column=3).number_format = '#,##0.00'
        ws.cell(row=r, column=4).number_format = '0.0%'
        ws.cell(row=r, column=5).number_format = '0.0%'
    ws.cell(row=17, column=1, value="الاجمالي").font = BOLD_PLUM
    ws.cell(row=17, column=2, value="=SUM(B4:B16)")
    ws.cell(row=17, column=3, value="=SUM(C4:C16)")
    for col in range(1, 7):
        c = ws.cell(row=17, column=col)
        c.border = BORDER; c.fill = PatternFill("solid", fgColor=GOLD_SOFT)
        if col > 1:
            c.alignment = CENTER; c.font = BOLD_PLUM
    ws.cell(row=17, column=3).number_format = '#,##0.00'
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = VIOLET



def build_count_plan(ws):
    setup_sheet(ws, "خطة الجرد الدوري", [13, 26, 10, 17, 13, 14, 16, 14, 12, 16, 10, 14, 16])
    style_title(ws, "A1:M1", "خطة الجرد الدوري حسب ABC، المتاخر اولا (SAMPLE)")
    back_link(ws)
    inputs = [("سعة العد اليومية (صنف في اليوم)", 5, '#,##0'),
              ("افق الخطة (اسابيع، من 4 الى 8)", 6, '#,##0'),
              ("تاريخ بداية الخطة", "=TODAY()", "yyyy-mm-dd")]
    for i, (label, value, fmt) in enumerate(inputs, start=3):
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=1)
        ws.cell(row=i, column=1, value=label).font = BOLD_PLUM
        ws.cell(row=i, column=1).alignment = RIGHT
        c = ws.cell(row=i, column=2, value=value)
        c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        c.font = Font(name="Calibri", size=12, bold=True, color=PLUM_DEEP)
        c.alignment = CENTER; c.border = BORDER; c.number_format = fmt
    ws.merge_cells("C3:M3")
    ws["C3"] = "عدل الخلايا الصفراء B3 الى B5. تاريخ البداية الافتراضي اليوم، واكتب تاريخا ثابتا لو عايز خطة ثابتة للطباعة."
    ws["C3"].font = SMALL_GREY; ws["C3"].alignment = RIGHT
    ws.merge_cells("C4:M4")
    ws["C4"] = "الاولوية للمتاخر عن دوريته ثم الاقرب استحقاقا، وتاريخ العد المخطط يحترم السعة اليومية تقريبا حسب ترتيب الاولوية. الايام متتالية."
    ws["C4"].font = SMALL_GREY; ws["C4"].alignment = RIGHT
    header_row(ws, 7, ["الاسبوع", "من", "الى", "الاجمالي", "A", "B", "C", "السعة"])
    for w in range(1, 9):
        r = 7 + w
        ws.cell(row=r, column=1, value=w)
        ws.cell(row=r, column=2, value=f"=IF($A{r}>$B$4,\"\",$B$5+({w}-1)*7)")
        ws.cell(row=r, column=3, value=f"=IF($A{r}>$B$4,\"\",$B$5+{w}*7-1)")
        ws.cell(row=r, column=4, value=f"=COUNTIF($K$18:$K$47,$A{r})")
        for col, cls in ((5, "A"), (6, "B"), (7, "C")):
            ws.cell(row=r, column=col,
                    value=f"=COUNTIFS($K$18:$K$47,$A{r},$C$18:$C$47,\"{cls}\")")
        ws.cell(row=r, column=8, value=f"=IF($A{r}>$B$4,\"\",$B$3*7)")
        for col in range(1, 9):
            c = ws.cell(row=r, column=col)
            c.border = BORDER; c.alignment = CENTER; c.font = NORMAL
            if col > 1:
                c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
        ws.cell(row=r, column=2).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=3).number_format = "yyyy-mm-dd"
    header_row(ws, 17, ["الكود", "الصنف", "ABC", "الموقع", "خانة الرف", "اخر عد",
                        "الاستحقاق التالي", "ايام التاخر", "الاولوية", "تاريخ العد المخطط",
                        "الاسبوع", "درجة الاولوية", "الحالة"])
    for offset in range(LAST_ROW - FIRST_ROW + 1):
        src = FIRST_ROW + offset
        abc_row = 6 + offset
        r = 18 + offset
        formulas = {
            1: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$A{src})",
            2: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$B{src})",
            3: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$U{src})",
            4: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$E{src})",
            5: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$V{src}&\"\")",
            6: f"=IF('إدخال'!$A{src}=\"\",\"\",'جدول الجرد الدوري'!$F{abc_row})",
            7: f"=IF('إدخال'!$A{src}=\"\",\"\",'جدول الجرد الدوري'!$G{abc_row})",
            8: f"=IF(OR($A{r}=\"\",$G{r}=\"\"),\"\",MAX(0,$B$5-$G{r}))",
            12: (f"=IF($A{r}=\"\",\"\",IF('إدخال'!$M{src}=\"معتمد\",-1,"
                 f"IF($G{r}=\"\",20000,IF($G{r}<$B$5,10000+($B$5-$G{r}),1000-($G{r}-$B$5)))))"),
            9: f"=IF($A{r}=\"\",\"\",COUNTIF($L$18:$L$47,\">\"&$L{r})+COUNTIF($L$18:$L{r},$L{r}))",
            10: (f"=IF(OR($A{r}=\"\",'إدخال'!$M{src}=\"معتمد\",AND($G{r}<>\"\",$G{r}>$B$5+$B$4*7-1)),\"\","
                 f"MAX(IF($G{r}=\"\",$B$5,$G{r}),$B$5+INT(($I{r}-1)/MAX(1,$B$3))))"),
            11: f"=IF($J{r}=\"\",\"\",INT(($J{r}-$B$5)/7)+1)",
            13: (f"=IF($A{r}=\"\",\"\",IF('إدخال'!$M{src}=\"معتمد\",\"معتمد\","
                 f"IF(AND($G{r}<>\"\",$G{r}>$B$5+$B$4*7-1),\"بعد الافق\","
                 f"IF($G{r}=\"\",\"لا اخر عد، مستحق فورا\",IF($G{r}<$B$5,\"متاخر\",\"في موعده\")))))"),
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL; c.alignment = RIGHT if col == 2 else CENTER; c.border = BORDER
        for col in (6, 7, 10):
            ws.cell(row=r, column=col).number_format = "yyyy-mm-dd"
    ws.auto_filter.ref = "A17:M47"
    ws.freeze_panes = "A18"
    ws.print_title_rows = "1:17"
    ws.sheet_properties.tabColor = VIOLET


def build_recount_queue(ws):
    setup_sheet(ws, "قائمة اعادة العد", [11, 13, 26, 16, 14, 14, 24, 13, 15, 18, 16, 26])
    style_title(ws, "A1:L1", "قائمة اعادة العد والتصعيد بالاولوية (SAMPLE)")
    back_link(ws)
    ws.merge_cells("A2:L2")
    # keep back link in A2 visible for tests: note goes to row above header instead
    back_link(ws)
    header_row(ws, 3, ["الاولوية", "الكود", "الصنف", "قيمة الفرق", "نسبة الفرق",
                       "سبب التجاوز", "الحالة", "العمر بالايام", "كمية اعادة العد",
                       "القائم باعادة العد", "قرار التصعيد", "ملاحظة التصعيد"])
    for offset in range(LAST_ROW - FIRST_ROW + 1):
        src = FIRST_ROW + offset
        r = 4 + offset
        in_queue = (f"AND('إدخال'!$A{src}<>\"\",OR('إدخال'!$L{src}=\"نعم\","
                    f"'إدخال'!$P{src}<>\"\",'إدخال'!$AE{src}<>\"\"))")
        formulas = {
            1: f"=IF(NOT({in_queue}),\"\",SUMPRODUCT(('إدخال'!$L${FIRST_ROW}:$L${LAST_ROW}=\"نعم\")*(('إدخال'!$J${FIRST_ROW}:$J${LAST_ROW}>ABS('إدخال'!$J{src}))+('إدخال'!$J${FIRST_ROW}:$J${LAST_ROW}<-ABS('إدخال'!$J{src}))))+1)",
            2: f"=IF(NOT({in_queue}),\"\",'إدخال'!$A{src})",
            3: f"=IF(NOT({in_queue}),\"\",'إدخال'!$B{src})",
            4: f"=IF(NOT({in_queue}),\"\",'إدخال'!$J{src})",
            5: f"=IF(NOT({in_queue}),\"\",'إدخال'!$K{src})",
            6: (f"=IF(NOT({in_queue}),\"\",IF(AND(ABS('إدخال'!$K{src})>='إدخال'!$B$3,"
                f"ABS('إدخال'!$J{src})>='إدخال'!$B$4),\"نسبة وقيمة\","
                f"IF(ABS('إدخال'!$J{src})>='إدخال'!$B$4,\"قيمة\",\"نسبة\")))"),
            7: (f"=IF(NOT({in_queue}),\"\",IF('إدخال'!$M{src}=\"معتمد\",\"محلول\","
                f"IF('إدخال'!$AC{src}=\"accept_variance\",\"محلول\","
                f"IF(AND(OR('إدخال'!$P{src}<>\"\",'إدخال'!$AE{src}<>\"\"),'إدخال'!$L{src}=\"نعم\"),\"مصعد لقرار المعتمد\","
                f"IF(OR('إدخال'!$P{src}<>\"\",'إدخال'!$AE{src}<>\"\"),\"تمت اعادة العد وحل الفرق\",\"بانتظار اعادة العد\")))))"),
            8: f"=IF(NOT({in_queue}),\"\",IF('إدخال'!$AA{src}=\"\",\"غير مسجل\",MAX(0,TODAY()-DATEVALUE('إدخال'!$AA{src}))))",
            9: f"=IF(OR(NOT({in_queue}),'إدخال'!$P{src}=\"\"),\"\",'إدخال'!$P{src})",
            10: f"=IF(NOT({in_queue}),\"\",'إدخال'!$W{src}&\"\")",
            11: (f"=IF(NOT({in_queue}),\"\",IF('إدخال'!$AC{src}=\"accept_variance\",\"قبول الفرق\","
                 f"IF('إدخال'!$AC{src}=\"third_count\",\"عد ثالث\",\"\")))"),
            12: f"=IF(NOT({in_queue}),\"\",'إدخال'!$AD{src}&\"\")",
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL; c.alignment = RIGHT if col in (3, 12) else CENTER; c.border = BORDER
        ws.cell(row=r, column=4).number_format = '#,##0.00;[Red]-#,##0.00'
        ws.cell(row=r, column=5).number_format = '0.0%;[Red]-0.0%'
    ws.auto_filter.ref = "A3:L33"
    ws.freeze_panes = "A4"
    ws.print_title_rows = "1:3"
    ws.sheet_properties.tabColor = GOLD


def build_trend(ws):
    setup_sheet(ws, "اتجاه العجز", [14, 11, 18, 16, 16, 16, 18, 14, 16])
    style_title(ws, "A1:I1", "اتجاه العجز حسب شهر الجرد وفئة ABC (SAMPLE)")
    back_link(ws)
    header_row(ws, 3, ["شهر الجرد", "اصناف", "القيمة الدفترية", "العجز", "الزيادة",
                       "الصافي", "العجز من الدفتري", "دقة الجرد", "تحتاج اعادة عد"])
    months = ["2026-07", "2026-08", "2026-09", "2026-10", "2026-11", "2026-12",
              "2027-01", "2027-02", "2027-03", "2027-04", "2027-05", "2027-06"]
    first, last = FIRST_ROW, LAST_ROW
    for i, month in enumerate(months):
        r = 4 + i
        c = ws.cell(row=r, column=1, value=month)
        c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        formulas = {
            2: f"=COUNTIF('إدخال'!$S${first}:$S${last},$A{r})",
            3: f"=SUMIF('إدخال'!$S${first}:$S${last},$A{r},'إدخال'!$T${first}:$T${last})",
            4: f"=SUMIFS('إدخال'!$J${first}:$J${last},'إدخال'!$S${first}:$S${last},$A{r},'إدخال'!$J${first}:$J${last},\"<0\")",
            5: f"=SUMIFS('إدخال'!$J${first}:$J${last},'إدخال'!$S${first}:$S${last},$A{r},'إدخال'!$J${first}:$J${last},\">0\")",
            6: f"=SUMIF('إدخال'!$S${first}:$S${last},$A{r},'إدخال'!$J${first}:$J${last})",
            7: f"=IF(C{r}=0,0,ABS(D{r})/C{r})",
            8: f"=IF(B{r}=0,0,COUNTIFS('إدخال'!$S${first}:$S${last},$A{r},'إدخال'!$I${first}:$I${last},0)/B{r})",
            9: f"=COUNTIFS('إدخال'!$S${first}:$S${last},$A{r},'إدخال'!$L${first}:$L${last},\"نعم\")",
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        for col in (3, 4, 5, 6):
            ws.cell(row=r, column=col).number_format = '#,##0.00;[Red]-#,##0.00'
        ws.cell(row=r, column=7).number_format = '0.00%'
        ws.cell(row=r, column=8).number_format = '0.0%'
    ws.cell(row=16, column=1, value="الاجمالي").font = BOLD_PLUM
    for col in range(1, 10):
        c = ws.cell(row=16, column=col)
        c.border = BORDER; c.fill = PatternFill("solid", fgColor=GOLD_SOFT); c.alignment = CENTER
        if col > 1:
            letter = get_column_letter(col)
            if col in (7, 8):
                c.value = (f"=IF(C16=0,0,ABS(D16)/C16)" if col == 7 else
                           f"=IF(B16=0,0,SUMPRODUCT($B$4:$B$15,$H$4:$H$15)/B16)")
            else:
                c.value = f"=SUM({letter}4:{letter}15)"
            c.font = BOLD_PLUM
    for col in (3, 4, 5, 6):
        ws.cell(row=16, column=col).number_format = '#,##0.00;[Red]-#,##0.00'
    ws.cell(row=16, column=7).number_format = '0.00%'
    ws.cell(row=16, column=8).number_format = '0.0%'
    header_row(ws, 18, ["فئة ABC", "اصناف", "القيمة الدفترية", "العجز", "الزيادة",
                        "الصافي", "العجز من الدفتري", "دقة الجرد", "تحتاج اعادة عد"])
    for i, cls in enumerate(["A", "B", "C"]):
        r = 19 + i
        ws.cell(row=r, column=1, value=cls).font = BOLD_PLUM
        ws.cell(row=r, column=1).alignment = CENTER
        formulas = {
            2: f"=COUNTIF('إدخال'!$U${first}:$U${last},$A{r})",
            3: f"=SUMIF('إدخال'!$U${first}:$U${last},$A{r},'إدخال'!$T${first}:$T${last})",
            4: f"=SUMIFS('إدخال'!$J${first}:$J${last},'إدخال'!$U${first}:$U${last},$A{r},'إدخال'!$J${first}:$J${last},\"<0\")",
            5: f"=SUMIFS('إدخال'!$J${first}:$J${last},'إدخال'!$U${first}:$U${last},$A{r},'إدخال'!$J${first}:$J${last},\">0\")",
            6: f"=SUMIF('إدخال'!$U${first}:$U${last},$A{r},'إدخال'!$J${first}:$J${last})",
            7: f"=IF(C{r}=0,0,ABS(D{r})/C{r})",
            8: f"=IF(B{r}=0,0,COUNTIFS('إدخال'!$U${first}:$U${last},$A{r},'إدخال'!$I${first}:$I${last},0)/B{r})",
            9: f"=COUNTIFS('إدخال'!$U${first}:$U${last},$A{r},'إدخال'!$L${first}:$L${last},\"نعم\")",
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        for col in (3, 4, 5, 6):
            ws.cell(row=r, column=col).number_format = '#,##0.00;[Red]-#,##0.00'
        ws.cell(row=r, column=7).number_format = '0.00%'
        ws.cell(row=r, column=8).number_format = '0.0%'
    ws.merge_cells("A23:I23")
    ws["A23"] = "الشهور في العمود الاول صفراء قابلة للتعديل لتناسب شهور جردك، وصفوف بلا اصناف تظهر صفرا. لا توجد شهور مضافة من عندنا."
    ws["A23"].font = SMALL_GREY; ws["A23"].alignment = RIGHT
    ws.freeze_panes = "A4"
    ws.print_title_rows = "1:3"
    ws.sheet_properties.tabColor = VIOLET


def build_checks(ws, report_total_row):
    setup_sheet(ws, "فحوصات", [52, 22, 22, 16], landscape=False)
    style_title(ws, "A1:D1", "فحوصات المطابقة، يجب ان تكون كل الفروق صفرا")
    back_link(ws)
    header_row(ws, 3, ["الفحص", "القيمة الأولى", "القيمة الثانية", "الفرق / الحالة"])
    first, last = FIRST_ROW, LAST_ROW
    checks = [
        ("إجمالي قيمة الفرق: التقرير مقابل الإدخال",
         f"='تقرير'!C{report_total_row}", f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("عدد الأصناف: التقرير مقابل الإدخال",
         f"='تقرير'!B{report_total_row}", f"=COUNTA('إدخال'!$A${first}:$A${last})"),
        ("إعادات العد: التقرير مقابل الإدخال",
         f"='تقرير'!D{report_total_row}", f"=COUNTIF('إدخال'!$L${first}:$L${last},\"نعم\")"),
        ("العجز + الزيادة مقابل إجمالي قيمة الفرق",
         f"=SUMIF('إدخال'!$J${first}:$J${last},\"<0\")+SUMIF('إدخال'!$J${first}:$J${last},\">0\")",
         f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("إجمالي اللوحة مقابل إجمالي التقرير",
         "='لوحة المتابعة'!C4", f"='تقرير'!C{report_total_row}"),
        ("توازن معاينة قيد التسوية، مدين مقابل دائن",
         "='قيد التسوية'!B12", "='قيد التسوية'!C12"),
        ("Pareto: عدد اصناف الفروق مقابل الادخال",
         "='Pareto الاسباب'!B17",
         f"=SUMPRODUCT(('إدخال'!$I${first}:$I${last}<>0)*('إدخال'!$A${first}:$A${last}<>\"\"))"),
        ("Pareto: قيمة مطلقة مقابل مجموع مطلق الادخال",
         "='Pareto الاسباب'!C17",
         f"=SUMIF('إدخال'!$J${first}:$J${last},\">0\")-SUMIF('إدخال'!$J${first}:$J${last},\"<0\")"),
        ("اتجاه العجز: صافي الشهور مقابل اجمالي الادخال",
         "='اتجاه العجز'!F16", f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("قائمة اعادة العد: المتجاوزون مقابل علم الادخال",
         "=SUMPRODUCT(--('قائمة اعادة العد'!$A$4:$A$33<>\"\"))",
         f"=SUMPRODUCT(('إدخال'!$A${first}:$A${last}<>\"\")*(('إدخال'!$L${first}:$L${last}=\"نعم\")+('إدخال'!$P${first}:$P${last}<>\"\")>0))"),
        ("خطة الجرد: مجدول داخل الافق زائد بعد الافق مقابل الاصناف غير المعتمدة",
         "=SUMPRODUCT(--('خطة الجرد الدوري'!$K$18:$K$47<>\"\"))+COUNTIF('خطة الجرد الدوري'!$M$18:$M$47,\"بعد الافق\")+COUNTIF('خطة الجرد الدوري'!$M$18:$M$47,\"معتمد\")",
         f"=COUNTA('إدخال'!$A${first}:$A${last})"),
        ("عدد اصناف ABC مقابل عدد الاصناف",
         f"=COUNTIF('إدخال'!$U${first}:$U${last},\"A\")+COUNTIF('إدخال'!$U${first}:$U${last},\"B\")+COUNTIF('إدخال'!$U${first}:$U${last},\"C\")", f"=COUNTA('إدخال'!$A${first}:$A${last})"),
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
                     value=f'=IF(SUMPRODUCT(ABS(D4:D{r - 1}))<0.01,"✓ صفر: مطابق","✗ راجع الفروق")')
    status.font = Font(name="Calibri", size=13, bold=True, color=PLUM_DEEP)
    status.fill = PatternFill("solid", fgColor=GREEN_SOFT)
    status.alignment = CENTER
    status.border = BORDER
    ws.freeze_panes = "A4"
    ws.sheet_properties.tabColor = "16794C"


def build(output_path):
    wb = Workbook()
    home = wb.active
    dashboard = wb.create_sheet()
    entry = wb.create_sheet()
    report = wb.create_sheet()
    journal = wb.create_sheet()
    abc = wb.create_sheet()
    queue = wb.create_sheet()
    pareto = wb.create_sheet()
    plan = wb.create_sheet()
    recount = wb.create_sheet()
    trend = wb.create_sheet()
    checks = wb.create_sheet()
    guide = wb.create_sheet()

    build_home(home)
    build_input(entry)
    report_total_row = build_report(report)
    build_dashboard(dashboard, report_total_row)
    build_journal(journal)
    build_abc_schedule(abc)
    build_daily_queue(queue)
    build_pareto(pareto)
    build_count_plan(plan)
    build_recount_queue(recount)
    build_trend(trend)
    build_checks(checks, report_total_row)
    build_guide(guide)

    wb.active = wb["Home"]
    wb.properties.creator = "Ahmed Ezzat Ahmed, portfolio and learning project (SAMPLE data)"
    wb.properties.title = "التحكم في فروق جرد المخزون، الاصدار 4 (SAMPLE)"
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
