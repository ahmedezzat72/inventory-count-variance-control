#!/usr/bin/env python3
"""Build the inventory count variance workbook v5 (SAMPLE data only).

Version 5 dated 01/01/2027, companion workbook: Home sheet first, guide last.
All dates are real Excel dates shown as day/month/year (dd/mm/yyyy).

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
from datetime import date

from openpyxl.utils import get_column_letter

DATE_FMT = "dd/mm/yyyy"  # day/month/year everywhere a date is shown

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
    ws.oddHeader.center.text = "فروق جرد المخزون: بيانات SAMPLE التجريبية"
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
    c.value = "رجوع إلى الصفحة الرئيسية Home"
    c.hyperlink = "#Home!A1"
    c.font = Font(name="Calibri", size=11, bold=True, color=VIOLET, underline="single")
    c.alignment = RIGHT


def build_home(ws):
    setup_sheet(ws, "Home", [34, 80], landscape=False)
    style_title(ws, "A1:B1", "فروق جرد المخزون")
    ws["A2"] = "الإصدار 5 بتاريخ 01/01/2027، وكل التواريخ بصيغة يوم/شهر/سنة"
    ws["A2"].font = BOLD_PLUM
    ws["A2"].alignment = RIGHT
    ws.merge_cells("A3:B3")
    ws["A3"] = "بيانات الأصناف في هذا الملف خيالية ومكتوب عليها SAMPLE للتعلم فقط. امسحها واكتب بياناتك الحقيقية قبل الاستخدام الفعلي."
    ws["A3"].font = NORMAL
    ws["A3"].alignment = RIGHT
    ws.row_dimensions[3].height = 34
    links = [
        ("لوحة المتابعة", "المؤشرات الرئيسية ورسم قيمة الفرق حسب الفئة."),
        ("إدخال", "بيانات الأصناف وأكبر فرق مسموح وحالة كل صنف وسبب الفرق والاعتماد."),
        ("تقرير", "ملخص قيمة الفرق وعدد الأصناف والأصناف التي تحتاج إعادة عد في كل فئة."),
        ("قيد التسوية", "شكل قيد تسوية الفروق للمراجعة فقط، ولا يسجل أي قيد."),
        ("جدول الجرد الدوري", "تصنيف ABC وموعد الجرد القادم والأصناف المتأخرة عن موعدها."),
        ("قائمة العد اليومية", "ورقة عد للطباعة فيها المكان وسبب العد اليوم، من غير الكمية في الدفاتر."),
        ("أسباب الفروق", "أسباب الفروق مرتبة من الأكبر إلى الأصغر بالعدد والقيمة والمجموع التراكمي."),
        ("خطة الجرد الدوري", "جدول عد من 4 إلى 8 أسابيع حسب ABC، بعدد أقصى في اليوم وعدد أصناف كل أسبوع، والمتأخر أولا."),
        ("قائمة إعادة العد", "الأصناف التي فرقها أكبر من الحد، بالأولوية والحالة وعدد الأيام وقرار المعتمد."),
        ("العجز حسب الشهر", "العجز والزيادة والصافي ونسبة العجز ودقة الجرد في كل شهر وحسب فئة ABC."),
        ("تحقيق الفروق", "سجل تحقيق كل فرق وتصنيفه والمستندات المراجعة والإجراء التصحيحي ومسؤوله وتاريخ استحقاقه، ثم ملخص حسب التصنيف."),
        ("فحوصات", "مراجعات مطابقة يجب أن تكون فروقها صفرا."),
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
        "الخلايا الصفراء للكتابة فيها، والزرقاء فيها معادلات تحسب وحدها فلا تكتب فوقها.",
        "قفل الشهر يكون في تطبيق الويب ويمنع تعديل الشهر، وفك القفل عنده بسبب مكتوب. في ملف Excel هذا اكتب شهر الجرد في عموده كتاريخ بيوم 01 من الشهر، مثل 01/12/2026، وبعد اعتماد الشهر احفظ نسخة من الملف ولا تعدل أرقام الشهر المقفول.",
        "الصنف المعتمد في تطبيق الويب يقفل من التعديل. في هذا الملف اكتب الحالة واسم المعتمد وتاريخ الاعتماد في ورقة الإدخال.",
        "إذا كان الفرق أكبر من الحد المسموح فاكتب سبب الفرق قبل الاعتماد.",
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
        ("الهدف", "مقارنة الكمية في الدفاتر بالكمية المعدودة فعليا لكل صنف، وحساب فرق الكمية وقيمته بالجنيه ونسبته، ومعرفة الأصناف التي تحتاج إعادة عد."),
        ("بيانات SAMPLE", "كل البيانات في هذا الملف خيالية ومكتوب عليها SAMPLE، للعرض والتعلم فقط، وليست بيانات أي شركة أو مطعم حقيقي."),
        ("الخلايا الصفراء", "اكتب فيها فقط: بيانات الأصناف وأكبر فرق مسموح في شيت «إدخال»."),
        ("الخلايا الزرقاء", "فيها معادلات تحسب وحدها فرق الكمية وقيمة الفرق والنسبة وهل يحتاج الصنف إعادة عد، فلا تكتب فوقها."),
        ("أكبر فرق مسموح", "يكتب أمام الصنف «نعم» في عمود يحتاج إعادة عد إذا كانت نسبة فرقه، بالزيادة أو النقص، أكبر من النسبة المسموحة أو كانت قيمة فرقه أكبر من القيمة المسموحة، وهما الخليتان B3 وB4 في شيت «إدخال»."),
        ("نسبة الفرق", "فرق الكمية مقسوما على الكمية في الدفاتر. إذا كانت الكمية في الدفاتر صفرا تظهر النسبة صفرا حتى لا نقسم على صفر."),
        ("لوحة المتابعة", "شيت «لوحة المتابعة» يعرض الملخص الرئيسي ورسما لقيمة الفرق حسب الفئة، ويتغير وحده من شيت «إدخال»."),
        ("التقرير", "شيت «تقرير» يلخص قيمة الفرق وعدد الأصناف والأصناف التي تحتاج إعادة عد في كل فئة."),
        ("الفحوصات", "ورقة «فحوصات» يقارن الإجماليات من أكثر من مكان، ويجب أن تكون كل الفروق صفرا والنتيجة «✓ صفر: مطابق»."),
        ("إضافة أصناف", "توجد صفوف فارغة بمعادلات جاهزة حتى الصف 36 في شيت «إدخال»، املأ فيها الخلايا الصفراء فقط."),
        ("الحالة وسبب الفرق", "في ورقة الإدخال اكتب حالة كل صنف: لم يعتمد بعد أو تمت إعادة العد أو معتمد، وسبب الفرق واسم من قام بالعد وكمية إعادة العد واسم المعتمد وتاريخ الاعتماد وشهر الجرد. كمية إعادة العد إذا كتبت هي الكمية النهائية التي يحسب عليها الفرق."),
        ("تصنيف ABC", "يحسب من قيمة الصنف في الدفاتر في ورقة الإدخال، وورقة جدول الجرد الدوري يعرض كل متى يجرد الصنف وموعد جرده القادم وهل هو متأخر."),
        ("قيد التسوية", "شيت قيد التسوية يعرض شكل القيد للمراجعة فقط، مدين ودائن العجز والزيادة بأسماء حسابات تقدر تعدلها، ولا يسجل أي قيد."),
        ("قائمة العد اليومية", "شيت قائمة العد اليومية ورقة عد للطباعة: الكود والاسم والمكان على الرف والوحدة وسبب العد اليوم ومكان فارغ لكتابة الكمية، من غير الكمية في الدفاتر. ويعد الصنف مرة إضافية إذا كان رصيده صفرا أو جاءت شكوى أنه نفد أو حصل استلام كبير أو اختير في عينة عشوائية أو كان راكدا أكثر من 180 يوم."),
        ("أسباب الفروق", "ورقة أسباب الفروق يجمع كل سبب بعدد أصنافه وقيمة فرقه دون النظر إلى إشارته وحصته والمجموع التراكمي، مرتبا من الأكبر إلى الأصغر، ومراجعته في ورقة الفحوصات يجب أن تكون صفرا."),
        ("من يقوم بكل خطوة", "إعادة العد بشخص غير من قام بالعد الأول، والمعتمد شخص ثالث غير الاثنين. اكتب اسم من قام بإعادة العد في عموده، وإذا حدث صرف أو استلام وقت العد يتوقف الاعتماد في تطبيق الويب حتى تعيد العد أو تكتب ما حدث."),
        ("قفل الشهر", "قفل شهر الجرد وفك القفل بسبب مكتوب يكونان في تطبيق الويب. في ملف Excel هذا احفظ نسخة بعد اعتماد الشهر ولا تعدل أرقامه."),
        ("خطة الجرد الدوري", "شيت خطة الجرد الدوري يعمل جدول عد من مواعيد كل فئة ABC وتاريخ آخر عد في شيت جدول الجرد الدوري. عدل أقصى عدد في اليوم ومدة الخطة بالأسابيع وتاريخ البداية في الخلايا الصفراء، والمتأخر عن موعده يوضع أولا، وعدد أصناف كل أسبوع وحسب الفئة في أعلى الشيت. الأيام متتالية فعدل العدد اليومي حسب أيام شغلك."),
        ("قائمة إعادة العد", "شيت قائمة إعادة العد يعرض الأصناف التي فرقها أكبر من الحد مرتبة بقيمة الفرق من الأكبر إلى الأصغر، مع الحالة: بانتظار إعادة العد أو تمت إعادة العد وانتهى الفرق أو بانتظار قرار المعتمد أو انتهى، وعدد الأيام من تاريخ بدء الحاجة لإعادة العد في ورقة الإدخال. إذا بقي الفرق أكبر من الحد بعد إعادة العد اكتب قرار المعتمد وملاحظته في ورقة الإدخال: قبول الفرق كما هو أو عد ثالث."),
        ("العجز حسب الشهر", "شيت العجز حسب الشهر يجمع حسب شهر الجرد في ورقة الإدخال: العجز والزيادة والصافي والقيمة في الدفاتر ونسبة العجز منها ودقة الجرد، مع تفصيل حسب فئة ABC. الشهور في العمود الأول صفراء تقدر تعدلها وتكتب بيوم 01 من الشهر مثل 01/12/2026، والتقرير من بياناتك المسجلة فقط."),
        ("حد اعتماد القيمة", "الخلية B5 في شيت إدخال هي حد اعتماد القيمة بالجنيه، وقيمته الافتراضية 5,000 جنيه. هو حد منفصل عن حد إعادة العد في B3 وB4، وسياسة داخلية عندك في مكان شغلك تقدر تعدلها وليست قاعدة قانونية. الصنف الذي تتجاوز قيمة فرقه هذا الحد يظهر بعلامة فوق حد اعتماد القيمة في قائمة إعادة العد وسجل تحقيق الفروق، وفي تطبيق الويب يقف اعتماده حتى يسجل المعتمد قراره، والمعتمد غير من قام بالعد ومن قام بإعادة العد."),
        ("تحقيق الفروق", "اكتب في شيت إدخال تصنيف تحقيق الفرق لكل صنف: خطأ عد أو حركة غير مسجلة أو عجز غير مفسر أو زيادة غير مفسرة أو تلف أو انخفاض قيمة أو لسه بيتحقق، واكتب نعم أمام ما راجعته من المستندات الستة: استلام وصرف وتحويلات ومرتجعات ووحدة قياس وتلف، ثم الإجراء التصحيحي ومسؤوله وتاريخ استحقاقه وحالته: مفتوح أو تم أو مش مطلوب. شيت تحقيق الفروق يعرض التفاصيل أولا ثم ملخصا حسب التصنيف ومراجعة فرقها صفر، والإجراء المفتوح المتأخر عن تاريخ استحقاقه يظهر متأخرا، وفروق كل موقع تعرض لوحدها ولا تخصم من فروق موقع ثان."),
        ("التواريخ والطباعة", "كل التواريخ في هذا الملف تواريخ Excel حقيقية تظهر بصيغة يوم/شهر/سنة، وشهر الجرد يكتب بيوم 01 من الشهر. وكل شيت مضبوط للطباعة على A4 بالعرض، ما عدا الشرح بالطول، ويناسب عرض صفحة واحدة."),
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
                             16, 15, 16, 24, 16, 18, 15, 18, 18, 13, 13, 13, 13, 13,
                             13, 34, 18, 16, 16])
    style_title(ws, "A1:AS1", "إدخال نتائج الجرد، الأصفر للكتابة والأزرق معادلات تحسب وحدها (SAMPLE)")
    back_link(ws)

    ws["A3"] = "أكبر نسبة فرق مسموحة قبل إعادة العد"
    ws["A3"].font = BOLD_PLUM
    ws.merge_cells("A3:A3")
    ws["B3"] = 0.05
    ws["B3"].number_format = "0.0%"
    ws["A4"] = "أكبر قيمة فرق مسموحة قبل إعادة العد (جنيه)"
    ws["A4"].font = BOLD_PLUM
    ws["B4"] = 500
    ws["B4"].number_format = '#,##0'
    for cell in ("B3", "B4"):
        ws[cell].fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        ws[cell].font = Font(name="Calibri", size=12, bold=True, color=PLUM_DEEP)
        ws[cell].alignment = CENTER
        ws[cell].border = BORDER
    ws.column_dimensions["A"].width = 13
    ws.merge_cells("C3:AS3")
    ws["C3"] = "عدل الرقمين في الخليتين الصفراوين B3 وB4 وسيتغير عمود «يحتاج إعادة عد؟» في الحال."
    ws["C3"].font = SMALL_GREY
    ws["C3"].alignment = RIGHT
    ws.merge_cells("C4:AS4")
    ws["C4"] = "شهر الجرد في العمود S ويكتب كتاريخ بيوم 01 من الشهر، مثل 01/12/2026، وكل التواريخ بصيغة يوم/شهر/سنة. قفل الشهر يكون في تطبيق الويب، وبعد الاعتماد لا تعدل أرقام الشهر المقفول."
    ws["C4"].font = SMALL_GREY
    ws["C4"].alignment = RIGHT
    ws["A5"] = "حد اعتماد القيمة (جنيه)"
    ws["A5"].font = BOLD_PLUM
    ws["B5"] = 5000
    ws["B5"].number_format = '#,##0'
    ws["B5"].fill = PatternFill("solid", fgColor=YELLOW_INPUT)
    ws["B5"].font = Font(name="Calibri", size=12, bold=True, color=PLUM_DEEP)
    ws["B5"].alignment = CENTER
    ws["B5"].border = BORDER
    ws.merge_cells("C5:AS5")
    ws["C5"] = "حد اعتماد القيمة في الخلية الصفراء B5 حد منفصل عن حد إعادة العد، وسياسة داخلية عندك في مكان شغلك تقدر تعدلها وليست قاعدة قانونية. الصنف الذي تتجاوز قيمة فرقه هذا الحد يظهر بعلامة فوق حد اعتماد القيمة، وفي تطبيق الويب يقف اعتماده حتى يسجل المعتمد قراره."
    ws["C5"].font = SMALL_GREY
    ws["C5"].alignment = RIGHT

    headers = ["كود الصنف", "اسم الصنف", "الفئة", "الوحدة", "الموقع أو المخزن",
               "الكمية في الدفاتر", "الكمية المعدودة فعليا", "تكلفة الوحدة (جنيه)",
               "فرق الكمية", "قيمة الفرق (جنيه)", "نسبة الفرق", "يحتاج إعادة عد؟",
               "حالة الصنف", "سبب الفرق", "اسم من قام بالعد", "كمية إعادة العد",
               "اسم المعتمد", "تاريخ الاعتماد", "شهر الجرد", "القيمة في الدفاتر (جنيه)",
               "تصنيف ABC", "مكان الصنف على الرف", "اسم من قام بإعادة العد", "تاريخ آخر حركة",
               "سبب إضافي لعد الصنف", "حدث صرف أو استلام وقت العد؟", "تاريخ بدء الحاجة لإعادة العد",
               "تاريخ إعادة العد", "قرار المعتمد عند بقاء الفرق", "ملاحظة قرار المعتمد",
               "كمية العد الثالث", "اسم من قام بالعد الثالث", "اسم صاحب قرار المعتمد",
               "تاريخ قرار المعتمد", "تصنيف تحقيق الفرق", "راجع مستندات الاستلام",
               "راجع مستندات الصرف", "راجع التحويلات", "راجع المرتجعات",
               "راجع وحدة القياس", "راجع التلف", "الإجراء التصحيحي",
               "مسؤول الإجراء التصحيحي", "تاريخ استحقاق الإجراء التصحيحي",
               "حالة الإجراء التصحيحي"]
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
        reasons = {0: "صرف بدون إذن", 2: "خطأ في وحدة القياس", 5: "خلط أصناف متشابهة", 8: "استلام غير مسجل", 9: "تلف"}
        extra = [("لم يعتمد بعد" if item else None),
                 (reasons.get(offset) if item else None),
                 ("من قام بالعد (SAMPLE)" if item else None),
                 None, None, None,
                 (date(2026, 12, 1) if item else None)]
        for j, value in enumerate(extra, start=13):
            c = ws.cell(row=r, column=j, value=value)
            c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
            c.font = NORMAL
            c.alignment = CENTER
            c.border = BORDER
        ws.cell(row=r, column=16).number_format = '#,##0.00'
        for date_col in (18, 19):
            ws.cell(row=r, column=date_col).number_format = DATE_FMT
        bins = {0:"A-1-2",2:"F-2-1",5:"B-3-2",8:"A-2-1",9:"C-1-3"}
        last_move = {0:date(2026,12,20),2:date(2026,12,26),5:date(2026,5,10),8:date(2026,12,18),9:date(2026,12,25)}
        v3extra = [bins.get(offset) if item else None, None,
                   last_move.get(offset) if item else None,
                   ("صنف راكد يحتاج قرار" if offset == 5 and item else None),
                   ("نعم" if offset == 2 and item else None)]
        for j, value in enumerate(v3extra, start=22):
            c = ws.cell(row=r, column=j, value=value)
            c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
            c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        flagged = {i: date(2026, 12, 27) for i in (0, 2, 5, 8, 9)}
        v4extra = [flagged.get(offset) if item else None, None, None, None, None, None, None, None]
        for j, value in enumerate(v4extra, start=27):
            c = ws.cell(row=r, column=j, value=value)
            c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
            c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        investigation = {
            0: ["حركة غير مسجلة", None, "نعم", "نعم", None, None, None,
                "مطابقة أذون الصرف مع الكميات الخارجة من المخزن الرئيسي (SAMPLE)",
                "مسؤول المخزن (SAMPLE)", date(2027, 1, 5), "مفتوح"],
            2: ["لسه بيتحقق", "نعم", "نعم", None, None, "نعم", None,
                "مراجعة أوزان الاستلام ووحدة القياس مع مسؤول الفريزر (SAMPLE)",
                "مسؤول الفريزر (SAMPLE)", date(2026, 12, 30), "مفتوح"],
            9: ["تلف أو انخفاض قيمة", "نعم", "نعم", None, "نعم", None, "نعم",
                "عزل الكمية التالفة وكتابة محضر تلف ومراجعة حرارة الثلاجة (SAMPLE)",
                "مسؤول الثلاجة (SAMPLE)", date(2026, 12, 29), "تم"],
        }.get(offset) if item else None
        for j in range(35, 46):
            c = ws.cell(row=r, column=j,
                        value=investigation[j - 35] if investigation else None)
            c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
            c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        ws.cell(row=r, column=31).number_format = '#,##0.00'
        for date_col in (24, 27, 28, 34, 44):
            ws.cell(row=r, column=date_col).number_format = DATE_FMT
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

    ws.auto_filter.ref = f"A6:AS{LAST_ROW}"
    ws.freeze_panes = "A7"
    ws.print_title_rows = "1:6"
    ws.sheet_properties.tabColor = VIOLET


def build_report(ws):
    setup_sheet(ws, "تقرير", [24, 16, 20, 18, 20])
    style_title(ws, "A1:E1", "تقرير فروق الجرد حسب الفئة (SAMPLE)")
    back_link(ws)
    header_row(ws, 3, ["الفئة", "عدد الأصناف", "قيمة الفرق (جنيه)", "أصناف تحتاج إعادة عد", "ملاحظة"])
    first, last = FIRST_ROW, LAST_ROW
    r = 4
    for cat in CATEGORIES:
        ws.cell(row=r, column=1, value=cat).font = BOLD_PLUM
        ws.cell(row=r, column=2, value=f"=COUNTIF('إدخال'!$C${first}:$C${last},$A{r})")
        ws.cell(row=r, column=3, value=f"=SUMIF('إدخال'!$C${first}:$C${last},$A{r},'إدخال'!$J${first}:$J${last})")
        ws.cell(row=r, column=4, value=f"=COUNTIFS('إدخال'!$C${first}:$C${last},$A{r},'إدخال'!$L${first}:$L${last},\"نعم\")")
        ws.cell(row=r, column=5, value=f'=IF(C{r}<0,"النتيجة عجز في هذه الفئة",IF(C{r}>0,"النتيجة زيادة في هذه الفئة","لا يوجد فرق"))')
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
        ("عدد الأصناف التي تم عدها", f"=COUNTA('إدخال'!$A${first}:$A${last})", '#,##0'),
        ("إجمالي قيمة الفرق (جنيه)", f"=SUM('إدخال'!$J${first}:$J${last})", '#,##0.00;[Red]-#,##0.00'),
        ("قيمة العجز (جنيه)", f"=SUMIF('إدخال'!$J${first}:$J${last},\"<0\")", '#,##0.00;[Red]-#,##0.00'),
        ("قيمة الزيادة (جنيه)", f"=SUMIF('إدخال'!$J${first}:$J${last},\">0\")", '#,##0.00'),
        ("أصناف تحتاج إعادة عد", f"=COUNTIF('إدخال'!$L${first}:$L${last},\"نعم\")", '#,##0'),
        ("دقة الجرد: أصناف بلا أي فرق",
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
    note.value = "كل الأرقام في الأعلى معادلات من شيت «إدخال»: عدل البيانات أو أكبر فرق مسموح وستتغير اللوحة في الحال."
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
    style_title(ws, "A1:D1", "شكل قيد تسوية فروق الجرد، للمراجعة فقط ولا يسجل أي قيد")
    back_link(ws)
    accounts = [("اسم حساب عجز الجرد", "فروق الجرد - عجز"),
                ("اسم حساب زيادة الجرد", "فروق الجرد - زيادة"),
                ("اسم حساب المخزون", "المخزون")]
    for i, (label, value) in enumerate(accounts, start=3):
        ws.cell(row=i, column=1, value=label).font = BOLD_PLUM
        ws.cell(row=i, column=1).alignment = RIGHT
        c = ws.cell(row=i, column=2, value=value)
        c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        c.font = NORMAL
        c.alignment = CENTER
        c.border = BORDER
    ws.merge_cells("A6:D6")
    ws["A6"] = "عدل أسماء الحسابات في الخلايا الصفراء حسب دليل حساباتك. هذا شكل القيد للمراجعة فقط ولا يسجل أي قيد."
    ws["A6"].font = SMALL_GREY
    ws["A6"].alignment = RIGHT
    header_row(ws, 7, ["الحساب", "مدين (جنيه)", "دائن (جنيه)", "البيان"])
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
    ws.cell(row=12, column=1, value="الإجمالي")
    ws.cell(row=12, column=2, value="=SUM(B8:B11)")
    ws.cell(row=12, column=3, value="=SUM(C8:C11)")
    ws.cell(row=12, column=4, value='=IF(ROUND(B12-C12,2)=0,"القيد متوازن، الفرق صفر","القيد غير متوازن، راجع الأرقام")')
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
    ws["A3"] = "فئة A تجرد كل شهر، وB كل 3 أشهر، وC كل 6 أشهر. تاريخ آخر عد في العمود F خلية صفراء تكتب فيها التاريخ بصيغة يوم/شهر/سنة."
    ws["A3"].font = SMALL_GREY
    ws["A3"].alignment = RIGHT
    header_row(ws, 5, ["كود الصنف", "اسم الصنف", "تصنيف ABC", "القيمة في الدفاتر (جنيه)",
                       "كل متى يجرد؟", "تاريخ آخر عد", "تاريخ الجرد القادم", "الحالة"])
    for offset in range(LAST_ROW - FIRST_ROW + 1):
        r = 6 + offset
        src = FIRST_ROW + offset
        formulas = {
            1: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$A{src})",
            2: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$B{src})",
            3: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$U{src})",
            4: f"=IF('إدخال'!$A{src}=\"\",\"\",'إدخال'!$T{src})",
            5: f'=IF($A{r}="","",IF($C{r}="A","كل شهر",IF($C{r}="B","كل 3 أشهر","كل 6 أشهر")))',
            7: f'=IF(OR($A{r}="",$F{r}=""),"",EDATE($F{r},IF($C{r}="A",1,IF($C{r}="B",3,6))))',
            8: f'=IF($G{r}="","اكتب تاريخ آخر عد",IF($G{r}<TODAY(),"متأخر عن موعد الجرد","في موعده"))',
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
        c.number_format = DATE_FMT
        ws.cell(row=r, column=4).number_format = '#,##0.00'
        ws.cell(row=r, column=7).number_format = DATE_FMT
    ws.auto_filter.ref = f"A5:H{5 + LAST_ROW - FIRST_ROW + 1}"
    ws.freeze_panes = "A6"
    ws.print_title_rows = "1:5"
    ws.sheet_properties.tabColor = VIOLET


def build_daily_queue(ws):
    setup_sheet(ws, "قائمة العد اليومية", [13, 26, 18, 18, 10, 44, 22])
    style_title(ws, "A1:G1", "قائمة العد اليومية، ورقة عد للطباعة من غير الكمية في الدفاتر (SAMPLE)")
    back_link(ws)
    header_row(ws, 3, ["كود الصنف", "اسم الصنف", "الموقع أو المخزن", "مكان الصنف على الرف", "الوحدة",
                       "لماذا يتم عدها اليوم؟", "الكمية المعدودة، تكتب باليد"])
    for offset in range(LAST_ROW - FIRST_ROW + 1):
        r_in = FIRST_ROW + offset
        r = 4 + offset
        def pull(col_letter):
            return f"=IF('إدخال'!A{r_in}=\"\",\"\",'إدخال'!{col_letter}{r_in}&\"\")"
        queue_reason = (
            f"=IF('إدخال'!A{r_in}=\"\",\"\","
            f"IF('إدخال'!Y{r_in}<>\"\",'إدخال'!Y{r_in}&\"؛ \",\"\")&"
            f"IF('إدخال'!F{r_in}=0,\"الكمية في الدفاتر صفر؛ \",\"\")&"
            f"IF('إدخال'!X{r_in}=\"\",\"\",IF(AND('إدخال'!F{r_in}>0,TODAY()-'إدخال'!X{r_in}>180),\"راكد بلا حركة أكثر من 180 يوم؛ \",\"\"))&"
            f"IF('إدخال'!Z{r_in}=\"نعم\",\"حدث صرف أو استلام وقت العد، يحتاج إلى إعادة عد؛ \",\"\")&"
            f"IF('إدخال'!L{r_in}=\"نعم\",\"فرقه أكبر من الحد المسموح، يحتاج إعادة عد\",\"\"))")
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
    setup_sheet(ws, "أسباب الفروق", [28, 16, 26, 18, 18, 22])
    style_title(ws, "A1:F1", "أسباب فروق الجرد مرتبة من الأكبر إلى الأصغر (SAMPLE)")
    back_link(ws)
    header_row(ws, 3, ["سبب الفرق", "عدد الأصناف", "قيمة الفرق (جنيه) دون النظر إلى إشارته",
                       "حصة السبب من القيمة", "المجموع التراكمي", "من أهم الأسباب؟"])
    reasons = ["خطأ في وحدة القياس", "تلف", "سبب غير مسجل", "خلط أصناف متشابهة",
               "صرف بدون إذن", "استلام غير مسجل", "فقد أو سرقة", "خطأ إدخال",
               "خطأ في العد", "تحويل غير مسجل", "انتهاء الصلاحية", "مرتجع غير مسجل", "أخرى"]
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
        ws.cell(row=r, column=6, value=f"=IF(C{r}=0,\"\",IF(E{r}-D{r}<0.8,\"من أهم الأسباب، عالجه أولا\",\"أقل أهمية\"))")
        for col in range(1, 7):
            c = ws.cell(row=r, column=col)
            c.border = BORDER
            if col > 1:
                c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
                c.alignment = CENTER
        ws.cell(row=r, column=3).number_format = '#,##0.00'
        ws.cell(row=r, column=4).number_format = '0.0%'
        ws.cell(row=r, column=5).number_format = '0.0%'
    ws.cell(row=17, column=1, value="الإجمالي").font = BOLD_PLUM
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
    style_title(ws, "A1:M1", "خطة الجرد الدوري حسب ABC، المتأخر عن موعده أولا (SAMPLE)")
    back_link(ws)
    inputs = [("أقصى عدد أصناف تعد في اليوم", 5, '#,##0'),
              ("مدة الخطة بالأسابيع، من 4 إلى 8", 6, '#,##0'),
              ("تاريخ بداية الخطة", "=TODAY()", DATE_FMT)]
    for i, (label, value, fmt) in enumerate(inputs, start=3):
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=1)
        ws.cell(row=i, column=1, value=label).font = BOLD_PLUM
        ws.cell(row=i, column=1).alignment = RIGHT
        c = ws.cell(row=i, column=2, value=value)
        c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        c.font = Font(name="Calibri", size=12, bold=True, color=PLUM_DEEP)
        c.alignment = CENTER; c.border = BORDER; c.number_format = fmt
    ws.merge_cells("C3:M3")
    ws["C3"] = "عدل الخلايا الصفراء B3 إلى B5. تاريخ بداية الخطة هو اليوم تلقائيا، واكتب تاريخا ثابتا بصيغة يوم/شهر/سنة لو أردت خطة ثابتة للطباعة."
    ws["C3"].font = SMALL_GREY; ws["C3"].alignment = RIGHT
    ws.merge_cells("C4:M4")
    ws["C4"] = "الأولوية للمتأخر عن موعده ثم الأقرب في الموعد، وتاريخ العد المخطط لا يزيد عن أقصى عدد في اليوم تقريبا حسب ترتيب الأولوية. الأيام متتالية فعدل العدد اليومي حسب أيام شغلك."
    ws["C4"].font = SMALL_GREY; ws["C4"].alignment = RIGHT
    header_row(ws, 7, ["الأسبوع", "من تاريخ", "إلى تاريخ", "إجمالي الأصناف", "فئة A", "فئة B", "فئة C", "أقصى عدد في الأسبوع"])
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
        ws.cell(row=r, column=2).number_format = DATE_FMT
        ws.cell(row=r, column=3).number_format = DATE_FMT
    header_row(ws, 17, ["كود الصنف", "اسم الصنف", "تصنيف ABC", "الموقع أو المخزن", "مكان الصنف على الرف", "تاريخ آخر عد",
                        "تاريخ الاستحقاق", "أيام التأخير", "الأولوية", "تاريخ العد المخطط",
                        "الأسبوع", "ترتيب الأولوية", "الحالة"])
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
                 f"IF(AND($G{r}<>\"\",$G{r}>$B$5+$B$4*7-1),\"موعدها بعد مدة الخطة\","
                 f"IF($G{r}=\"\",\"لا يوجد تاريخ عد سابق، مستحق فورا\",IF($G{r}<$B$5,\"متأخر\",\"في موعده\")))))"),
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL; c.alignment = RIGHT if col == 2 else CENTER; c.border = BORDER
        for col in (6, 7, 10):
            ws.cell(row=r, column=col).number_format = DATE_FMT
    ws.auto_filter.ref = "A17:M47"
    ws.freeze_panes = "A18"
    ws.print_title_rows = "1:17"
    ws.sheet_properties.tabColor = VIOLET


def build_recount_queue(ws):
    setup_sheet(ws, "قائمة إعادة العد", [11, 13, 26, 18, 14, 24, 26, 20, 15, 20, 20, 26, 18])
    style_title(ws, "A1:M1", "قائمة إعادة العد وقرار المعتمد، بالأولوية (SAMPLE)")
    back_link(ws)
    ws.merge_cells("A2:M2")
    # keep back link in A2 visible for tests: note goes to row above header instead
    back_link(ws)
    header_row(ws, 3, ["الأولوية", "كود الصنف", "اسم الصنف", "قيمة الفرق (جنيه)", "نسبة الفرق",
                       "تجاوز الحد بسبب", "الحالة", "عدد الأيام من ظهور الحاجة لإعادة العد", "كمية إعادة العد",
                       "اسم من قام بإعادة العد", "قرار المعتمد", "ملاحظة قرار المعتمد",
                       "فوق حد اعتماد القيمة؟"])
    for offset in range(LAST_ROW - FIRST_ROW + 1):
        src = FIRST_ROW + offset
        r = 4 + offset
        in_queue = (f"AND('إدخال'!$A{src}<>\"\",OR('إدخال'!$L{src}=\"نعم\","
                    f"'إدخال'!$P{src}<>\"\",'إدخال'!$AE{src}<>\"\","
                    f"OR('إدخال'!$J{src}>'إدخال'!$B$5,'إدخال'!$J{src}<-'إدخال'!$B$5)))")
        formulas = {
            1: (f"=IF(NOT({in_queue}),\"\",SUMPRODUCT(('إدخال'!$A${FIRST_ROW}:$A${LAST_ROW}<>\"\")*"
                f"(('إدخال'!$L${FIRST_ROW}:$L${LAST_ROW}=\"نعم\")+('إدخال'!$P${FIRST_ROW}:$P${LAST_ROW}<>\"\")+"
                f"('إدخال'!$J${FIRST_ROW}:$J${LAST_ROW}>'إدخال'!$B$5)+('إدخال'!$J${FIRST_ROW}:$J${LAST_ROW}<-'إدخال'!$B$5)>0)*"
                f"(('إدخال'!$J${FIRST_ROW}:$J${LAST_ROW}>ABS('إدخال'!$J{src}))+"
                f"('إدخال'!$J${FIRST_ROW}:$J${LAST_ROW}<-ABS('إدخال'!$J{src}))>0))+1)"),
            2: f"=IF(NOT({in_queue}),\"\",'إدخال'!$A{src})",
            3: f"=IF(NOT({in_queue}),\"\",'إدخال'!$B{src})",
            4: f"=IF(NOT({in_queue}),\"\",'إدخال'!$J{src})",
            5: f"=IF(NOT({in_queue}),\"\",'إدخال'!$K{src})",
            6: (f"=IF(NOT({in_queue}),\"\",IF(OR('إدخال'!$J{src}>'إدخال'!$B$5,'إدخال'!$J{src}<-'إدخال'!$B$5),"
                f"IF('إدخال'!$L{src}=\"نعم\","
                f"IF(AND(ABS('إدخال'!$K{src})>='إدخال'!$B$3,ABS('إدخال'!$J{src})>='إدخال'!$B$4),"
                f"\"النسبة والقيمة معا، وفوق حد اعتماد القيمة\","
                f"IF(ABS('إدخال'!$J{src})>='إدخال'!$B$4,\"قيمة الفرق، وفوق حد اعتماد القيمة\","
                f"\"نسبة الفرق، وفوق حد اعتماد القيمة\")),\"فوق حد اعتماد القيمة\"),"
                f"IF(AND(ABS('إدخال'!$K{src})>='إدخال'!$B$3,ABS('إدخال'!$J{src})>='إدخال'!$B$4),"
                f"\"النسبة والقيمة معا\",IF(ABS('إدخال'!$J{src})>='إدخال'!$B$4,\"قيمة الفرق\",\"نسبة الفرق\"))))"),
            7: (f"=IF(NOT({in_queue}),\"\",IF('إدخال'!$M{src}=\"معتمد\",\"انتهى\","
                f"IF(OR('إدخال'!$AC{src}=\"قبول الفرق كما هو\",'إدخال'!$AC{src}=\"accept_variance\"),\"انتهى\","
                f"IF(OR(AND(OR('إدخال'!$P{src}<>\"\",'إدخال'!$AE{src}<>\"\"),"
                f"OR('إدخال'!$L{src}=\"نعم\",OR('إدخال'!$J{src}>'إدخال'!$B$5,'إدخال'!$J{src}<-'إدخال'!$B$5))),"
                f"AND('إدخال'!$P{src}=\"\",'إدخال'!$AE{src}=\"\",OR('إدخال'!$J{src}>'إدخال'!$B$5,'إدخال'!$J{src}<-'إدخال'!$B$5),"
                f"'إدخال'!$L{src}<>\"نعم\")),\"بانتظار قرار المعتمد\","
                f"IF(OR('إدخال'!$P{src}<>\"\",'إدخال'!$AE{src}<>\"\"),\"تمت إعادة العد وانتهى الفرق\",\"بانتظار إعادة العد\")))))"),
            8: f"=IF(NOT({in_queue}),\"\",IF('إدخال'!$AA{src}=\"\",\"التاريخ غير مسجل\",MAX(0,TODAY()-'إدخال'!$AA{src})))",
            9: f"=IF(OR(NOT({in_queue}),'إدخال'!$P{src}=\"\"),\"\",'إدخال'!$P{src})",
            10: f"=IF(NOT({in_queue}),\"\",'إدخال'!$W{src}&\"\")",
            11: (f"=IF(NOT({in_queue}),\"\",IF(OR('إدخال'!$AC{src}=\"قبول الفرق كما هو\","
                 f"'إدخال'!$AC{src}=\"accept_variance\"),\"قبول الفرق كما هو\","
                 f"IF(OR('إدخال'!$AC{src}=\"عد ثالث\",'إدخال'!$AC{src}=\"third_count\"),\"عد ثالث\",'إدخال'!$AC{src}&\"\")))"),
            12: f"=IF(NOT({in_queue}),\"\",'إدخال'!$AD{src}&\"\")",
            13: f"=IF(NOT({in_queue}),\"\",IF(OR('إدخال'!$J{src}>'إدخال'!$B$5,'إدخال'!$J{src}<-'إدخال'!$B$5),\"نعم\",\"لا\"))",
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL; c.alignment = RIGHT if col in (3, 12) else CENTER; c.border = BORDER
        ws.cell(row=r, column=4).number_format = '#,##0.00;[Red]-#,##0.00'
        ws.cell(row=r, column=5).number_format = '0.0%;[Red]-0.0%'
    ws.auto_filter.ref = "A3:M33"
    ws.freeze_panes = "A4"
    ws.print_title_rows = "1:3"
    ws.sheet_properties.tabColor = GOLD


def build_trend(ws):
    setup_sheet(ws, "العجز حسب الشهر", [14, 13, 20, 16, 16, 16, 24, 14, 20])
    style_title(ws, "A1:I1", "العجز والزيادة حسب شهر الجرد وفئة ABC (SAMPLE)")
    back_link(ws)
    header_row(ws, 3, ["شهر الجرد", "عدد الأصناف", "القيمة في الدفاتر (جنيه)", "العجز (جنيه)", "الزيادة (جنيه)",
                       "الصافي (جنيه)", "نسبة العجز من القيمة في الدفاتر", "دقة الجرد", "أصناف تحتاج إعادة عد"])
    months = [date(2026, m, 1) for m in range(7, 13)] + [date(2027, m, 1) for m in range(1, 7)]
    first, last = FIRST_ROW, LAST_ROW
    for i, month in enumerate(months):
        r = 4 + i
        c = ws.cell(row=r, column=1, value=month)
        c.fill = PatternFill("solid", fgColor=YELLOW_INPUT)
        c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        c.number_format = DATE_FMT
        month_range = (f"'إدخال'!$S${first}:$S${last},\">=\"&$A{r},"
                       f"'إدخال'!$S${first}:$S${last},\"<\"&EDATE($A{r},1)")
        formulas = {
            2: f"=COUNTIFS({month_range})",
            3: f"=SUMIFS('إدخال'!$T${first}:$T${last},{month_range})",
            4: f"=SUMIFS('إدخال'!$J${first}:$J${last},{month_range},'إدخال'!$J${first}:$J${last},\"<0\")",
            5: f"=SUMIFS('إدخال'!$J${first}:$J${last},{month_range},'إدخال'!$J${first}:$J${last},\">0\")",
            6: f"=SUMIFS('إدخال'!$J${first}:$J${last},{month_range})",
            7: f"=IF(C{r}=0,0,ABS(D{r})/C{r})",
            8: f"=IF(B{r}=0,0,COUNTIFS({month_range},'إدخال'!$I${first}:$I${last},0)/B{r})",
            9: f"=COUNTIFS({month_range},'إدخال'!$L${first}:$L${last},\"نعم\")",
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL; c.alignment = CENTER; c.border = BORDER
        for col in (3, 4, 5, 6):
            ws.cell(row=r, column=col).number_format = '#,##0.00;[Red]-#,##0.00'
        ws.cell(row=r, column=7).number_format = '0.00%'
        ws.cell(row=r, column=8).number_format = '0.0%'
    ws.cell(row=16, column=1, value="الإجمالي").font = BOLD_PLUM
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
    header_row(ws, 18, ["فئة ABC", "عدد الأصناف", "القيمة في الدفاتر (جنيه)", "العجز (جنيه)", "الزيادة (جنيه)",
                        "الصافي (جنيه)", "نسبة العجز من القيمة في الدفاتر", "دقة الجرد", "أصناف تحتاج إعادة عد"])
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
    ws["A23"] = "الشهور في العمود الأول صفراء تقدر تعدلها لتناسب شهور جردك، وتكتب بيوم 01 من الشهر مثل 01/12/2026، والصفوف التي لا توجد بها أصناف تظهر صفرا. لا توجد شهور مضافة من عندنا."
    ws["A23"].font = SMALL_GREY; ws["A23"].alignment = RIGHT
    ws.freeze_panes = "A4"
    ws.print_title_rows = "1:3"
    ws.sheet_properties.tabColor = VIOLET



def build_investigation(ws):
    """Detail first, then summary by classification with zero checks."""
    setup_sheet(ws, "تحقيق الفروق", [13, 26, 17, 12, 13, 16, 18, 15, 34, 18, 15, 15, 14, 18, 20])
    style_title(ws, "A1:O1", "سجل تحقيق الفروق والإجراءات التصحيحية، التفاصيل أولا ثم الملخص (SAMPLE)")
    back_link(ws)
    header_row(ws, 3, ["كود الصنف", "اسم الصنف", "الموقع أو المخزن", "شهر الجرد",
                       "فرق الكمية", "قيمة الفرق (جنيه)", "تصنيف تحقيق الفرق",
                       "المستندات المراجعة من 6", "الإجراء التصحيحي",
                       "مسؤول الإجراء التصحيحي", "تاريخ استحقاق الإجراء التصحيحي",
                       "حالة الإجراء التصحيحي", "متأخر؟", "فوق حد اعتماد القيمة؟",
                       "فرق متكرر؟"])
    first, last = FIRST_ROW, LAST_ROW
    for offset in range(last - first + 1):
        src = first + offset
        r = 4 + offset
        in_register = (f"AND('إدخال'!$A{src}<>\"\","
                       f"OR('إدخال'!$I{src}<>0,'إدخال'!$AI{src}<>\"\"))")
        formulas = {
            1: f"=IF(NOT({in_register}),\"\",'إدخال'!$A{src})",
            2: f"=IF(NOT({in_register}),\"\",'إدخال'!$B{src})",
            3: f"=IF(NOT({in_register}),\"\",'إدخال'!$E{src}&\"\")",
            4: f"=IF(NOT({in_register}),\"\",'إدخال'!$S{src})",
            5: f"=IF(NOT({in_register}),\"\",'إدخال'!$I{src})",
            6: f"=IF(NOT({in_register}),\"\",'إدخال'!$J{src})",
            7: (f"=IF(NOT({in_register}),\"\",IF('إدخال'!$AI{src}=\"\","
                f"\"من غير تصنيف\",'إدخال'!$AI{src}))"),
            8: f"=IF(NOT({in_register}),\"\",COUNTIF('إدخال'!$AJ{src}:$AO{src},\"نعم\")&\"/6\")",
            9: f"=IF(NOT({in_register}),\"\",'إدخال'!$AP{src}&\"\")",
            10: f"=IF(NOT({in_register}),\"\",'إدخال'!$AQ{src}&\"\")",
            11: f"=IF(OR(NOT({in_register}),'إدخال'!$AR{src}=\"\"),\"\",'إدخال'!$AR{src})",
            12: f"=IF(NOT({in_register}),\"\",'إدخال'!$AS{src}&\"\")",
            13: (f"=IF(NOT({in_register}),\"\",IF(AND('إدخال'!$AS{src}=\"مفتوح\","
                 f"'إدخال'!$AR{src}<>\"\",'إدخال'!$AR{src}<TODAY()),\"نعم، متأخر\",\"لا\"))"),
            14: (f"=IF(NOT({in_register}),\"\",IF(OR('إدخال'!$J{src}>'إدخال'!$B$5,'إدخال'!$J{src}<-'إدخال'!$B$5),"
                 f"\"نعم\",\"لا\"))"),
            15: (f"=IF(NOT({in_register}),\"\",IF(COUNTIFS($A$4:$A$33,$A{r},"
                 f"$E$4:$E$33,\"<>0\")>=2,\"فرق متكرر\",\"لا\"))"),
        }
        for col, formula in formulas.items():
            c = ws.cell(row=r, column=col, value=formula)
            c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
            c.font = NORMAL
            c.alignment = RIGHT if col in (2, 9) else CENTER
            c.border = BORDER
        ws.cell(row=r, column=4).number_format = DATE_FMT
        ws.cell(row=r, column=5).number_format = '#,##0.00;[Red]-#,##0.00'
        ws.cell(row=r, column=6).number_format = '#,##0.00;[Red]-#,##0.00'
        ws.cell(row=r, column=11).number_format = DATE_FMT
    # Summary after the detail: counts and value by classification.
    header_row(ws, 35, ["تصنيف تحقيق الفرق", "عدد الأصناف", "قيمة الفرق (جنيه)"])
    classes = ["خطأ عد", "حركة غير مسجلة", "عجز غير مفسر", "زيادة غير مفسرة",
               "تلف أو انخفاض قيمة", "لسه بيتحقق", "من غير تصنيف"]
    for i, label in enumerate(classes):
        r = 36 + i
        ws.cell(row=r, column=1, value=label).font = NORMAL
        ws.cell(row=r, column=1).alignment = RIGHT
        if label == "من غير تصنيف":
            count_f = (f"=SUMPRODUCT(('إدخال'!$A${first}:$A${last}<>\"\")*"
                       f"('إدخال'!$AI${first}:$AI${last}=\"\")*"
                       f"('إدخال'!$I${first}:$I${last}<>0))")
            value_f = (f"=SUMIFS('إدخال'!$J${first}:$J${last},"
                       f"'إدخال'!$A${first}:$A${last},\"<>\","
                       f"'إدخال'!$AI${first}:$AI${last},\"\","
                       f"'إدخال'!$I${first}:$I${last},\"<>0\")")
        else:
            count_f = (f"=COUNTIFS('إدخال'!$A${first}:$A${last},\"<>\","
                       f"'إدخال'!$AI${first}:$AI${last},$A{r})")
            value_f = (f"=SUMIFS('إدخال'!$J${first}:$J${last},"
                       f"'إدخال'!$A${first}:$A${last},\"<>\","
                       f"'إدخال'!$AI${first}:$AI${last},$A{r})")
        ws.cell(row=r, column=2, value=count_f)
        ws.cell(row=r, column=3, value=value_f)
        for col in range(1, 4):
            c = ws.cell(row=r, column=col)
            c.border = BORDER
            if col > 1:
                c.fill = PatternFill("solid", fgColor=BLUE_FORMULA)
                c.alignment = CENTER
        ws.cell(row=r, column=3).number_format = '#,##0.00;[Red]-#,##0.00'
    register = (f"(('إدخال'!$I${first}:$I${last}<>0)+"
                f"('إدخال'!$AI${first}:$AI${last}<>\"\")>0)")
    summary_rows = [
        ("الإجمالي", "=SUM(B36:B42)", "=SUM(C36:C42)"),
        ("إجمالي قيمة فرق أصناف السجل", None, f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("الفرق في المراجعة، يجب أن يكون صفرا", None, "=C43-C44"),
        ("إجراءات تصحيحية مفتوحة",
         f"=SUMPRODUCT(('إدخال'!$A${first}:$A${last}<>\"\")*{register}*"
         f"('إدخال'!$AS${first}:$AS${last}=\"مفتوح\"))", None),
        ("إجراءات تصحيحية متأخرة",
         f"=SUMPRODUCT(('إدخال'!$A${first}:$A${last}<>\"\")*{register}*"
         f"('إدخال'!$AS${first}:$AS${last}=\"مفتوح\")*"
         f"('إدخال'!$AR${first}:$AR${last}<>\"\")*"
         f"('إدخال'!$AR${first}:$AR${last}<TODAY()))", None),
        ("أصناف من غير تصنيف تحقيق", "=B42", None),
        ("أصناف مستنداتها المراجعة ناقصة عن 6",
         f"=SUMPRODUCT(('إدخال'!$A${first}:$A${last}<>\"\")*{register}*"
         f"((('إدخال'!$AJ${first}:$AJ${last}=\"نعم\")+"
         f"('إدخال'!$AK${first}:$AK${last}=\"نعم\")+"
         f"('إدخال'!$AL${first}:$AL${last}=\"نعم\")+"
         f"('إدخال'!$AM${first}:$AM${last}=\"نعم\")+"
         f"('إدخال'!$AN${first}:$AN${last}=\"نعم\")+"
         f"('إدخال'!$AO${first}:$AO${last}=\"نعم\"))<6))", None),
        ("أصناف فوق حد اعتماد القيمة",
         f"=SUMPRODUCT(('إدخال'!$A${first}:$A${last}<>\"\")*"
         f"(('إدخال'!$J${first}:$J${last}>'إدخال'!$B$5)+"
         f"('إدخال'!$J${first}:$J${last}<-'إدخال'!$B$5)>0))", None),
    ]
    for i, (label, count_f, value_f) in enumerate(summary_rows):
        r = 43 + i
        ws.cell(row=r, column=1, value=label).font = BOLD_PLUM
        ws.cell(row=r, column=1).alignment = RIGHT
        if count_f:
            ws.cell(row=r, column=2, value=count_f)
        if value_f:
            ws.cell(row=r, column=3, value=value_f)
        for col in range(1, 4):
            c = ws.cell(row=r, column=col)
            c.border = BORDER
            c.fill = PatternFill("solid", fgColor=GOLD_SOFT)
            if col > 1:
                c.alignment = CENTER
                c.font = BOLD_PLUM
        ws.cell(row=r, column=3).number_format = '#,##0.00;[Red]-#,##0.00'
    ws.merge_cells("A52:O52")
    ws["A52"] = ("اكتب تصنيف التحقيق والمستندات المراجعة والإجراء التصحيحي في شيت إدخال. "
                 "فروق كل موقع تعرض لوحدها ولا تخصم من فروق موقع ثان، والصنف الذي يظهر فرقه "
                 "في أكثر من شهر جرد يظهر بعلامة فرق متكرر. حد اعتماد القيمة في خلية إدخال B5 "
                 "سياسة داخلية تقدر تعدلها وليست قاعدة قانونية.")
    ws["A52"].font = SMALL_GREY
    ws["A52"].alignment = RIGHT
    ws.row_dimensions[52].height = 36
    ws.auto_filter.ref = "A3:O33"
    ws.freeze_panes = "A4"
    ws.print_title_rows = "1:3"
    ws.sheet_properties.tabColor = GOLD


def build_checks(ws, report_total_row):
    setup_sheet(ws, "فحوصات", [52, 22, 22, 16], landscape=False)
    style_title(ws, "A1:D1", "فحوصات المطابقة، يجب أن تكون كل الفروق صفرا")
    back_link(ws)
    header_row(ws, 3, ["الفحص", "القيمة الأولى", "القيمة الثانية", "الفرق / الحالة"])
    first, last = FIRST_ROW, LAST_ROW
    checks = [
        ("إجمالي قيمة الفرق: التقرير مقابل الإدخال",
         f"='تقرير'!C{report_total_row}", f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("عدد الأصناف: التقرير مقابل الإدخال",
         f"='تقرير'!B{report_total_row}", f"=COUNTA('إدخال'!$A${first}:$A${last})"),
        ("أصناف تحتاج إعادة عد: التقرير مقابل الإدخال",
         f"='تقرير'!D{report_total_row}", f"=COUNTIF('إدخال'!$L${first}:$L${last},\"نعم\")"),
        ("العجز + الزيادة مقابل إجمالي قيمة الفرق",
         f"=SUMIF('إدخال'!$J${first}:$J${last},\"<0\")+SUMIF('إدخال'!$J${first}:$J${last},\">0\")",
         f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("إجمالي اللوحة مقابل إجمالي التقرير",
         "='لوحة المتابعة'!C4", f"='تقرير'!C{report_total_row}"),
        ("توازن شكل قيد التسوية، المدين مقابل الدائن",
         "='قيد التسوية'!B12", "='قيد التسوية'!C12"),
        ("أسباب الفروق: عدد أصناف الفروق مقابل الإدخال",
         "='أسباب الفروق'!B17",
         f"=SUMPRODUCT(('إدخال'!$I${first}:$I${last}<>0)*('إدخال'!$A${first}:$A${last}<>\"\"))"),
        ("أسباب الفروق: قيمة الفرق دون النظر إلى إشارته مقابل مجموعها في الإدخال",
         "='أسباب الفروق'!C17",
         f"=SUMIF('إدخال'!$J${first}:$J${last},\">0\")-SUMIF('إدخال'!$J${first}:$J${last},\"<0\")"),
        ("العجز حسب الشهر: صافي الشهور مقابل إجمالي الإدخال",
         "='العجز حسب الشهر'!F16", f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("قائمة إعادة العد: الأصناف التي فرقها أكبر من الحد مقابل الإدخال",
         "=SUMPRODUCT(--('قائمة إعادة العد'!$A$4:$A$33<>\"\"))",
         f"=SUMPRODUCT(('إدخال'!$A${first}:$A${last}<>\"\")*(('إدخال'!$L${first}:$L${last}=\"نعم\")+('إدخال'!$P${first}:$P${last}<>\"\")+('إدخال'!$J${first}:$J${last}>'إدخال'!$B$5)+('إدخال'!$J${first}:$J${last}<-'إدخال'!$B$5)>0))"),
        ("خطة الجرد: المخطط داخل مدة الخطة زائد ما موعده بعدها مقابل الأصناف غير المعتمدة",
         "=SUMPRODUCT(--('خطة الجرد الدوري'!$K$18:$K$47<>\"\"))+COUNTIF('خطة الجرد الدوري'!$M$18:$M$47,\"موعدها بعد مدة الخطة\")+COUNTIF('خطة الجرد الدوري'!$M$18:$M$47,\"معتمد\")",
         f"=COUNTA('إدخال'!$A${first}:$A${last})"),
        ("تحقيق الفروق: مجموع قيمة الفرق حسب التصنيف مقابل إجمالي الإدخال",
         "='تحقيق الفروق'!C43", f"=SUM('إدخال'!$J${first}:$J${last})"),
        ("تحقيق الفروق: عدد أصناف السجل مقابل الإدخال",
         "='تحقيق الفروق'!B43",
         f"=SUMPRODUCT(('إدخال'!$A${first}:$A${last}<>\"\")*"
         f"(('إدخال'!$I${first}:$I${last}<>0)+('إدخال'!$AI${first}:$AI${last}<>\"\")>0))"),
        ("عدد أصناف فئات ABC مقابل عدد الأصناف",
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
    investigation = wb.create_sheet()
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
    build_investigation(investigation)
    build_checks(checks, report_total_row)
    build_guide(guide)

    wb.active = wb["Home"]
    wb.properties.creator = "Ahmed Ezzat Ahmed, portfolio and learning project (SAMPLE data)"
    wb.properties.title = "فروق جرد المخزون، الإصدار 5 بتاريخ 01/01/2027 (SAMPLE)"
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
