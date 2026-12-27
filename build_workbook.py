#!/usr/bin/env python3
"""Build fixed-assets-budget-forecast.xlsx — SAMPLE fixed assets / budget / forecast.

Standalone openpyxl builder. Usage:
    python3 build_workbook.py [output.xlsx]

Yellow cells = inputs, blue cells = formulas. No macros, no external links.
v2 (2026-12-27): location/custodian/next-maintenance columns, budget variance-reason + month-lock columns, replacement & transfer-history sheet. Seed data is fictional SAMPLE data; clear yellow cells to use with real data. Dates are generated relative to the build
date so depreciation ages stay alive. Straight-line depreciation capped at
the depreciable amount (MIN). Designed by accountant Ahmed Ezzat Ahmed.
"""
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

TODAY = date.today()


def add_months(d, delta):
    idx = d.year * 12 + (d.month - 1) + delta
    return date(idx // 12, idx % 12 + 1, min(d.day, 28))


# code, name, dept, category, cost, salvage, life_years, months_ago,
# status, disposal_months_ago (or None), proceeds
ASSETS = [
    ("FA-001", "خط تعبئة نصف آلي (SAMPLE)", "العمليات", "آلات ومعدات", 480000, 24000, 10, 30, "نشط", None, 0),
    ("FA-002", "رافعة شوكية (SAMPLE)", "العمليات", "معدات مناولة", 320000, 32000, 8, 50, "نشط", None, 0),
    ("FA-003", "تكييف مركزي (SAMPLE)", "الإدارة", "تجهيزات", 180000, 9000, 10, 72, "نشط", None, 0),
    ("FA-004", "أثاث مكتبي (SAMPLE)", "الإدارة", "أثاث", 95000, 5000, 7, 90, "نشط", None, 0),
    ("FA-005", "خوادم وشبكة (SAMPLE)", "تقنية المعلومات", "أجهزة تقنية", 210000, 10000, 5, 36, "نشط", None, 0),
    ("FA-006", "حواسيب محمولة — 10 أجهزة (SAMPLE)", "تقنية المعلومات", "أجهزة تقنية", 260000, 13000, 4, 30, "نشط", None, 0),
    ("FA-007", "سيارة توصيل (SAMPLE)", "المبيعات", "مركبات", 650000, 65000, 6, 24, "نشط", None, 0),
    ("FA-008", "سيارة مبيعات (SAMPLE)", "المبيعات", "مركبات", 420000, 42000, 6, 66, "مستبعد", 6, 120000),
    ("FA-009", "مولد كهرباء (SAMPLE)", "العمليات", "آلات ومعدات", 390000, 19500, 12, 18, "نشط", None, 0),
    ("FA-010", "نظام كاميرات وحضور (SAMPLE)", "الإدارة", "أجهزة تقنية", 75000, 3750, 5, 58, "نشط", None, 0),
    ("FA-011", "طابعة صناعية (SAMPLE)", "المبيعات", "آلات ومعدات", 140000, 7000, 7, 12, "نشط", None, 0),
    ("FA-012", "أثاث معرض (SAMPLE)", "المبيعات", "أثاث", 110000, 5500, 8, 40, "مستبعد", 3, 55000),
]

PLAN = {
    "العمليات": {"b": [180, 185, 185, 190, 190, 195], "a": [172, 191, 178, 203, 186, 198]},
    "الإدارة": {"b": [92, 92, 95, 95, 98, 98], "a": [88, 97, 91, 93, 102, 96]},
    "المبيعات": {"b": [125, 128, 130, 132, 135, 138], "a": [118, 121, 139, 127, 142, 131]},
    "تقنية المعلومات": {"b": [68, 70, 70, 72, 74, 76], "a": [71, 66, 78, 69, 73, 82]},
}
DEPTS = list(PLAN.keys())
CATS = ["آلات ومعدات", "معدات مناولة", "تجهيزات", "أثاث", "أجهزة تقنية", "مركبات"]

EMERALD = "06392C"
EMERALD2 = "0A5C46"
BRASS = "B08A3E"
IVORY = "F7F2E7"
YELLOW = PatternFill("solid", fgColor="FFF3B0")   # input
BLUE = PatternFill("solid", fgColor="DCEBF7")     # formula
HDR_FILL = PatternFill("solid", fgColor=EMERALD)
TITLE_FILL = PatternFill("solid", fgColor=EMERALD2)
THIN = Side(style="thin", color="D8CBA8")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FONT = Font(name="Calibri", bold=True, color="F4ECD9", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=15)
BOLD = Font(name="Calibri", bold=True, size=11)
NORMAL = Font(name="Calibri", size=11)
MONEY = '#,##0.00'
PCT = '0.00%'
DATEF = 'yyyy-mm-dd'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)


def style_header(ws, row, cols):
    for c in range(1, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.alignment = CENTER
        cell.border = BORDER


def title_row(ws, text, cols):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=cols)
    c = ws.cell(row=1, column=1, value=text)
    c.fill = TITLE_FILL
    c.font = TITLE_FONT
    c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[1].height = 30


def setup_sheet(ws, widths, freeze="A3"):
    ws.sheet_view.rightToLeft = True
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = freeze
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:2"


def put(ws, row, col, value, fill=None, fmt=None, font=NORMAL, align=RIGHT):
    c = ws.cell(row=row, column=col, value=value)
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    c.font = font
    c.alignment = align
    c.border = BORDER
    return c


def build(out_path):
    wb = Workbook()

    # ---------- 1) شرح ----------
    ws = wb.active
    ws.title = "شرح"
    setup_sheet(ws, [34, 95], freeze="A2")
    title_row(ws, "AssetLedger — الأصول الثابتة والموازنة والتوقع v2 (بذرة SAMPLE)", 2)
    rows = [
        ("الغرض", "سجل أصول ثابتة وإهلاك بالقسط الثابت واستبعادات، وموازنة مقابل فعلي حسب الإدارة والشهر، وسيناريوهات توقع لنهاية العام — ببيانات خيالية SAMPLE."),
        ("الأصفر / الأزرق", "الخلايا الصفراء إدخال، والزرقاء معادلات حية. لا تعدل الزرقاء يدويًا."),
        ("الإهلاك", "القسط السنوي = (التكلفة − الخردة) ÷ العمر الإنتاجي. المجمع = MIN(المبلغ القابل للإهلاك، الشهور المنقضية × القسط الشهري) فلا تنزل NBV عن الخردة. شهر الشراء لا يُحتسب، وللمستبعد تتوقف الشهور عند شهر الاستبعاد."),
        ("الاستبعاد", "ربح/خسارة الاستبعاد = المتحصلات − NBV في تاريخ الاستبعاد (داخل سجل الأصول)."),
        ("الانحراف", "الانحراف = الفعلي − الموازنة، ونسبته = الانحراف ÷ الموازنة. الموجب في المصروفات تجاوز."),
        ("التوقع", "التوقع = الفعلي حتى تاريخه + موازنة الشهور المتبقية × (1 + تعديل السيناريو%). موازنة المتبقي = متوسط الموازنة الشهري × الشهور المتبقية (افتراض صريح)."),
        ("تاريخ «كما في»", "في شيت «لوحة» خلية B2 — غيره فيتحدث مجمع الإهلاك وNBV والتنبيهات."),
        ("بداية فترة جديدة", "انسخ الملف، امسح الصفوف الصفراء فقط في سجل الأصول والموازنة، وابدأ من جديد. الصفوف الاحتياطية جاهزة بالمعادلات."),
        ("نطاق صادق", "نموذج محفظة أعمال وتعليم SAMPLE صممه محاسب (أحمد عزت أحمد — تقارير مالية ومطابقة إيرادات وأنظمة Excel، القاهرة وعن بُعد). ليس إهلاكًا لأغراض ضريبية ولا إقفالًا شهريًا كاملًا، ولا توجد بيانات حقيقية."),
        ("الفحوصات", "شيت «فحوصات»: 6 فروق يجب أن تكون 0.00 دائمًا."),
        ("جديد في v2", "أعمدة الموقع والمسؤول والصيانة القادمة في سجل الأصول، وسبب الانحراف وقفل الشهر في الموازنة، وشيت «إحلال وحركة» لقائمة الإحلال والصيانة وسجل نقل الأصول بين الإدارات. تطبيق الويب v2 يبدأ فارغا لبياناتك الحقيقية مع استيراد Excel/CSV ونسخ JSON، وبيانات SAMPLE فيه اختيارية معلنة."),
        ("قفل الشهر", "في شيت الموازنة عمود «مقفل»: اكتب «نعم» بعد اعتماد الشهر تذكيرا بعدم تعديل بنوده (في تطبيق الويب القفل يمنع التعديل والاستيراد فعليا)."),
    ]
    r = 3
    for k, v in rows:
        put(ws, r, 1, k, font=BOLD)
        put(ws, r, 2, v)
        ws.row_dimensions[r].height = 42
        r += 1

    # ---------- 2) سجل الأصول ----------
    reg = wb.create_sheet("سجل الأصول")
    headers = ["الكود", "الأصل", "الإدارة", "التصنيف", "تاريخ الشراء", "التكلفة", "الخردة",
               "العمر (سنة)", "القسط السنوي", "شهور منقضية", "مجمع الإهلاك", "NBV",
               "الحالة", "تاريخ الاستبعاد", "المتحصلات", "ربح/خسارة الاستبعاد", "تنبيه",
               "الموقع", "المسؤول", "الصيانة القادمة"]
    setup_sheet(reg, [11, 34, 17, 15, 13, 14, 12, 11, 14, 12, 15, 15, 11, 14, 13, 17, 22, 18, 18, 15])
    title_row(reg, "سجل الأصول الثابتة والاستبعادات — SAMPLE (أصفر = إدخال، أزرق = معادلة)", len(headers))
    for i, h in enumerate(headers, 1):
        reg.cell(row=2, column=i, value=h)
    style_header(reg, 2, len(headers))
    FIRST, LAST = 3, 32  # 12 seed + 18 spare
    for i in range(FIRST, LAST + 1):
        a = ASSETS[i - FIRST] if i - FIRST < len(ASSETS) else None
        if a:
            code, name, dept, cat, cost, salvage, life, ago, status, disp_ago, proceeds = a
            put(reg, i, 1, code, YELLOW)
            put(reg, i, 2, name, YELLOW)
            put(reg, i, 3, dept, YELLOW)
            put(reg, i, 4, cat, YELLOW)
            put(reg, i, 5, add_months(TODAY, -ago), YELLOW, DATEF)
            put(reg, i, 6, cost, YELLOW, MONEY)
            put(reg, i, 7, salvage, YELLOW, MONEY)
            put(reg, i, 8, life, YELLOW, '0.0')
            put(reg, i, 13, status, YELLOW)
            put(reg, i, 14, add_months(TODAY, -disp_ago) if disp_ago is not None else None, YELLOW, DATEF)
            put(reg, i, 15, proceeds if status == "مستبعد" else None, YELLOW, MONEY)
            put(reg, i, 18, dept + " (SAMPLE)", YELLOW)
            put(reg, i, 19, "مسؤول عهدة (SAMPLE)", YELLOW)
            put(reg, i, 20, add_months(TODAY, [8, 1, 10, 2, 14, 5, 11, 0, 7, 1, 16, 0][i - FIRST]) if status != "مستبعد" else None, YELLOW, DATEF)
        else:
            for c in (1, 2, 3, 4, 5, 6, 7, 8, 13, 14, 15, 18, 19, 20):
                put(reg, i, c, None, YELLOW, DATEF if c in (5, 14, 20) else (MONEY if c in (6, 7, 15) else None))
        put(reg, i, 9, f'=IF($A{i}="","",MAX(0,$F{i}-$G{i})/MAX(0.0001,$H{i}))', BLUE, MONEY)
        put(reg, i, 10, f'=IF($A{i}="","",MAX(0,(YEAR(IF(AND($M{i}="مستبعد",$N{i}<>""),$N{i},لوحة!$B$2))-YEAR($E{i}))*12+MONTH(IF(AND($M{i}="مستبعد",$N{i}<>""),$N{i},لوحة!$B$2))-MONTH($E{i})))', BLUE, '0')
        put(reg, i, 11, f'=IF($A{i}="","",MIN(MAX(0,$F{i}-$G{i}),$I{i}/12*$J{i}))', BLUE, MONEY)
        put(reg, i, 12, f'=IF($A{i}="","",$F{i}-$K{i})', BLUE, MONEY)
        put(reg, i, 16, f'=IF($A{i}="","",IF($M{i}="مستبعد",$O{i}-$L{i},""))', BLUE, MONEY)
        put(reg, i, 17, f'=IF($A{i}="","",IF(AND($M{i}<>"مستبعد",$K{i}>=MAX(0,$F{i}-$G{i})-0.005,$F{i}>$G{i}),"مهلك بالكامل وما زال في الخدمة",IF(AND($M{i}<>"مستبعد",$L{i}<=$F{i}*0.1),"NBV منخفض","")))', BLUE)
    reg.auto_filter.ref = f"A2:T{LAST}"
    dv_dept = DataValidation(type="list", formula1='"' + ",".join(DEPTS) + '"', allow_blank=True)
    dv_cat = DataValidation(type="list", formula1='"' + ",".join(CATS) + '"', allow_blank=True)
    dv_status = DataValidation(type="list", formula1='"نشط,مستبعد"', allow_blank=True)
    dv_life = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
    for dv, rng in ((dv_dept, f"C{FIRST}:C{LAST}"), (dv_cat, f"D{FIRST}:D{LAST}"),
                    (dv_status, f"M{FIRST}:M{LAST}"), (dv_life, f"H{FIRST}:H{LAST}")):
        reg.add_data_validation(dv)
        dv.add(rng)

    # ---------- 3) جداول الإهلاك ----------
    sch = wb.create_sheet("جداول الإهلاك")
    YEARS = 12
    setup_sheet(sch, [11, 34] + [13] * YEARS + [16, 16])
    title_row(sch, "جداول الإهلاك — قسط كل سنة من سنوات العمر (قسط ثابت، بسقف المبلغ القابل للإهلاك) SAMPLE", 2 + YEARS + 2)
    sch.cell(row=2, column=1, value="الكود")
    sch.cell(row=2, column=2, value="الأصل")
    for y in range(1, YEARS + 1):
        sch.cell(row=2, column=2 + y, value=f"سنة {y}")
    sch.cell(row=2, column=3 + YEARS, value="مجموع الجدول")
    sch.cell(row=2, column=4 + YEARS, value="القابل للإهلاك")
    style_header(sch, 2, 4 + YEARS)
    for i in range(FIRST, LAST + 1):
        put(sch, i, 1, f"='سجل الأصول'!A{i}", BLUE)
        put(sch, i, 2, f"='سجل الأصول'!B{i}", BLUE)
        for y in range(1, YEARS + 1):
            col = get_column_letter(2 + y)
            put(sch, i, 2 + y,
                f'=IF($A{i}="","",MAX(0,MIN(\'سجل الأصول\'!$I{i},MAX(0,\'سجل الأصول\'!$F{i}-\'سجل الأصول\'!$G{i})-\'سجل الأصول\'!$I{i}*{y-1})))',
                BLUE, MONEY)
        put(sch, i, 3 + YEARS, f'=IF($A{i}="","",SUM(C{i}:{get_column_letter(2+YEARS)}{i}))', BLUE, MONEY)
        put(sch, i, 4 + YEARS, f'=IF($A{i}="","",MAX(0,\'سجل الأصول\'!F{i}-\'سجل الأصول\'!G{i}))', BLUE, MONEY)
    tr = LAST + 1
    put(sch, tr, 2, "إجمالي كل سنة", font=BOLD)
    for y in range(1, YEARS + 1):
        col = get_column_letter(2 + y)
        put(sch, tr, 2 + y, f"=SUM({col}{FIRST}:{col}{LAST})", BLUE, MONEY, BOLD)
    put(sch, tr, 3 + YEARS, f"=SUM({get_column_letter(3+YEARS)}{FIRST}:{get_column_letter(3+YEARS)}{LAST})", BLUE, MONEY, BOLD)
    put(sch, tr, 4 + YEARS, f"=SUM({get_column_letter(4+YEARS)}{FIRST}:{get_column_letter(4+YEARS)}{LAST})", BLUE, MONEY, BOLD)
    sch.auto_filter.ref = f"A2:{get_column_letter(4+YEARS)}{LAST}"

    # ---------- 4) موازنة مقابل فعلي ----------
    bud = wb.create_sheet("موازنة مقابل فعلي")
    bh = ["الإدارة", "الشهر", "الموازنة", "الفعلي", "الانحراف", "الانحراف %", "الحالة", "سبب الانحراف", "مقفل"]
    setup_sheet(bud, [20, 14, 16, 16, 16, 13, 18, 30, 10])
    title_row(bud, "الموازنة مقابل الفعلي حسب الإدارة والشهر — SAMPLE (4 إدارات × 6 شهور)", len(bh))
    for i, h in enumerate(bh, 1):
        bud.cell(row=2, column=i, value=h)
    style_header(bud, 2, len(bh))
    BFIRST, BLAST = 3, 38  # 24 seed + 12 spare
    lines = []
    for dept in DEPTS:
        for i in range(6):
            m = add_months(TODAY, i - 5)
            lines.append((dept, date(m.year, m.month, 1), PLAN[dept]["b"][i] * 1000, PLAN[dept]["a"][i] * 1000))
    for i in range(BFIRST, BLAST + 1):
        ln = lines[i - BFIRST] if i - BFIRST < len(lines) else None
        if ln:
            put(bud, i, 1, ln[0], YELLOW)
            put(bud, i, 2, ln[1], YELLOW, 'yyyy-mm')
            put(bud, i, 3, ln[2], YELLOW, MONEY)
            put(bud, i, 4, ln[3], YELLOW, MONEY)
            put(bud, i, 8, "سبب تجاوز تجريبي SAMPLE" if ln[3] > ln[2] else None, YELLOW)
            put(bud, i, 9, "لا", YELLOW)
        else:
            put(bud, i, 1, None, YELLOW)
            put(bud, i, 2, None, YELLOW, 'yyyy-mm')
            put(bud, i, 3, None, YELLOW, MONEY)
            put(bud, i, 4, None, YELLOW, MONEY)
            put(bud, i, 8, None, YELLOW)
            put(bud, i, 9, None, YELLOW)
        put(bud, i, 5, f'=IF($A{i}="","",$D{i}-$C{i})', BLUE, MONEY)
        put(bud, i, 6, f'=IF($A{i}="","",IF($C{i}=0,0,$E{i}/$C{i}))', BLUE, PCT)
        put(bud, i, 7, f'=IF($A{i}="","",IF($E{i}>0,"تجاوز موازنة","ضمن الموازنة"))', BLUE)
    btr = BLAST + 1
    put(bud, btr, 1, "الإجمالي", font=BOLD)
    for c in (3, 4, 5):
        col = get_column_letter(c)
        put(bud, btr, c, f"=SUM({col}{BFIRST}:{col}{BLAST})", BLUE, MONEY, BOLD)
    put(bud, btr, 6, f"=IF(C{btr}=0,0,E{btr}/C{btr})", BLUE, PCT, BOLD)
    bud.auto_filter.ref = f"A2:I{BLAST}"
    dv_bdept = DataValidation(type="list", formula1='"' + ",".join(DEPTS) + '"', allow_blank=True)
    bud.add_data_validation(dv_bdept)
    dv_bdept.add(f"A{BFIRST}:A{BLAST}")
    dv_lock = DataValidation(type="list", formula1='"نعم,لا"', allow_blank=True)
    bud.add_data_validation(dv_lock)
    dv_lock.add(f"I{BFIRST}:I{BLAST}")

    # ---------- 5) سيناريوهات توقع ----------
    sc = wb.create_sheet("سيناريوهات توقع")
    setup_sheet(sc, [38, 20, 62], freeze="A2")
    title_row(sc, "سيناريوهات توقع مصروفات نهاية العام — SAMPLE", 3)
    sc.cell(row=2, column=1, value="البند")
    sc.cell(row=2, column=2, value="القيمة")
    sc.cell(row=2, column=3, value="ملاحظة")
    style_header(sc, 2, 3)
    sc_rows = [
        ("الشهور المنقضية في البنود", 6, YELLOW, '0', "عدد شهور بنود الموازنة المعروضة (افتراض)."),
        ("الشهور المتبقية للتوقع", 6, YELLOW, '0', "قابلة للتعديل."),
        ("إجمالي الموازنة (منقضٍ)", f"='موازنة مقابل فعلي'!C{btr}", BLUE, MONEY, "من شيت الموازنة."),
        ("إجمالي الفعلي حتى تاريخه", f"='موازنة مقابل فعلي'!D{btr}", BLUE, MONEY, "من شيت الموازنة."),
        ("متوسط الموازنة الشهري", "=IF(B3=0,0,B5/B3)", BLUE, MONEY, "إجمالي الموازنة ÷ الشهور المنقضية."),
        ("موازنة الشهور المتبقية", "=B7*B4", BLUE, MONEY, "المتوسط الشهري × الشهور المتبقية."),
        ("تعديل المحافظ %", 0.06, YELLOW, PCT, "مصروف أعلى = حذر في المصروفات."),
        ("تعديل الأساسي %", 0.0, YELLOW, PCT, ""),
        ("تعديل المتفائل %", -0.04, YELLOW, PCT, "وفورات متوقعة."),
        ("توقع المحافظ", "=B6+B8*(1+B9)", BLUE, MONEY, "فعلي + متبقٍ × (1+التعديل)."),
        ("توقع الأساسي", "=B6+B8*(1+B10)", BLUE, MONEY, "فعلي + متبقٍ × (1+التعديل)."),
        ("توقع المتفائل", "=B6+B8*(1+B11)", BLUE, MONEY, "فعلي + متبقٍ × (1+التعديل)."),
    ]
    for j, (label, val, fill, fmt, note) in enumerate(sc_rows):
        r = 3 + j
        put(sc, r, 1, label, font=BOLD if r >= 12 else NORMAL)
        put(sc, r, 2, val, fill, fmt)
        put(sc, r, 3, note)

    # ---------- 6) لوحة ----------
    dash = wb.create_sheet("لوحة")
    setup_sheet(dash, [42, 22, 55], freeze="A2")
    title_row(dash, "لوحة المؤشرات — AssetLedger SAMPLE", 3)
    put(dash, 2, 1, "كما في تاريخ (إدخال)", font=BOLD)
    put(dash, 2, 2, TODAY, YELLOW, DATEF)
    put(dash, 2, 3, "يحرك مجمع الإهلاك وNBV في سجل الأصول.")
    R = f"'سجل الأصول'"
    kpis = [
        ("التكلفة الإجمالية (نشط)", f'=SUMIFS({R}!F{FIRST}:F{LAST},{R}!M{FIRST}:M{LAST},"نشط")', MONEY),
        ("مجمع الإهلاك (نشط)", f'=SUMIFS({R}!K{FIRST}:K{LAST},{R}!M{FIRST}:M{LAST},"نشط")', MONEY),
        ("صافي القيمة الدفترية NBV (نشط)", f'=SUMIFS({R}!L{FIRST}:L{LAST},{R}!M{FIRST}:M{LAST},"نشط")', MONEY),
        ("قسط الإهلاك السنوي (نشط غير مهلك)", f'=SUMIFS({R}!I{FIRST}:I{LAST},{R}!M{FIRST}:M{LAST},"نشط",{R}!Q{FIRST}:Q{LAST},"<>مهلك بالكامل وما زال في الخدمة")', MONEY),
        ("ربح/خسارة الاستبعادات", f'=SUM({R}!P{FIRST}:P{LAST})', MONEY),
        ("عدد الأصول النشطة", f'=COUNTIFS({R}!M{FIRST}:M{LAST},"نشط")', '0'),
        ("عدد الأصول المستبعدة", f'=COUNTIFS({R}!M{FIRST}:M{LAST},"مستبعد")', '0'),
        ("تنبيهات مهلك بالكامل قيد الخدمة", f'=COUNTIFS({R}!Q{FIRST}:Q{LAST},"مهلك بالكامل وما زال في الخدمة")', '0'),
        ("إجمالي الموازنة", f"='موازنة مقابل فعلي'!C{btr}", MONEY),
        ("إجمالي الفعلي", f"='موازنة مقابل فعلي'!D{btr}", MONEY),
        ("الانحراف الكلي", f"='موازنة مقابل فعلي'!E{btr}", MONEY),
        ("بنود تجاوزت الموازنة", f'=COUNTIFS(\'موازنة مقابل فعلي\'!G{BFIRST}:G{BLAST},"تجاوز موازنة")', '0'),
        ("توقع نهاية العام — محافظ", "='سيناريوهات توقع'!B12", MONEY),
        ("توقع نهاية العام — أساسي", "='سيناريوهات توقع'!B13", MONEY),
        ("توقع نهاية العام — متفائل", "='سيناريوهات توقع'!B14", MONEY),
    ]
    r = 4
    put(dash, r, 1, "المؤشر", HDR_FILL, font=HDR_FONT, align=CENTER)
    put(dash, r, 2, "القيمة", HDR_FILL, font=HDR_FONT, align=CENTER)
    put(dash, r, 3, "المصدر", HDR_FILL, font=HDR_FONT, align=CENTER)
    for label, formula, fmt in kpis:
        r += 1
        put(dash, r, 1, label, font=BOLD)
        put(dash, r, 2, formula, BLUE, fmt)
        put(dash, r, 3, "معادلة حية من الشيتات — SAMPLE")
    # NBV by department via SUMIFS
    r += 2
    put(dash, r, 1, "NBV حسب الإدارة (نشط)", font=BOLD)
    for dept in DEPTS:
        r += 1
        put(dash, r, 1, dept)
        put(dash, r, 2, f'=SUMIFS({R}!L{FIRST}:L{LAST},{R}!C{FIRST}:C{LAST},A{r},{R}!M{FIRST}:M{LAST},"نشط")', BLUE, MONEY)
        put(dash, r, 3, "SUMIFS من سجل الأصول")
    nbv_dept_first, nbv_dept_last = r - len(DEPTS) + 1, r

    # ---------- 7) فحوصات ----------
    # ---------- 7) إحلال وحركة (v2) ----------
    rep_ws = wb.create_sheet("إحلال وحركة")
    rh = ["الكود", "الأصل", "الإدارة", "NBV", "NBV %", "متبقي من العمر (شهر)",
          "الصيانة القادمة", "سبب الإحلال / الصيانة"]
    setup_sheet(rep_ws, [11, 34, 17, 15, 11, 18, 15, 44])
    title_row(rep_ws, "قائمة الإحلال والصيانة المستحقة وسجل نقل الأصول — v2", len(rh))
    for i, h in enumerate(rh, 1):
        rep_ws.cell(row=2, column=i, value=h)
    style_header(rep_ws, 2, len(rh))
    for i in range(FIRST, LAST + 1):
        put(rep_ws, i, 1, f"='سجل الأصول'!A{i}", BLUE)
        put(rep_ws, i, 2, f"='سجل الأصول'!B{i}", BLUE)
        put(rep_ws, i, 3, f"='سجل الأصول'!C{i}", BLUE)
        put(rep_ws, i, 4, f"=IF($A{i}=\"\",\"\",'سجل الأصول'!L{i})", BLUE, MONEY)
        put(rep_ws, i, 5, f"=IF($A{i}=\"\",\"\",IF('سجل الأصول'!F{i}=0,0,$D{i}/'سجل الأصول'!F{i}))", BLUE, PCT)
        put(rep_ws, i, 6, f"=IF($A{i}=\"\",\"\",MAX(0,ROUND('سجل الأصول'!H{i}*12,0)-'سجل الأصول'!J{i}))", BLUE, '0')
        put(rep_ws, i, 7, f"='سجل الأصول'!T{i}", BLUE, DATEF)
        put(rep_ws, i, 8, f'=IF($A{i}="","",IF(\'سجل الأصول\'!M{i}="مستبعد","مستبعد",IF(\'سجل الأصول\'!Q{i}<>"",\'سجل الأصول\'!Q{i},IF($F{i}<=ROUND(\'سجل الأصول\'!H{i}*12*0.2,0),"تجاوز 80% من العمر الإنتاجي",IF(AND($G{i}<>"",$G{i}<=EDATE(لوحة!$B$2,3)),"صيانة مستحقة خلال 3 شهور","")))))', BLUE)
    rep_ws.auto_filter.ref = f"A2:H{LAST}"
    hr = LAST + 3
    put(rep_ws, hr, 1, "سجل نقل الأصول بين الإدارات (إدخال أصفر)", font=BOLD)
    hh = ["التاريخ", "الكود", "من إدارة", "إلى إدارة", "ملاحظة"]
    for i, h in enumerate(hh, 1):
        rep_ws.cell(row=hr + 1, column=i, value=h)
    style_header(rep_ws, hr + 1, len(hh))
    put(rep_ws, hr + 2, 1, add_months(TODAY, -2), YELLOW, DATEF)
    put(rep_ws, hr + 2, 2, "FA-011", YELLOW)
    put(rep_ws, hr + 2, 3, "الإدارة", YELLOW)
    put(rep_ws, hr + 2, 4, "المبيعات", YELLOW)
    put(rep_ws, hr + 2, 5, "نقل تجريبي SAMPLE", YELLOW)
    for r in range(hr + 3, hr + 13):
        for c in range(1, 6):
            put(rep_ws, r, c, None, YELLOW, DATEF if c == 1 else None)

    chk = wb.create_sheet("فحوصات")
    setup_sheet(chk, [58, 20, 30], freeze="A2")
    title_row(chk, "الفحوصات الصفرية — يجب أن تكون كلها 0.00", 3)
    chk.cell(row=2, column=1, value="الفحص")
    chk.cell(row=2, column=2, value="الفرق")
    chk.cell(row=2, column=3, value="الحالة")
    style_header(chk, 2, 3)
    # dashboard KPI rows: r starts 4 header, kpis from row5: gross5 accum6 nbv7 annual8 gain9
    checks = [
        ("التكلفة الإجمالية − المجمع − NBV (نشط)", "=لوحة!B5-لوحة!B6-لوحة!B7"),
        ("مجموع NBV بالإدارات − إجمالي NBV", f"=SUM(لوحة!B{nbv_dept_first}:B{nbv_dept_last})-لوحة!B7"),
        ("مجموع انحراف بنود الموازنة − الانحراف الكلي",
         f"=SUM('موازنة مقابل فعلي'!E{BFIRST}:E{BLAST})-'موازنة مقابل فعلي'!E{btr}"),
        ("متحصلات الاستبعاد − NBV عند الاستبعاد − الربح/الخسارة",
         f'=SUMIFS({R}!O{FIRST}:O{LAST},{R}!M{FIRST}:M{LAST},"مستبعد")-SUMIFS({R}!L{FIRST}:L{LAST},{R}!M{FIRST}:M{LAST},"مستبعد")-SUM({R}!P{FIRST}:P{LAST})'),
        ("مجموع جداول الإهلاك − المبلغ القابل للإهلاك (كل الأصول)",
         f"='جداول الإهلاك'!{get_column_letter(3+YEARS)}{tr}-'جداول الإهلاك'!{get_column_letter(4+YEARS)}{tr}"),
        ("توقع الأساسي − (فعلي + موازنة متبقٍ × (1+تعديل الأساسي))",
         "='سيناريوهات توقع'!B13-('سيناريوهات توقع'!B6+'سيناريوهات توقع'!B8*(1+'سيناريوهات توقع'!B10))"),
    ]
    for j, (label, formula) in enumerate(checks):
        r = 3 + j
        put(chk, r, 1, label)
        put(chk, r, 2, formula, BLUE, MONEY)
        put(chk, r, 3, f'=IF(ROUND(B{r},2)=0,"✓ صفر","✗ فرق!")', BLUE)

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "AssetLedger — Fixed Assets, Budget & Forecast (SAMPLE)"
    wb.properties.description = "Fictional SAMPLE fixed-assets register, straight-line depreciation, disposals, budget vs actual and forecast scenarios."
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / "fixed-assets-budget-forecast.xlsx"
    print(build(out))
