#!/usr/bin/env python3
"""Build fixed-assets-budget-forecast.xlsx — SAMPLE fixed assets / budget / forecast.

Standalone openpyxl builder. Usage:
    python3 build_workbook.py [output.xlsx]

Yellow cells = inputs, blue cells = formulas. No macros, no external links.
version 3 (29/12/2026): home sheet first and guide last, depreciation methods
(straight / declining / declining-then-straight / none) with annual rate,
available-for-use date, opening accumulated depreciation, disposal type
(sell/write-off), insurance and physical-verification columns, register
movement sheet (opening + additions - disposal NBV - period depreciation =
closing), and budget commitments with remaining. Seed stays straight-line
SAMPLE so totals are unchanged. Seed data is fictional SAMPLE data; clear
yellow cells to use with real data. Dates are generated relative to the
build date so depreciation ages stay alive. Depreciation capped at the
depreciable amount so NBV never falls below salvage. Designed by
accountant Ahmed Ezzat Ahmed.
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
INS_MONTHS = [8, 1, 10, 2, 14, 5, 11, None, 7, -1, 16, None]
VER_MONTHS_AGO = [3, 14, 6, 20, 2, 5, 8, None, 4, 18, 1, None]
CONDITIONS = ["جيدة", "جيدة", "جيدة", "متوسطة", "جيدة", "جيدة", "جيدة",
              "متوسطة", "جيدة", "تحتاج صيانة", "جيدة", "متوسطة"]
COMMITTED_LAST = {"العمليات": 5000, "الإدارة": 3000, "المبيعات": 4000,
                  "تقنية المعلومات": 2000}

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
DATEF = 'dd/mm/yyyy'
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


def acc_formula(i, months_ref):
    """Accumulated depreciation at a month count, interpolating the
    method-aware schedule sheet; capped at the depreciable amount."""
    sch = "'جداول الإهلاك'"
    return (f"MIN(MAX(0,$F{i}-$G{i}),$X{i}"
            f"+IF(INT({months_ref}/12)=0,0,SUM(OFFSET({sch}!$C{i},0,0,1,"
            f"MIN(INT({months_ref}/12),12))))"
            f"+IF(INT({months_ref}/12)>=12,0,INDEX({sch}!$C{i}:$N{i},"
            f"INT({months_ref}/12)+1)*(MOD({months_ref},12)/12)))")


def home_link(ws, row):
    put(ws, row, 1, '=HYPERLINK("#الرئيسية!A1","عودة إلى الرئيسية")', font=BOLD)


def build(out_path):
    wb = Workbook()

    # ---------- 1) الرئيسية ----------
    ws = wb.active
    ws.title = "الرئيسية"
    setup_sheet(ws, [34, 80], freeze="A2")
    title_row(ws, "AssetLedger — الأصول الثابتة والموازنة وتوقع نهاية العام، الإصدار 3 — 29/12/2026 (بيانات SAMPLE)", 2)
    home_rows = [
        ("الغرض", "سجل أصول ثابتة وإهلاك واستبعاد بالبيع أو الشطب، وموازنة مقابل فعلي لكل إدارة وشهر، وتوقع لنهاية العام. البيانات تجريبية ومكتوب عليها SAMPLE. التواريخ خلايا تاريخ حقيقية بصيغة يوم/شهر/سنة، وشهور الموازنة بصيغة شهر/سنة."),
        ("القيمة الدفترية الصافية للأصول النشطة", "=لوحة!B7"),
        ("توقع نهاية العام — أساسي", "=لوحة!B18"),
        ("المبالغ الملتزم بها من الموازنة", "=لوحة!B28"),
        ("المتبقي من الموازنة", "=لوحة!B29"),
    ]
    r = 3
    for k, v in home_rows:
        put(ws, r, 1, k, font=BOLD)
        if isinstance(v, str) and v.startswith("="):
            put(ws, r, 2, v, BLUE, MONEY)
        else:
            put(ws, r, 2, v)
            ws.row_dimensions[r].height = 42
        r += 1
    r += 1
    put(ws, r, 1, "أوراق الملف", font=BOLD)
    r += 1
    for name in ["سجل الأصول", "جداول الإهلاك", "موازنة مقابل فعلي",
                 "سيناريوهات توقع", "لوحة", "الاستبدال ونقل الأصول", "مطابقة حركة الأصول",
                 "فحوصات", "شرح"]:
        put(ws, r, 1, f'=HYPERLINK("#\'{name}\'!A1","{name}")', font=BOLD)
        r += 1

    # ---------- 2) سجل الأصول ----------
    reg = wb.create_sheet("سجل الأصول")
    headers = ["الكود", "اسم الأصل", "الإدارة", "التصنيف", "تاريخ الشراء", "التكلفة", "قيمة الخردة في نهاية العمر",
               "العمر الإنتاجي (سنوات)", "قسط الإهلاك السنوي", "الشهور المنقضية", "مجمع الإهلاك", "القيمة الدفترية الصافية",
               "الحالة", "تاريخ الاستبعاد", "المتحصلات", "ربح/خسارة الاستبعاد", "تنبيه",
               "الموقع", "المسؤول عن العهدة", "تاريخ الصيانة القادمة",
               "طريقة الإهلاك", "نسبة الإهلاك %", "تاريخ الإتاحة للاستخدام", "مجمع الإهلاك الافتتاحي",
               "نوع الاستبعاد", "تاريخ انتهاء التأمين", "شركة التأمين", "رقم وثيقة التأمين",
               "تاريخ آخر جرد فعلي", "القائم بالجرد", "الحالة الفنية",
               "تاريخ بدء الإهلاك", "الشهور المنقضية في أول الفترة", "الشهور المنقضية في آخر الفترة",
               "مجمع الإهلاك في أول الفترة", "مجمع الإهلاك في آخر الفترة", "القيمة الدفترية في أول الفترة",
               "إضافات الفترة", "القيمة الدفترية للأصول المستبعدة", "إهلاك الفترة",
               "القيمة الدفترية في آخر الفترة"]
    setup_sheet(reg, [11, 34, 17, 15, 13, 14, 12, 11, 14, 12, 15, 15, 11, 14, 13, 17, 22, 18, 18, 15,
                      16, 13, 13, 14, 12, 13, 18, 15, 13, 15, 14,
                      13, 13, 13, 15, 15, 15, 14, 15, 15, 15])
    title_row(reg, "سجل الأصول الثابتة والاستبعادات — بيانات SAMPLE (الخلايا الصفراء للإدخال والزرقاء فيها معادلات، وأعمدة آخر الجدول تساعد في مطابقة حركة الأصول)", len(headers))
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
            put(reg, i, 21, "قسط ثابت", YELLOW)
            put(reg, i, 22, 0, YELLOW, '0.00')
            put(reg, i, 23, add_months(TODAY, -ago), YELLOW, DATEF)
            put(reg, i, 24, 0, YELLOW, MONEY)
            put(reg, i, 25, "بيع" if status == "مستبعد" else None, YELLOW)
            ins_m = INS_MONTHS[i - FIRST]
            put(reg, i, 26, add_months(TODAY, ins_m) if ins_m is not None else None, YELLOW, DATEF)
            put(reg, i, 27, "شركة تأمين (SAMPLE)" if ins_m is not None else None, YELLOW)
            put(reg, i, 28, f"POL-SAMPLE-{i - FIRST + 1:02d}" if ins_m is not None else None, YELLOW)
            ver_m = VER_MONTHS_AGO[i - FIRST]
            put(reg, i, 29, add_months(TODAY, -ver_m) if ver_m is not None else None, YELLOW, DATEF)
            put(reg, i, 30, "مسؤول جرد (SAMPLE)" if ver_m is not None else None, YELLOW)
            put(reg, i, 31, CONDITIONS[i - FIRST], YELLOW)
        else:
            for c in (1, 2, 3, 4, 5, 6, 7, 8, 13, 14, 15, 18, 19, 20,
                      21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31):
                put(reg, i, c, None, YELLOW, DATEF if c in (5, 14, 20, 23, 26, 29) else (MONEY if c in (6, 7, 15, 24) else None))
        put(reg, i, 9, f'=IF($A{i}="","",IF($U{i}="لا يهلك",0,INDEX(\'جداول الإهلاك\'!$C{i}:$N{i},MIN(MAX(1,INT($J{i}/12)+1),12))))', BLUE, MONEY)
        put(reg, i, 10, f'=IF($A{i}="","",MAX(0,(YEAR(IF(AND($M{i}="مستبعد",$N{i}<>""),$N{i},لوحة!$B$2))-YEAR($AF{i}))*12+MONTH(IF(AND($M{i}="مستبعد",$N{i}<>""),$N{i},لوحة!$B$2))-MONTH($AF{i})))', BLUE, '0')
        put(reg, i, 11, f'=IF($A{i}="","",{acc_formula(i, f"$J{i}")})', BLUE, MONEY)
        mv_from = "'مطابقة حركة الأصول'!$B$2"
        mv_to = "'مطابقة حركة الأصول'!$B$3"
        put(reg, i, 32, f'=IF($A{i}="","",IF($W{i}="",$E{i},$W{i}))', BLUE, DATEF)
        put(reg, i, 33, f'=IF($A{i}="","",MAX(0,(YEAR(EDATE({mv_from},-1))-YEAR($AF{i}))*12+MONTH(EDATE({mv_from},-1))-MONTH($AF{i})))', BLUE, '0')
        put(reg, i, 34, f'=IF($A{i}="","",MAX(0,(YEAR(IF(AND($M{i}="مستبعد",$N{i}<>"",$N{i}<={mv_to}),$N{i},{mv_to}))-YEAR($AF{i}))*12+MONTH(IF(AND($M{i}="مستبعد",$N{i}<>"",$N{i}<={mv_to}),$N{i},{mv_to}))-MONTH($AF{i})))', BLUE, '0')
        put(reg, i, 35, f'=IF($A{i}="","",{acc_formula(i, f"$AG{i}")})', BLUE, MONEY)
        put(reg, i, 36, f'=IF($A{i}="","",{acc_formula(i, f"$AH{i}")})', BLUE, MONEY)
        put(reg, i, 37, f'=IF(OR($A{i}="",$E{i}>={mv_from},AND($M{i}="مستبعد",$N{i}<{mv_from})),0,$F{i}-$AI{i})', BLUE, MONEY)
        put(reg, i, 38, f'=IF(AND($A{i}<>"",$E{i}>={mv_from},$E{i}<={mv_to}),$F{i}-$X{i},0)', BLUE, MONEY)
        put(reg, i, 39, f'=IF(AND($M{i}="مستبعد",$N{i}>={mv_from},$N{i}<={mv_to}),$F{i}-$AJ{i},0)', BLUE, MONEY)
        put(reg, i, 40, f'=IF(OR($A{i}="",$E{i}>{mv_to},AND($M{i}="مستبعد",$N{i}<{mv_from})),0,$AJ{i}-IF($E{i}>={mv_from},$X{i},$AI{i}))', BLUE, MONEY)
        put(reg, i, 41, f'=IF(OR($A{i}="",$E{i}>{mv_to},AND($M{i}="مستبعد",$N{i}<={mv_to})),0,$F{i}-$AJ{i})', BLUE, MONEY)
        put(reg, i, 12, f'=IF($A{i}="","",$F{i}-$K{i})', BLUE, MONEY)
        put(reg, i, 16, f'=IF($A{i}="","",IF($M{i}="مستبعد",$O{i}-$L{i},""))', BLUE, MONEY)
        put(reg, i, 17, f'=IF($A{i}="","",IF(AND($M{i}<>"مستبعد",$K{i}>=MAX(0,$F{i}-$G{i})-0.005,$F{i}>$G{i}),"مستهلك بالكامل وما زال في الخدمة",IF(AND($M{i}<>"مستبعد",$L{i}<=$F{i}*0.1),"قيمة دفترية منخفضة","")))', BLUE)
    reg.auto_filter.ref = f"A2:AE{LAST}"
    home_link(reg, LAST + 2)
    dv_dept = DataValidation(type="list", formula1='"' + ",".join(DEPTS) + '"', allow_blank=True)
    dv_cat = DataValidation(type="list", formula1='"' + ",".join(CATS) + '"', allow_blank=True)
    dv_status = DataValidation(type="list", formula1='"نشط,مستبعد"', allow_blank=True)
    dv_life = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
    dv_method = DataValidation(type="list", formula1='"قسط ثابت,متناقص,متناقص ثم ثابت,لا يهلك"', allow_blank=True)
    dv_rate = DataValidation(type="decimal", operator="between", formula1="0", formula2="100", allow_blank=True)
    dv_dtype = DataValidation(type="list", formula1='"بيع,شطب"', allow_blank=True)
    dv_cond = DataValidation(type="list", formula1='"جيدة,متوسطة,ضعيفة,تحتاج صيانة"', allow_blank=True)
    for dv, rng in ((dv_dept, f"C{FIRST}:C{LAST}"), (dv_cat, f"D{FIRST}:D{LAST}"),
                    (dv_status, f"M{FIRST}:M{LAST}"), (dv_life, f"H{FIRST}:H{LAST}"),
                    (dv_method, f"U{FIRST}:U{LAST}"), (dv_rate, f"V{FIRST}:V{LAST}"),
                    (dv_dtype, f"Y{FIRST}:Y{LAST}"), (dv_cond, f"AE{FIRST}:AE{LAST}")):
        reg.add_data_validation(dv)
        dv.add(rng)

    # ---------- 3) جداول الإهلاك ----------
    sch = wb.create_sheet("جداول الإهلاك")
    YEARS = 12
    setup_sheet(sch, [11, 34] + [13] * YEARS + [16, 16])
    title_row(sch, "جداول الإهلاك — قسط كل سنة حسب طريقة إهلاك كل أصل (لا يزيد المجمع على المبلغ القابل للإهلاك، وقسط السنة الأخيرة يكمل حتى قيمة الخردة) — بيانات SAMPLE", 2 + YEARS + 2)
    sch.cell(row=2, column=1, value="الكود")
    sch.cell(row=2, column=2, value="الأصل")
    for y in range(1, YEARS + 1):
        sch.cell(row=2, column=2 + y, value=f"سنة {y}")
    sch.cell(row=2, column=3 + YEARS, value="مجموع الجدول شامل الافتتاحي")
    sch.cell(row=2, column=4 + YEARS, value="إجمالي الجدول المتوقع")
    style_header(sch, 2, 4 + YEARS)
    for i in range(FIRST, LAST + 1):
        put(sch, i, 1, f"='سجل الأصول'!A{i}", BLUE)
        put(sch, i, 2, f"='سجل الأصول'!B{i}", BLUE)
        for y in range(1, YEARS + 1):
            prev = "0" if y == 1 else f"SUM($C{i}:{get_column_letter(1 + y)}{i})"
            pool = (f"MAX(0,'سجل الأصول'!$F{i}-'سجل الأصول'!$G{i}"
                    f"-'سجل الأصول'!$X{i}-({prev}))")
            nbv_start = f"('سجل الأصول'!$F{i}-'سجل الأصول'!$X{i}-({prev}))"
            straight = (f"(('سجل الأصول'!$F{i}-'سجل الأصول'!$G{i}"
                        f"-'سجل الأصول'!$X{i})/MAX(0.0001,'سجل الأصول'!$H{i}))")
            decl = f"({nbv_start}*'سجل الأصول'!$V{i}/100)"
            put(sch, i, 2 + y,
                f'=IF($A{i}="","",IF(\'سجل الأصول\'!$U{i}="لا يهلك",0,'
                f'IF({y}>=CEILING(\'سجل الأصول\'!$H{i},1),{pool},'
                f'MIN({pool},IF(\'سجل الأصول\'!$U{i}="متناقص",{decl},'
                f'IF(\'سجل الأصول\'!$U{i}="متناقص ثم ثابت",'
                f'MAX({decl},{pool}/MAX(0.0001,\'سجل الأصول\'!$H{i}-{y - 1})),'
                f'{straight}))))))',
                BLUE, MONEY)
        put(sch, i, 3 + YEARS, f'=IF($A{i}="","",SUM(C{i}:{get_column_letter(2+YEARS)}{i})+\'سجل الأصول\'!$X{i})', BLUE, MONEY)
        put(sch, i, 4 + YEARS, f'=IF($A{i}="","",IF(\'سجل الأصول\'!$U{i}="لا يهلك",\'سجل الأصول\'!$X{i},MAX(0,\'سجل الأصول\'!F{i}-\'سجل الأصول\'!G{i})))', BLUE, MONEY)
    tr = LAST + 1
    put(sch, tr, 2, "إجمالي كل سنة", font=BOLD)
    for y in range(1, YEARS + 1):
        col = get_column_letter(2 + y)
        put(sch, tr, 2 + y, f"=SUM({col}{FIRST}:{col}{LAST})", BLUE, MONEY, BOLD)
    put(sch, tr, 3 + YEARS, f"=SUM({get_column_letter(3+YEARS)}{FIRST}:{get_column_letter(3+YEARS)}{LAST})", BLUE, MONEY, BOLD)
    put(sch, tr, 4 + YEARS, f"=SUM({get_column_letter(4+YEARS)}{FIRST}:{get_column_letter(4+YEARS)}{LAST})", BLUE, MONEY, BOLD)
    sch.auto_filter.ref = f"A2:{get_column_letter(4+YEARS)}{LAST}"
    home_link(sch, tr + 2)

    # ---------- 4) موازنة مقابل فعلي ----------
    bud = wb.create_sheet("موازنة مقابل فعلي")
    bh = ["الإدارة", "الشهر", "الموازنة", "الفعلي", "الانحراف", "نسبة الانحراف %", "الحالة", "سبب الانحراف", "الشهر مقفل", "المبالغ الملتزم بها", "المتبقي"]
    setup_sheet(bud, [20, 14, 16, 16, 16, 13, 18, 30, 10, 16, 16])
    title_row(bud, "الموازنة مقابل الفعلي والمبالغ الملتزم بها لكل إدارة وشهر — بيانات SAMPLE (المتبقي = الموازنة − الفعلي − الملتزم به)", len(bh))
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
            put(bud, i, 2, ln[1], YELLOW, 'mm/yyyy')
            put(bud, i, 3, ln[2], YELLOW, MONEY)
            put(bud, i, 4, ln[3], YELLOW, MONEY)
            put(bud, i, 8, "سبب تجاوز تجريبي SAMPLE" if ln[3] > ln[2] else None, YELLOW)
            put(bud, i, 9, "لا", YELLOW)
            put(bud, i, 10, COMMITTED_LAST[ln[0]] if (i - BFIRST) % 6 == 5 else 0, YELLOW, MONEY)
        else:
            put(bud, i, 1, None, YELLOW)
            put(bud, i, 2, None, YELLOW, 'mm/yyyy')
            put(bud, i, 3, None, YELLOW, MONEY)
            put(bud, i, 4, None, YELLOW, MONEY)
            put(bud, i, 8, None, YELLOW)
            put(bud, i, 9, None, YELLOW)
            put(bud, i, 10, None, YELLOW, MONEY)
        put(bud, i, 5, f'=IF($A{i}="","",$D{i}-$C{i})', BLUE, MONEY)
        put(bud, i, 6, f'=IF($A{i}="","",IF($C{i}=0,0,$E{i}/$C{i}))', BLUE, PCT)
        put(bud, i, 7, f'=IF($A{i}="","",IF($E{i}>0,"تجاوز الموازنة","ضمن الموازنة"))', BLUE)
        put(bud, i, 11, f'=IF($A{i}="","",$C{i}-$D{i}-$J{i})', BLUE, MONEY)
    btr = BLAST + 1
    put(bud, btr, 1, "الإجمالي", font=BOLD)
    for c in (3, 4, 5, 10, 11):
        col = get_column_letter(c)
        put(bud, btr, c, f"=SUM({col}{BFIRST}:{col}{BLAST})", BLUE, MONEY, BOLD)
    home_link(bud, btr + 2)
    put(bud, btr, 6, f"=IF(C{btr}=0,0,E{btr}/C{btr})", BLUE, PCT, BOLD)
    bud.auto_filter.ref = f"A2:K{BLAST}"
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
    home_link(sc, 17)

    # ---------- 6) لوحة ----------
    dash = wb.create_sheet("لوحة")
    setup_sheet(dash, [42, 22, 55], freeze="A2")
    title_row(dash, "المؤشرات الرئيسية — AssetLedger (بيانات SAMPLE)", 3)
    put(dash, 2, 1, "حساب الإهلاك حتى تاريخ (إدخال)", font=BOLD)
    put(dash, 2, 2, TODAY, YELLOW, DATEF)
    put(dash, 2, 3, "غير هذا التاريخ فيتحدث مجمع الإهلاك والقيمة الدفترية في سجل الأصول.")
    R = f"'سجل الأصول'"
    kpis = [
        ("التكلفة الإجمالية للأصول النشطة", f'=SUMIFS({R}!F{FIRST}:F{LAST},{R}!M{FIRST}:M{LAST},"نشط")', MONEY),
        ("مجمع الإهلاك للأصول النشطة", f'=SUMIFS({R}!K{FIRST}:K{LAST},{R}!M{FIRST}:M{LAST},"نشط")', MONEY),
        ("القيمة الدفترية الصافية للأصول النشطة", f'=SUMIFS({R}!L{FIRST}:L{LAST},{R}!M{FIRST}:M{LAST},"نشط")', MONEY),
        ("قسط الإهلاك السنوي للأصول النشطة غير المستهلكة بالكامل", f'=SUMIFS({R}!I{FIRST}:I{LAST},{R}!M{FIRST}:M{LAST},"نشط",{R}!Q{FIRST}:Q{LAST},"<>مستهلك بالكامل وما زال في الخدمة")', MONEY),
        ("ربح أو خسارة الاستبعادات", f'=SUM({R}!P{FIRST}:P{LAST})', MONEY),
        ("عدد الأصول النشطة", f'=COUNTIFS({R}!M{FIRST}:M{LAST},"نشط")', '0'),
        ("عدد الأصول المستبعدة", f'=COUNTIFS({R}!M{FIRST}:M{LAST},"مستبعد")', '0'),
        ("عدد الأصول المستهلكة بالكامل وما زالت في الخدمة", f'=COUNTIFS({R}!Q{FIRST}:Q{LAST},"مستهلك بالكامل وما زال في الخدمة")', '0'),
        ("إجمالي الموازنة", f"='موازنة مقابل فعلي'!C{btr}", MONEY),
        ("إجمالي الفعلي", f"='موازنة مقابل فعلي'!D{btr}", MONEY),
        ("إجمالي الانحراف", f"='موازنة مقابل فعلي'!E{btr}", MONEY),
        ("عدد البنود التي تجاوزت الموازنة", f'=COUNTIFS(\'موازنة مقابل فعلي\'!G{BFIRST}:G{BLAST},"تجاوز الموازنة")', '0'),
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
        put(dash, r, 3, "معادلة حية من أوراق الملف — بيانات SAMPLE")
    # NBV by department via SUMIFS
    r += 2
    put(dash, r, 1, "القيمة الدفترية الصافية لكل إدارة (الأصول النشطة)", font=BOLD)
    for dept in DEPTS:
        r += 1
        put(dash, r, 1, dept)
        put(dash, r, 2, f'=SUMIFS({R}!L{FIRST}:L{LAST},{R}!C{FIRST}:C{LAST},A{r},{R}!M{FIRST}:M{LAST},"نشط")', BLUE, MONEY)
        put(dash, r, 3, "SUMIFS من سجل الأصول")
    nbv_dept_first, nbv_dept_last = r - len(DEPTS) + 1, r
    r += 2
    put(dash, r, 1, "المبالغ الملتزم بها والتأمين والجرد", font=BOLD)
    v3_kpis = [
        ("المبالغ الملتزم بها من الموازنة", f"='موازنة مقابل فعلي'!J{btr}", MONEY),
        ("المتبقي من الموازنة", f"='موازنة مقابل فعلي'!K{btr}", MONEY),
        ("عدد الأصول النشطة التي ينتهي تأمينها خلال 60 يوما",
         f'=COUNTIFS({R}!M{FIRST}:M{LAST},"نشط",{R}!Z{FIRST}:Z{LAST},">="&$B$2,{R}!Z{FIRST}:Z{LAST},"<="&($B$2+60))', '0'),
        ("عدد الأصول النشطة التي انتهى تأمينها",
         f'=COUNTIFS({R}!M{FIRST}:M{LAST},"نشط",{R}!Z{FIRST}:Z{LAST},"<"&$B$2,{R}!Z{FIRST}:Z{LAST},"<>")', '0'),
        ("عدد الأصول النشطة المتأخر جردها أكثر من 12 شهرا",
         f'=COUNTIFS({R}!M{FIRST}:M{LAST},"نشط",{R}!AC{FIRST}:AC{LAST},"=")+COUNTIFS({R}!M{FIRST}:M{LAST},"نشط",{R}!AC{FIRST}:AC{LAST},"<"&EDATE($B$2,-12))', '0'),
    ]
    for label, formula, fmt in v3_kpis:
        r += 1
        put(dash, r, 1, label, font=BOLD)
        put(dash, r, 2, formula, BLUE, fmt)
        put(dash, r, 3, "معادلة حية من سجل الأصول والموازنة — SAMPLE")
    home_link(dash, r + 2)

    # ---------- 7) فحوصات ----------
    # ---------- 7) إحلال وحركة (v2) ----------
    rep_ws = wb.create_sheet("الاستبدال ونقل الأصول")
    rh = ["الكود", "اسم الأصل", "الإدارة", "القيمة الدفترية الصافية", "القيمة الدفترية % من التكلفة", "المتبقي من العمر بالشهور",
          "تاريخ الصيانة القادمة", "أسباب الاستبدال أو الصيانة"]
    setup_sheet(rep_ws, [11, 34, 17, 15, 11, 18, 15, 44])
    title_row(rep_ws, "الأصول التي تحتاج إلى استبدال أو صيانة، وسجل نقل الأصول", len(rh))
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
    home_link(rep_ws, hr + 14)

    # ---------- حركة السجل (v3) ----------
    mv_ws = wb.create_sheet("مطابقة حركة الأصول")
    setup_sheet(mv_ws, [26, 16, 16, 16, 16, 16, 14], freeze="A6")
    title_row(mv_ws, "مطابقة حركة الأصول في الفترة (القيمة الدفترية في أول الفترة + الإضافات − المستبعد − إهلاك الفترة = القيمة الدفترية في آخر الفترة)", 7)
    put(mv_ws, 2, 1, "من تاريخ (إدخال)", font=BOLD)
    put(mv_ws, 2, 2, date(TODAY.year, 1, 1), YELLOW, DATEF)
    put(mv_ws, 2, 3, "غير تاريخي الفترة فيتحدث كل شيء من أعمدة المساعدة في سجل الأصول.")
    put(mv_ws, 3, 1, "إلى تاريخ (إدخال)", font=BOLD)
    put(mv_ws, 3, 2, TODAY, YELLOW, DATEF)
    mvh = ["التجميع حسب", "القيمة الدفترية في أول الفترة", "إضافات الفترة", "القيمة الدفترية للأصول المستبعدة", "إهلاك الفترة",
           "القيمة الدفترية في آخر الفترة", "فرق المطابقة"]
    for i, h in enumerate(mvh, 1):
        mv_ws.cell(row=5, column=i, value=h)
    style_header(mv_ws, 5, len(mvh))
    helper_cols = ["AK", "AL", "AM", "AN", "AO"]
    put(mv_ws, 6, 1, "الإجمالي", font=BOLD)
    for j, hc in enumerate(helper_cols):
        put(mv_ws, 6, 2 + j, f"=SUM({R}!{hc}{FIRST}:{hc}{LAST})", BLUE, MONEY, BOLD)
    put(mv_ws, 6, 7, "=B6+C6-D6-E6-F6", BLUE, MONEY, BOLD)
    mr = 7
    for dept in DEPTS:
        put(mv_ws, mr, 1, dept)
        for j, hc in enumerate(helper_cols):
            put(mv_ws, mr, 2 + j,
                f"=SUMIF({R}!C{FIRST}:C{LAST},$A{mr},{R}!{hc}{FIRST}:{hc}{LAST})",
                BLUE, MONEY)
        put(mv_ws, mr, 7, f"=B{mr}+C{mr}-D{mr}-E{mr}-F{mr}", BLUE, MONEY)
        mr += 1
    for cat in CATS:
        put(mv_ws, mr, 1, cat)
        for j, hc in enumerate(helper_cols):
            put(mv_ws, mr, 2 + j,
                f"=SUMIF({R}!D{FIRST}:D{LAST},$A{mr},{R}!{hc}{FIRST}:{hc}{LAST})",
                BLUE, MONEY)
        put(mv_ws, mr, 7, f"=B{mr}+C{mr}-D{mr}-E{mr}-F{mr}", BLUE, MONEY)
        mr += 1
    put(mv_ws, mr + 1, 1, "إضافات الفترة = التكلفة − مجمع الإهلاك الافتتاحي. التجميع حسب إدارة الأصل وتصنيفه الحاليين. فرق المطابقة يجب أن يكون 0.00 في كل صف.")
    home_link(mv_ws, mr + 3)

    chk = wb.create_sheet("فحوصات")
    setup_sheet(chk, [58, 20, 30], freeze="A2")
    title_row(chk, "فحوصات المطابقة — يجب أن تكون كلها 0.00", 3)
    chk.cell(row=2, column=1, value="الفحص")
    chk.cell(row=2, column=2, value="الفرق")
    chk.cell(row=2, column=3, value="الحالة")
    style_header(chk, 2, 3)
    # dashboard KPI rows: r starts 4 header, kpis from row5: gross5 accum6 nbv7 annual8 gain9
    checks = [
        ("التكلفة الإجمالية − مجمع الإهلاك − القيمة الدفترية الصافية (الأصول النشطة)", "=لوحة!B5-لوحة!B6-لوحة!B7"),
        ("مجموع القيمة الدفترية لكل الإدارات − إجمالي القيمة الدفترية", f"=SUM(لوحة!B{nbv_dept_first}:B{nbv_dept_last})-لوحة!B7"),
        ("مجموع انحراف بنود الموازنة − الانحراف الكلي",
         f"=SUM('موازنة مقابل فعلي'!E{BFIRST}:E{BLAST})-'موازنة مقابل فعلي'!E{btr}"),
        ("متحصلات الاستبعاد − القيمة الدفترية عند الاستبعاد − ربح أو خسارة الاستبعاد",
         f'=SUMIFS({R}!O{FIRST}:O{LAST},{R}!M{FIRST}:M{LAST},"مستبعد")-SUMIFS({R}!L{FIRST}:L{LAST},{R}!M{FIRST}:M{LAST},"مستبعد")-SUM({R}!P{FIRST}:P{LAST})'),
        ("مجموع جداول الإهلاك مع مجمع الإهلاك الافتتاحي − الإجمالي المتوقع (كل الأصول)",
         f"='جداول الإهلاك'!{get_column_letter(3+YEARS)}{tr}-'جداول الإهلاك'!{get_column_letter(4+YEARS)}{tr}"),
        ("التوقع الأساسي − (الفعلي + موازنة الشهور المتبقية × (1 + نسبة تعديل الأساسي))",
         "='سيناريوهات توقع'!B13-('سيناريوهات توقع'!B6+'سيناريوهات توقع'!B8*(1+'سيناريوهات توقع'!B10))"),
        ("مطابقة حركة الأصول: أول الفترة + الإضافات − المستبعد − إهلاك الفترة − آخر الفترة",
         "='مطابقة حركة الأصول'!G6"),
        ("متبقي الموازنة − (موازنة − فعلي − ملتزم به)",
         f"='موازنة مقابل فعلي'!K{btr}-('موازنة مقابل فعلي'!C{btr}-'موازنة مقابل فعلي'!D{btr}-'موازنة مقابل فعلي'!J{btr})"),
    ]
    for j, (label, formula) in enumerate(checks):
        r = 3 + j
        put(chk, r, 1, label)
        put(chk, r, 2, formula, BLUE, MONEY)
        put(chk, r, 3, f'=IF(ROUND(B{r},2)=0,"✓ صفر","✗ فرق!")', BLUE)
    home_link(chk, 13)

    # ---------- شرح (الدليل أخيرا) ----------
    ws = wb.create_sheet("شرح")
    setup_sheet(ws, [34, 95], freeze="A2")
    title_row(ws, "AssetLedger — الأصول الثابتة والموازنة وتوقع نهاية العام، الإصدار 3 — 29/12/2026 (بيانات SAMPLE)", 2)
    rows = [
        ("الغرض", "سجل أصول ثابتة وإهلاك واستبعاد بالبيع أو الشطب، وموازنة مقابل فعلي لكل إدارة وشهر، وتوقع لنهاية العام. البيانات تجريبية ومكتوب عليها SAMPLE. التواريخ خلايا تاريخ حقيقية بصيغة يوم/شهر/سنة، وشهور الموازنة بصيغة شهر/سنة."),
        ("الأصفر / الأزرق", "الخلايا الصفراء للإدخال، والزرقاء فيها معادلات حية. لا تعدل الخلايا الزرقاء يدويا."),
        ("الإهلاك", "القسط الثابت = (التكلفة − قيمة الخردة − مجمع الإهلاك الافتتاحي) ÷ العمر الإنتاجي. المتناقص = نسبة سنوية × القيمة الدفترية في أول السنة. المتناقص ثم الثابت = القسط الأكبر بين الطريقتين كل سنة. بدون إهلاك = صفر. يبدأ الإهلاك من تاريخ الإتاحة للاستخدام، ولا يزيد مجمع الإهلاك على المبلغ القابل للإهلاك، فلا تنزل القيمة الدفترية عن قيمة الخردة، وقسط السنة الأخيرة يكمل حتى قيمة الخردة. لا يحسب شهر الإتاحة نفسه، وللأصل المستبعد تتوقف الشهور عند شهر الاستبعاد."),
        ("الاستبعاد", "ربح أو خسارة الاستبعاد = متحصلات الاستبعاد − القيمة الدفترية في تاريخ الاستبعاد، ويظهر داخل سجل الأصول."),
        ("الانحراف", "الانحراف = الفعلي − الموازنة، ونسبة الانحراف = الانحراف ÷ الموازنة. الانحراف الموجب في المصروفات يعني تجاوز الموازنة."),
        ("التوقع", "توقع نهاية العام = الفعلي حتى تاريخه + موازنة الشهور المتبقية × (1 + نسبة تعديل السيناريو). موازنة الشهور المتبقية = متوسط الموازنة الشهري × عدد الشهور المتبقية. هذا افتراض واضح يمكنك تعديله."),
        ("تاريخ حساب الإهلاك", "في ورقة «لوحة» في الخلية B2. غير هذا التاريخ فيتحدث مجمع الإهلاك والقيمة الدفترية والتنبيهات."),
        ("بداية فترة جديدة", "انسخ الملف، وامسح الخلايا الصفراء فقط في سجل الأصول والموازنة، ثم ابدأ من جديد. الصفوف الاحتياطية جاهزة بالمعادلات."),
        ("ما لا يفعله هذا الملف", "نموذج لعرض الأعمال والتعليم ببيانات SAMPLE أعده محاسب، أحمد عزت أحمد، محاسب تقارير مالية ومطابقة إيرادات وأنظمة Excel، القاهرة وعن بعد. الإهلاك هنا محاسبي وليس لأغراض ضريبية، والملف لا يقوم بإقفال شهري كامل، ولا توجد فيه بيانات حقيقية."),
        ("فحوصات المطابقة", "في ورقة «فحوصات» ثمانية فروق يجب أن تكون كلها 0.00 دائما."),
        ("الإصدار 3", "ورقة الرئيسية أولا والدليل أخيرا. طرق الإهلاك: القسط الثابت، والمتناقص بنسبة سنوية من القيمة الدفترية في أول السنة، والمتناقص ثم الثابت الذي يأخذ القسط الأكبر كل سنة، وبدون إهلاك. يبدأ الإهلاك من تاريخ الإتاحة للاستخدام، ويوجد مجمع إهلاك افتتاحي للأصول الموجودة، ونوع استبعاد بالبيع أو الشطب، وأعمدة للتأمين والجرد الفعلي والحالة الفنية، وورقة مطابقة حركة الأصول، وعمود للمبالغ الملتزم بها والمتبقي في الموازنة. تطبيق الويب يبدأ فارغا لبياناتك الحقيقية، وفيه استيراد Excel وCSV ونسخة احتياطية ووضع ليلي، وبيانات SAMPLE فيه اختيارية."),
        ("مطابقة حركة الأصول", "في ورقة «مطابقة حركة الأصول»: القيمة الدفترية في أول الفترة + إضافات الفترة − القيمة الدفترية للأصول المستبعدة − إهلاك الفترة = القيمة الدفترية في آخر الفترة، وفرق المطابقة صفر، إجمالا ولكل إدارة وتصنيف. غير تاريخي الفترة في الأعلى فيتحدث كل شيء من أعمدة المساعدة في سجل الأصول."),
        ("المبالغ الملتزم بها", "في ورقة الموازنة: المبلغ الملتزم به شراء معتمد لم يصبح مصروفا فعليا بعد، والمتبقي من الموازنة = الموازنة − الفعلي − المبلغ الملتزم به."),
        ("التأمين والجرد", "المؤشرات الرئيسية تعد الأصول التي انتهى تأمينها أو ينتهي خلال ستين يوما، والأصول المتأخر جردها الفعلي أكثر من 12 شهرا، من أعمدة سجل الأصول."),
        ("قفل الشهر", "في ورقة الموازنة في عمود «الشهر مقفل» اكتب «نعم» بعد اعتماد الشهر تذكيرا بعدم تعديل بنوده. في تطبيق الويب يمنع القفل التعديل والاستيراد فعلا."),
    ]
    r = 3
    for k, v in rows:
        put(ws, r, 1, k, font=BOLD)
        put(ws, r, 2, v)
        ws.row_dimensions[r].height = 42
        r += 1

    home_link(ws, r + 1)

    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "AssetLedger — Fixed Assets, Budget & Forecast (SAMPLE)"
    wb.properties.description = "Fictional SAMPLE fixed-assets register, version 3: depreciation methods, available-for-use date, opening accumulated, sell/write-off disposals, insurance and verification, register movement, budget commitments, budget vs actual and forecast scenarios."
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / "fixed-assets-budget-forecast.xlsx"
    print(build(out))
