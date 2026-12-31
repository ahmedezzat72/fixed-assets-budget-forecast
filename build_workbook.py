#!/usr/bin/env python3
"""Build fixed-assets-budget-forecast.xlsx — SAMPLE fixed assets / budget / forecast.

Standalone openpyxl builder. Usage:
    python3 build_workbook.py [output.xlsx]

Yellow cells = inputs, blue cells = formulas. No macros, no external links.
version 4 (31/12/2026): English workbook, Home first, detail sheets before Summary, Guide last, navy/teal identity, depreciation methods
(straight / declining / declining-then-straight / none) with annual rate,
available-for-use date, opening accumulated depreciation, disposal type
(sell/write-off), insurance and physical-verification columns, register
movement, budget commitments, components and major overhauls, CWIP ageing
and capitalisation, capex approval requests, and management impairment
reviews (estimate only, never posted). Seed stays straight-line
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
    ("FA-001", "Semi-automatic packing line (SAMPLE)", "Operations", "Machinery", 480000, 24000, 10, 30, "Active", None, 0),
    ("FA-002", "Forklift (SAMPLE)", "Operations", "Handling equipment", 320000, 32000, 8, 50, "Active", None, 0),
    ("FA-003", "Central air conditioning (SAMPLE)", "Management", "Fixtures", 180000, 9000, 10, 72, "Active", None, 0),
    ("FA-004", "Office furniture (SAMPLE)", "Management", "Furniture", 95000, 5000, 7, 90, "Active", None, 0),
    ("FA-005", "Servers and network (SAMPLE)", "IT", "Tech equipment", 210000, 10000, 5, 36, "Active", None, 0),
    ("FA-006", "Laptops - 10 units (SAMPLE)", "IT", "Tech equipment", 260000, 13000, 4, 30, "Active", None, 0),
    ("FA-007", "Delivery van (SAMPLE)", "Sales", "Vehicles", 650000, 65000, 6, 24, "Active", None, 0),
    ("FA-008", "Sales car (SAMPLE)", "Sales", "Vehicles", 420000, 42000, 6, 66, "Disposed", 6, 120000),
    ("FA-009", "Generator (SAMPLE)", "Operations", "Machinery", 390000, 19500, 12, 18, "Active", None, 0),
    ("FA-010", "Cameras and attendance system (SAMPLE)", "Management", "Tech equipment", 75000, 3750, 5, 58, "Active", None, 0),
    ("FA-011", "Industrial printer (SAMPLE)", "Sales", "Machinery", 140000, 7000, 7, 12, "Active", None, 0),
    ("FA-012", "Showroom furniture (SAMPLE)", "Sales", "Furniture", 110000, 5500, 8, 40, "Disposed", 3, 55000),
]

PLAN = {
    "Operations": {"b": [180, 185, 185, 190, 190, 195], "a": [172, 191, 178, 203, 186, 198]},
    "Management": {"b": [92, 92, 95, 95, 98, 98], "a": [88, 97, 91, 93, 102, 96]},
    "Sales": {"b": [125, 128, 130, 132, 135, 138], "a": [118, 121, 139, 127, 142, 131]},
    "IT": {"b": [68, 70, 70, 72, 74, 76], "a": [71, 66, 78, 69, 73, 82]},
}
DEPTS = list(PLAN.keys())
CATS = ["Machinery", "Handling equipment", "Fixtures", "Furniture", "Tech equipment", "Vehicles"]
INS_MONTHS = [8, 1, 10, 2, 14, 5, 11, None, 7, -1, 16, None]
VER_MONTHS_AGO = [3, 14, 6, 20, 2, 5, 8, None, 4, 18, 1, None]
CONDITIONS = ["Good", "Good", "Good", "Fair", "Good", "Good", "Good",
              "Fair", "Good", "Needs maintenance", "Good", "Fair"]
COMMITTED_LAST = {"Operations": 5000, "Management": 3000, "Sales": 4000,
                  "IT": 2000}

EMERALD = "123F48"
EMERALD2 = "17505A"
BRASS = "2A9D8F"
IVORY = "EDF5F3"
YELLOW = PatternFill("solid", fgColor="FFF3B0")   # input
BLUE = PatternFill("solid", fgColor="DCEBF7")     # formula
HDR_FILL = PatternFill("solid", fgColor=EMERALD)
TITLE_FILL = PatternFill("solid", fgColor=EMERALD2)
THIN = Side(style="thin", color="B9D2CC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HDR_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=15)
BOLD = Font(name="Calibri", bold=True, size=11)
NORMAL = Font(name="Calibri", size=11)
MONEY = '#,##0.00'
PCT = '0.00%'
DATEF = 'dd/mm/yyyy'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="left", vertical="center", wrap_text=True)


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
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30


def setup_sheet(ws, widths, freeze="A3"):
    ws.sheet_view.rightToLeft = False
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
    sch = "'Depreciation Schedules'"
    return (f"MIN(MAX(0,$F{i}-$G{i}),$X{i}"
            f"+IF(INT({months_ref}/12)=0,0,SUM(OFFSET({sch}!$C{i},0,0,1,"
            f"MIN(INT({months_ref}/12),12))))"
            f"+IF(INT({months_ref}/12)>=12,0,INDEX({sch}!$C{i}:$N{i},"
            f"INT({months_ref}/12)+1)*(MOD({months_ref},12)/12)))")


def home_link(ws, row):
    put(ws, row, 1, '=HYPERLINK("#Home!A1","Back to Home")', font=BOLD)


def build(out_path):
    wb = Workbook()

    # ---------- 1) Home ----------
    ws = wb.active
    ws.title = "Home"
    setup_sheet(ws, [34, 80], freeze="A2")
    title_row(ws, "AssetLedger - Fixed Assets, Budget and Forecast, version 4 - 31/12/2026 (SAMPLE data)", 2)
    home_rows = [
        ("Purpose", "Fixed asset register with depreciation, sell/write-off disposals, components and overhauls, CWIP, capex approvals, management impairment reviews, budget vs actual by department and month, and year-end forecast. Fictional SAMPLE data. Dates are real date cells dd/mm/yyyy; budget months mm/yyyy."),
        ("Net book value of active assets", "=Summary!B7"),
        ("Year-end forecast - base", "=Summary!B18"),
        ("Budget commitments", "=Summary!B28"),
        ("Budget remaining", "=Summary!B29"),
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
    put(ws, r, 1, "Workbook sheets", font=BOLD)
    r += 1
    for name in ["Assets", "Depreciation Schedules", "Budget vs Actual",
                 "Forecast Scenarios", "Components", "CWIP", "Capex Requests",
                 "Impairment Reviews", "Replacement and Transfers", "Register Movement",
                 "Summary", "Checks", "Guide"]:
        put(ws, r, 1, f'=HYPERLINK("#\'{name}\'!A1","{name}")', font=BOLD)
        r += 1

    # ---------- 2) Assets ----------
    reg = wb.create_sheet("Assets")
    headers = ["Code", "Asset name", "Management", "Category", "Purchase date", "Cost", "Salvage value",
               "Useful life (years)", "Annual depreciation", "Months elapsed", "Accumulated depreciation", "Net book value",
               "Status", "Disposal date", "Proceeds", "Gain/loss on disposal", "Alert",
               "Location", "Custodian", "Next maintenance",
               "Depreciation method", "Depreciation rate %", "Available-for-use date", "Opening accumulated",
               "Disposal type", "Insurance expiry", "Insurer", "Policy number",
               "Last physical verification", "Verifier", "Condition",
               "Depreciation start", "Months elapsed at period start", "Months elapsed at period end",
               "Accumulated at period start", "Accumulated at period end", "Opening NBV",
               "Period additions", "Disposal NBV", "Period depreciation",
               "Closing NBV"]
    setup_sheet(reg, [11, 34, 17, 15, 13, 14, 12, 11, 14, 12, 15, 15, 11, 14, 13, 17, 22, 18, 18, 15,
                      16, 13, 13, 14, 12, 13, 18, 15, 13, 15, 14,
                      13, 13, 13, 15, 15, 15, 14, 15, 15, 15])
    title_row(reg, "Fixed assets and disposals - SAMPLE data (yellow inputs, blue formulas; trailing helper columns feed Register Movement)", len(headers))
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
            put(reg, i, 15, proceeds if status == "Disposed" else None, YELLOW, MONEY)
            put(reg, i, 18, dept + " (SAMPLE)", YELLOW)
            put(reg, i, 19, "Custodian (SAMPLE)", YELLOW)
            put(reg, i, 20, add_months(TODAY, [8, 1, 10, 2, 14, 5, 11, 0, 7, 1, 16, 0][i - FIRST]) if status != "Disposed" else None, YELLOW, DATEF)
            put(reg, i, 21, "Straight", YELLOW)
            put(reg, i, 22, 0, YELLOW, '0.00')
            put(reg, i, 23, add_months(TODAY, -ago), YELLOW, DATEF)
            put(reg, i, 24, 0, YELLOW, MONEY)
            put(reg, i, 25, "Sell" if status == "Disposed" else None, YELLOW)
            ins_m = INS_MONTHS[i - FIRST]
            put(reg, i, 26, add_months(TODAY, ins_m) if ins_m is not None else None, YELLOW, DATEF)
            put(reg, i, 27, "Insurer (SAMPLE)" if ins_m is not None else None, YELLOW)
            put(reg, i, 28, f"POL-SAMPLE-{i - FIRST + 1:02d}" if ins_m is not None else None, YELLOW)
            ver_m = VER_MONTHS_AGO[i - FIRST]
            put(reg, i, 29, add_months(TODAY, -ver_m) if ver_m is not None else None, YELLOW, DATEF)
            put(reg, i, 30, "Verifier (SAMPLE)" if ver_m is not None else None, YELLOW)
            put(reg, i, 31, CONDITIONS[i - FIRST], YELLOW)
        else:
            for c in (1, 2, 3, 4, 5, 6, 7, 8, 13, 14, 15, 18, 19, 20,
                      21, 22, 23, 24, 25, 26, 27, 28, 29, 30, 31):
                put(reg, i, c, None, YELLOW, DATEF if c in (5, 14, 20, 23, 26, 29) else (MONEY if c in (6, 7, 15, 24) else None))
        put(reg, i, 9, f'=IF($A{i}="","",IF($U{i}="None",0,INDEX(\'Depreciation Schedules\'!$C{i}:$N{i},MIN(MAX(1,INT($J{i}/12)+1),12))))', BLUE, MONEY)
        put(reg, i, 10, f'=IF($A{i}="","",MAX(0,(YEAR(IF(AND($M{i}="Disposed",$N{i}<>""),$N{i},Summary!$B$2))-YEAR($AF{i}))*12+MONTH(IF(AND($M{i}="Disposed",$N{i}<>""),$N{i},Summary!$B$2))-MONTH($AF{i})))', BLUE, '0')
        put(reg, i, 11, f'=IF($A{i}="","",{acc_formula(i, f"$J{i}")})', BLUE, MONEY)
        mv_from = "'Register Movement'!$B$2"
        mv_to = "'Register Movement'!$B$3"
        put(reg, i, 32, f'=IF($A{i}="","",IF($W{i}="",$E{i},$W{i}))', BLUE, DATEF)
        put(reg, i, 33, f'=IF($A{i}="","",MAX(0,(YEAR(EDATE({mv_from},-1))-YEAR($AF{i}))*12+MONTH(EDATE({mv_from},-1))-MONTH($AF{i})))', BLUE, '0')
        put(reg, i, 34, f'=IF($A{i}="","",MAX(0,(YEAR(IF(AND($M{i}="Disposed",$N{i}<>"",$N{i}<={mv_to}),$N{i},{mv_to}))-YEAR($AF{i}))*12+MONTH(IF(AND($M{i}="Disposed",$N{i}<>"",$N{i}<={mv_to}),$N{i},{mv_to}))-MONTH($AF{i})))', BLUE, '0')
        put(reg, i, 35, f'=IF($A{i}="","",{acc_formula(i, f"$AG{i}")})', BLUE, MONEY)
        put(reg, i, 36, f'=IF($A{i}="","",{acc_formula(i, f"$AH{i}")})', BLUE, MONEY)
        put(reg, i, 37, f'=IF(OR($A{i}="",$E{i}>={mv_from},AND($M{i}="Disposed",$N{i}<{mv_from})),0,$F{i}-$AI{i})', BLUE, MONEY)
        put(reg, i, 38, f'=IF(AND($A{i}<>"",$E{i}>={mv_from},$E{i}<={mv_to}),$F{i}-$X{i},0)', BLUE, MONEY)
        put(reg, i, 39, f'=IF(AND($M{i}="Disposed",$N{i}>={mv_from},$N{i}<={mv_to}),$F{i}-$AJ{i},0)', BLUE, MONEY)
        put(reg, i, 40, f'=IF(OR($A{i}="",$E{i}>{mv_to},AND($M{i}="Disposed",$N{i}<{mv_from})),0,$AJ{i}-IF($E{i}>={mv_from},$X{i},$AI{i}))', BLUE, MONEY)
        put(reg, i, 41, f'=IF(OR($A{i}="",$E{i}>{mv_to},AND($M{i}="Disposed",$N{i}<={mv_to})),0,$F{i}-$AJ{i})', BLUE, MONEY)
        put(reg, i, 12, f'=IF($A{i}="","",$F{i}-$K{i})', BLUE, MONEY)
        put(reg, i, 16, f'=IF($A{i}="","",IF($M{i}="Disposed",$O{i}-$L{i},""))', BLUE, MONEY)
        put(reg, i, 17, f'=IF($A{i}="","",IF(AND($M{i}<>"Disposed",$K{i}>=MAX(0,$F{i}-$G{i})-0.005,$F{i}>$G{i}),"Fully depreciated, still in use",IF(AND($M{i}<>"Disposed",$L{i}<=$F{i}*0.1),"Low NBV","")))', BLUE)
    reg.auto_filter.ref = f"A2:AE{LAST}"
    home_link(reg, LAST + 2)
    dv_dept = DataValidation(type="list", formula1='"' + ",".join(DEPTS) + '"', allow_blank=True)
    dv_cat = DataValidation(type="list", formula1='"' + ",".join(CATS) + '"', allow_blank=True)
    dv_status = DataValidation(type="list", formula1='"Active,Disposed"', allow_blank=True)
    dv_life = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
    dv_method = DataValidation(type="list", formula1='"Straight,Declining,Declining then straight,None"', allow_blank=True)
    dv_rate = DataValidation(type="decimal", operator="between", formula1="0", formula2="100", allow_blank=True)
    dv_dtype = DataValidation(type="list", formula1='"Sell,Write-off"', allow_blank=True)
    dv_cond = DataValidation(type="list", formula1='"Good,Fair,Poor,Needs maintenance"', allow_blank=True)
    for dv, rng in ((dv_dept, f"C{FIRST}:C{LAST}"), (dv_cat, f"D{FIRST}:D{LAST}"),
                    (dv_status, f"M{FIRST}:M{LAST}"), (dv_life, f"H{FIRST}:H{LAST}"),
                    (dv_method, f"U{FIRST}:U{LAST}"), (dv_rate, f"V{FIRST}:V{LAST}"),
                    (dv_dtype, f"Y{FIRST}:Y{LAST}"), (dv_cond, f"AE{FIRST}:AE{LAST}")):
        reg.add_data_validation(dv)
        dv.add(rng)

    # ---------- 3) Depreciation Schedules ----------
    sch = wb.create_sheet("Depreciation Schedules")
    YEARS = 12
    setup_sheet(sch, [11, 34] + [13] * YEARS + [16, 16])
    title_row(sch, "Depreciation schedules - annual charge by method (capped at depreciable amount, final year plugs to salvage) - SAMPLE data", 2 + YEARS + 2)
    sch.cell(row=2, column=1, value="Code")
    sch.cell(row=2, column=2, value="Asset")
    for y in range(1, YEARS + 1):
        sch.cell(row=2, column=2 + y, value=f"Year {y}")
    sch.cell(row=2, column=3 + YEARS, value="Schedule total incl. opening")
    sch.cell(row=2, column=4 + YEARS, value="Expected schedule total")
    style_header(sch, 2, 4 + YEARS)
    for i in range(FIRST, LAST + 1):
        put(sch, i, 1, f"='Assets'!A{i}", BLUE)
        put(sch, i, 2, f"='Assets'!B{i}", BLUE)
        for y in range(1, YEARS + 1):
            prev = "0" if y == 1 else f"SUM($C{i}:{get_column_letter(1 + y)}{i})"
            pool = (f"MAX(0,'Assets'!$F{i}-'Assets'!$G{i}"
                    f"-'Assets'!$X{i}-({prev}))")
            nbv_start = f"('Assets'!$F{i}-'Assets'!$X{i}-({prev}))"
            straight = (f"(('Assets'!$F{i}-'Assets'!$G{i}"
                        f"-'Assets'!$X{i})/MAX(0.0001,'Assets'!$H{i}))")
            decl = f"({nbv_start}*'Assets'!$V{i}/100)"
            put(sch, i, 2 + y,
                f'=IF($A{i}="","",IF(\'Assets\'!$U{i}="None",0,'
                f'IF({y}>=CEILING(\'Assets\'!$H{i},1),{pool},'
                f'MIN({pool},IF(\'Assets\'!$U{i}="Declining",{decl},'
                f'IF(\'Assets\'!$U{i}="Declining then straight",'
                f'MAX({decl},{pool}/MAX(0.0001,\'Assets\'!$H{i}-{y - 1})),'
                f'{straight}))))))',
                BLUE, MONEY)
        put(sch, i, 3 + YEARS, f'=IF($A{i}="","",SUM(C{i}:{get_column_letter(2+YEARS)}{i})+\'Assets\'!$X{i})', BLUE, MONEY)
        put(sch, i, 4 + YEARS, f'=IF($A{i}="","",IF(\'Assets\'!$U{i}="None",\'Assets\'!$X{i},MAX(0,\'Assets\'!F{i}-\'Assets\'!G{i})))', BLUE, MONEY)
    tr = LAST + 1
    put(sch, tr, 2, "Total per year", font=BOLD)
    for y in range(1, YEARS + 1):
        col = get_column_letter(2 + y)
        put(sch, tr, 2 + y, f"=SUM({col}{FIRST}:{col}{LAST})", BLUE, MONEY, BOLD)
    put(sch, tr, 3 + YEARS, f"=SUM({get_column_letter(3+YEARS)}{FIRST}:{get_column_letter(3+YEARS)}{LAST})", BLUE, MONEY, BOLD)
    put(sch, tr, 4 + YEARS, f"=SUM({get_column_letter(4+YEARS)}{FIRST}:{get_column_letter(4+YEARS)}{LAST})", BLUE, MONEY, BOLD)
    sch.auto_filter.ref = f"A2:{get_column_letter(4+YEARS)}{LAST}"
    home_link(sch, tr + 2)

    # ---------- 4) Budget vs Actual ----------
    bud = wb.create_sheet("Budget vs Actual")
    bh = ["Management", "Month", "Budget", "Actual", "Variance", "Variance %", "Status", "Variance reason", "Month locked", "Committed", "Remaining"]
    setup_sheet(bud, [20, 14, 16, 16, 16, 13, 18, 30, 10, 16, 16])
    title_row(bud, "Budget vs actual and commitments by department and month - SAMPLE data (remaining = budget - actual - committed)", len(bh))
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
            put(bud, i, 8, "SAMPLE overrun reason" if ln[3] > ln[2] else None, YELLOW)
            put(bud, i, 9, "No", YELLOW)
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
        put(bud, i, 7, f'=IF($A{i}="","",IF($E{i}>0,"Over budget","Within budget"))', BLUE)
        put(bud, i, 11, f'=IF($A{i}="","",$C{i}-$D{i}-$J{i})', BLUE, MONEY)
    btr = BLAST + 1
    put(bud, btr, 1, "Total", font=BOLD)
    for c in (3, 4, 5, 10, 11):
        col = get_column_letter(c)
        put(bud, btr, c, f"=SUM({col}{BFIRST}:{col}{BLAST})", BLUE, MONEY, BOLD)
    home_link(bud, btr + 2)
    put(bud, btr, 6, f"=IF(C{btr}=0,0,E{btr}/C{btr})", BLUE, PCT, BOLD)
    bud.auto_filter.ref = f"A2:K{BLAST}"
    dv_bdept = DataValidation(type="list", formula1='"' + ",".join(DEPTS) + '"', allow_blank=True)
    bud.add_data_validation(dv_bdept)
    dv_bdept.add(f"A{BFIRST}:A{BLAST}")
    dv_lock = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    bud.add_data_validation(dv_lock)
    dv_lock.add(f"I{BFIRST}:I{BLAST}")

    # ---------- 5) Forecast Scenarios ----------
    sc = wb.create_sheet("Forecast Scenarios")
    setup_sheet(sc, [38, 20, 62], freeze="A2")
    title_row(sc, "Year-end expense forecast scenarios - SAMPLE", 3)
    sc.cell(row=2, column=1, value="Item")
    sc.cell(row=2, column=2, value="Value")
    sc.cell(row=2, column=3, value="Note")
    style_header(sc, 2, 3)
    sc_rows = [
        ("Elapsed budget months", 6, YELLOW, '0', "Number of budget months shown (assumption)."),
        ("Remaining forecast months", 6, YELLOW, '0', "Editable."),
        ("Elapsed budget total", f"='Budget vs Actual'!C{btr}", BLUE, MONEY, "From the Budget vs Actual sheet."),
        ("Actual to date", f"='Budget vs Actual'!D{btr}", BLUE, MONEY, "From the Budget vs Actual sheet."),
        ("Average monthly budget", "=IF(B3=0,0,B5/B3)", BLUE, MONEY, "Budget total / elapsed months."),
        ("Remaining-months budget", "=B7*B4", BLUE, MONEY, "Monthly average x remaining months."),
        ("Conservative adjustment %", 0.06, YELLOW, PCT, "Higher expense = cautious for costs."),
        ("Base adjustment %", 0.0, YELLOW, PCT, ""),
        ("Optimistic adjustment %", -0.04, YELLOW, PCT, "Expected savings."),
        ("Conservative forecast", "=B6+B8*(1+B9)", BLUE, MONEY, "Actual + remaining x (1+adjustment)."),
        ("Base forecast", "=B6+B8*(1+B10)", BLUE, MONEY, "Actual + remaining x (1+adjustment)."),
        ("Optimistic forecast", "=B6+B8*(1+B11)", BLUE, MONEY, "Actual + remaining x (1+adjustment)."),
    ]
    for j, (label, val, fill, fmt, note) in enumerate(sc_rows):
        r = 3 + j
        put(sc, r, 1, label, font=BOLD if r >= 12 else NORMAL)
        put(sc, r, 2, val, fill, fmt)
        put(sc, r, 3, note)
    home_link(sc, 17)

    # ---------- 6) Summary ----------
    # ---------- v4 detail sheets: Components / CWIP / Capex / Impairment ----------
    comp_ws = wb.create_sheet("Components")
    ch = ["Code", "Component", "Parent asset", "Type", "Start date", "Cost", "Life (years)",
          "Status", "Replaced date", "Derecognised NBV", "New cost", "Months elapsed",
          "Accumulated", "Component NBV", "Next due", "Alert"]
    setup_sheet(comp_ws, [12, 36, 13, 16, 13, 14, 11, 13, 13, 16, 13, 13, 15, 15, 13, 26])
    title_row(comp_ws, "Components and major overhauls - SAMPLE data (tracking only; does not change parent asset NBV)", len(ch))
    for i, h in enumerate(ch, 1):
        comp_ws.cell(row=2, column=i, value=h)
    style_header(comp_ws, 2, len(ch))
    comp_seed = [
        ("CMP-001", "Packing line motor (SAMPLE)", "FA-001", "Physical", -30, 120000, 5, "Active", None, 0, 0),
        ("CMP-002", "Generator major overhaul (SAMPLE)", "FA-009", "Overhaul", -18, 60000, 4, "Active", None, 0, 0),
        ("CMP-003", "Old air-conditioning compressor (SAMPLE)", "FA-003", "Physical", -60, 45000, 6, "Replaced", -6, 9000, 58000),
        ("CMP-004", "New air-conditioning compressor (SAMPLE)", "FA-003", "Physical", -6, 58000, 6, "Active", None, 0, 0),
    ]
    CFIRST, CLAST = 3, 14
    for i in range(CFIRST, CLAST + 1):
        row = comp_seed[i - CFIRST] if i - CFIRST < len(comp_seed) else None
        if row:
            code, name, parent, typ, ago, cost, life, status, rep_ago, derecog, new_cost = row
            put(comp_ws, i, 1, code, YELLOW); put(comp_ws, i, 2, name, YELLOW)
            put(comp_ws, i, 3, parent, YELLOW); put(comp_ws, i, 4, typ, YELLOW)
            put(comp_ws, i, 5, add_months(TODAY, ago), YELLOW, DATEF)
            put(comp_ws, i, 6, cost, YELLOW, MONEY); put(comp_ws, i, 7, life, YELLOW, '0.0')
            put(comp_ws, i, 8, status, YELLOW)
            put(comp_ws, i, 9, add_months(TODAY, rep_ago) if rep_ago is not None else None, YELLOW, DATEF)
            put(comp_ws, i, 10, derecog, YELLOW, MONEY); put(comp_ws, i, 11, new_cost, YELLOW, MONEY)
        else:
            for c in range(1, 12):
                put(comp_ws, i, c, None, YELLOW, DATEF if c in (5, 9) else (MONEY if c in (6, 10, 11) else None))
        put(comp_ws, i, 12, f'=IF($A{i}="","",MAX(0,(YEAR(Summary!$B$2)-YEAR($E{i}))*12+MONTH(Summary!$B$2)-MONTH($E{i})))', BLUE, '0')
        put(comp_ws, i, 13, f'=IF($A{i}="","",IF($H{i}="Replaced",MAX(0,$F{i}-$J{i}),MIN($F{i},$F{i}/MAX(0.0001,$G{i})*$L{i}/12)))', BLUE, MONEY)
        put(comp_ws, i, 14, f'=IF($A{i}="","",IF($H{i}="Replaced",0,$F{i}-$M{i}))', BLUE, MONEY)
        put(comp_ws, i, 15, f'=IF($A{i}="","",EDATE($E{i},ROUND($G{i}*12,0)))', BLUE, DATEF)
        put(comp_ws, i, 16, f'=IF($A{i}="","",IF($H{i}="Replaced","Replaced",IF($O{i}<Summary!$B$2,"Overdue for replacement/overhaul",IF($O{i}<=EDATE(Summary!$B$2,6),"Due within 6 months",""))))', BLUE)
    ctr = CLAST + 1
    put(comp_ws, ctr, 1, "Totals (active)", font=BOLD)
    put(comp_ws, ctr, 6, f'=SUMIF($H{CFIRST}:$H{CLAST},"Active",$F{CFIRST}:$F{CLAST})', BLUE, MONEY, BOLD)
    put(comp_ws, ctr, 13, f'=SUMIF($H{CFIRST}:$H{CLAST},"Active",$M{CFIRST}:$M{CLAST})', BLUE, MONEY, BOLD)
    put(comp_ws, ctr, 14, f'=SUMIF($H{CFIRST}:$H{CLAST},"Active",$N{CFIRST}:$N{CLAST})', BLUE, MONEY, BOLD)
    comp_ws.auto_filter.ref = f"A2:P{CLAST}"
    dv = DataValidation(type="list", formula1='"Physical,Overhaul,Inspection"', allow_blank=True)
    comp_ws.add_data_validation(dv); dv.add(f"D{CFIRST}:D{CLAST}")
    dv = DataValidation(type="list", formula1='"Active,Replaced"', allow_blank=True)
    comp_ws.add_data_validation(dv); dv.add(f"H{CFIRST}:H{CLAST}")
    home_link(comp_ws, ctr + 2)

    cwip_ws = wb.create_sheet("CWIP")
    wh = ["Code", "Project", "Department", "Start date", "Expected ready date", "Budget",
          "Accumulated cost", "Capitalised", "Written off", "Remaining", "Age (months)",
          "Ageing bucket", "Status", "Linked asset", "Owner", "Delay reason", "Alert"]
    setup_sheet(cwip_ws, [12, 38, 15, 13, 15, 14, 16, 14, 13, 14, 12, 18, 20, 13, 20, 26, 28])
    title_row(cwip_ws, "Capital work in progress (CWIP) ageing and capitalisation - SAMPLE data (remaining = accumulated - capitalised - written off)", len(wh))
    for i, h in enumerate(wh, 1):
        cwip_ws.cell(row=2, column=i, value=h)
    style_header(cwip_ws, 2, len(wh))
    cwip_seed = [
        ("CWIP-001", "New packing line under installation (SAMPLE)", "Operations", -14, 2, 900000, 640000, 0, 0, "In progress", "", "Project owner (SAMPLE)", "Awaiting trial run"),
        ("CWIP-002", "New branch fit-out (SAMPLE)", "Sales", -26, -1, 500000, 480000, 420000, 10000, "Partially capitalised", "FA-011", "Project owner (SAMPLE)", "Finishing works delayed"),
        ("CWIP-003", "Generator installation (SAMPLE)", "Operations", -20, -18, 300000, 300000, 300000, 0, "Capitalised", "FA-009", "Project owner (SAMPLE)", ""),
    ]
    WFIRST, WLAST = 3, 12
    for i in range(WFIRST, WLAST + 1):
        row = cwip_seed[i - WFIRST] if i - WFIRST < len(cwip_seed) else None
        if row:
            code, name, dept, ago, exp, budget, accum, cap, wo, status, linked, owner, reason = row
            put(cwip_ws, i, 1, code, YELLOW); put(cwip_ws, i, 2, name, YELLOW)
            put(cwip_ws, i, 3, dept, YELLOW)
            put(cwip_ws, i, 4, add_months(TODAY, ago), YELLOW, DATEF)
            put(cwip_ws, i, 5, add_months(TODAY, exp), YELLOW, DATEF)
            put(cwip_ws, i, 6, budget, YELLOW, MONEY); put(cwip_ws, i, 7, accum, YELLOW, MONEY)
            put(cwip_ws, i, 8, cap, YELLOW, MONEY); put(cwip_ws, i, 9, wo, YELLOW, MONEY)
            put(cwip_ws, i, 13, status, YELLOW); put(cwip_ws, i, 14, linked, YELLOW)
            put(cwip_ws, i, 15, owner, YELLOW); put(cwip_ws, i, 16, reason, YELLOW)
        else:
            for c in list(range(1, 10)) + [13, 14, 15, 16]:
                put(cwip_ws, i, c, None, YELLOW, DATEF if c in (4, 5) else (MONEY if c in (6, 7, 8, 9) else None))
        put(cwip_ws, i, 10, f'=IF($A{i}="","",$G{i}-$H{i}-$I{i})', BLUE, MONEY)
        put(cwip_ws, i, 11, f'=IF($A{i}="","",MAX(0,(YEAR(Summary!$B$2)-YEAR($D{i}))*12+MONTH(Summary!$B$2)-MONTH($D{i})))', BLUE, '0')
        put(cwip_ws, i, 12, f'=IF($A{i}="","",IF($K{i}<12,"Under 1 year",IF($K{i}<24,"1-2 years",IF($K{i}<36,"2-3 years","Over 3 years"))))', BLUE)
        put(cwip_ws, i, 17, f'=IF($A{i}="","",IF(AND($J{i}>0,$M{i}="Ready not capitalised"),"Ready but not capitalised",IF(AND($J{i}>0,$E{i}<>"",$E{i}<Summary!$B$2),"Overdue","")))', BLUE)
    wtr = WLAST + 1
    put(cwip_ws, wtr, 1, "Totals", font=BOLD)
    for c in (6, 7, 8, 9, 10):
        col = get_column_letter(c)
        put(cwip_ws, wtr, c, f"=SUM({col}{WFIRST}:{col}{WLAST})", BLUE, MONEY, BOLD)
    cwip_ws.auto_filter.ref = f"A2:Q{WLAST}"
    dv = DataValidation(type="list", formula1='"In progress,Ready not capitalised,Partially capitalised,Capitalised,Suspended"', allow_blank=True)
    cwip_ws.add_data_validation(dv); dv.add(f"M{WFIRST}:M{WLAST}")
    home_link(cwip_ws, wtr + 2)

    capex_ws = wb.create_sheet("Capex Requests")
    xh = ["Code", "Request", "Department", "Request date", "Needed date", "Requester",
          "Approver", "Estimated", "Approved amount", "Actual spend", "Variance vs approved",
          "Budgeted", "Priority", "Status", "Linked asset", "Alert"]
    setup_sheet(capex_ws, [12, 38, 15, 13, 13, 24, 24, 14, 15, 14, 16, 11, 20, 15, 13, 34])
    title_row(capex_ws, "Capex approval requests - SAMPLE data (approver must differ from requester; actual above approved needs extra approval)", len(xh))
    for i, h in enumerate(xh, 1):
        capex_ws.cell(row=2, column=i, value=h)
    style_header(capex_ws, 2, len(xh))
    capex_seed = [
        ("CAP-001", "Replace cooling unit (SAMPLE)", "Operations", -3, 1, "Operations manager (SAMPLE)", "Finance manager (SAMPLE)", 350000, 340000, 0, "Yes", "Revenue protection", "Approved", ""),
        ("CAP-002", "Extra attendance system (SAMPLE)", "Management", -1, 3, "Admin manager (SAMPLE)", "", 180000, 0, 0, "No", "Experience", "Pending", ""),
        ("CAP-003", "Extra industrial printer (SAMPLE)", "Sales", -8, -6, "Sales manager (SAMPLE)", "Finance manager (SAMPLE)", 220000, 210000, 235000, "Yes", "Growth", "Delivered", "FA-011"),
        ("CAP-004", "Extra furniture (SAMPLE)", "Management", -5, -4, "Admin manager (SAMPLE)", "Finance manager (SAMPLE)", 90000, 0, 0, "Yes", "Experience", "Rejected", ""),
    ]
    XFIRST, XLAST = 3, 12
    for i in range(XFIRST, XLAST + 1):
        row = capex_seed[i - XFIRST] if i - XFIRST < len(capex_seed) else None
        if row:
            code, title, dept, ago, need, req, appr, est, approved, actual, budgeted, prio, status, linked = row
            put(capex_ws, i, 1, code, YELLOW); put(capex_ws, i, 2, title, YELLOW)
            put(capex_ws, i, 3, dept, YELLOW)
            put(capex_ws, i, 4, add_months(TODAY, ago), YELLOW, DATEF)
            put(capex_ws, i, 5, add_months(TODAY, need), YELLOW, DATEF)
            put(capex_ws, i, 6, req, YELLOW); put(capex_ws, i, 7, appr, YELLOW)
            put(capex_ws, i, 8, est, YELLOW, MONEY); put(capex_ws, i, 9, approved, YELLOW, MONEY)
            put(capex_ws, i, 10, actual, YELLOW, MONEY); put(capex_ws, i, 12, budgeted, YELLOW)
            put(capex_ws, i, 13, prio, YELLOW); put(capex_ws, i, 14, status, YELLOW)
            put(capex_ws, i, 15, linked, YELLOW)
        else:
            for c in list(range(1, 11)) + [12, 13, 14, 15]:
                put(capex_ws, i, c, None, YELLOW, DATEF if c in (4, 5) else (MONEY if c in (8, 9, 10) else None))
        put(capex_ws, i, 11, f'=IF($A{i}="","",IF($I{i}>0,$J{i}-$I{i},0))', BLUE, MONEY)
        put(capex_ws, i, 16, f'=IF($A{i}="","",IF(AND($G{i}<>"",$F{i}=$G{i}),"Approver must differ from requester",IF(AND($I{i}>0,$J{i}>$I{i}),"Over approved amount - extra approval needed",IF(AND($L{i}="No",OR($N{i}="Approved",$N{i}="Delivered",$N{i}="Capitalised")),"Unbudgeted but approved",""))))', BLUE)
    xtr = XLAST + 1
    put(capex_ws, xtr, 1, "Totals", font=BOLD)
    for c in (8, 9, 10, 11):
        col = get_column_letter(c)
        put(capex_ws, xtr, c, f"=SUM({col}{XFIRST}:{col}{XLAST})", BLUE, MONEY, BOLD)
    capex_ws.auto_filter.ref = f"A2:P{XLAST}"
    for formula, rng in (('"Yes,No"', f"L{XFIRST}:L{XLAST}"),
                         ('"Safety,Revenue protection,Growth,Experience"', f"M{XFIRST}:M{XLAST}"),
                         ('"Pending,Approved,Delivered,Capitalised,Rejected"', f"N{XFIRST}:N{XLAST}")):
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        capex_ws.add_data_validation(dv); dv.add(rng)
    home_link(capex_ws, xtr + 2)

    imp_ws = wb.create_sheet("Impairment Reviews")
    ih = ["Code", "Asset", "Review date", "External indicators", "Internal indicators",
          "Fair value", "Disposal costs", "Fair value less disposal costs",
          "Annual cash flow", "Years", "Discount rate %", "Terminal amount",
          "Value in use", "Carrying amount (NBV at as-of date)", "Recoverable amount",
          "Indicated loss (management only)", "Reviewer", "Decision", "Status", "Check helper"]
    setup_sheet(imp_ws, [12, 12, 13, 30, 30, 14, 14, 18, 16, 9, 13, 15, 15, 20, 17, 20, 20, 26, 13, 13])
    title_row(imp_ws, "Management impairment reviews - SAMPLE data (estimate only; never posted, never changes NBV)", len(ih))
    for i, h in enumerate(ih, 1):
        imp_ws.cell(row=2, column=i, value=h)
    style_header(imp_ws, 2, len(ih))
    imp_seed = [
        ("IMP-001", "FA-003", -1, "Falling prices for similar units (SAMPLE)", "Repeated breakdowns (SAMPLE)", 40000, 3000, 12000, 3, 10, 5000, "Reviewer (SAMPLE)", "Management follow-up (SAMPLE)", "Reviewed"),
        ("IMP-002", "FA-009", -1, "No clear external indicator (SAMPLE)", "Routine check (SAMPLE)", 360000, 5000, 60000, 5, 10, 25000, "Reviewer (SAMPLE)", "No indicated loss (SAMPLE)", "Reviewed"),
    ]
    IFIRST, ILAST = 3, 10
    for i in range(IFIRST, ILAST + 1):
        row = imp_seed[i - IFIRST] if i - IFIRST < len(imp_seed) else None
        if row:
            code, asset, ago, ext, intn, fair, disp, cf, years, disc, term, reviewer, decision, status = row
            put(imp_ws, i, 1, code, YELLOW); put(imp_ws, i, 2, asset, YELLOW)
            put(imp_ws, i, 3, add_months(TODAY, ago), YELLOW, DATEF)
            put(imp_ws, i, 4, ext, YELLOW); put(imp_ws, i, 5, intn, YELLOW)
            put(imp_ws, i, 6, fair, YELLOW, MONEY); put(imp_ws, i, 7, disp, YELLOW, MONEY)
            put(imp_ws, i, 9, cf, YELLOW, MONEY); put(imp_ws, i, 10, years, YELLOW, '0')
            put(imp_ws, i, 11, disc, YELLOW, '0.00'); put(imp_ws, i, 12, term, YELLOW, MONEY)
            put(imp_ws, i, 17, reviewer, YELLOW); put(imp_ws, i, 18, decision, YELLOW)
            put(imp_ws, i, 19, status, YELLOW)
        else:
            for c in [1, 2, 3, 4, 5, 6, 7, 9, 10, 11, 12, 17, 18, 19]:
                put(imp_ws, i, c, None, YELLOW, DATEF if c == 3 else (MONEY if c in (6, 7, 9, 12) else None))
        put(imp_ws, i, 8, f'=IF($A{i}="","",$F{i}-$G{i})', BLUE, MONEY)
        put(imp_ws, i, 13, f'=IF($A{i}="","",IF($K{i}=0,$I{i}*$J{i}+$L{i},$I{i}*(1-(1+$K{i}/100)^-$J{i})/($K{i}/100)+$L{i}/(1+$K{i}/100)^$J{i}))', BLUE, MONEY)
        put(imp_ws, i, 14, f'=IF($A{i}="","",IFERROR(VLOOKUP($B{i},Assets!$A$3:$L$32,12,FALSE),0))', BLUE, MONEY)
        put(imp_ws, i, 15, f'=IF($A{i}="","",MAX($H{i},$M{i}))', BLUE, MONEY)
        put(imp_ws, i, 16, f'=IF($A{i}="","",MAX(0,$N{i}-$O{i}))', BLUE, MONEY)
        put(imp_ws, i, 20, f'=IF($A{i}="","",$P{i}-MAX(0,$N{i}-$O{i}))', BLUE, MONEY)
    itr = ILAST + 1
    put(imp_ws, itr, 1, "Totals", font=BOLD)
    for c in (14, 15, 16, 20):
        col = get_column_letter(c)
        put(imp_ws, itr, c, f"=SUM({col}{IFIRST}:{col}{ILAST})", BLUE, MONEY, BOLD)
    imp_ws.auto_filter.ref = f"A2:T{ILAST}"
    dv = DataValidation(type="list", formula1='"Open,Reviewed,Closed"', allow_blank=True)
    imp_ws.add_data_validation(dv); dv.add(f"S{IFIRST}:S{ILAST}")
    home_link(imp_ws, itr + 2)

    dash = wb.create_sheet("Summary")
    setup_sheet(dash, [42, 22, 55], freeze="A2")
    title_row(dash, "Summary - Key indicators - AssetLedger (SAMPLE data)", 3)
    put(dash, 2, 1, "Depreciation as-of date (input)", font=BOLD)
    put(dash, 2, 2, TODAY, YELLOW, DATEF)
    put(dash, 2, 3, "Change this date and accumulated depreciation and NBV in Assets update.")
    R = f"'Assets'"
    kpis = [
        ("Gross cost of active assets", f'=SUMIFS({R}!F{FIRST}:F{LAST},{R}!M{FIRST}:M{LAST},"Active")', MONEY),
        ("Accumulated depreciation of active assets", f'=SUMIFS({R}!K{FIRST}:K{LAST},{R}!M{FIRST}:M{LAST},"Active")', MONEY),
        ("Net book value of active assets", f'=SUMIFS({R}!L{FIRST}:L{LAST},{R}!M{FIRST}:M{LAST},"Active")', MONEY),
        ("Annual charge of active assets not fully depreciated", f'=SUMIFS({R}!I{FIRST}:I{LAST},{R}!M{FIRST}:M{LAST},"Active",{R}!Q{FIRST}:Q{LAST},"<>Fully depreciated, still in use")', MONEY),
        ("Gain/loss on disposals", f'=SUM({R}!P{FIRST}:P{LAST})', MONEY),
        ("Active assets", f'=COUNTIFS({R}!M{FIRST}:M{LAST},"Active")', '0'),
        ("Disposed assets", f'=COUNTIFS({R}!M{FIRST}:M{LAST},"Disposed")', '0'),
        ("Fully depreciated still in use", f'=COUNTIFS({R}!Q{FIRST}:Q{LAST},"Fully depreciated, still in use")', '0'),
        ("Budget total", f"='Budget vs Actual'!C{btr}", MONEY),
        ("Actual total", f"='Budget vs Actual'!D{btr}", MONEY),
        ("Variance total", f"='Budget vs Actual'!E{btr}", MONEY),
        ("Over-budget lines", f'=COUNTIFS(\'Budget vs Actual\'!G{BFIRST}:G{BLAST},"Over budget")', '0'),
        ("Year-end forecast - conservative", "='Forecast Scenarios'!B12", MONEY),
        ("Year-end forecast - base", "='Forecast Scenarios'!B13", MONEY),
        ("Year-end forecast - optimistic", "='Forecast Scenarios'!B14", MONEY),
    ]
    r = 4
    put(dash, r, 1, "Indicator", HDR_FILL, font=HDR_FONT, align=CENTER)
    put(dash, r, 2, "Value", HDR_FILL, font=HDR_FONT, align=CENTER)
    put(dash, r, 3, "Source", HDR_FILL, font=HDR_FONT, align=CENTER)
    for label, formula, fmt in kpis:
        r += 1
        put(dash, r, 1, label, font=BOLD)
        put(dash, r, 2, formula, BLUE, fmt)
        put(dash, r, 3, "Live formula from workbook sheets - SAMPLE data")
    # NBV by department via SUMIFS
    r += 2
    put(dash, r, 1, "Net book value by department (active assets)", font=BOLD)
    for dept in DEPTS:
        r += 1
        put(dash, r, 1, dept)
        put(dash, r, 2, f'=SUMIFS({R}!L{FIRST}:L{LAST},{R}!C{FIRST}:C{LAST},A{r},{R}!M{FIRST}:M{LAST},"Active")', BLUE, MONEY)
        put(dash, r, 3, "SUMIFS from Assets")
    nbv_dept_first, nbv_dept_last = r - len(DEPTS) + 1, r
    r += 2
    put(dash, r, 1, "Commitments, insurance and verification", font=BOLD)
    v3_kpis = [
        ("Budget commitments", f"='Budget vs Actual'!J{btr}", MONEY),
        ("Budget remaining", f"='Budget vs Actual'!K{btr}", MONEY),
        ("Active assets with insurance expiring within 60 days",
         f'=COUNTIFS({R}!M{FIRST}:M{LAST},"Active",{R}!Z{FIRST}:Z{LAST},">="&$B$2,{R}!Z{FIRST}:Z{LAST},"<="&($B$2+60))', '0'),
        ("Active assets with expired insurance",
         f'=COUNTIFS({R}!M{FIRST}:M{LAST},"Active",{R}!Z{FIRST}:Z{LAST},"<"&$B$2,{R}!Z{FIRST}:Z{LAST},"<>")', '0'),
        ("Active assets not verified for over 12 months",
         f'=COUNTIFS({R}!M{FIRST}:M{LAST},"Active",{R}!AC{FIRST}:AC{LAST},"=")+COUNTIFS({R}!M{FIRST}:M{LAST},"Active",{R}!AC{FIRST}:AC{LAST},"<"&EDATE($B$2,-12))', '0'),
    ]
    for label, formula, fmt in v3_kpis:
        r += 1
        put(dash, r, 1, label, font=BOLD)
        put(dash, r, 2, formula, BLUE, fmt)
        put(dash, r, 3, "Live formula from Assets and Budget - SAMPLE")
    r += 2
    put(dash, r, 1, "Components, CWIP, capex and impairment (v4)", font=BOLD)
    v4_kpis = [
        ("Component NBV (active)", "=Components!N15", MONEY),
        ("CWIP remaining", "=CWIP!J13", MONEY),
        ("Capex approved not delivered", "=SUMIF('Capex Requests'!N3:N12,\"Approved\",'Capex Requests'!I3:I12)", MONEY),
        ("Indicated impairment loss (management only)", "='Impairment Reviews'!P11", MONEY),
    ]
    for label, formula, fmt in v4_kpis:
        r += 1
        put(dash, r, 1, label, font=BOLD)
        put(dash, r, 2, formula, BLUE, fmt)
        put(dash, r, 3, "Live formula from v4 detail sheets - SAMPLE")
    home_link(dash, r + 2)

    # ---------- 7) Checks ----------
    # ---------- Replacement and transfers ----------
    rep_ws = wb.create_sheet("Replacement and Transfers")
    rh = ["Code", "Asset name", "Management", "Net book value", "NBV % of cost", "Months of life remaining",
          "Next maintenance", "Replacement / maintenance reasons"]
    setup_sheet(rep_ws, [11, 34, 17, 15, 11, 18, 15, 44])
    title_row(rep_ws, "Assets needing replacement or maintenance, and asset transfers", len(rh))
    for i, h in enumerate(rh, 1):
        rep_ws.cell(row=2, column=i, value=h)
    style_header(rep_ws, 2, len(rh))
    for i in range(FIRST, LAST + 1):
        put(rep_ws, i, 1, f"='Assets'!A{i}", BLUE)
        put(rep_ws, i, 2, f"='Assets'!B{i}", BLUE)
        put(rep_ws, i, 3, f"='Assets'!C{i}", BLUE)
        put(rep_ws, i, 4, f"=IF($A{i}=\"\",\"\",'Assets'!L{i})", BLUE, MONEY)
        put(rep_ws, i, 5, f"=IF($A{i}=\"\",\"\",IF('Assets'!F{i}=0,0,$D{i}/'Assets'!F{i}))", BLUE, PCT)
        put(rep_ws, i, 6, f"=IF($A{i}=\"\",\"\",MAX(0,ROUND('Assets'!H{i}*12,0)-'Assets'!J{i}))", BLUE, '0')
        put(rep_ws, i, 7, f"='Assets'!T{i}", BLUE, DATEF)
        put(rep_ws, i, 8, f'=IF($A{i}="","",IF(\'Assets\'!M{i}="Disposed","Disposed",IF(\'Assets\'!Q{i}<>"",\'Assets\'!Q{i},IF($F{i}<=ROUND(\'Assets\'!H{i}*12*0.2,0),"Over 80% of useful life",IF(AND($G{i}<>"",$G{i}<=EDATE(Summary!$B$2,3)),"Maintenance due within 3 months","")))))', BLUE)
    rep_ws.auto_filter.ref = f"A2:H{LAST}"
    hr = LAST + 3
    put(rep_ws, hr, 1, "Asset transfer log between departments (yellow inputs)", font=BOLD)
    hh = ["Date", "Code", "From department", "To department", "Note"]
    for i, h in enumerate(hh, 1):
        rep_ws.cell(row=hr + 1, column=i, value=h)
    style_header(rep_ws, hr + 1, len(hh))
    put(rep_ws, hr + 2, 1, add_months(TODAY, -2), YELLOW, DATEF)
    put(rep_ws, hr + 2, 2, "FA-011", YELLOW)
    put(rep_ws, hr + 2, 3, "Management", YELLOW)
    put(rep_ws, hr + 2, 4, "Sales", YELLOW)
    put(rep_ws, hr + 2, 5, "SAMPLE transfer", YELLOW)
    for r in range(hr + 3, hr + 13):
        for c in range(1, 6):
            put(rep_ws, r, c, None, YELLOW, DATEF if c == 1 else None)
    home_link(rep_ws, hr + 14)

    # ---------- Register movement ----------
    mv_ws = wb.create_sheet("Register Movement")
    setup_sheet(mv_ws, [26, 16, 16, 16, 16, 16, 14], freeze="A6")
    title_row(mv_ws, "Register movement for the period (opening NBV + additions - disposal NBV - period depreciation = closing NBV)", 7)
    put(mv_ws, 2, 1, "From date (input)", font=BOLD)
    put(mv_ws, 2, 2, date(TODAY.year, 1, 1), YELLOW, DATEF)
    put(mv_ws, 2, 3, "Change the period dates and everything updates from Assets helper columns.")
    put(mv_ws, 3, 1, "To date (input)", font=BOLD)
    put(mv_ws, 3, 2, TODAY, YELLOW, DATEF)
    mvh = ["Grouped by", "Opening NBV", "Period additions", "Disposal NBV", "Period depreciation",
           "Closing NBV", "Reconciliation difference"]
    for i, h in enumerate(mvh, 1):
        mv_ws.cell(row=5, column=i, value=h)
    style_header(mv_ws, 5, len(mvh))
    helper_cols = ["AK", "AL", "AM", "AN", "AO"]
    put(mv_ws, 6, 1, "Total", font=BOLD)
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
    put(mv_ws, mr + 1, 1, "Period additions = cost - opening accumulated. Grouped by current department and category. Difference must be 0.00 on every row.")
    home_link(mv_ws, mr + 3)

    chk = wb.create_sheet("Checks")
    setup_sheet(chk, [58, 20, 30], freeze="A2")
    title_row(chk, "Reconciliation checks - all must be 0.00", 3)
    chk.cell(row=2, column=1, value="Check")
    chk.cell(row=2, column=2, value="Difference")
    chk.cell(row=2, column=3, value="Status")
    style_header(chk, 2, 3)
    # dashboard KPI rows: r starts 4 header, kpis from row5: gross5 accum6 nbv7 annual8 gain9
    checks = [
        ("Gross cost - accumulated - NBV (active assets)", "=Summary!B5-Summary!B6-Summary!B7"),
        ("Sum of department NBV - total NBV", f"=SUM(Summary!B{nbv_dept_first}:B{nbv_dept_last})-Summary!B7"),
        ("Sum of budget line variances - total variance",
         f"=SUM('Budget vs Actual'!E{BFIRST}:E{BLAST})-'Budget vs Actual'!E{btr}"),
        ("Disposal proceeds - disposal NBV - gain/loss",
         f'=SUMIFS({R}!O{FIRST}:O{LAST},{R}!M{FIRST}:M{LAST},"Disposed")-SUMIFS({R}!L{FIRST}:L{LAST},{R}!M{FIRST}:M{LAST},"Disposed")-SUM({R}!P{FIRST}:P{LAST})'),
        ("Depreciation schedules incl. opening - expected total (all assets)",
         f"='Depreciation Schedules'!{get_column_letter(3+YEARS)}{tr}-'Depreciation Schedules'!{get_column_letter(4+YEARS)}{tr}"),
        ("Base forecast - (actual + remaining budget x (1 + base adjustment))",
         "='Forecast Scenarios'!B13-('Forecast Scenarios'!B6+'Forecast Scenarios'!B8*(1+'Forecast Scenarios'!B10))"),
        ("Register movement: opening + additions - disposals - period depreciation - closing",
         "='Register Movement'!G6"),
        ("Budget remaining - (budget - actual - committed)",
         f"='Budget vs Actual'!K{btr}-('Budget vs Actual'!C{btr}-'Budget vs Actual'!D{btr}-'Budget vs Actual'!J{btr})"),
        ("Active components: cost - accumulated - NBV",
         "=Components!F15-Components!M15-Components!N15"),
        ("CWIP: accumulated - capitalised - written off - remaining",
         "=CWIP!G13-CWIP!H13-CWIP!I13-CWIP!J13"),
        ("Capex: actual on approved requests - approved - variance total",
         "=SUMIFS('Capex Requests'!J3:J12,'Capex Requests'!I3:I12,\">0\")-SUM('Capex Requests'!I3:I12)-'Capex Requests'!K13"),
        ("Impairment: indicated loss - max(0, carrying - recoverable)",
         "='Impairment Reviews'!T11"),
    ]
    for j, (label, formula) in enumerate(checks):
        r = 3 + j
        put(chk, r, 1, label)
        put(chk, r, 2, formula, BLUE, MONEY)
        put(chk, r, 3, f'=IF(ROUND(B{r},2)=0,"OK zero","Difference!")', BLUE)
    home_link(chk, 17)

    # ---------- Guide (last) ----------
    ws = wb.create_sheet("Guide")
    setup_sheet(ws, [34, 95], freeze="A2")
    title_row(ws, "AssetLedger - Fixed Assets, Budget and Forecast, version 4 - 31/12/2026 (SAMPLE data)", 2)
    rows = [
        ('Purpose', 'Fixed asset register with depreciation, sell/write-off disposals, components and major overhauls, CWIP ageing and capitalisation, capex approval requests, management impairment reviews, budget vs actual by department and month, and year-end forecast. Fictional SAMPLE data. Dates are real date cells dd/mm/yyyy; budget months mm/yyyy.'),
        ('Yellow / blue', 'Yellow cells are inputs, blue cells are live formulas. Do not overwrite blue cells.'),
        ('Depreciation', 'Straight = (cost - salvage - opening accumulated) / useful life. Declining = annual rate x opening NBV. Declining then straight = the larger charge each year. None = zero. Depreciation starts at the available-for-use date, accumulated is capped at the depreciable amount so NBV never falls below salvage, and the final year plugs to salvage. The available month itself is not counted; disposed assets stop at the disposal month.'),
        ('Disposal', 'Gain/loss on disposal = proceeds - NBV at disposal date, shown in Assets.'),
        ('Variance', 'Variance = actual - budget; variance % = variance / budget. Positive expense variance means over budget.'),
        ('Forecast', 'Year-end forecast = actual to date + remaining-months budget x (1 + scenario adjustment). Remaining-months budget = average monthly budget x remaining months. A clear editable assumption.'),
        ('As-of date', 'Summary cell B2. Change it and accumulated depreciation, NBV and alerts update.'),
        ('New period', 'Copy the file, clear only the yellow cells in the detail sheets, and start again. Spare rows already carry formulas.'),
        ('What this file does not do', 'A portfolio and learning model with SAMPLE data by accountant Ahmed Ezzat Ahmed, financial reporting, revenue reconciliation and Excel systems, Cairo and Remote. Depreciation here is accounting depreciation, not tax depreciation; the file does not do a full month-end close and holds no real company data.'),
        ('Checks', 'The Checks sheet holds twelve differences that must always read 0.00.'),
        ('Version 4', 'Home first, detail sheets before Summary, Guide last. Adds Components, CWIP, Capex Requests and Impairment Reviews sheets with live formulas. The web app starts empty for real data, with Excel/CSV import, JSON backup, dark mode and optional labelled SAMPLE data.'),
        ('Register movement', 'Opening NBV + period additions - disposal NBV - period depreciation = closing NBV, difference zero in total and by department and category. Change the period dates and everything updates from Assets helper columns.'),
        ('Commitments', 'A committed amount is approved spend not yet actual. Budget remaining = budget - actual - committed.'),
        ('Insurance and verification', 'Summary counts assets with expired or soon-expiring insurance and assets not physically verified for over 12 months, from Assets columns.'),
        ('Month lock', 'Write Yes in the Month locked column after approval as a reminder. In the web app the lock actually blocks edits and import.'),
        ('Components and overhauls', 'Each significant component or major overhaul is tracked against its parent asset with its own cost and life. On replacement, record the derecognised NBV of the old component and the new cost. Tracking only; it does not change the parent asset NBV.'),
        ('CWIP', 'Remaining = accumulated cost - capitalised - written off. Ageing buckets: under 1 year, 1-2 years, 2-3 years, over 3 years from the start date. Capitalise ready projects promptly.'),
        ('Capex approvals', 'The approver must differ from the requester. Actual above the approved amount needs extra approval. Unbudgeted approved requests need a funding source.'),
        ('Impairment reviews', 'Recoverable amount = higher of fair value less disposal costs and discounted value in use. Indicated loss = max(0, carrying amount - recoverable amount). Management estimate only; never posted and never changes NBV.'),
    ]
    r = 3
    for k, v in rows:
        put(ws, r, 1, k, font=BOLD)
        put(ws, r, 2, v)
        ws.row_dimensions[r].height = 42
        r += 1

    home_link(ws, r + 1)

    wb.move_sheet("Summary", offset=2)
    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "AssetLedger — Fixed Assets, Budget & Forecast (SAMPLE)"
    wb.properties.description = "Fictional SAMPLE fixed-assets register, version 4: depreciation methods, available-for-use date, opening accumulated, sell/write-off disposals, insurance and verification, register movement, budget commitments, budget vs actual and forecast scenarios."
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    out = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / "fixed-assets-budget-forecast.xlsx"
    print(build(out))
