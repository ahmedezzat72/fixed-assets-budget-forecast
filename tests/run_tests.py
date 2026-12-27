#!/usr/bin/env python3
"""Tests for AssetLedger SAMPLE suite (fixed assets / budget / forecast).

- Extracts the pure JS logic from index.html and runs assertions under node
  (seed totals, zero checks, depreciation cap, disposal gain/loss, live entry).
- Checks responsive CSS markers (viewport, breakpoints 320..1440, overflow-x,
  >=44px touch targets, >=16px inputs, safe-area insets, fluid SVG charts).
- Checks workbook structure/formulas with openpyxl.
- If LibreOffice is available, headless-recalculates the workbook and
  verifies the zero-difference checks are 0 and no formula errors exist.
- Forbidden-claims scan across deliverables.
Prints PASS/FAIL counts; exits non-zero on any failure.
"""
import csv
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PASS = 0
FAIL = 0
FAILURES = []


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"PASS  {name}")
    else:
        FAIL += 1
        FAILURES.append(name)
        print(f"FAIL  {name}  {detail}")


def near(a, b, tol=0.01):
    return a is not None and abs(a - b) <= tol


# ---------- files ----------
for f in ["index.html", "README.md", "preview.svg", "sample-data.csv",
          "build_workbook.py", "fixed-assets-budget-forecast.xlsx"]:
    check(f"file exists: {f}", (ROOT / f).exists())

html = (ROOT / "index.html").read_text(encoding="utf-8")
m = re.search(r"/\*PURE_START\*/(.*?)/\*PURE_END\*/", html, re.S)
check("pure JS block extractable", bool(m))
script_m = re.search(r"<script>(.*?)</script>", html, re.S)
check("script block present", bool(script_m))
head = html.split("<script>")[0]
check("no external deps / no CDN", "jsdelivr" not in html.lower() and "exceljs" not in html.lower()
      and "<link" not in html.lower() and html.count('src="http') == 0)
check("SAMPLE marked in app", html.count("SAMPLE") >= 8)
check("RTL Arabic app", 'lang="ar" dir="rtl"' in html)
check("localStorage + CSV + print wired",
      "localStorage" in html and "combinedCsv" in html and "window.print" in html)
check("v2 version/date marker", "v2" in html and "2026-12-27" in html)
check("empty start + migrate existing (no silent seed)",
      "state=emptyState()" in html and "normalizeState" in html
      and "if(!state||!Array.isArray(state.assets))state=seedData" not in html)
check("SAMPLE optional labelled + wipe double-confirm type مسح",
      "تحميل بيانات SAMPLE التجريبية" in html
      and "إعادة تهيئة / مسح كل البيانات" in html and 'typed.trim()!=="مسح"' in html)
check("import Excel/CSV + preview + guide + backup wired",
      all(k in html for k in ["importPreview", "sheetsFromXlsx", "rowsFromSpreadsheetML",
          "guidePanel", "btnBackup", "btnRestore", "btnExportXls", "data-report"]))
check("no shadda in app", "ّ" not in html)
check("focus-visible + reduced-motion + tabular-nums",
      ":focus-visible" in html and "prefers-reduced-motion" in html
      and "tabular-nums" in html)

# ---------- responsive markers ----------
check("viewport meta with viewport-fit=cover",
      'name="viewport"' in html and "width=device-width" in html and "viewport-fit=cover" in html)
for bp in ["1280px", "1024px", "820px", "768px", "480px", "390px"]:
    check(f"media query breakpoint {bp}", f"max-width:{bp}" in html)
check("no horizontal overflow guard", "overflow-x:hidden" in html)
check("tables scroll horizontally on small screens",
      ".table-wrap{overflow-x:auto" in html and "-webkit-overflow-scrolling:touch" in html)
check("touch targets >=44px", "min-height:44px" in html and "min-width:44px" in html)
check("inputs font-size >=16px (iOS zoom prevention)",
      "button,input,select,textarea{font:inherit;font-size:16px}" in html)
check("safe-area insets used", html.count("env(safe-area-inset-") >= 3)
check("fluid SVG charts (viewBox + width:100%)",
      'viewBox="0 0 ${W} ${H}"' in html and "svg.chart{width:100%" in html)
check("fluid layout (clamp + % widths)", "clamp(" in html and "max-width:1440px" in html)
check("print styles", "@media print" in html)

# ---------- JS logic via node ----------
node = shutil.which("node")
check("node available", bool(node))
if node and script_m:
    with tempfile.TemporaryDirectory() as td:
        js = Path(td) / "app.js"
        js.write_text(script_m.group(1), encoding="utf-8")
        r = subprocess.run([node, "--check", str(js)], capture_output=True, text=True)
        check("JS syntax check (node --check)", r.returncode == 0, r.stderr[:400])

if node and m:
    harness = m.group(1) + r"""
const out = {};
const seed = seedData("2026-12-26");
out.assets = seed.assets.length;
out.lines = seed.budgetLines.length;
out.depts = [...new Set(seed.budgetLines.map(b=>b.dept))].length;
out.months = [...new Set(seed.budgetLines.map(b=>b.month))].length;
const st = computeState(seed.assets, seed.budgetLines, "2026-12-26", seed.scenarios, seed.remainingMonths);
out.active = st.active.length; out.disposed = st.disposed.length;
out.gross = st.gross; out.accumulated = st.accumulated; out.nbv = st.nbv;
out.annual = st.annualCharge; out.monthly = st.monthlyCharge;
out.gain = st.disposalGainLoss; out.budget = st.budget; out.actual = st.actual;
out.variance = st.variance; out.varPct = st.variancePct;
out.forecast = st.forecast; out.remainingBudget = st.remainingBudget;
out.checks = zeroChecks(seed.assets, seed.budgetLines, "2026-12-26", seed.scenarios, seed.remainingMonths).map(c=>c.value);
out.over = st.overBudget.length;
out.fully = st.fullyInUse.map(a=>a.code);
out.low = st.lowNbvAssets.map(a=>a.code);
// depreciation cap: FA-004 bought 90 months ago, life 7y -> capped at 90,000, NBV = salvage 5,000
const fa4 = seed.assets.find(a=>a.code==="FA-004");
out.fa4 = assetCalc(fa4, "2026-12-26");
// disposal: FA-008 gain 15,000; FA-012 loss
out.fa8 = assetCalc(seed.assets.find(a=>a.code==="FA-008"), "2026-12-26");
out.fa12 = assetCalc(seed.assets.find(a=>a.code==="FA-012"), "2026-12-26");
// schedule sums to depreciable amount
out.schedSum = scheduleForAsset(fa4).reduce((s,r)=>s+r.charge,0);
// live entry: add an asset + budget line, totals move, checks stay zero
const a2 = seed.assets.concat([{id:"FA-099",code:"FA-099",name:"أصل اختبار",dept:"العمليات",cat:"آلات ومعدات",
  purchase:"2025-12-26",cost:120000,salvage:0,life:10,status:"active",disposal:"",proceeds:0}]);
const b2 = seed.budgetLines.concat([{id:"BL-99",dept:"العمليات",month:"2026-12",budget:10000,actual:13000}]);
const st2 = computeState(a2, b2, "2026-12-26", seed.scenarios, seed.remainingMonths);
out.liveGross = st2.gross; out.liveNbv = st2.nbv; out.liveVariance = st2.variance;
out.liveChecks = zeroChecks(a2, b2, "2026-12-26", seed.scenarios, seed.remainingMonths).map(c=>c.value);
// filter-like subset (one department) checks stay zero
const sub = seed.assets.filter(a=>a.dept==="المبيعات");
const subl = seed.budgetLines.filter(b=>b.dept==="المبيعات");
out.subChecks = zeroChecks(sub, subl, "2026-12-26", seed.scenarios, seed.remainingMonths).map(c=>c.value);
// empty state does not crash and checks are zero
out.emptyChecks = zeroChecks([], [], "2026-12-26", seed.scenarios, 6).map(c=>c.value);
// ---- v2 real-use logic ----
out.emptyMode = emptyState().mode; out.emptyAssets = emptyState().assets.length;
out.migratedSample = normalizeState(seed).mode;
out.migratedReal = normalizeState({assets:[{code:"X1",name:"real asset"}],budgetLines:[]}).mode;
out.migratedKeeps = normalizeState(seed).assets.length;
out.valDup = validateAsset(Object.assign({},seed.assets[0],{id:"NEW"}),seed.assets,null);
out.valSalvage = validateAsset({code:"Z",name:"z",dept:"d",cat:"c",purchase:"2026-01-01",cost:100,salvage:100,life:5,status:"active"},[],null);
out.valDisposalEarly = validateAsset({code:"Z",name:"z",dept:"d",cat:"c",purchase:"2026-06-01",cost:100,salvage:0,life:5,status:"disposed",disposal:"2026-01-01",proceeds:0},[],null);
out.valBudgetDup = validateBudgetLine({dept:seed.budgetLines[0].dept,month:seed.budgetLines[0].month,budget:1,actual:1},seed.budgetLines,null,[]);
out.valBudgetLocked = validateBudgetLine({dept:"جديدة",month:"2026-12",budget:1,actual:1},[],null,["2026-12"]);
out.due = replacementDue(seed.assets,"2026-12-26").map(d=>d.code);
out.dueReasons = replacementDue(seed.assets,"2026-12-26").map(d=>d.reasons.join("|"));
const dsum = depreciationSummary(seed.assets,"2026-12-26");
out.sumDeptNbv = dsum.byDept.reduce((s,r)=>s+r.nbv,0);
out.sumCatNbv = dsum.byCat.reduce((s,r)=>s+r.nbv,0);
const tr = applyTransfer(seed.assets,seed.history,"FA-001","المبيعات","2026-12-20","نقل اختبار","موقع جديد","");
out.transferOk = tr.ok; out.transferDept = tr.assets[0].dept;
out.transferHist = tr.history.length; out.transferOrigDept = seed.assets[0].dept;
out.transferDisposed = applyTransfer(seed.assets,[],"FA-008","الإدارة","2026-12-20","").ok;
const impEn = importSheets([[["code","name","department","category","purchase_date","cost","salvage","life_years","status"],
  ["FA-1","A","Ops","Mach","2025-01-15","120,000","0","10","active"],
  ["FA-1","dup","Ops","Mach","2025-01-15","5","9","10","active"],
  ["FA-2","B","Ops","Mach","bad","x","0","0","active"]]],[]);
out.impEnAssets = impEn.assets.length; out.impEnErrors = impEn.errors;
const impAr = importSheets([[["الإدارة","الشهر","الموازنة","الفعلي","سبب الانحراف"],
  ["العمليات","2026-12","١٠٠٠٠","12000","صيانة"],
  ["العمليات","2026-12","5","5",""],
  ["الإدارة","2026-11","100","-5",""]]],["2026-11"]);
out.impArLines = impAr.budgetLines.length; out.impArErrors = impAr.errors;
out.impArNote = impAr.budgetLines[0] && impAr.budgetLines[0].note;
const impNone = importSheets([[["foo","bar"],["1","2"]]],[]);
out.impNoneFound = impNone.foundAssets || impNone.foundBudget;
const bk = validateBackup(makeBackup(seed));
out.backupOk = bk.ok; out.backupAssets = bk.state.assets.length;
out.backupLines = bk.state.budgetLines.length;
out.backupTamper = validateBackup({app:"fixed-assets-budget-forecast",
  assets:[{code:"A",name:"x",dept:"d",cat:"c",purchase:"2026-01-01",cost:100,salvage:200,life:5,status:"active"}],
  budgetLines:[]}).ok;
out.backupWrongApp = validateBackup({app:"other",assets:[],budgetLines:[]}).ok;
const xml = buildExcelXml(seed,"2026-12-26");
out.xmlSheets = (xml.match(/<Worksheet /g)||[]).length;
out.xmlHasDue = xml.includes("الإحلال والصيانة") && xml.includes("FA-004");
const rt = importSheets([parseCsvRows(combinedCsv(seed))],[]);
out.csvRtAssets = rt.assets.length; out.csvRtLines = rt.budgetLines.length;
out.csvRtErrors = rt.errors;
console.log(JSON.stringify(out));
"""
    with tempfile.TemporaryDirectory() as td:
        js = Path(td) / "harness.js"
        js.write_text(harness, encoding="utf-8")
        r = subprocess.run([node, str(js)], capture_output=True, text=True)
        check("node harness runs", r.returncode == 0, r.stderr[:400])
        if r.returncode == 0:
            o = json.loads(r.stdout)
            check("seed: 12 assets", o["assets"] == 12)
            check("seed: 10 active + 2 disposed", o["active"] == 10 and o["disposed"] == 2)
            check("seed: 24 budget lines = 4 depts x 6 months",
                  o["lines"] == 24 and o["depts"] == 4 and o["months"] == 6)
            check("gross cost (active) = 2,800,000", near(o["gross"], 2800000), o["gross"])
            check("accumulated depreciation = 1,060,162.50", near(o["accumulated"], 1060162.50), o["accumulated"])
            check("NBV = 1,739,837.50", near(o["nbv"], 1739837.50), o["nbv"])
            check("annual charge (excl. fully depreciated) = 362,075", near(o["annual"], 362075), o["annual"])
            check("disposal gain/loss net = 276.04", near(o["gain"], 276.04), o["gain"])
            check("budget = 2,913,000 / actual = 2,912,000",
                  near(o["budget"], 2913000) and near(o["actual"], 2912000))
            check("variance = -1,000 (-0.03%)", near(o["variance"], -1000) and near(o["varPct"], -0.0343, 0.001))
            check("forecast base = 5,825,000", near(o["forecast"]["base"], 5825000), o["forecast"])
            check("forecast conservative > base > optimistic",
                  o["forecast"]["conservative"] > o["forecast"]["base"] > o["forecast"]["optimistic"])
            check("6 zero checks all 0.00", len(o["checks"]) == 6 and all(abs(v) < 0.005 for v in o["checks"]), o["checks"])
            check("over-budget lines = 10", o["over"] == 10, o["over"])
            check("fully depreciated still in use = FA-004", o["fully"] == ["FA-004"], o["fully"])
            check("low NBV alert = FA-010", o["low"] == ["FA-010"], o["low"])
            check("depreciation cap: FA-004 accumulated = 90,000, NBV = salvage 5,000",
                  near(o["fa4"]["accumulated"], 90000) and near(o["fa4"]["nbv"], 5000), o["fa4"])
            check("disposal FA-008 gain = 15,000", near(o["fa8"]["gainLoss"], 15000), o["fa8"])
            check("disposal FA-012 loss = -14,723.96", near(o["fa12"]["gainLoss"], -14723.96), o["fa12"])
            check("asset schedule sums to depreciable 90,000", near(o["schedSum"], 90000), o["schedSum"])
            check("live entry moves gross/NBV/variance",
                  near(o["liveGross"], 2920000) and near(o["liveNbv"], 1847837.50) and near(o["liveVariance"], 2000),
                  (o["liveGross"], o["liveNbv"], o["liveVariance"]))
            check("live entry checks stay zero", all(abs(v) < 0.005 for v in o["liveChecks"]), o["liveChecks"])
            check("filtered subset checks stay zero", all(abs(v) < 0.005 for v in o["subChecks"]), o["subChecks"])
            check("empty state checks zero, no crash", all(abs(v) < 0.005 for v in o["emptyChecks"]))
            # ---- v2 ----
            check("v2 empty start", o["emptyMode"] == "empty" and o["emptyAssets"] == 0)
            check("v2 migrate: sample stays sample, real stays real, data kept",
                  o["migratedSample"] == "sample" and o["migratedReal"] == "real"
                  and o["migratedKeeps"] == 12)
            check("v2 validation: duplicate code rejected", len(o["valDup"]) >= 1)
            check("v2 validation: salvage >= cost rejected", len(o["valSalvage"]) >= 1)
            check("v2 validation: disposal before purchase rejected",
                  len(o["valDisposalEarly"]) >= 1)
            check("v2 validation: duplicate dept+month rejected", len(o["valBudgetDup"]) >= 1)
            check("v2 validation: locked month rejected", len(o["valBudgetLocked"]) >= 1)
            check("v2 replacement due = FA-004, FA-010, FA-002",
                  o["due"] == ["FA-004", "FA-010", "FA-002"], o["due"])
            check("v2 due reasons mention fully/low/maintenance",
                  "مهلك بالكامل" in o["dueReasons"][0] and "10%" in o["dueReasons"][1]
                  and "صيانة" in o["dueReasons"][2], o["dueReasons"])
            check("v2 depreciation summary dept+cat NBV = total NBV",
                  near(o["sumDeptNbv"], 1739837.50) and near(o["sumCatNbv"], 1739837.50))
            check("v2 transfer moves dept + history, original untouched",
                  o["transferOk"] and o["transferDept"] == "المبيعات"
                  and o["transferHist"] == 2 and o["transferOrigDept"] == "العمليات")
            check("v2 transfer of disposed asset rejected", o["transferDisposed"] is False)
            check("v2 import EN headers: 1 asset, numbered row errors",
                  o["impEnAssets"] == 1 and len(o["impEnErrors"]) == 2
                  and "صف 3" in o["impEnErrors"][0] and "صف 4" in o["impEnErrors"][1],
                  o["impEnErrors"])
            check("v2 import AR headers + Arabic digits + note, dup/locked/negative errors",
                  o["impArLines"] == 1 and o["impArNote"] == "صيانة"
                  and len(o["impArErrors"]) == 2, o["impArErrors"])
            check("v2 import unknown headers -> nothing found", o["impNoneFound"] is False)
            check("v2 backup round-trip ok", o["backupOk"] and o["backupAssets"] == 12
                  and o["backupLines"] == 24)
            check("v2 backup tampered + wrong app rejected",
                  o["backupTamper"] is False and o["backupWrongApp"] is False)
            check("v2 Excel XML export: 8 sheets incl replacement",
                  o["xmlSheets"] == 8 and o["xmlHasDue"])
            check("v2 CSV export->import round-trip 12+24 no errors",
                  o["csvRtAssets"] == 12 and o["csvRtLines"] == 24
                  and o["csvRtErrors"] == [], o["csvRtErrors"])

# ---------- sample-data.csv matches seed ----------
csv_path = ROOT / "sample-data.csv"
if csv_path.exists():
    rows = list(csv.DictReader(csv_path.read_text(encoding="utf-8-sig").splitlines()))
    assets = [r for r in rows if r["type"] == "asset"]
    lines = [r for r in rows if r["type"] == "budget"]
    check("CSV: 12 assets + 24 budget lines", len(assets) == 12 and len(lines) == 24)
    check("CSV: SAMPLE marked", all("SAMPLE" in r["name"] for r in assets))
    check("CSV: active gross = 2,800,000",
          near(sum(float(r["cost"]) for r in assets if r["status"] == "active"), 2800000))
    check("CSV: budget/actual totals match seed",
          near(sum(float(r["budget"]) for r in lines), 2913000)
          and near(sum(float(r["actual"]) for r in lines), 2912000))

# ---------- workbook structure / formulas ----------
try:
    from openpyxl import load_workbook
    wb = load_workbook(ROOT / "fixed-assets-budget-forecast.xlsx")
    expected = ["شرح", "سجل الأصول", "جداول الإهلاك", "موازنة مقابل فعلي",
                "سيناريوهات توقع", "لوحة", "إحلال وحركة", "فحوصات"]
    check("workbook: 8 sheets in order (v2)", wb.sheetnames == expected, wb.sheetnames)
    check("workbook v2: register location/custodian/maintenance cols",
          (wb["سجل الأصول"]["R2"].value == "الموقع"
          and wb["سجل الأصول"]["T2"].value == "الصيانة القادمة"))
    check("workbook v2: budget note + lock cols",
          wb["موازنة مقابل فعلي"]["H2"].value == "سبب الانحراف"
          and wb["موازنة مقابل فعلي"]["I2"].value == "مقفل")
    check("workbook v2: replacement sheet formulas live",
          "سجل الأصول" in str(wb["إحلال وحركة"]["H3"].value))
    check("workbook: all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in expected))
    check("workbook: no external links", not getattr(wb, "_external_links", []))
    reg = wb["سجل الأصول"]
    check("register: depreciation capped with MIN", "MIN(" in str(reg["K3"].value), reg["K3"].value)
    check("register: spare-row formulas present (row 32)", "MIN(" in str(reg["K32"].value))
    check("register: yellow input / blue formula fills",
          reg["F3"].fill.fgColor.rgb.endswith("FFF3B0") and reg["K3"].fill.fgColor.rgb.endswith("DCEBF7"))
    check("register: freeze + filter + validations",
          reg.freeze_panes == "A3" and bool(reg.auto_filter.ref)
          and len(reg.data_validations.dataValidation) >= 4)
    check("register: A4 landscape fit-to-width",
          reg.page_setup.orientation == "landscape" and reg.page_setup.fitToWidth == 1)
    dash = wb["لوحة"]
    dash_formulas = " ".join(str(c.value) for row in dash.iter_rows() for c in row if c.value)
    check("dashboard: SUMIFS + COUNTIFS live formulas",
          "SUMIFS" in dash_formulas and "COUNTIFS" in dash_formulas)
    bud = wb["موازنة مقابل فعلي"]
    check("budget: variance formula + spare rows", "$D3-$C3" in str(bud["E3"].value) and "$D38-$C38" in str(bud["E38"].value))
    chk = wb["فحوصات"]
    check("checks sheet: 6 formulas", all(str(chk.cell(row=r, column=2).value).startswith("=") for r in range(3, 9)))
except Exception as e:  # noqa: BLE001
    check("workbook opens with openpyxl", False, repr(e))

# ---------- LibreOffice recalc ----------
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as td:
        r = subprocess.run([soffice, "--headless", "--calc", "--convert-to", "xlsx",
                            "--outdir", td, str(ROOT / "fixed-assets-budget-forecast.xlsx")],
                           capture_output=True, text=True, timeout=180)
        converted = Path(td) / "fixed-assets-budget-forecast.xlsx"
        check("LibreOffice recalc conversion", r.returncode == 0 and converted.exists(), r.stderr[:300])
        if converted.exists():
            from openpyxl import load_workbook
            wb2 = load_workbook(converted, data_only=True)
            chk = wb2["فحوصات"]
            vals = [chk.cell(row=r, column=2).value for r in range(3, 9)]
            check("LibreOffice: 6 zero checks = 0", all(v is not None and abs(v) < 0.005 for v in vals), vals)
            dash = wb2["لوحة"]
            check("LibreOffice: NBV KPI = 1,739,837.50", near(dash["B7"].value, 1739837.50, 1), dash["B7"].value)
            check("LibreOffice: forecast base = 5,825,000", near(dash["B18"].value, 5825000, 1), dash["B18"].value)
            errors = []
            for ws in wb2.worksheets:
                for row in ws.iter_rows():
                    for c in row:
                        if isinstance(c.value, str) and c.value.startswith("#"):
                            errors.append(f"{ws.title}!{c.coordinate}={c.value}")
            check("LibreOffice: no formula errors", not errors, errors[:8])
else:
    print("SKIP  LibreOffice not available")

# ---------- forbidden claims scan ----------
forbidden = ["Odoo", "Daftra", "SAP", "Oracle", "QuickBooks", "Xero", "Power BI", "IFRS",
             "CMA", "ACCA", "Excel Specialist", "POS"]
# personal salary figures must never appear (word-boundary so asset costs
# like 180000 do not false-positive)
salary_patterns = [r"\b18,000\b", r"\b20,000\b", r"\b18000\b", r"\b20000\b"]
scan_files = ["index.html", "README.md", "preview.svg", "sample-data.csv", "build_workbook.py"]
hits = []
for f in scan_files:
    text = (ROOT / f).read_text(encoding="utf-8")
    for word in forbidden:
        if word in text:
            hits.append(f"{f}: {word}")
    for pat in salary_patterns:
        if re.search(pat, text):
            hits.append(f"{f}: salary-figure {pat}")
check("forbidden claims scan clean", not hits, hits)
readme = (ROOT / "README.md").read_text(encoding="utf-8") if (ROOT / "README.md").exists() else ""
check("README: live URL + v2 real-use features",
      "https://ahmedezzat72.github.io/fixed-assets-budget-forecast/" in readme
      and "v2" in readme and "2026-12-27" in readme and "يبدأ فارغا" in readme
      and "نسخة احتياطية JSON" in readme)
check("no shadda in README", "ّ" not in readme)
check("README: portfolio + GitHub links",
      "https://ahmedezzat72.github.io/" in readme and "https://github.com/ahmedezzat72" in readme)
check("README: preview is illustration not screenshot",
      "illustration" in readme.lower() and "ليست لقطة شاشة" in readme)
check("preview.svg: SAMPLE illustration note",
      "SAMPLE" in (ROOT / "preview.svg").read_text(encoding="utf-8")
      and "not a screenshot" in (ROOT / "preview.svg").read_text(encoding="utf-8"))

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", "; ".join(FAILURES))
sys.exit(1 if FAIL else 0)

