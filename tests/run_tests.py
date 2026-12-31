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
check("version/date marker", "الإصدار 4" in html and "31/12/2026" in html)
readme = (ROOT / "README.md").read_text(encoding="utf-8")
preview = (ROOT / "preview.svg").read_text(encoding="utf-8")
check("no shadda in app/readme/workbook/preview",
      "ّ" not in html + readme + preview
      + (ROOT / "build_workbook.py").read_text(encoding="utf-8"))
check("v3 dark mode toggle + separate storage key + dark theme CSS",
      "btnTheme" in html and "assetledger-theme-v1" in html
      and 'html[data-theme="dark"]' in html and "الوضع الليلي" in html)
check("v3 form fields: method/rate/available/opening/disposal-type/insurance/verification/committed",
      all(k in html for k in ["aMethod", "aRate", "aAvailable", "aOpening",
          "aDisposalType", "aInsuranceExpiry", "aInsurer", "aPolicy",
          "aLastVerified", "aVerifier", "aCondition", "bCommitted"]))
check("v4 panels: components + CWIP + capex + impairment forms/tables",
      all(k in html for k in ["componentTable","cwipTable","capexTable","impairmentTable",
          "componentForm","cwipForm","capexForm","impairmentForm",
          "مكونات الأصول والعمرات الكبرى","الأعمال الرأسمالية تحت التنفيذ",
          "طلبات الإنفاق الرأسمالي","مراجعات الاضمحلال الإدارية",
          "تقدير إداري للمتابعة فقط"]))
check("v3 panels: register movement + insurance + verification",
      all(k in html for k in ["movementTable", "insuranceTable",
          "verificationTable", "mvFrom", "mvTo", "مطابقة حركة الأصول"]))
check("empty start + migrate existing (no silent seed)",
      "state=emptyState()" in html and "normalizeState" in html
      and "if(!state||!Array.isArray(state.assets))state=seedData" not in html)
check("SAMPLE optional labelled + wipe double-confirm type مسح",
      "تجربة بيانات SAMPLE" in html
      and "مسح كل البيانات" in html and 'typed.trim()!=="مسح"' in html)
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
out.checks = zeroChecks(seed.assets, seed.budgetLines, "2026-12-26", seed.scenarios, seed.remainingMonths, seed).map(c=>c.value);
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
out.xmlHasDue = xml.includes("الاستبدال والصيانة") && xml.includes("FA-004");
const rt = importSheets([parseCsvRows(combinedCsv(seed))],[]);
out.csvRtAssets = rt.assets.length; out.csvRtLines = rt.budgetLines.length;
out.csvRtErrors = rt.errors;

// ---- v3 methods / available / opening ----
const mkA = o => Object.assign({id:"T",code:"T",name:"t",dept:"d",cat:"c",
  purchase:"2025-01-01",availableDate:"2025-01-01",cost:100000,salvage:10000,
  life:5,status:"active",disposal:"",proceeds:0,method:"straight",rate:0,
  openingAccum:0}, o);
const decl = mkA({method:"declining",rate:20});
out.declCalc = assetCalc(decl,"2026-01-01");
out.declSched = scheduleForAsset(decl);
out.declSchedSum = out.declSched.reduce((s,r)=>s+r.charge,0);
const declStr = mkA({method:"declining-straight",rate:20});
out.declStrSched = scheduleForAsset(declStr);
out.declStrSum = out.declStrSched.reduce((s,r)=>s+r.charge,0);
const noneA = mkA({method:"none",cost:50000,salvage:5000,life:10});
out.noneCalc = assetCalc(noneA,"2030-01-01");
out.noneSchedSum = scheduleForAsset(noneA).reduce((s,r)=>s+r.charge,0);
const availA = mkA({purchase:"2025-01-01",availableDate:"2025-07-01",
  cost:120000,salvage:0,life:10});
out.availCalc = assetCalc(availA,"2026-01-01");
const openA = mkA({purchase:"2024-01-01",availableDate:"2025-01-01",openingAccum:30000});
out.openCalc = assetCalc(openA,"2026-01-01");
out.openSched = scheduleForAsset(openA);
out.openSchedSum = out.openSched.reduce((s,r)=>s+r.charge,0);
out.capDecl = assetCalc(mkA({method:"declining",rate:90}),"2040-01-01");
out.accFor = accumulatedFor(decl,"2026-01-01");
// migration v1/v2 backups + old state
const oldAsset = {code:"OLD-1",name:"old",dept:"d",cat:"c",purchase:"2025-01-01",
  cost:12000,salvage:0,life:5,status:"active",disposal:"",proceeds:0};
out.backupV1 = validateBackup({app:"fixed-assets-budget-forecast",version:1,
  assets:[oldAsset],budgetLines:[{dept:"d",month:"2026-01",budget:100,actual:90}]});
out.backupV2 = validateBackup({app:"fixed-assets-budget-forecast",version:2,
  assets:[oldAsset],budgetLines:[]});
out.backupV4 = validateBackup({app:"fixed-assets-budget-forecast",version:4,
  assets:[],budgetLines:[]}).ok;
out.backupV5 = validateBackup({app:"fixed-assets-budget-forecast",version:5,
  assets:[],budgetLines:[]}).ok;
out.backupVersion = makeBackup(seed).version;
const migOld = normalizeState({version:2,assets:[oldAsset],
  budgetLines:[{dept:"d",month:"2026-01",budget:100,actual:90}]});
out.migMethod = migOld.assets[0].method;
out.migAvailable = migOld.assets[0].availableDate;
out.migCommitted = migOld.budgetLines[0].committed;
out.migVersion = migOld.version;
// validation v3
out.valDeclNoRate = validateAsset(mkA({method:"declining",rate:0}),[],null);
out.valRate101 = validateAsset(mkA({method:"declining",rate:101}),[],null);
out.valOpeningBig = validateAsset(mkA({openingAccum:90001}),[],null);
out.valAvailEarly = validateAsset(mkA({availableDate:"2024-12-01"}),[],null);
out.valInsBad = validateAsset(mkA({insuranceExpiry:"2026-13-01"}),[],null);
out.valVerBad = validateAsset(mkA({lastVerified:"not-a-date"}),[],null);
out.valWriteoffProceeds = validateAsset(mkA({status:"disposed",
  disposal:"2026-01-01",disposalType:"writeoff",proceeds:500}),[],null);
out.valCommittedNeg = validateBudgetLine({dept:"d",month:"2026-01",
  budget:100,actual:0,committed:-1},[],null,[]);
// movement / commitments / insurance / verification on seed
out.mvSeed = registerMovement(seed.assets,"2026-01-01","2026-12-26");
out.mvCustom = registerMovement([mkA({code:"NEW-1",purchase:"2026-06-01",
  availableDate:"2026-06-01",cost:120000,salvage:0,life:10})],
  "2026-01-01","2026-12-01");
out.committed = st.committed; out.remaining = st.remaining;
out.insAlerts = insuranceAlerts(seed.assets,"2026-12-26");
out.verOver = verificationOverdue(seed.assets,"2026-12-26").map(x=>x.code);
// import v3 headers
const impV3 = importSheets([[["type","code","name","department","category",
  "purchase_date","cost","salvage","life_years","status","method","rate",
  "available_date","opening_accum","disposal_type","insurance_expiry",
  "last_verified","month","budget","actual","committed"],
  ["asset","FA-9","A","Ops","Mach","2025-01-01","100000","10000","5","active",
   "declining","20","2025-02-01","5000","","2027-01-15","2026-06-01","","","",""],
  ["budget","","","Ops","","","","","","","","","","","","","",
   "2026-12","10000","8000","1500"]]],[]);
out.impV3Assets = impV3.assets.length; out.impV3Lines = impV3.budgetLines.length;
out.impV3Errors = impV3.errors;
out.impV3Method = impV3.assets[0] && impV3.assets[0].method;
out.impV3Rate = impV3.assets[0] && impV3.assets[0].rate;
out.impV3Committed = impV3.budgetLines[0] && impV3.budgetLines[0].committed;
out.csvRtMethod = rt.assets[0] && rt.assets[0].method;
out.csvRtCommitted = rt.budgetLines.reduce((s,b)=>s+(b.committed||0),0);
out.xmlV3 = xml.includes("مطابقة حركة الأصول") && xml.includes("التأمين والجرد")
  && xml.includes("المبالغ الملتزم بها");

// dates + months + numbers + semicolon CSV
out.dateParse=[parseDateLoose("29/12/2026"),parseDateLoose("2026-12-29"),
  parseDateLoose(46385),parseDateLoose("29 ديسمبر 2026"),parseDateLoose("31/02/2026"),
  fmtDateDMY("2026-12-29")];
out.monthParse=[normalizeMonth("12/2026"),normalizeMonth("2026-12"),
  normalizeMonth("01/12/2026"),normalizeMonth(46385),normalizeMonth("13/2026"),
  fmtMonthMY("2026-12")];
const semi=importSheets([parseCsvRows(
  "الكود;اسم الأصل;الإدارة;التصنيف;تاريخ الشراء;التكلفة;قيمة الخردة في نهاية العمر;العمر الإنتاجي (سنوات)\n"+
  "SEMI-1;أصل;العمليات;آلات;29/12/2026;100000;10000;5")],[]);
out.semi={n:semi.assets.length,date:semi.assets[0]&&semi.assets[0].purchase,
  errs:semi.errors};
// REAL round-trip: own Excel export -> parse -> re-import -> totals equal
function sheetsFromXmlForTest(xmlText){
  return xmlText.split("<Worksheet ").slice(1).map(function(part){
    const rows=[];
    part.split("<Row").slice(1).forEach(function(rp){
      const cells=[];
      rp.split("<Cell").slice(1).forEach(function(cp){
        const mm=cp.match(/<Data[^>]*>([^<]*)<\/Data>/);
        cells.push(mm?mm[1]:"");
        const mg=cp.match(/MergeAcross="(\d+)"/);
        if(mg) for(let k=0;k<Number(mg[1]);k++) cells.push("");
      });
      if(cells.some(c=>String(c).trim()!=="")) rows.push(cells);
    });
    return rows;
  });
}
const rtImp=importSheets(sheetsFromXmlForTest(xml),[]);
const rtSt=computeState(rtImp.assets||[],rtImp.budgetLines||[],"2026-12-26",
  seed.scenarios,seed.remainingMonths);
out.roundTrip={errs:rtImp.errors,a:(rtImp.assets||[]).length,
  comp:(rtImp.components||[]).length,cwip:(rtImp.cwip||[]).length,
  capex:(rtImp.capex||[]).length,imp:(rtImp.impairment||[]).length,
  b:(rtImp.budgetLines||[]).length,nbv:rtSt.nbv,gross:rtSt.gross,
  budget:rtSt.budget,actual:rtSt.actual,committed:rtSt.committed,
  forecastBase:rtSt.forecast.base,
  types:(rtImp.assets||[]).every(a=>typeof a.cost==="number"&&typeof a.life==="number")
    &&(rtImp.budgetLines||[]).every(b=>typeof b.budget==="number")};
out.xmlTyped={dateStyle:xml.includes('ss:Format="dd/mm/yyyy"'),
  monthStyle:xml.includes('ss:Format="mm/yyyy"'),
  dateTime:xml.includes('ss:Type="DateTime">2026-'),
  number:xml.includes('ss:Type="Number">480000'),
  noTextIsoDate:!/<Data ss:Type="String">\d{4}-\d{2}-\d{2}/.test(xml),
  titleDmy:xml.includes("حتى 26/12/2026")};
out.csvDmy=/\d{2}\/\d{2}\/\d{4}/.test(combinedCsv(seed))
  &&/\d{2}\/\d{4}/.test(combinedCsv(seed))
  &&!/\d{4}-\d{2}-\d{2}/.test(combinedCsv(seed));

// ---- v4 components / CWIP / capex / impairment ----
out.seedCounts = [seed.components.length, seed.cwip.length, seed.capex.length, seed.impairment.length];
const ex = extrasSummary(seed, seed.assets, "2026-12-26");
out.comp = {cost:ex.components.costActive, acc:ex.components.accumulatedActive,
  nbv:ex.components.nbvActive, derecog:ex.components.derecognised,
  newCost:ex.components.newCost, due:ex.components.dueSoon.map(c=>c.code)};
out.cwip = {acc:ex.cwip.accumulatedCost, cap:ex.cwip.capitalized, wo:ex.cwip.writtenOff,
  rem:ex.cwip.remaining, buckets:ex.cwip.buckets,
  overdue:ex.cwip.overdue.map(x=>x.code)};
out.capex = {est:ex.capex.estimated, appr:ex.capex.approved, act:ex.capex.actual,
  notDelivered:ex.capex.approvedNotDelivered, pending:ex.capex.pendingEstimated,
  over:ex.capex.overApproved.map(r=>r.code)};
out.imp = ex.impairment.rows.map(r=>({code:r.code,carrying:r.carrying,fvlcd:r.fvlcd,
  viu:r.viu,recoverable:r.recoverable,loss:r.indicatedLoss}));
out.impTotal = ex.impairment.indicatedLoss;
out.valCompDup = validateComponent(Object.assign({},seed.components[0],{id:"NEW"}),seed.components,seed.assets,null);
out.valCompParent = validateComponent({code:"C9",name:"x",parentCode:"NOPE",startDate:"2026-01-01",cost:100,life:5,status:"active"},[],seed.assets,null);
out.valCompDerecog = validateComponent({code:"C9",name:"x",parentCode:"FA-001",startDate:"2026-01-01",cost:100,life:5,status:"replaced",replacedDate:"2026-06-01",derecognisedNbv:200},[],seed.assets,null);
out.valCwipOver = validateCwip({code:"W9",name:"x",dept:"d",startDate:"2026-01-01",budget:100,accumulatedCost:100,capitalizedAmount:80,writtenOff:30,status:"in-progress",linkedAsset:"FA-001"},[],null);
out.valCwipCapRemaining = validateCwip({code:"W9",name:"x",dept:"d",startDate:"2026-01-01",budget:100,accumulatedCost:100,capitalizedAmount:50,writtenOff:0,status:"capitalized",linkedAsset:"FA-001"},[],null);
out.valCapexSame = validateCapex({code:"X9",title:"x",dept:"d",requestDate:"2026-01-01",requester:"same",approver:"same",estimated:100,approvedAmount:90,status:"approved",budgeted:true},[],null);
out.valCapexNoApprover = validateCapex({code:"X9",title:"x",dept:"d",requestDate:"2026-01-01",requester:"a",approver:"",estimated:100,approvedAmount:90,status:"approved",budgeted:true},[],null);
out.valImpNoIndicator = validateImpairment({code:"I9",assetCode:"FA-001",reviewDate:"2026-01-01",fairValue:100,disposalCosts:10,annualCashFlow:10,years:3,discountRate:10},[],seed.assets,null);
out.valImpCosts = validateImpairment({code:"I9",assetCode:"FA-001",reviewDate:"2026-01-01",externalIndicators:"x",fairValue:100,disposalCosts:200,annualCashFlow:10,years:3,discountRate:10},[],seed.assets,null);
const impV4 = importSheets([
 [["type","component_code","name","parent_code","component_type","start_date","cost","component_life","status"],
  ["component","CMP-9","Motor","FA-001","overhaul","01/01/2026","60000","4","active"],
  ["component","CMP-9","dup","FA-001","physical","01/01/2026","1","1","active"]],
 [["النوع","كود المشروع","اسم المشروع","الإدارة","تاريخ البدء","الموازنة","التكلفة المجمعة","المبلغ المرسمل","المشطوب","الحالة","الأصل المرتبط"],
  ["cwip","CWIP-9","مشروع","العمليات","01/01/2026","100000","80000","90000","0","قيد التنفيذ","FA-001"]],
 [["type","capex_code","name","department","request_date","requester","approver","estimated","approved_amount","actual_spend","budgeted","priority","status"],
  ["capex","CAP-9","Unit","Ops","01/01/2026","a","a","100","90","0","yes","safety","approved"]],
 [["type","impairment_code","linked_asset","review_date","external_indicators","fair_value","disposal_costs","annual_cash_flow","years","discount_rate"],
  ["impairment","IMP-9","FA-001","01/01/2026","market down","1000","100","200","3","10"]]],[]);
out.impV4 = {comp:impV4.components.length,cwip:impV4.cwip.length,
  capex:impV4.capex.length,imp:impV4.impairment.length,errs:impV4.errors,
  found:[impV4.foundComponents,impV4.foundCwip,impV4.foundCapex,impV4.foundImpairment]};
out.csvRtCounts = [rt.components.length,rt.cwip.length,rt.capex.length,rt.impairment.length];
out.xmlV4 = xml.includes("المكونات والعمرات") && xml.includes("أعمال تحت التنفيذ")
  && xml.includes("طلبات الإنفاق الرأسمالي") && xml.includes("مراجعات الاضمحلال");
out.backupCounts = [bk.state.components.length,bk.state.cwip.length,
  bk.state.capex.length,bk.state.impairment.length];
out.migV3 = normalizeState({version:3,assets:seed.assets,budgetLines:seed.budgetLines});
out.migV3 = {version:out.migV3.version,comp:out.migV3.components.length,
  cwip:out.migV3.cwip.length,capex:out.migV3.capex.length,imp:out.migV3.impairment.length};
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
            check("12 zero checks all 0.00", len(o["checks"]) == 12 and all(abs(v) < 0.005 for v in o["checks"]), o["checks"])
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
                  "مستهلك بالكامل" in o["dueReasons"][0] and "10%" in o["dueReasons"][1]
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
            check("v4 Excel XML export: 14 sheets incl v4 detail sheets",
                  o["xmlSheets"] == 14 and o["xmlHasDue"] and o["xmlV3"] and o["xmlV4"])
            check("CSV export->import round-trip 12+24+4+3+4+2 no errors",
                  o["csvRtAssets"] == 12 and o["csvRtLines"] == 24
                  and o["csvRtCounts"] == [4, 3, 4, 2]
                  and o["csvRtErrors"] == [], o["csvRtErrors"])
            # ---- v3 ----
            check("v3 declining: year1 acc 20,000 NBV 80,000, current annual 16,000",
                  near(o["declCalc"]["accumulated"], 20000)
                  and near(o["declCalc"]["nbv"], 80000)
                  and near(o["declCalc"]["annual"], 16000), o["declCalc"])
            check("v3 declining schedule 20k/16k/12.8k/10.24k/plug, sum=depreciable, final NBV=salvage",
                  [round(r["charge"], 2) for r in o["declSched"]]
                  == [20000, 16000, 12800, 10240, 30960]
                  and near(o["declSchedSum"], 90000)
                  and near(o["declSched"][-1]["nbv"], 10000), o["declSched"])
            check("v3 declining-then-straight switches (20k then 17.5k), sum + final NBV",
                  near(o["declStrSched"][0]["charge"], 20000)
                  and near(o["declStrSched"][1]["charge"], 17500)
                  and near(o["declStrSum"], 90000)
                  and near(o["declStrSched"][-1]["nbv"], 10000), o["declStrSched"])
            check("v3 none: no depreciation, schedule sum 0",
                  near(o["noneCalc"]["accumulated"], 0)
                  and near(o["noneCalc"]["nbv"], 50000)
                  and near(o["noneSchedSum"], 0))
            check("v3 available date delays depreciation (6 months = 6,000)",
                  o["availCalc"]["months"] == 6
                  and near(o["availCalc"]["accumulated"], 6000), o["availCalc"])
            check("v3 opening accum: acc 42,000 NBV 58,000, schedule incl opening = depreciable",
                  near(o["openCalc"]["accumulated"], 42000)
                  and near(o["openCalc"]["nbv"], 58000)
                  and o["openSched"][0]["year"] == 0
                  and near(o["openSchedSum"], 90000)
                  and near(o["openSched"][-1]["nbv"], 10000), o["openCalc"])
            check("v3 cap: declining 90% never below salvage",
                  near(o["capDecl"]["accumulated"], 90000)
                  and near(o["capDecl"]["nbv"], 10000))
            check("v3 accumulatedFor matches assetCalc", near(o["accFor"], 20000))
            check("migration: v1/v2/v3/v4 backups accepted, v5 rejected, backup writes v4",
                  o["backupV1"]["ok"] and o["backupV2"]["ok"]
                  and o["backupV1"]["state"]["assets"][0]["method"] == "straight"
                  and o["backupV4"] is True and o["backupV5"] is False
                  and o["backupVersion"] == 4 and o["backupCounts"] == [4, 3, 4, 2])
            check("migration: old state defaults method/available/committed, version 4, empty v4 lists",
                  o["migMethod"] == "straight"
                  and o["migAvailable"] == "2025-01-01"
                  and o["migCommitted"] == 0 and o["migVersion"] == 4
                  and o["migV3"] == {"version": 4, "comp": 0, "cwip": 0, "capex": 0, "imp": 0})
            check("v3 validation: declining rate required + <=100",
                  len(o["valDeclNoRate"]) >= 1 and len(o["valRate101"]) >= 1)
            check("v3 validation: opening > depreciable, available < purchase rejected",
                  len(o["valOpeningBig"]) >= 1 and len(o["valAvailEarly"]) >= 1)
            check("v3 validation: bad insurance/verification dates, writeoff proceeds, negative committed",
                  len(o["valInsBad"]) >= 1 and len(o["valVerBad"]) >= 1
                  and len(o["valWriteoffProceeds"]) >= 1
                  and len(o["valCommittedNeg"]) >= 1)
            check("v3 movement seed: closing = NBV, zero check total+dept+cat",
                  near(o["mvSeed"]["closing"], 1739837.50)
                  and abs(o["mvSeed"]["check"]) < 0.005
                  and all(abs(t["check"]) < 0.005 for t in o["mvSeed"]["byDept"])
                  and all(abs(t["check"]) < 0.005 for t in o["mvSeed"]["byCat"]),
                  o["mvSeed"]["check"])
            check("v3 movement custom addition: 120,000 - 6,000 = 114,000",
                  near(o["mvCustom"]["additions"], 120000)
                  and near(o["mvCustom"]["periodDepreciation"], 6000)
                  and near(o["mvCustom"]["closing"], 114000)
                  and abs(o["mvCustom"]["check"]) < 0.005, o["mvCustom"])
            check("v3 commitments seed: committed 14,000 remaining -13,000",
                  near(o["committed"], 14000) and near(o["remaining"], -13000))
            check("v3 insurance alerts: FA-010 expired, FA-002 due <=60d",
                  [x["code"] for x in o["insAlerts"]] == ["FA-010", "FA-002"]
                  and o["insAlerts"][0]["status"] == "expired"
                  and o["insAlerts"][1]["status"] == "due", o["insAlerts"])
            check("v3 verification overdue: FA-004, FA-010, FA-002",
                  o["verOver"] == ["FA-004", "FA-010", "FA-002"], o["verOver"])
            check("v3 import: method/rate/committed parsed, no errors",
                  o["impV3Assets"] == 1 and o["impV3Lines"] == 1
                  and o["impV3Errors"] == []
                  and o["impV3Method"] == "declining"
                  and near(o["impV3Rate"], 20)
                  and near(o["impV3Committed"], 1500), o["impV3Errors"])
            check("v3 CSV round-trip preserves method + committed total",
                  o["csvRtMethod"] == "straight"
                  and near(o["csvRtCommitted"], 14000))
            check("date parsing DMY/ISO/serial/Arabic month + DMY display",
                  o["dateParse"] == ["2026-12-29"] * 4 + ["", "29/12/2026"],
                  str(o["dateParse"]))
            check("month parsing MM/YYYY, YYYY-MM, full date, serial + display",
                  o["monthParse"] == ["2026-12"] * 4 + ["", "12/2026"],
                  str(o["monthParse"]))
            check("semicolon CSV import with DMY date",
                  o["semi"]["n"] == 1 and o["semi"]["date"] == "2026-12-29"
                  and not o["semi"]["errs"], str(o["semi"]))
            rt2 = o["roundTrip"]
            check("Excel export re-imports cleanly (12+24+4+3+4+2)",
                  rt2["a"] == 12 and rt2["b"] == 24 and rt2["comp"] == 4
                  and rt2["cwip"] == 3 and rt2["capex"] == 4 and rt2["imp"] == 2
                  and not rt2["errs"],
                  str(rt2["errs"][:4]))
            check("Excel round-trip totals preserved",
                  near(rt2["nbv"], 1739837.50) and near(rt2["gross"], 2800000)
                  and near(rt2["budget"], 2913000) and near(rt2["actual"], 2912000)
                  and near(rt2["committed"], 14000)
                  and near(rt2["forecastBase"], 5825000), str(rt2))
            check("Excel round-trip numbers typed as numbers", rt2["types"])
            check("Excel export typed date/month/number cells",
                  all(o["xmlTyped"].values()), str(o["xmlTyped"]))
            check("CSV export dates DD/MM/YYYY and months MM/YYYY", o["csvDmy"])
            check("v4 seed counts components/CWIP/capex/impairment = 4/3/4/2",
                  o["seedCounts"] == [4, 3, 4, 2])
            check("v4 components: active cost 238,000 NBV 150,666.67 derecognised 9,000",
                  near(o["comp"]["cost"], 238000) and near(o["comp"]["nbv"], 150666.67)
                  and near(o["comp"]["derecog"], 9000) and near(o["comp"]["newCost"], 58000), o["comp"])
            check("v4 CWIP: accumulated 1,420,000 capitalised 720,000 remaining 690,000 ageing buckets",
                  near(o["cwip"]["acc"], 1420000) and near(o["cwip"]["cap"], 720000)
                  and near(o["cwip"]["rem"], 690000)
                  and near(o["cwip"]["buckets"]["من سنة إلى سنتين"], 640000)
                  and near(o["cwip"]["buckets"]["من سنتين إلى ثلاث سنوات"], 50000)
                  and o["cwip"]["overdue"] == ["CWIP-002"], o["cwip"])
            check("v4 capex: estimated 840,000 approved 550,000 actual 235,000 not delivered 340,000 over CAP-003",
                  near(o["capex"]["est"], 840000) and near(o["capex"]["appr"], 550000)
                  and near(o["capex"]["act"], 235000)
                  and near(o["capex"]["notDelivered"], 340000)
                  and o["capex"]["over"] == ["CAP-003"], o["capex"])
            check("v4 impairment IMP-001 recoverable 37,000 loss 41,825; IMP-002 no loss",
                  near(o["imp"][0]["recoverable"], 37000)
                  and near(o["imp"][0]["loss"], 41825)
                  and near(o["imp"][1]["loss"], 0)
                  and near(o["impTotal"], 41825), o["imp"])
            check("v4 validation: component dup/parent/derecognised rejected",
                  len(o["valCompDup"]) >= 1 and len(o["valCompParent"]) >= 1
                  and len(o["valCompDerecog"]) >= 1)
            check("v4 validation: CWIP over-capitalised and capitalised-with-remaining rejected",
                  len(o["valCwipOver"]) >= 1 and len(o["valCwipCapRemaining"]) >= 1)
            check("v4 validation: capex same approver and missing approver rejected",
                  len(o["valCapexSame"]) >= 1 and len(o["valCapexNoApprover"]) >= 1)
            check("v4 validation: impairment indicator required and disposal costs capped",
                  len(o["valImpNoIndicator"]) >= 1 and len(o["valImpCosts"]) >= 1)
            check("v4 import EN/AR headers: 1+0+0+1 valid, numbered errors for dup/CWIP/capex",
                  o["impV4"]["comp"] == 1 and o["impV4"]["cwip"] == 0
                  and o["impV4"]["capex"] == 0 and o["impV4"]["imp"] == 1
                  and len(o["impV4"]["errs"]) == 3
                  and all(o["impV4"]["found"]), o["impV4"])

# ---------- sample-data.csv matches seed ----------
csv_path = ROOT / "sample-data.csv"
if csv_path.exists():
    rows = list(csv.DictReader(csv_path.read_text(encoding="utf-8-sig").splitlines()))
    assets = [r for r in rows if r["type"] == "asset"]
    lines = [r for r in rows if r["type"] == "budget"]
    check("CSV: 12 assets + 24 budget lines", len(assets) == 12 and len(lines) == 24)
    check("CSV v4: 4 components + 3 CWIP + 4 capex + 2 impairment rows",
          [sum(1 for r in rows if r["type"] == t) for t in
           ("component", "cwip", "capex", "impairment")] == [4, 3, 4, 2])
    check("sample-data.csv dates DD/MM/YYYY and months MM/YYYY",
          all(re.fullmatch(r"\d{2}/\d{2}/\d{4}", r["purchase_date"])
              for r in assets)
          and all(re.fullmatch(r"\d{2}/\d{4}", r["month"]) for r in lines))
    check("CSV: SAMPLE marked", all("SAMPLE" in r["name"] for r in assets))
    check("CSV: active gross = 2,800,000",
          near(sum(float(r["cost"]) for r in assets if r["status"] == "active"), 2800000))
    check("CSV: budget/actual totals match seed",
          near(sum(float(r["budget"]) for r in lines), 2913000)
          and near(sum(float(r["actual"]) for r in lines), 2912000))
    check("CSV v3: method/available/opening columns, committed total 14,000",
          all(r["method"] == "straight" and r["available_date"] == r["purchase_date"]
              and float(r["opening_accum"]) == 0 for r in assets)
          and near(sum(float(r["committed"] or 0) for r in lines), 14000))

# ---------- workbook structure / formulas ----------
try:
    from openpyxl import load_workbook
    wb = load_workbook(ROOT / "fixed-assets-budget-forecast.xlsx")
    expected = ["Home", "Assets", "Depreciation Schedules", "Budget vs Actual",
                "Forecast Scenarios", "Components", "CWIP", "Capex Requests",
                "Impairment Reviews", "Replacement and Transfers", "Register Movement",
                "Summary", "Checks", "Guide"]
    check("workbook: 14 English sheets, Home first, detail before Summary, Guide last (v4)",
          wb.sheetnames == expected, wb.sheetnames)
    import datetime as _dt
    _date_cells = [c for wsx in wb.worksheets for row in wsx.iter_rows()
                   for c in row
                   if isinstance(c.value, (_dt.date, _dt.datetime))]
    check("workbook date cells real dates dd/mm/yyyy, budget months mm/yyyy",
          len(_date_cells) >= 50
          and all(c.number_format in ("dd/mm/yyyy", "mm/yyyy")
                  for c in _date_cells)
          and any(c.number_format == "mm/yyyy" for c in _date_cells),
          f"{len(_date_cells)} cells, formats "
          f"{sorted(set(c.number_format for c in _date_cells))}")
    check("workbook v3: register method/available/opening/insurance/verification cols",
          (wb["Assets"]["U2"].value == "Depreciation method"
          and wb["Assets"]["W2"].value == "Available-for-use date"
          and wb["Assets"]["X2"].value == "Opening accumulated"
          and wb["Assets"]["Z2"].value == "Insurance expiry"
          and wb["Assets"]["AC2"].value == "Last physical verification"))
    check("workbook v3: budget committed + remaining cols/formula",
          wb["Budget vs Actual"]["J2"].value == "Committed"
          and wb["Budget vs Actual"]["K2"].value == "Remaining"
          and "$C3-$D3-$J3" in str(wb["Budget vs Actual"]["K3"].value))
    check("workbook v3: movement sheet period inputs + SUMIF groups + diff formula",
          "Register Movement" in wb.sheetnames
          and "SUMIF" in str(wb["Register Movement"]["B7"].value)
          and wb["Register Movement"]["G6"].value == "=B6+C6-D6-E6-F6")
    check("workbook v3: home links + KPI links",
          "HYPERLINK" in str(wb["Home"]["A10"].value)
          and wb["Home"]["B4"].value == "=Summary!B7")
    check("workbook v2: register location/custodian/maintenance cols",
          (wb["Assets"]["R2"].value == "Location"
          and wb["Assets"]["T2"].value == "Next maintenance"))
    check("workbook v2: budget note + lock cols",
          wb["Budget vs Actual"]["H2"].value == "Variance reason"
          and wb["Budget vs Actual"]["I2"].value == "Month locked")
    check("workbook v2: replacement sheet formulas live",
          "Assets" in str(wb["Replacement and Transfers"]["H3"].value))
    check("workbook: English LTR sheets", not any(wb[s].sheet_view.rightToLeft for s in expected))
    check("workbook: no external links", not getattr(wb, "_external_links", []))
    reg = wb["Assets"]
    check("register: depreciation capped with MIN + schedule interpolation",
          "MIN(" in str(reg["K3"].value) and "Depreciation Schedules" in str(reg["K3"].value), reg["K3"].value)
    check("register: spare-row formulas present (row 32)", "MIN(" in str(reg["K32"].value))
    check("register: yellow input / blue formula fills",
          reg["F3"].fill.fgColor.rgb.endswith("FFF3B0") and reg["K3"].fill.fgColor.rgb.endswith("DCEBF7"))
    check("register: freeze + filter + validations",
          reg.freeze_panes == "A3" and bool(reg.auto_filter.ref)
          and len(reg.data_validations.dataValidation) >= 4)
    check("register: A4 landscape fit-to-width",
          reg.page_setup.orientation == "landscape" and reg.page_setup.fitToWidth == 1)
    dash = wb["Summary"]
    dash_formulas = " ".join(str(c.value) for row in dash.iter_rows() for c in row if c.value)
    check("dashboard: SUMIFS + COUNTIFS live formulas",
          "SUMIFS" in dash_formulas and "COUNTIFS" in dash_formulas)
    bud = wb["Budget vs Actual"]
    check("budget: variance formula + spare rows", "$D3-$C3" in str(bud["E3"].value) and "$D38-$C38" in str(bud["E38"].value))
    chk = wb["Checks"]
    check("checks sheet: 12 formulas", all(str(chk.cell(row=r, column=2).value).startswith("=") for r in range(3, 15)))
    check("workbook v4: Components/CWIP/Capex/Impairment live formulas + back-to-home",
          "SUMIF" in str(wb["Components"]["N15"].value)
          and "$G3-$H3-$I3" in str(wb["CWIP"]["J3"].value)
          and "Over approved" in str(wb["Capex Requests"]["P3"].value)
          and "VLOOKUP" in str(wb["Impairment Reviews"]["N3"].value)
          and "MAX($H3,$M3)" in str(wb["Impairment Reviews"]["O3"].value)
          and all("Back to Home" in str(c.value) for wsx in wb.worksheets[1:]
                  for row in wsx.iter_rows() for c in row if c.value and "HYPERLINK" in str(c.value)))
    check("workbook v4: navy/teal identity headers",
          wb["Assets"]["A2"].fill.fgColor.rgb.endswith("123F48"))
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
            chk = wb2["Checks"]
            vals = [chk.cell(row=r, column=2).value for r in range(3, 15)]
            check("LibreOffice: 12 zero checks = 0", all(v is not None and abs(v) < 0.005 for v in vals), vals)
            dash = wb2["Summary"]
            check("LibreOffice: NBV KPI = 1,739,837.50", near(dash["B7"].value, 1739837.50, 1), dash["B7"].value)
            check("LibreOffice: forecast base = 5,825,000", near(dash["B18"].value, 5825000, 1), dash["B18"].value)
            check("LibreOffice v3: committed 14,000 remaining -13,000",
                  near(dash["B28"].value, 14000, 1) and near(dash["B29"].value, -13000, 1),
                  (dash["B28"].value, dash["B29"].value))
            check("LibreOffice v3: insurance due/expired + verification counts",
                  dash["B30"].value in (1, 2) and dash["B31"].value == 1
                  and dash["B32"].value == 3,
                  (dash["B30"].value, dash["B31"].value, dash["B32"].value))
            mv = wb2["Register Movement"]
            check("LibreOffice v3: movement closing = NBV, all diffs 0",
                  near(mv["F6"].value, 1739837.50, 1)
                  and all(abs(mv.cell(row=r, column=7).value) < 0.005
                          for r in range(6, 17)), mv["F6"].value)
            check("LibreOffice v4: component NBV 150,666.67 CWIP remaining 690,000",
                  near(wb2["Components"]["N15"].value, 150666.67, 1)
                  and near(wb2["CWIP"]["J13"].value, 690000, 1),
                  (wb2["Components"]["N15"].value, wb2["CWIP"]["J13"].value))
            check("LibreOffice v4: capex approved-not-delivered 340,000 impairment indicated >0",
                  near(dash["B37"].value, 340000, 1)
                  and wb2["Impairment Reviews"]["P11"].value > 0,
                  (dash["B37"].value, wb2["Impairment Reviews"]["P11"].value))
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
check("README: live URL + v4 real-use features",
      "https://ahmedezzat72.github.io/fixed-assets-budget-forecast/" in readme
      and "الإصدار 4" in readme and "31/12/2026" in readme and "يبدأ فارغا" in readme
      and "المكونات والعمرات" in readme and "CWIP" in readme
      and "طلبات الإنفاق الرأسمالي" in readme and "مراجعات الاضمحلال" in readme
      and "نسخة احتياطية JSON" in readme and "مطابقة حركة الأصول" in readme
      and "يوم/شهر/سنة" in readme
      and "الوضع الليلي" in readme)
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

