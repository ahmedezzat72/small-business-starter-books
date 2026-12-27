#!/usr/bin/env python3
"""Tests for Small Business Starter Books.

Covers JS core logic (journal/TB/BS/cash), CSV, workbook structure/formulas,
LibreOffice recalculation when available, responsive statics, forbidden claims.
Run: python3 tests/run_tests.py
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
HTML = (ROOT / "index.html").read_text(encoding="utf-8")
README = (ROOT / "README.md").read_text(encoding="utf-8")

passed, failed = [], []


def check(name, cond, detail=""):
    (passed if cond else failed).append(name)
    print(("PASS " if cond else "FAIL ") + name + (f" — {detail}" if detail and not cond else ""))


# ---------- JS core logic via node ----------
core = re.search(r"/\* CORE START \*/(.*?)/\* CORE END \*/", HTML, re.S)
check("core JS block extractable", core is not None)
node = shutil.which("node")
check("node available for JS logic tests", node is not None)

if core and node:
    sample_csv = (ROOT / "sample-data.csv").read_text(encoding="utf-8")
    js = core.group(1) + f"""
const assert = require('assert');
const S = seedState();
const out = {{}};
// Seed integrity + zero-difference checks
out.accounts = S.accounts.length;
out.entries = S.entries.length;
const checks = allChecks(S);
out.allChecksOk = Object.values(checks).every(c => c.ok && c.diff === 0);
const tb = trialBalance(S), bs = balanceSheet(S), pl = profitLoss(S), cash = cashSummary(S), arap = arApSummary(S);
out.tb = [tb.totalDebit, tb.totalCredit, tb.diff];
out.bs = [bs.totalAssets, bs.totalLiabEquityProfit, bs.diff];
out.pl = [pl.totalRevenue, pl.totalExpenses, pl.netProfit];
out.cash = [cash.cash, cash.bank, cash.total, cash.tieDiff];
out.arap = [arap.receivables, arap.payables];
// Every seed entry balanced
out.seedBalanced = S.entries.every(e => entryTotals(e).diff === 0);
// Quick entry: all 9 types balanced with expected accounts
const types = ['sale_cash','sale_credit','purchase_cash','purchase_credit','expense','receipt','payment','owner_in','owner_out'];
out.quick = types.map(t => {{
  const e = buildQuickEntry({{type:t, date:'2026-12-23', amount:1000, cashAccount:'1010', expenseAccount:'5100', desc:'test'}});
  const v = validateEntry(S, e);
  return [t, v.ok, e.lines[0].account, e.lines[1].account, entryTotals(e).diff];
}});
// Validation rejects bad entries
out.rejectUnbalanced = !validateEntry(S, {{date:'2026-12-23', desc:'x', lines:[{{account:'1000',debit:100,credit:0}},{{account:'4000',debit:0,credit:90}}]}}).ok;
out.rejectUnknown = !validateEntry(S, {{date:'2026-12-23', desc:'x', lines:[{{account:'9999',debit:100,credit:0}},{{account:'4000',debit:0,credit:100}}]}}).ok;
out.rejectSingleLine = !validateEntry(S, {{date:'2026-12-23', desc:'x', lines:[{{account:'1000',debit:100,credit:0}}]}}).ok;
out.rejectBothSides = !validateEntry(S, {{date:'2026-12-23', desc:'x', lines:[{{account:'1000',debit:100,credit:100}},{{account:'4000',debit:0,credit:0}}]}}).ok;
let threw = false; try {{ buildQuickEntry({{type:'sale_cash', date:'2026-12-23', amount:0}}); }} catch(e) {{ threw = true; }}
out.rejectZeroAmount = threw;
// Adding a quick sale keeps all checks at zero and moves profit/cash exactly
const S2 = JSON.parse(JSON.stringify(S));
S2.entries.push(buildQuickEntry({{type:'sale_cash', date:'2026-12-24', amount:2000, cashAccount:'1000', desc:'extra'}}));
out.afterSaleChecksOk = Object.values(allChecks(S2)).every(c => c.ok);
out.afterSaleProfit = profitLoss(S2).netProfit;
out.afterSaleCash = cashSummary(S2).cash;
// CSV round-trip
const csv = entriesToCSV(S);
const back = importCSV(seedState(), csv);
out.csvRoundTrip = [back.accepted.length, back.rejected.length];
const S3 = seedState(); S3.entries = back.accepted;
out.csvRoundTripTbDiff = trialBalance(S3).diff;
out.csvRoundTripProfit = profitLoss(S3).netProfit;
// v2 real-use
const E = emptyState();
out.empty = [E.entries.length, E.accounts.every(a=>!a.openingDebit&&!a.openingCredit), trialBalance(E).diff, E.mode];
const D = seedState(); const draft = buildQuickEntry({{type:'sale_cash',date:'2026-12-24',amount:9999,desc:'draft'}}); draft.status='draft'; D.entries.push(draft);
out.draftExcluded = profitLoss(D).netProfit === 1150;
const R = seedState(); const rev = reverseEntry(R,'s1','2026-12-25','تصحيح تجريبي');
out.reversal = [rev.status, R.entries[0].status, profitLoss(R).netProfit, trialBalance(R).diff];
let revThrew=false; try{{ reverseEntry(R,'s1','2026-12-26','again'); }}catch(e){{ revThrew=true; }}
out.reversalTwiceRejected = revThrew;
const L = seedState(); L.lockedMonths=['2026-12'];
out.lockedRejected = !validateEntry(L,{{date:'2026-12-15',desc:'x',status:'posted',lines:[{{account:'1000',debit:10,credit:0}},{{account:'4000',debit:0,credit:10}}]}}).ok;
out.lockedDraftOk = validateEntry(L,{{date:'2026-12-15',desc:'x',status:'draft',lines:[{{account:'1000',debit:10,credit:0}},{{account:'4000',debit:0,credit:10}}]}}).ok;
const ar = importPreviewRows(seedState(), [['التاريخ','المرجع','البيان','كود الحساب','مدين','دائن','الحالة'],
 ['2026-12-01','A1','بيع','1000','١٠٠٠','0','مرحل'],['2026-12-01','A1','بيع','4000','0','1000','مرحل'],
 ['bad','A2','خطا','1000','50','0',''],['bad','A2','خطا','4000','0','40','']]);
out.arImport = [ar.accepted.length, ar.rejected.length, ar.rejected[0].row, ar.accepted[0].status];
const bk = restoreBackup(JSON.parse(JSON.stringify(makeBackup(seedState()))));
out.backupRoundTrip = [bk.entries.length, trialBalance(bk).diff];
let badBk=false; try{{ restoreBackup({{app:'other',state:seedState()}}); }}catch(e){{ badBk=true; }}
out.backupForeignRejected = badBk;
const mig = migrateState({{accounts:seedState().accounts,entries:[{{id:'x',date:'2026-01-01',desc:'old',source:'manual',lines:[{{account:'1000',debit:5,credit:0}},{{account:'4000',debit:0,credit:5}}]}}]}});
out.migration = [mig.entries[0].status, mig.mode, mig.version];
out.xmlSheets = (buildSpreadsheetML(seedState()).match(/<Worksheet /g)||[]).length;
out.exportSheetNames = exportSheets(seedState()).map(s=>s.name);
// CSV import rejects unbalanced + unknown-account groups, accepts good group
const bad = ['date,ref,description,source,account_code,debit,credit',
 '2026-12-25,BAD-1,unbalanced,import,1000,500,0',
 '2026-12-25,BAD-1,unbalanced,import,4000,0,400',
 '2026-12-25,BAD-2,unknown,import,9999,100,0',
 '2026-12-25,BAD-2,unknown,import,4000,0,100',
 '2026-12-25,OK-1,good,import,1000,300,0',
 '2026-12-25,OK-1,good,import,4000,0,300'].join('\\n');
const imp = importCSV(seedState(), bad);
out.csvImport = [imp.accepted.length, imp.rejected.length];
// Bundled sample-data.csv imports cleanly as 12 balanced entries
const sample = importCSV(seedState(), {json.dumps(sample_csv)});
out.sampleCsv = [sample.accepted.length, sample.rejected.length];
console.log(JSON.stringify(out));
"""
    with tempfile.TemporaryDirectory() as td:
        script = Path(td) / "core_test.js"
        script.write_text(js, encoding="utf-8")
        proc = subprocess.run([node, str(script)], capture_output=True, text=True, timeout=60)
    check("node core script runs", proc.returncode == 0, proc.stderr.strip()[:500])
    if proc.returncode == 0:
        o = json.loads(proc.stdout.strip().splitlines()[-1])
        check("seed has 17 accounts / 12 entries", o["accounts"] == 17 and o["entries"] == 12, str(o))
        check("all zero-difference checks pass on SAMPLE", o["allChecksOk"] is True)
        check("trial balance 139600 = 139600, diff 0", o["tb"] == [139600, 139600, 0], str(o["tb"]))
        check("balance sheet 115150 = 115150, diff 0", o["bs"] == [115150, 115150, 0], str(o["bs"]))
        check("P&L revenue 23600, expenses 22450, profit 1150", o["pl"] == [23600, 22450, 1150], str(o["pl"]))
        check("cash 23150 + bank 32800 = 55950, tie diff 0", o["cash"] == [23150, 32800, 55950, 0], str(o["cash"]))
        check("AR 9200 / AP 15000", o["arap"] == [9200, 15000], str(o["arap"]))
        check("every seed journal entry balanced", o["seedBalanced"] is True)
        expected_quick = {
            "sale_cash": ("1010", "4000"), "sale_credit": ("1100", "4000"),
            "purchase_cash": ("5000", "1010"), "purchase_credit": ("5000", "2000"),
            "expense": ("5100", "1010"), "receipt": ("1010", "1100"),
            "payment": ("2000", "1010"), "owner_in": ("1010", "3000"),
            "owner_out": ("3100", "1010"),
        }
        quick_ok = all(
            ok and (d, c) == expected_quick[t] and diff == 0
            for t, ok, d, c, diff in o["quick"]
        ) and len(o["quick"]) == 9
        check("9 quick-entry types generate correct balanced journals", quick_ok, str(o["quick"]))
        check("validation rejects unbalanced entry", o["rejectUnbalanced"] is True)
        check("validation rejects unknown account", o["rejectUnknown"] is True)
        check("validation rejects single-line entry", o["rejectSingleLine"] is True)
        check("validation rejects debit+credit on one line", o["rejectBothSides"] is True)
        check("quick entry rejects zero amount", o["rejectZeroAmount"] is True)
        check("checks stay zero after extra cash sale", o["afterSaleChecksOk"] is True)
        check("profit/cash move exactly by sale amount", o["afterSaleProfit"] == 3150 and o["afterSaleCash"] == 25150)
        check("CSV round-trip: 12 accepted, 0 rejected", o["csvRoundTrip"] == [12, 0], str(o["csvRoundTrip"]))
        check("CSV round-trip preserves TB diff 0 and profit", o["csvRoundTripTbDiff"] == 0 and o["csvRoundTripProfit"] == 1150)
        check("CSV import accepts 1 good, rejects 2 bad groups", o["csvImport"] == [1, 2], str(o["csvImport"]))
        check("sample-data.csv imports as 12 balanced entries", o["sampleCsv"] == [12, 0], str(o["sampleCsv"]))
        check("v2 empty start zero openings", o["empty"] == [0, True, 0, "empty"], str(o["empty"]))
        check("v2 draft excluded from reports", o["draftExcluded"] is True)
        check("v2 reversal cancels and stays balanced", o["reversal"] == ["posted", "reversed", -5350, 0], str(o["reversal"]))
        check("v2 double reversal rejected", o["reversalTwiceRejected"] is True)
        check("v2 locked month blocks posted, allows draft", o["lockedRejected"] and o["lockedDraftOk"])
        check("v2 Arabic import preview numbered errors", o["arImport"] == [1, 1, 4, "posted"], str(o["arImport"]))
        check("v2 JSON backup round-trip", o["backupRoundTrip"] == [12, 0], str(o["backupRoundTrip"]))
        check("v2 foreign backup rejected", o["backupForeignRejected"] is True)
        check("v2 old data migration preserves posted", o["migration"] == ["posted", "real", 2], str(o["migration"]))
        check("v2 formatted Excel export 6 sheets local", o["xmlSheets"] == 6, str(o["xmlSheets"]))

# ---------- Responsive / UX statics ----------
statics = {
    "Arabic RTL document": '<html lang="ar" dir="rtl">' in HTML,
    "viewport-fit=cover": "viewport-fit=cover" in HTML,
    "safe-area insets": "safe-area-inset" in HTML,
    "no page overflow guard": "overflow-x:hidden" in HTML,
    "tables scroll internally": ".table-wrap{overflow-x:auto" in HTML,
    "touch targets >=44px": "min-height:44px" in HTML,
    "inputs 16px (no iOS zoom)": "font-size:16px" in HTML,
    "fluid canvas charts": "width:100%" in HTML and "<canvas" in HTML,
    "breakpoints 1024/820/560/360": all(f"max-width:{w}px" in HTML for w in (1024, 820, 560, 360)),
    "localStorage persistence": "localStorage" in HTML,
    "wipe + sample optional": "wipeBtn" in HTML and "sampleBtn" in HTML and "مسح" in HTML,
    "v2 guide + opening wizard + lock": all(x in HTML for x in ("دليل الاستخدام","معالج الارصدة الافتتاحية","قفل الفترة","ملحوظات التدقيق")),
    "v2 json + excel local no CDN": "backupBtn" in HTML and "exportXlsBtn" in HTML and "cdn" not in HTML.lower(),
    "CSV import/export UI": "exportBtn" in HTML and "importFile" in HTML,
    "print stylesheet": "@media print" in HTML,
    "month checklist": "checklist" in HTML,
    "SAMPLE labelled": HTML.count("SAMPLE") >= 5,
    "honest limits disclaimer": "ليست إقفالًا محاسبيًا كاملًا" in HTML and "لأي إقرار ضريبي" in HTML and "ولا تدقيقًا" in HTML,
    "author + portfolio links": "أحمد عزت أحمد" in HTML and "https://ahmedezzat72.github.io/" in HTML,
    "project homepage link": "https://ahmedezzat72.github.io/small-business-starter-books/" in HTML,
}
for name, cond in statics.items():
    check("static: " + name, cond)

# ---------- Forbidden / dishonest claims scan ----------
forbidden = ["POS", "Odoo", "SAP", "QuickBooks", "Xero", "Power BI", "PowerBI",
             "VBA", "مبرمج", "خبير ضرائب", "مدقق معتمد", "إقفال شهري كامل مضمون"]
haystack = HTML + "\n" + README
for word in forbidden:
    check(f"forbidden claim absent: {word}", word not in haystack)

# ---------- Workbook ----------
build = subprocess.run([sys.executable, str(ROOT / "build_workbook.py")],
                       capture_output=True, text=True, timeout=120)
check("build_workbook.py runs", build.returncode == 0, build.stderr.strip()[:500])
xlsx = ROOT / "small-business-starter-books.xlsx"
check("workbook file generated", xlsx.exists() and xlsx.stat().st_size > 5000)

from openpyxl import load_workbook  # noqa: E402

wb = load_workbook(xlsx)
expected_sheets = ["لوحة المتابعة", "دليل الحسابات", "الإدخال السريع", "قيود اليومية",
                   "ميزان المراجعة", "التقارير", "قائمة الشهر"]
check("workbook has exactly the 7 Arabic sheets", wb.sheetnames == expected_sheets, str(wb.sheetnames))
check("all sheets RTL", all(wb[s].sheet_view.rightToLeft for s in expected_sheets))
check("all sheets print fit-to-width A4 landscape",
      all(wb[s].page_setup.fitToWidth == 1 and wb[s].page_setup.orientation == "landscape"
          for s in expected_sheets))

formulas = yellow = blue = 0
for ws in wb.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                formulas += 1
            fill = (c.fill.fgColor.rgb or "") if c.fill and c.fill.fgColor else ""
            if fill.endswith("FFF2CC"):
                yellow += 1
            if fill.endswith("DDEBF7"):
                blue += 1
check("workbook formulas present (>150)", formulas > 150, str(formulas))
check("yellow input cells present", yellow > 80, str(yellow))
check("blue formula cells present", blue > 100, str(blue))
check("data validations present (quick type / accounts / checklist)",
      len(wb["الإدخال السريع"].data_validations.dataValidation) >= 3
      and len(wb["قيود اليومية"].data_validations.dataValidation) >= 1
      and len(wb["قائمة الشهر"].data_validations.dataValidation) >= 1)
check("journal spare rows for new entries", wb["قيود اليومية"].max_row >= 48)
check("SAMPLE + limits text in workbook",
      "SAMPLE" in str(wb["لوحة المتابعة"]["A3"].value)
      and any("ليست إقفالًا" in str(c.value or "") for row in wb["قائمة الشهر"].iter_rows() for c in row))

# ---------- LibreOffice recalculation ----------
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as td:
        env = dict(os.environ, HOME=td)
        proc = subprocess.run(
            [soffice, "--headless", "--calc", "--convert-to", "xlsx",
             "--outdir", td, str(xlsx)],
            capture_output=True, text=True, timeout=180, env=env)
        converted = Path(td) / xlsx.name
        check("LibreOffice recalculates workbook", proc.returncode == 0 and converted.exists(),
              (proc.stderr or proc.stdout).strip()[:400])
        if converted.exists():
            rwb = load_workbook(converted, data_only=True)
            dash = rwb["لوحة المتابعة"]
            diffs = [dash.cell(row=r, column=4).value for r in range(5, 10)]
            check("LO: all 5 dashboard check diffs = 0",
                  all(v is not None and abs(v) < 0.005 for v in diffs), str(diffs))
            check("LO: cash+bank KPI = 55950", abs((dash["B7"].value or 0) - 55950) < 0.005, str(dash["B7"].value))
            check("LO: net profit KPI = 1150", abs((dash["B12"].value or 0) - 1150) < 0.005, str(dash["B12"].value))
            tb = rwb["ميزان المراجعة"]
            check("LO: TB totals 139600 / 139600 diff 0",
                  abs((tb["C24"].value or 0) - 139600) < 0.005
                  and abs((tb["D24"].value or 0) - 139600) < 0.005
                  and abs((tb["C25"].value or 0)) < 0.005,
                  f"{tb['C24'].value} {tb['D24'].value} {tb['C25'].value}")
            rep = rwb["التقارير"]
            check("LO: P&L revenue 23600 expenses 22450 profit 1150",
                  abs((rep["B8"].value or 0) - 23600) < 0.005
                  and abs((rep["B17"].value or 0) - 22450) < 0.005
                  and abs((rep["B18"].value or 0) - 1150) < 0.005,
                  f"{rep['B8'].value} {rep['B17'].value} {rep['B18'].value}")
            check("LO: BS assets 115150 and diff 0",
                  abs((rep["E11"].value or 0) - 115150) < 0.005
                  and abs((rep["E23"].value or 0)) < 0.005,
                  f"{rep['E11'].value} {rep['E23'].value}")
            quick = rwb["الإدخال السريع"]
            check("LO: quick-entry examples generate accounts + zero diff",
                  str(quick["G5"].value) == "1000" and str(quick["H5"].value) == "4000"
                  and str(quick["G6"].value) == "5300" and str(quick["H6"].value) == "1000"
                  and abs((quick["K5"].value or 0)) < 0.005,
                  f"{quick['G5'].value} {quick['H5'].value} {quick['G6'].value} {quick['H6'].value} {quick['K5'].value}")
else:
    print("SKIP LibreOffice recalculation (not installed)")

# ---------- Deliverable files ----------
for fname in ["index.html", "README.md", "preview.svg", "sample-data.csv",
              "build_workbook.py", "small-business-starter-books.xlsx", "tests/run_tests.py"]:
    p = ROOT / fname
    check(f"file exists: {fname}", p.exists() and p.stat().st_size > 200)

print(f"\n{len(passed)} passed, {len(failed)} failed")
if failed:
    print("FAILED:", "; ".join(failed))
    sys.exit(1)

# --- Ahmed formatted Excel export check ---
def _excel_export_check():
    import pathlib as _p
    _html = (_p.Path(__file__).resolve().parent.parent / "index.html").read_text(encoding="utf-8")
    assert "buildSpreadsheetML" in _html, "local excel export missing"
    assert "تصدير تقرير Excel" in _html, "excel export button missing"
    assert "cdn" not in _html.lower(), "CDN must be removed"
    print("PASS formatted Excel export present")
_excel_export_check()

