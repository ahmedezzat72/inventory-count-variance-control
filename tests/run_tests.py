#!/usr/bin/env python3
"""Runnable tests for the inventory count variance control project.

Usage: python3 tests/run_tests.py
Checks required files, JS syntax + calculation logic (via node, if present),
the Excel workbook builder output, and scans for forbidden claim words.
"""
import csv
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FAILURES = []


def check(name, condition, detail=""):
    status = "PASS" if condition else "FAIL"
    print(f"[{status}] {name}" + (f" — {detail}" if detail and not condition else ""))
    if not condition:
        FAILURES.append(name)


def approx(a, b, tol=1e-9):
    return abs(a - b) <= tol


def test_files_and_html():
    for rel in ["index.html", "README.md", "sample-data.csv",
                "build_workbook.py", "preview.svg", "tests/run_tests.py"]:
        check(f"exists: {rel}", (ROOT / rel).is_file())
    html = (ROOT / "index.html").read_text(encoding="utf-8")
    check("html is Arabic RTL", 'lang="ar"' in html and 'dir="rtl"' in html)
    check("no external dependencies",
          "<script src" not in html and "<link" not in html
          and "cdn" not in html.lower())
    for token in ["localStorage", "restoreBtn", "clearBtn", "exportBtn",
                  "importFile", "categoryChart", "balanceChart",
                  "thresholdPct", "thresholdValue", "@media print",
                  "overflow-x:auto"]:
        check(f"html contains {token}", token in html)
    rows = list(csv.DictReader((ROOT / "sample-data.csv").open(encoding="utf-8")))
    check("sample-data.csv has 10 SAMPLE rows",
          len(rows) == 10 and all("SAMPLE" in r["name"] for r in rows))
    check("csv columns match app fields",
          list(rows[0].keys()) == ["code", "name", "category", "unit",
                                   "location", "bookQty", "countedQty", "unitCost"])
    return html


def extract_js(html):
    match = re.search(r"<script>(.*?)</script>", html, re.S)
    assert match, "no <script> block found"
    return match.group(1)


NODE_HARNESS = r"""
const fs = require("fs");
const assert = require("assert");
const app = require(process.argv[2]);
const T = {pct: 5, value: 500};

// variance qty / value / %
let r = app.calcVariance({bookQty: 200, countedQty: 188, unitCost: 145}, T);
assert.strictEqual(r.varianceQty, -12);
assert.strictEqual(r.varianceValue, -1740);
assert.ok(Math.abs(r.variancePct - (-6)) < 1e-9);
assert.strictEqual(r.recount, true);

// divide-by-zero guard: book qty 0 -> pct 0, recount decided by value
r = app.calcVariance({bookQty: 0, countedQty: 3, unitCost: 10}, T);
assert.strictEqual(r.variancePct, 0);
assert.strictEqual(r.varianceValue, 30);
assert.strictEqual(r.recount, false);
r = app.calcVariance({bookQty: 0, countedQty: 100, unitCost: 10}, T);
assert.strictEqual(r.variancePct, 0);
assert.strictEqual(r.recount, true); // value 1000 >= 500

// recount by % only / by value only / exact count never recounts
assert.strictEqual(app.calcVariance({bookQty: 50, countedQty: 47, unitCost: 1}, T).recount, true);
assert.strictEqual(app.calcVariance({bookQty: 1000, countedQty: 990, unitCost: 100}, T).recount, true);
assert.strictEqual(app.calcVariance({bookQty: 60, countedQty: 60, unitCost: 42}, T).recount, false);
assert.strictEqual(app.calcVariance({bookQty: 60, countedQty: 60, unitCost: 42}, {pct: 0, value: 0}).recount, false);

// SAMPLE KPIs
const k = app.computeKpis(app.SAMPLE_ITEMS, app.DEFAULT_THRESHOLDS);
assert.strictEqual(k.count, 10);
assert.strictEqual(k.totalVariance, -4047);
assert.strictEqual(k.shortage, -4342);
assert.strictEqual(k.recountCount, 5);

// category aggregation sums back to the total
const cats = app.varianceByCategory(app.SAMPLE_ITEMS, T);
assert.strictEqual(cats.reduce((s, c) => s + c.value, 0), -4047);
assert.strictEqual(cats.find(c => c.category === "مواد غذائية").value, -3112);

// shortage vs surplus + accuracy + worst item
const bal = app.shortageSurplus(app.SAMPLE_ITEMS, T);
assert.strictEqual(bal.shortage, -4342);
assert.strictEqual(bal.surplus, 295);
assert.strictEqual(bal.accuracyPct, 10);
assert.strictEqual(bal.worst.code, "INV-003");

// CSV round-trip + parsing the shipped sample-data.csv
const parsed = app.parseCsv(app.toCsv(app.SAMPLE_ITEMS));
assert.strictEqual(parsed.length, 10);
assert.strictEqual(parsed[2].code, "INV-003");
assert.strictEqual(parsed[2].bookQty, 200);
const shipped = app.parseCsv(fs.readFileSync(process.argv[3], "utf8"));
assert.strictEqual(shipped.length, 10);
assert.strictEqual(app.computeKpis(shipped, T).totalVariance, -4047);

console.log("node logic assertions: all passed");
"""


def test_js(html):
    js = extract_js(html)
    node = shutil.which("node")
    if not node:
        print("[SKIP] node not available — JS syntax/logic checks skipped")
        return
    with tempfile.TemporaryDirectory() as tmp:
        app_js = Path(tmp) / "app.js"
        app_js.write_text(js, encoding="utf-8")
        syntax = subprocess.run([node, "--check", str(app_js)],
                                capture_output=True, text=True)
        check("node --check on extracted JS", syntax.returncode == 0, syntax.stderr)
        harness = Path(tmp) / "harness.js"
        harness.write_text(NODE_HARNESS, encoding="utf-8")
        run = subprocess.run(
            [node, str(harness), str(app_js), str(ROOT / "sample-data.csv")],
            capture_output=True, text=True)
        check("calculation-logic assertions via node", run.returncode == 0,
              run.stderr.strip()[-500:])
        if run.returncode == 0:
            print("       " + run.stdout.strip())


def test_workbook():
    try:
        from openpyxl import load_workbook
    except ImportError:
        check("openpyxl available", False, "pip install openpyxl")
        return
    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / "wb.xlsx"
        run = subprocess.run(
            [sys.executable, str(ROOT / "build_workbook.py"), str(out)],
            capture_output=True, text=True)
        check("workbook builder runs", run.returncode == 0, run.stderr[-500:])
        if run.returncode != 0:
            return
        wb = load_workbook(out)
        expected = ["شرح", "لوحة المتابعة", "إدخال", "تقرير", "فحوصات"]
        check("workbook sheets", wb.sheetnames == expected, str(wb.sheetnames))
        check("all sheets RTL",
              all(wb[s].sheet_view.rightToLeft for s in expected))
        entry = wb["إدخال"]
        check("thresholds seeded", entry["B3"].value == 0.05 and entry["B4"].value == 500)
        check("variance qty formula", "G7-F7" in str(entry["I7"].value))
        check("variance value formula", "I7*H7" in str(entry["J7"].value))
        check("variance % zero-guard formula", "IF(F7=0,0" in str(entry["K7"].value))
        check("recount formula uses thresholds",
              "$B$3" in str(entry["L7"].value) and "$B$4" in str(entry["L7"].value))
        check("spare rows carry formulas", str(entry["I36"].value).startswith("="))
        check("input cells yellow / formula cells blue",
              entry["F7"].fill.fgColor.rgb.endswith("FFF2CC")
              and entry["J7"].fill.fgColor.rgb.endswith("DDEBF7"))
        check("freeze panes + filter + print setup",
              entry.freeze_panes == "A7" and entry.auto_filter.ref is not None
              and entry.page_setup.orientation == "landscape"
              and entry.sheet_properties.pageSetUpPr.fitToPage)
        dash = wb["لوحة المتابعة"]
        check("dashboard KPI formulas",
              "COUNTA" in str(dash["A4"].value) and "SUM(" in str(dash["C4"].value)
              and "COUNTIF" in str(dash["C7"].value))
        check("dashboard has a chart", len(dash._charts) >= 1)
        report = wb["تقرير"]
        check("report SUMIF/COUNTIFS formulas",
              "SUMIF" in str(report["C4"].value) and "COUNTIFS" in str(report["D4"].value))
        checks = wb["فحوصات"]
        check("checks zero-difference formulas",
              str(checks["D4"].value) == "=B4-C4"
              and "SUMPRODUCT(ABS(" in str(checks["D10"].value))
        # Recompute SAMPLE totals in Python and compare with expected values.
        items = [(entry.cell(row=r, column=6).value,
                  entry.cell(row=r, column=7).value,
                  entry.cell(row=r, column=8).value) for r in range(7, 17)]
        total = sum((c - b) * cost for b, c, cost in items)
        check("workbook SAMPLE total variance = -4047", approx(total, -4047), str(total))


FORBIDDEN = [
    r"\bPOS\b", r"\bOdoo\b", r"\bSAP\b", r"\bQuickBooks\b", r"\bXero\b",
    r"Power\s*BI", r"fluent\s+English", r"tax\s+filing",
    r"full\s+month-end\s+closing", r"professional\s+programmer",
    r"expert\s+developer",
]


def test_forbidden_claims():
    targets = ["index.html", "README.md", "sample-data.csv",
               "build_workbook.py", "preview.svg"]
    for rel in targets:
        text = (ROOT / rel).read_text(encoding="utf-8")
        hits = [p for p in FORBIDDEN if re.search(p, text, re.I)]
        check(f"no forbidden claims in {rel}", not hits, ", ".join(hits))
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    check("README honest positioning",
          "Ahmed Ezzat Ahmed" in readme and "SAMPLE" in readme
          and "Microsoft 365 Excel" in readme)


def main():
    html = test_files_and_html()
    test_js(html)
    test_workbook()
    test_forbidden_claims()
    print()
    if FAILURES:
        print(f"FAILED: {len(FAILURES)} check(s): {', '.join(FAILURES)}")
        return 1
    print("ALL TESTS PASSED")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
