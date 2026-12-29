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
PASSED = 0


def check(name, condition, detail=""):
    global PASSED
    if condition:
        PASSED += 1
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
    check("no external deps and no CDN",
          "<script src" not in html and "<link" not in html
          and "jsdelivr" not in html.lower() and "exceljs" not in html.lower()
          and "cdn" not in html.lower())
    check("version banner v4 real use",
          "الاصدار 4 — 2026-12-29 للاستخدام الحقيقي" in html)
    check("no shadda in html", "\u0651" not in html)
    rems = [float(x) for x in re.findall(r"font-size:\s*([0-9.]+)rem", html)]
    check("no font below 13px in rem", all(v * 16 >= 13 for v in rems), str(rems))
    check("reduced motion and tabular nums",
          "prefers-reduced-motion" in html and "tabular-nums" in html)
    for token in ["localStorage", "sampleBtn", "clearBtn", "exportBtn", "excelBtn",
                  "importFile", "backupBtn", "restoreFile", "blindToggle", "revealBtn",
                  "recountBtn", "approveBtn", "reopenBtn", "lockBtn", "unlockBtn",
                  "statusFilter", "abcFilter", "importPreview", "journalBody", "abcBody",
                  "auditList", "categoryChart", "balanceChart",
                  "thresholdPct", "thresholdValue", "@media print",
                  "overflow-x:auto", "inventory-count-variance-control-v1",
                  "مسح", "دليل الاستخدام", "queueBody", "paretoBody", "dailyCap",
                  "fBin", "fTrigger", "fMoved", "prefers-color-scheme",
                  "planWeeks", "planCapacity", "planBody", "planWeeksBody",
                  "recountQueueBody", "trendBody", "trendClassBody", "trendChart",
                  "escalateBtn", "wfEscalationDecision", "wfEscalationNote",
                  "inventory-count-variance-control-v4",
                  "inventory-count-variance-control-v3", "printPlanBtn"]:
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


// v2: empty start, sample state totals unchanged, migration from v1 shape
assert.strictEqual(app.emptyState().items.length, 0);
const sample = app.sampleState();
assert.strictEqual(sample.items.length, 10);
assert.strictEqual(app.computeKpis(sample.items, sample.thresholds).totalVariance, -4047);
const migrated = app.migrateState({items: app.SAMPLE_ITEMS, thresholds: {pct: 5, value: 500}});
assert.strictEqual(migrated.items.length, 10);
assert.strictEqual(migrated.items[0].status, "pending");
assert.strictEqual(migrated.version, 4);

// import Arabic headers, numbered errors, duplicates, skip bad rows
let rows = [["كود الصنف","اسم الصنف","الفئة","الكمية الدفترية","الكمية المعدودة","تكلفة الوحدة","شهر الجرد"],
  ["A1","صنف اول","فئة",10,9,5,"2026-12"],
  ["A1","مكرر","فئة",1,1,1,"2026-12"],
  ["A2","سالب","فئة",-1,1,1,"2026-12"],
  ["A3","شهر غلط","فئة",1,1,1,"2026-13"]];
let prev = app.importPreview(rows, [], {});
assert.strictEqual(prev.accepted.length, 1);
assert.strictEqual(prev.rejected.length, 3);
assert.strictEqual(prev.rejected[0].row, 3);
assert.ok(prev.rejected[0].errors.join(" ").includes("مكرر"));
// import English headers + duplicate against existing + locked month
rows = [["code","name","bookQty","countedQty","unitCost","countMonth","status"],
  ["A1","dup existing",1,1,1,"2026-12","pending"],
  ["B1","locked",1,1,1,"2026-11","pending"],
  ["B2","ok arabic status",2,2,3,"2026-12","معتمد"]];
prev = app.importPreview(rows, ["A1"], {"2026-11": {}});
assert.strictEqual(prev.accepted.length, 0); // approved without approver also rejected
assert.strictEqual(prev.rejected.length, 3);
// CSV round trip keeps v2 fields
const rtItem = app.normalizeItem({code:"X1",name:"صنف, بفاصلة",category:"ف",unit:"قطعة",location:"مخزن",
  bookQty:10,countedQty:8,unitCost:2,recountQty:9,counterName:"احمد",countMonth:"2026-12",
  countDate:"2026-12-27",status:"recounted",reason:"تلف"});
const rt = app.parseCsv(app.toCsv([rtItem]));
assert.strictEqual(rt.length, 1);
assert.strictEqual(rt[0].recountQty, 9);
assert.strictEqual(rt[0].status, "recounted");
assert.strictEqual(rt[0].reason, "تلف");
assert.strictEqual(app.calcVariance(rt[0], T).varianceQty, -1); // recount qty is final

// backup validation: foreign, duplicate, invalid rejected; good round trip
assert.throws(() => app.restoreBackup({app: "other", state: {items: []}}));
assert.throws(() => app.restoreBackup({app: app.APP_ID, state: {items: [rtItem, rtItem]}}));
assert.throws(() => app.restoreBackup({app: app.APP_ID, state: {items: [{code:"Z",name:"z",bookQty:-1,countedQty:0,unitCost:1}]}}));
const restored = app.restoreBackup(JSON.parse(JSON.stringify(app.makeBackup(sample))));
assert.strictEqual(restored.items.length, 10);

// recount, approval needs reason over threshold, approved locked, reopen needs reason
let st = app.sampleState();
let res = app.approveItem(st, "INV-003", "مدير", "2026-12-27");
assert.strictEqual(res.ok, false); // movement during count blocks approval
st.items.find(i => i.code === "INV-003").reasonNote = "استلام موثق اثناء العد";
res = app.approveItem(st, "INV-003", "مدير", "2026-12-27");
assert.strictEqual(res.ok, true);
assert.ok(app.guardItemEditable(st, st.items.find(i => i.code === "INV-003")).length > 0);
assert.strictEqual(app.applyRecount(st, "INV-003", 190, "احمد").ok, false);
assert.strictEqual(app.reopenItem(st, "INV-003", "").ok, false);
assert.strictEqual(app.reopenItem(st, "INV-003", "مراجعة").ok, true);
res = app.applyRecount(st, "INV-003", 190, "احمد");
assert.strictEqual(res.ok, true);
assert.strictEqual(st.items.find(i => i.code === "INV-003").status, "recounted");
assert.strictEqual(app.applyRecount(st, "INV-003", -1, "احمد").ok, false);
assert.strictEqual(app.applyRecount(st, "INV-003", 190, "").ok, false);

// month lock blocks recount, approval, import; unlock needs reason and audits
assert.strictEqual(app.lockMonth(st, "2026-12").ok, true);
assert.strictEqual(app.applyRecount(st, "INV-001", 114, "احمد").ok, false);
assert.strictEqual(app.approveItem(st, "INV-005", "مدير", "2026-12-27").ok, false);
assert.strictEqual(app.unlockMonth(st, "2026-12", "").ok, false);
assert.strictEqual(app.unlockMonth(st, "2026-12", "تصحيح").ok, true);
assert.ok(st.auditLog.some(e => e.action === "فك قفل شهر"));

// ABC classification, cycle, next due, overdue
const abc = app.abcClassification(sample.items, "2027-02-01");
assert.strictEqual(abc["INV-003"].cls, "A");
assert.strictEqual(abc["INV-003"].cycleMonths, 1);
assert.strictEqual(abc["INV-003"].nextDue, "2027-01-27");
assert.strictEqual(abc["INV-003"].overdue, true);
assert.strictEqual(abc["INV-005"].cls, "C");
assert.strictEqual(abc["INV-005"].cycleMonths, 6);
assert.strictEqual(app.addMonths("2026-01-31", 1), "2026-02-28");
assert.strictEqual(app.isValidDateStr("2026-02-30"), false);
assert.strictEqual(app.isValidMonth("2026-13"), false);

// journal preview balanced, shortage and surplus lines
const j = app.journalPreview(sample.items, T, app.DEFAULT_ACCOUNTS);
assert.strictEqual(j.shortage, 4342);
assert.strictEqual(j.surplus, 295);
assert.strictEqual(j.totalDebit, 4637);
assert.strictEqual(j.totalCredit, 4637);
assert.strictEqual(j.difference, 0);
assert.strictEqual(j.balanced, true);
assert.strictEqual(j.lines.length, 4);

// local Excel XML export, no network
const xml = app.buildExcelXml([{name:"ملخص",headers:["المؤشر","القيمة"],rows:[["اجمالي",-4047]],totalRow:0}], "2026-12-27");
assert.ok(xml.includes("Excel.Sheet") && xml.includes("-4047") && xml.includes("ملخص"));

// v3: daily queue, Pareto, accuracy by class, separation of duties, slow moving
const q = app.dailyCountQueue(sample.items, "2026-12-28", 15);
assert.strictEqual(q.rows[0].code, "INV-006"); // trigger + slow moving first
assert.ok(q.rows.some(r => r.code === "INV-003")); // movement during count
assert.strictEqual(app.dailyCountQueue(sample.items, "2026-12-28", 1).rows.length, 1);
assert.ok(q.annualCounts > 0);
const par = app.rootCausePareto(sample.items, T);
assert.strictEqual(par.totalCount, 9);
assert.strictEqual(par.totalValue, 4637);
assert.strictEqual(par.checkCount, 0);
assert.strictEqual(par.checkCum, 0);
assert.strictEqual(par.rows[0].reason, "خطا وحدة قياس");
assert.strictEqual(par.rows[0].absValue, 1740);
assert.ok(par.rows[0].vital && !par.rows[par.rows.length - 1].vital);
const acc = app.accuracyByClass(sample.items, T, "2026-12-28");
assert.strictEqual(acc.A.total + acc.B.total + acc.C.total, 10);
assert.strictEqual(acc.C.exact, 1);
assert.strictEqual(app.isSlowMoving(sample.items.find(i => i.code === "INV-006"), "2026-12-28"), true);
assert.strictEqual(app.daysBetween("2026-12-01", "2026-12-28"), 27);
let st3 = app.sampleState();
assert.strictEqual(app.applyRecount(st3, "INV-001", 114, "قائم بالعد (SAMPLE)").ok, false);
assert.strictEqual(app.applyRecount(st3, "INV-001", 114, "مراجع").ok, true);
assert.strictEqual(st3.items[0].counterName, "قائم بالعد (SAMPLE)"); // original kept
assert.strictEqual(st3.items[0].recountBy, "مراجع");
assert.strictEqual(app.approveItem(st3, "INV-001", "مراجع", "2026-12-28").ok, false);
assert.strictEqual(app.approveItem(st3, "INV-001", "قائم بالعد (SAMPLE)", "2026-12-28").ok, false);
assert.ok(app.validateItem(app.normalizeItem({code:"Y",name:"y",bookQty:1,countedQty:1,unitCost:1,trigger:"غلط"}), []).length > 0);
const rt3 = app.parseCsv(app.toCsv(sample.items));
assert.strictEqual(rt3.find(i => i.code === "INV-003").bin, "F-2-1");
assert.strictEqual(rt3.find(i => i.code === "INV-003").movedDuringCount, true);
const v2backup = app.restoreBackup({app: app.APP_ID, version: 2, state: {items: [{code:"X",name:"x",bookQty:1,countedQty:1,unitCost:2,countMonth:"2026-12"}]}});
assert.strictEqual(v2backup.items[0].bin, "");
assert.strictEqual(v2backup.settings.dailyCap, 15);


// v4: recount queue priority, aging, escalation, third count, accept decision
const rq = app.recountQueue(sample.items, T, "2027-01-06");
assert.deepStrictEqual(rq.rows.map(r => r.code),
  ["INV-003", "INV-010", "INV-006", "INV-001", "INV-009"]);
assert.strictEqual(rq.rows[0].priority, 1);
assert.strictEqual(rq.rows[0].ageDays, 10);
assert.strictEqual(rq.counts.pending, 5);
assert.strictEqual(rq.open, 5);
let st4 = app.sampleState();
assert.strictEqual(app.applyRecount(st4, "INV-003", 189, "مراجع", "2026-12-28").ok, true);
assert.strictEqual(app.recountStateOf(st4.items[2], T), "escalated");
assert.strictEqual(app.approveItem(st4, "INV-003", "مدير", "2026-12-29").ok, false);
assert.strictEqual(app.escalateRecount(st4, "INV-003", "third_count", "", "مدير").ok, false);
assert.strictEqual(app.escalateRecount(st4, "INV-003", "third_count", "فرق كبير", "مراجع").ok, false);
assert.strictEqual(app.escalateRecount(st4, "INV-003", "third_count", "فرق كبير يحتاج حسم", "مدير", "2026-12-29").ok, true);
assert.strictEqual(app.applyRecount(st4, "INV-003", 200, "مراجع").ok, false); // third counter differs
const third = app.applyRecount(st4, "INV-003", 200, "عداد ثالث", "2026-12-29");
assert.strictEqual(third.ok, true);
assert.strictEqual(third.third, true);
assert.strictEqual(app.calcVariance(st4.items[2], T).varianceValue, 0);
assert.strictEqual(app.recountStateOf(st4.items[2], T), "recounted");
assert.strictEqual(app.approveItem(st4, "INV-003", "مدير", "2026-12-29").ok, true);
assert.strictEqual(app.applyRecount(st4, "INV-010", 42, "مراجع", "2026-12-28").ok, true);
assert.strictEqual(app.recountStateOf(st4.items.find(i => i.code === "INV-010"), T), "escalated");
assert.strictEqual(app.escalateRecount(st4, "INV-010", "accept_variance", "تلف موثق", "مدير").ok, true);
assert.strictEqual(app.recountStateOf(st4.items.find(i => i.code === "INV-010"), T), "resolved");
assert.strictEqual(app.approveItem(st4, "INV-010", "مدير", "2026-12-29").ok, true);
assert.strictEqual(app.applyRecount(st4, "INV-001", 119, "مراجع").ok, true);
assert.strictEqual(app.recountStateOf(st4.items[0], T), "recounted");
// locked month blocks escalation too
app.lockMonth(st4, "2026-12");
assert.strictEqual(app.escalateRecount(st4, "INV-006", "accept_variance", "x", "مدير").ok, false);
app.unlockMonth(st4, "2026-12", "تصحيح");

// v4: cycle-count plan capacity, overdue first, workload, unscheduled spill
const plan = app.cycleCountPlan(sample.items, "2026-12-29", {weeks: 8, capacityPerDay: 2});
assert.strictEqual(plan.totalScheduled, 4);
assert.strictEqual(plan.beyondHorizon, 6);
assert.strictEqual(plan.weeks[4].total, 4);
assert.strictEqual(plan.weeks[4].A, 4);
assert.strictEqual(plan.weeks.reduce((s, w) => s + w.total, 0), plan.totalScheduled);
const perDay = {};
plan.rows.forEach(r => { perDay[r.scheduledDate] = (perDay[r.scheduledDate] || 0) + 1; });
assert.ok(Object.values(perDay).every(n => n <= 2));
const oldItems = sample.items.map(i => Object.assign({}, i, {countDate: "2026-10-27"}));
const planOld = app.cycleCountPlan(oldItems, "2026-12-29", {weeks: 4, capacityPerDay: 2});
assert.strictEqual(planOld.overdueCount, 4);
assert.ok(planOld.rows.slice(0, 4).every(r => r.overdue && r.cls === "A"));
assert.deepStrictEqual(planOld.rows.slice(0, 4).map(r => r.scheduledDate),
  ["2026-12-29", "2026-12-29", "2026-12-30", "2026-12-30"]);
const many = Array.from({length: 40}, (_, i) => app.normalizeItem(
  {code: "M" + i, name: "صنف " + i, bookQty: 10, countedQty: 10, unitCost: 10, countMonth: "2026-12"}));
const planMany = app.cycleCountPlan(many, "2026-12-29", {weeks: 4, capacityPerDay: 1});
assert.strictEqual(planMany.totalScheduled, 28);
assert.strictEqual(planMany.unscheduled.length, 12);

// v4: shrinkage trend math, by class, zero checks, SAMPLE single month only
const trend = app.shrinkageTrend(sample.items, T, "2026-12-29");
assert.strictEqual(trend.months.length, 1);
assert.strictEqual(trend.months[0].month, "2026-12");
assert.strictEqual(trend.months[0].bookValue, 89330);
assert.strictEqual(trend.months[0].shortage, -4342);
assert.strictEqual(trend.months[0].overage, 295);
assert.strictEqual(trend.months[0].net, -4047);
assert.ok(Math.abs(trend.months[0].shrinkagePct - 4.8606) < 0.001);
assert.strictEqual(trend.months[0].accuracyPct, 10);
assert.strictEqual(trend.checkNet, 0);
assert.strictEqual(trend.checkParts, 0);
assert.strictEqual(trend.byClass.reduce((s, r) => s + r.net, 0), -4047);
assert.strictEqual(trend.classTotals.find(r => r.cls === "A").net, -3498);
const twoMonths = [
  app.normalizeItem({code: "T1", name: "a", bookQty: 100, countedQty: 90, unitCost: 10, countMonth: "2026-11", countDate: "2026-11-27"}),
  app.normalizeItem({code: "T2", name: "b", bookQty: 50, countedQty: 50, unitCost: 10, countMonth: "2026-12", countDate: "2026-12-27"}),
  app.normalizeItem({code: "T3", name: "c", bookQty: 0, countedQty: 2, unitCost: 10, countMonth: "2026-12", countDate: "2026-12-27"})];
const trend2 = app.shrinkageTrend(twoMonths, T, "2026-12-29");
assert.strictEqual(trend2.months.length, 2);
assert.strictEqual(trend2.months[0].shrinkagePct, 10);
assert.strictEqual(trend2.months[1].accuracyPct, 50);
assert.strictEqual(trend2.checkNet, 0);
assert.strictEqual(app.shrinkageTrend([], T).months.length, 0);
assert.strictEqual(app.shrinkageTrend([], T).totals.shrinkagePct, 0);

// v4: export sheets present in local Excel XML
const xml4 = app.buildExcelXml([
  {name: "خطة الجرد الدوري", headers: ["الكود"], rows: [["INV-003"]], totalRow: -1},
  {name: "قائمة اعادة العد", headers: ["الكود"], rows: [["INV-003"]], totalRow: -1},
  {name: "اتجاه العجز", headers: ["الشهر"], rows: [["2026-12"]], totalRow: -1}], "2026-12-29");
assert.ok(xml4.includes("خطة الجرد الدوري") && xml4.includes("قائمة اعادة العد") && xml4.includes("اتجاه العجز"));

// v4: migration from v3 shape + backup/CSV carry new fields
const v3backup = app.restoreBackup({app: app.APP_ID, version: 3, state: {
  items: [{code: "X", name: "x", bookQty: 1, countedQty: 1, unitCost: 2, countMonth: "2026-12"}],
  settings: {blind: false, revealed: true, dailyCap: 9}}});
assert.strictEqual(v3backup.version, 4);
assert.strictEqual(v3backup.settings.planWeeks, 6);
assert.strictEqual(v3backup.settings.planCapacity, 5);
assert.strictEqual(v3backup.settings.dailyCap, 9);
assert.strictEqual(v3backup.items[0].escalationDecision, "");
assert.strictEqual(v3backup.items[0].thirdCountQty, null);
const backup4 = JSON.stringify(app.makeBackup(st4));
assert.ok(backup4.includes("accept_variance") && backup4.includes("planWeeks"));
const rt4 = app.parseCsv(app.toCsv(st4.items));
assert.strictEqual(rt4.find(i => i.code === "INV-010").escalationDecision, "accept_variance");
assert.strictEqual(rt4.find(i => i.code === "INV-003").thirdCountQty, 200);
assert.ok(app.validateItem({code: "Y", name: "y", bookQty: 1, countedQty: 1,
  unitCost: 1, countMonth: "2026-12", escalationDecision: "غلط"}, []).length > 0);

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
        blocks = re.findall(r"<script>(.*?)</script>", html, re.S)
        ui_js = Path(tmp) / "ui.js"
        ui_js.write_text("\n".join(blocks), encoding="utf-8")
        syntax2 = subprocess.run([node, "--check", str(ui_js)],
                                 capture_output=True, text=True)
        check("node --check on all script blocks", syntax2.returncode == 0, syntax2.stderr)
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
        expected = ["Home", "لوحة المتابعة", "إدخال", "تقرير", "قيد التسوية", "جدول الجرد الدوري", "قائمة العد اليومية", "Pareto الاسباب", "خطة الجرد الدوري", "قائمة اعادة العد", "اتجاه العجز", "فحوصات", "شرح"]
        check("workbook sheets", wb.sheetnames == expected, str(wb.sheetnames))
        check("all sheets RTL",
              all(wb[s].sheet_view.rightToLeft for s in expected))
        entry = wb["إدخال"]
        check("thresholds seeded", entry["B3"].value == 0.05 and entry["B4"].value == 500)
        check("variance qty formula uses recount qty when present", "P7" in str(entry["I7"].value) and "G7" in str(entry["I7"].value))
        check("variance value formula", "I7*H7" in str(entry["J7"].value))
        check("variance % zero-guard formula", "IF(F7=0,0" in str(entry["K7"].value))
        check("recount formula uses thresholds",
              "$B$3" in str(entry["L7"].value) and "$B$4" in str(entry["L7"].value))
        check("spare rows carry formulas", str(entry["I36"].value).startswith("="))
        check("home first and guide last", wb.sheetnames[0] == "Home" and wb.sheetnames[-1] == "شرح")
        check("back link on every sheet after Home",
              all("Home" in str(wb[s]["A2"].value) for s in expected[1:]))
        check("home links to sheets", wb["Home"]["A5"].hyperlink is not None)
        check("entry v2 headers", [entry.cell(row=6, column=c).value for c in (13, 14, 16, 17, 19, 21)]
              == ["الحالة", "سبب الفرق", "كمية اعادة العد", "المعتمد", "شهر الجرد", "تصنيف ABC"])
        check("abc formula in entry", "SUMIF" in str(entry["U7"].value))
        journal = wb["قيد التسوية"]
        check("journal preview formulas", "SUMIF" in str(journal["B8"].value)
              and str(journal["B12"].value) == "=SUM(B8:B11)")
        abc_sheet = wb["جدول الجرد الدوري"]
        check("abc schedule formulas", "EDATE" in str(abc_sheet["G6"].value)
              and "TODAY" in str(abc_sheet["H6"].value))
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
              and "SUMPRODUCT(ABS(D4:D15))" in str(checks["D17"].value))
        check("entry v3 headers", [entry.cell(row=6, column=c).value for c in (22, 23, 24, 25, 26)]
              == ["خانة الرف", "القائم باعادة العد", "تاريخ اخر حركة", "محفز عد اضافي", "حركة اثناء العد"])
        pareto = wb["Pareto الاسباب"]
        check("pareto formulas", "COUNTIFS" in str(pareto["B4"].value)
              and "SUMIFS" in str(pareto["C4"].value) and str(pareto["B17"].value) == "=SUM(B4:B16)")
        queue = wb["قائمة العد اليومية"]
        check("daily queue blind sheet formulas", "إدخال" in str(queue["A4"].value)
              and queue["G4"].value is None)
        check("entry v4 headers", [entry.cell(row=6, column=c).value for c in range(27, 35)]
              == ["تاريخ بدء اعادة العد", "تاريخ اعادة العد", "قرار التصعيد",
                  "ملاحظة التصعيد", "كمية العد الثالث", "القائم بالعد الثالث",
                  "صاحب قرار التصعيد", "تاريخ التصعيد"])
        check("entry variance uses third count first", "AE7" in str(entry["I7"].value))
        plan_sheet = wb["خطة الجرد الدوري"]
        check("plan inputs seeded", plan_sheet["B3"].value == 5 and plan_sheet["B4"].value == 6)
        check("plan schedule + workload formulas",
              "COUNTIFS" in str(plan_sheet["E8"].value)
              and "INT(($I18-1)" in str(plan_sheet["J18"].value)
              and "COUNTIF($L$18:$L$47" in str(plan_sheet["I18"].value))
        recount_sheet = wb["قائمة اعادة العد"]
        check("recount queue state + priority formulas",
              "مصعد لقرار المعتمد" in str(recount_sheet["G4"].value)
              and "SUMPRODUCT" in str(recount_sheet["A4"].value)
              and "DATEVALUE" in str(recount_sheet["H4"].value))
        trend_sheet = wb["اتجاه العجز"]
        check("trend month + class formulas",
              trend_sheet["A9"].value == "2026-12"
              and "SUMIFS" in str(trend_sheet["D9"].value)
              and str(trend_sheet["F16"].value) == "=SUM(F4:F15)"
              and "SUMIFS" in str(trend_sheet["D19"].value))
        # Recompute SAMPLE totals in Python and compare with expected values.
        items = [(entry.cell(row=r, column=6).value,
                  entry.cell(row=r, column=7).value,
                  entry.cell(row=r, column=8).value) for r in range(7, 17)]
        total = sum((c - b) * cost for b, c, cost in items)
        check("workbook SAMPLE total variance = -4047", approx(total, -4047), str(total))


FORBIDDEN = [
    r"\bPOS\b", r"\bOdoo\b", r"\bSAP\b", r"\bQuickBooks\b", r"\bXero\b",
    r"Power\s*BI", r"\bIFRS\b", r"fluent\s+English", r"tax\s+filing",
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
    print(f"checks passed: {PASSED}, failed: {len(FAILURES)}")
    if FAILURES:
        print(f"FAILED: {len(FAILURES)} check(s): {', '.join(FAILURES)}")
        return 1
    print("ALL TESTS PASSED")
    return 0




if __name__ == "__main__":
    raise SystemExit(main())
