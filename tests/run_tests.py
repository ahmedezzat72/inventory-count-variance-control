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
                "build_workbook.py", "preview.svg", "tests/run_tests.py",
                "tests/fixtures/company-inventory.csv",
                "tests/fixtures/restaurant-inventory.csv",
                "tests/fixtures/restaurant-inventory.xlsx"]:
        check(f"exists: {rel}", (ROOT / rel).is_file())
    html = (ROOT / "index.html").read_text(encoding="utf-8")
    check("html is Arabic RTL", 'lang="ar"' in html and 'dir="rtl"' in html)
    check("no external deps and no CDN",
          "<script src" not in html and "<link" not in html
          and "jsdelivr" not in html.lower() and "exceljs" not in html.lower()
          and "cdn" not in html.lower())
    check("version banner v5 with day/month/year date",
          "الإصدار 5 بتاريخ 01/01/2027" in html and "الإصدار 5 بتاريخ 2027-01-01" not in html)
    check("plain Arabic, no old jargon labels",
          all(x not in html for x in ["الوضع الاعمى مفعول", "مصعد", "قرار التصعيد عند",
              "محفز عد اضافي", "افق الخطة", "عبء اسابيع", "قيد العد", "الصيغة YYYY",
              "حد نسبة الفرق المطلق", "خانة الرف", "ليه يعد اليوم"]))
    check("dates explained as day/month/year",
          "يوم/شهر/سنة" in html and "27/12/2026" in html)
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
                  "inventory-count-variance-control-v5",
                  "inventory-count-variance-control-v4",
                  "inventory-count-variance-control-v3", "printPlanBtn",
                  "approvalValueLimit", "investigationBody",
                  "investigationSummaryBody", "invClassFilter", "invStatusFilter",
                  "invSearch", "fInvClass", "fDocReceipt", "fDocDamage",
                  "fCorrectiveAction", "fActionOwner", "fActionDue", "fActionStatus",
                  "سجل تحقيق الفروق والإجراءات التصحيحية", "فوق حد اعتماد القيمة",
                  "فرق متكرر", "لسه بيتحقق"]:
        check(f"html contains {token}", token in html)
    rows = list(csv.DictReader((ROOT / "sample-data.csv").open(encoding="utf-8")))
    check("sample-data.csv has 10 SAMPLE rows",
          len(rows) == 10 and all("SAMPLE" in r["اسم الصنف"] for r in rows))
    check("sample-data.csv Arabic headers and day/month/year dates",
          list(rows[0].keys()) == ["كود الصنف", "اسم الصنف", "الفئة", "الوحدة",
              "الموقع أو المخزن", "الكمية في الدفاتر", "الكمية المعدودة فعليا",
              "تكلفة الوحدة بالجنيه", "شهر الجرد", "تاريخ العد",
              "تصنيف تحقيق الفرق", "راجع مستندات الاستلام", "راجع مستندات الصرف",
              "راجع التحويلات", "راجع المرتجعات", "راجع وحدة القياس", "راجع التلف",
              "الإجراء التصحيحي", "مسؤول الإجراء التصحيحي",
              "تاريخ استحقاق الإجراء التصحيحي", "حالة الإجراء التصحيحي"]
          and rows[0]["شهر الجرد"] == "01/12/2026"
          and rows[0]["تاريخ العد"] == "27/12/2026")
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
assert.strictEqual(migrated.version, 5);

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
assert.ok(st.auditLog.some(e => e.action === "فك قفل شهر الجرد"));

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
assert.strictEqual(par.rows[0].reason, "خطأ في وحدة القياس");
assert.strictEqual(par.rows[0].absValue, 1740);
assert.ok(par.rows[0].vital && !par.rows[par.rows.length - 1].vital);
const acc = app.accuracyByClass(sample.items, T, "2026-12-28");
assert.strictEqual(acc.A.total + acc.B.total + acc.C.total, 10);
assert.strictEqual(acc.C.exact, 1);
assert.strictEqual(app.isSlowMoving(sample.items.find(i => i.code === "INV-006"), "2026-12-28"), true);
assert.strictEqual(app.daysBetween("2026-12-01", "2026-12-28"), 27);
let st3 = app.sampleState();
assert.strictEqual(app.applyRecount(st3, "INV-001", 114, "من قام بالعد (SAMPLE)").ok, false);
assert.strictEqual(app.applyRecount(st3, "INV-001", 114, "مراجع").ok, true);
assert.strictEqual(st3.items[0].counterName, "من قام بالعد (SAMPLE)"); // original kept
assert.strictEqual(st3.items[0].recountBy, "مراجع");
assert.strictEqual(app.approveItem(st3, "INV-001", "مراجع", "2026-12-28").ok, false);
assert.strictEqual(app.approveItem(st3, "INV-001", "من قام بالعد (SAMPLE)", "2026-12-28").ok, false);
// free-text reason/trigger from a real file is kept, not rejected
assert.strictEqual(app.validateItem(app.normalizeItem({code:"Y",name:"y",bookQty:1,countedQty:1,unitCost:1,trigger:"سبب من ملف الشركة",reason:"سبب مكتوب بحرية"}), []).length, 0);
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
  {name: "قائمة إعادة العد", headers: ["كود الصنف"], rows: [["INV-003"]], totalRow: -1},
  {name: "العجز حسب الشهر", headers: ["شهر الجرد"], rows: [[{excelDate: "2026-12-01"}]], totalRow: -1}], "2026-12-29");
assert.ok(xml4.includes("خطة الجرد الدوري") && xml4.includes("قائمة إعادة العد") && xml4.includes("العجز حسب الشهر"));
assert.ok(xml4.includes("01/01/2027") && xml4.includes("dd/mm/yyyy") && xml4.includes("DisplayRightToLeft"));

// v4: migration from v3 shape + backup/CSV carry new fields
const v3backup = app.restoreBackup({app: app.APP_ID, version: 3, state: {
  items: [{code: "X", name: "x", bookQty: 1, countedQty: 1, unitCost: 2, countMonth: "2026-12"}],
  settings: {blind: false, revealed: true, dailyCap: 9}}});
assert.strictEqual(v3backup.version, 5);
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


// plain dates: display day/month/year, import accepts every real form
assert.strictEqual(app.formatDateDMY("2026-12-27"), "27/12/2026");
assert.strictEqual(app.formatMonthDMY("2026-12"), "01/12/2026");
assert.strictEqual(app.formatDateTimeDMY("2026-12-29T10:30:00.000Z"), "29/12/2026 10:30");
assert.strictEqual(app.parseImportDate("27/12/2026"), "2026-12-27");
assert.strictEqual(app.parseImportDate("7/1/2027"), "2027-01-07");
assert.strictEqual(app.parseImportDate("27-12-2026"), "2026-12-27");
assert.strictEqual(app.parseImportDate("2026-12-27"), "2026-12-27");
assert.strictEqual(app.parseImportDate(46383), "2026-12-27"); // Excel date cell serial
assert.strictEqual(app.parseImportDate("46383"), "2026-12-27");
assert.strictEqual(app.parseImportDate("٢٧/١٢/٢٠٢٦"), "2026-12-27");
assert.strictEqual(app.parseImportDate("31/02/2026"), null);
assert.strictEqual(app.parseImportDate("امبارح"), null);
assert.strictEqual(app.parseImportMonth("01/12/2026"), "2026-12");
assert.strictEqual(app.parseImportMonth("12/2026"), "2026-12");
assert.strictEqual(app.parseImportMonth("2026-12"), "2026-12");
assert.strictEqual(app.parseImportMonth("ديسمبر 2026"), "2026-12");
assert.strictEqual(app.parseImportMonth(46383), "2026-12");
assert.strictEqual(app.parseImportNumber("1,200.50"), 1200.5);
assert.strictEqual(app.parseImportNumber("29,5"), 29.5);
assert.strictEqual(app.parseImportNumber("١٢٠٠"), 1200);
assert.strictEqual(app.parseImportNumber("950 جنيه"), 950);
assert.ok(isNaN(app.parseImportNumber("كثير")));

// CSV export: Arabic headers, day/month/year, round-trip keeps everything
const csvOut = app.toCsv(sample.items);
assert.ok(csvOut.startsWith("كود الصنف,اسم الصنف,"));
assert.ok(csvOut.includes("01/12/2026") && csvOut.includes("27/12/2026"));
assert.ok(!csvOut.includes("2026-12-27") && !csvOut.includes("bookQty"));
const csvBack = app.parseCsv(csvOut);
assert.strictEqual(csvBack.length, 10);
assert.strictEqual(app.computeKpis(csvBack, T).totalVariance, -4047);
assert.strictEqual(app.computeKpis(csvBack, T).shortage, -4342);
assert.strictEqual(csvBack.find(i => i.code === "INV-003").movedDuringCount, true);
assert.strictEqual(csvBack.find(i => i.code === "INV-003").reason, "خطأ في وحدة القياس");

// Excel export -> re-import the exported file: same items, totals, variances
const sheets = app.buildExportSheets(sample.items, T, app.DEFAULT_ACCOUNTS, "2026-12-29", sample.settings);
assert.strictEqual(sheets[0].name, "بيانات الجرد");
assert.strictEqual(sheets[0].headers[0], "كود الصنف");
const dataTotalRow = sheets[0].rows[sheets[0].totalRow];
assert.strictEqual(dataTotalRow[0], "الإجمالي");
const resultSheet = sheets.find(s => s.name === "نتائج الجرد");
assert.strictEqual(resultSheet.rows[resultSheet.totalRow][11], -4047);
const reportXml = app.buildExcelXml(sheets, "2026-12-29");
assert.ok(reportXml.includes('ss:Type="DateTime"'));
assert.ok(reportXml.includes("dd/mm/yyyy") && reportXml.includes("DisplayRightToLeft"));
assert.ok(reportXml.includes("تاريخ التقرير 29/12/2026"));
const backRows = app.parseSpreadsheetMlRows(reportXml);
const backPrev = app.importPreview(backRows, [], {});
assert.strictEqual(backPrev.accepted.length, 10);
assert.strictEqual(backPrev.rejected.length, 0);
assert.strictEqual(backPrev.skippedTotals, 1);
const backKpis = app.computeKpis(backPrev.accepted, T);
assert.strictEqual(backKpis.totalVariance, -4047);
assert.strictEqual(backKpis.shortage, -4342);
assert.strictEqual(backKpis.surplus, 295);
assert.strictEqual(backKpis.recountCount, 5);
sample.items.forEach(orig => {
  const back = backPrev.accepted.find(i => i.code === orig.code);
  assert.ok(back, orig.code);
  assert.strictEqual(app.calcVariance(back, T).varianceValue,
    app.calcVariance(orig, T).varianceValue);
  assert.strictEqual(back.countMonth, orig.countMonth);
  assert.strictEqual(back.countDate, orig.countDate);
});

// realistic company fixture: synonym headers, ignored variance column, total row
const companyText = fs.readFileSync(process.argv[4] + "/company-inventory.csv", "utf8");
const companyPrev = app.importPreview(
  app.trimRowsToHeader(app.parseCsvRows(companyText)), [], {});
assert.strictEqual(companyPrev.accepted.length, 5);
assert.strictEqual(companyPrev.rejected.length, 0);
assert.strictEqual(companyPrev.skippedTotals, 1);
assert.ok(companyPrev.ignored.includes("فرق الكمية"));
assert.ok(companyPrev.mapping.some(m => m.field === "bookQty" && m.label === "الكمية في الدفاتر"));
const companyKpis = app.computeKpis(companyPrev.accepted, T);
assert.strictEqual(companyKpis.totalVariance, -141);
assert.strictEqual(companyKpis.shortage, -2041);
assert.strictEqual(companyKpis.surplus, 1900);
assert.strictEqual(companyPrev.accepted[0].countDate, "2026-12-27");
assert.strictEqual(companyPrev.accepted[3].bookQty, 200); // Arabic-Indic digits

// realistic restaurant fixture: English synonyms, Excel serial date, decimal comma
const restText = fs.readFileSync(process.argv[4] + "/restaurant-inventory.csv", "utf8");
const restPrev = app.importPreview(
  app.trimRowsToHeader(app.parseCsvRows(restText)), [], {});
assert.strictEqual(restPrev.accepted.length, 5);
assert.strictEqual(restPrev.rejected.length, 0);
const restKpis = app.computeKpis(restPrev.accepted, T);
assert.strictEqual(restKpis.totalVariance, -2521);
assert.strictEqual(restKpis.shortage, -3301);
assert.strictEqual(restKpis.surplus, 780);
assert.strictEqual(restPrev.accepted[0].countDate, "2026-12-27"); // serial 46383
assert.strictEqual(restPrev.accepted[3].countedQty, 29.5); // 29,5 decimal comma
assert.strictEqual(restPrev.accepted[4].countMonth, "2026-12"); // ديسمبر 2026

// clear Arabic import errors, no English field names
const badPrev = app.importPreview([
  ["رقم الصنف", "البيان", "الرصيد بالنظام", "الرصيد الفعلي", "سعر الوحدة", "تاريخ الجرد"],
  ["X1", "صنف", "كثير", 1, 5, "32/13/2026"],
  ["X2", "صنف ثان", 10, "", 5, "27/12/2026"]], [], {});
assert.strictEqual(badPrev.accepted.length, 0);
const badText = badPrev.rejected.map(r => r.errors.join(" ")).join(" ");
assert.ok(badText.includes("الكمية في الدفاتر") && badText.includes("27/12/2026"));
assert.ok(!badText.includes("bookQty") && !badText.includes("countDate"));
assert.throws(() => app.importPreview([["أ", "ب"], ["1", "2"]], [], {}),
  /الأعمدة المطلوبة غير موجودة/);


// v5: SAMPLE investigation fields, totals and book value unchanged
const sample5 = app.sampleState();
assert.strictEqual(sample5.version, 5);
assert.strictEqual(sample5.settings.approvalValueLimit, 5000);
const k5 = app.computeKpis(sample5.items, app.effectiveThresholds(sample5));
assert.strictEqual(k5.count, 10);
assert.strictEqual(k5.totalVariance, -4047);
assert.strictEqual(k5.shortage, -4342);
assert.strictEqual(k5.surplus, 295);
assert.strictEqual(sample5.items.reduce((s, i) => s + i.bookQty * i.unitCost, 0), 89330);
assert.strictEqual(sample5.items.find(i => i.code === "INV-003").investigationClass, "لسه بيتحقق");
assert.strictEqual(sample5.items.find(i => i.code === "INV-010").actionStatus, "تم");
const reg5 = app.investigationRegister(sample5.items, app.effectiveThresholds(sample5), "2027-01-01");
assert.strictEqual(reg5.rows.length, 9);
assert.strictEqual(reg5.totalVarianceValue, -4047);
assert.strictEqual(reg5.check, 0);
assert.strictEqual(reg5.byClass.reduce((s, b) => s + b.value, 0), -4047);
assert.strictEqual(reg5.byClass.reduce((s, b) => s + b.count, 0), 9);
assert.strictEqual(reg5.openActions, 2);
assert.strictEqual(reg5.overdueActions, 1); // INV-003 open, due 30/12/2026
assert.strictEqual(reg5.rows.find(r => r.code === "INV-003").overdue, true);
assert.strictEqual(reg5.rows.find(r => r.code === "INV-001").overdue, false);
assert.strictEqual(reg5.rows.find(r => r.code === "INV-010").docsReviewed, 4);
assert.strictEqual(reg5.missingClassification, 6);
assert.strictEqual(reg5.overLimitCount, 0);
// register filters
assert.strictEqual(app.investigationRegister(sample5.items, app.effectiveThresholds(sample5),
  "2027-01-01", {classification: "لسه بيتحقق"}).rows.length, 1);
assert.strictEqual(app.investigationRegister(sample5.items, app.effectiveThresholds(sample5),
  "2027-01-01", {actionStatus: "تم"}).rows[0].code, "INV-010");
assert.strictEqual(app.investigationRegister(sample5.items, app.effectiveThresholds(sample5),
  "2027-01-01", {search: "INV-001"}).rows.length, 1);
assert.strictEqual(app.investigationRegister(sample5.items, app.effectiveThresholds(sample5),
  "2027-01-01", {classification: "__none"}).rows.length, 6);

// v5: migration v4 -> v5 defaults empty, JSON v5 and older backups accepted
const v4backup = app.restoreBackup({app: app.APP_ID, version: 4, state: {
  items: [{code: "X", name: "x", bookQty: 1, countedQty: 1, unitCost: 2, countMonth: "2026-12"}],
  thresholds: {pct: 5, value: 500}, settings: {blind: false, revealed: true, dailyCap: 9}}});
assert.strictEqual(v4backup.version, 5);
assert.strictEqual(v4backup.settings.approvalValueLimit, 5000);
assert.strictEqual(v4backup.items[0].investigationClass, "");
assert.strictEqual(v4backup.items[0].docReceipt, false);
assert.strictEqual(v4backup.items[0].correctiveAction, "");
assert.strictEqual(v4backup.items[0].actionStatus, "");
const backup5 = app.makeBackup(sample5);
assert.strictEqual(backup5.version, 5);
assert.ok(JSON.stringify(backup5).includes("approvalValueLimit"));
assert.ok(JSON.stringify(backup5).includes("لسه بيتحقق"));
assert.strictEqual(app.restoreBackup(JSON.parse(JSON.stringify(backup5))).items.length, 10);
assert.strictEqual(app.restoreBackup({app: app.APP_ID, version: 1,
  state: {items: [{code: "Y", name: "y", bookQty: 1, countedQty: 1, unitCost: 1}]}}).version, 5);
// custom limit survives migration, bad limit falls back to default
assert.strictEqual(app.migrateState({items: [], settings: {approvalValueLimit: 2500}})
  .settings.approvalValueLimit, 2500);
assert.strictEqual(app.migrateState({items: [], settings: {approvalValueLimit: -3}})
  .settings.approvalValueLimit, 5000);

// v5: value approval limit separate from recount threshold, decision blocks approval
let st5 = app.emptyState();
st5.thresholds = {pct: 5, value: 10000}; // recount value threshold high
st5.items = [app.normalizeItem({code: "BIG", name: "صنف كبير", bookQty: 10000,
  countedQty: 9940, unitCost: 100, countMonth: "2026-12", counterName: "العداد",
  reason: "تلف"})]; // variance -6000, pct -0.6: inside recount, over approval limit
const eff5 = app.effectiveThresholds(st5);
assert.strictEqual(app.calcVariance(st5.items[0], eff5).overThreshold, false);
assert.strictEqual(app.isOverApprovalLimit(st5.items[0], eff5), true);
assert.strictEqual(app.needsApproverDecision(st5.items[0], eff5), true);
assert.strictEqual(app.recountStateOf(st5.items[0], eff5), "escalated");
assert.strictEqual(app.breachType(app.calcVariance(st5.items[0], eff5), eff5),
  "فوق حد اعتماد القيمة");
const rq5 = app.recountQueue(st5.items, eff5, "2027-01-01");
assert.strictEqual(rq5.rows.length, 1);
assert.strictEqual(rq5.rows[0].overApprovalLimit, true);
assert.strictEqual(app.approveItem(st5, "BIG", "المعتمد", "2027-01-01").ok, false);
assert.strictEqual(app.escalateRecount(st5, "BIG", "accept_variance", "سبب", "العداد").ok, false);
assert.strictEqual(app.escalateRecount(st5, "BIG", "accept_variance", "", "المعتمد").ok, false);
assert.strictEqual(app.escalateRecount(st5, "BIG", "accept_variance",
  "راجعنا المستندات والفرق مقبول", "المعتمد", "2027-01-01").ok, true);
assert.strictEqual(app.approveItem(st5, "BIG", "المعتمد", "2027-01-01").ok, true);
// exactly at the limit is not over it; raising the limit unblocks
let st5b = app.emptyState();
st5b.items = [app.normalizeItem({code: "EQ", name: "x", bookQty: 100, countedQty: 50,
  unitCost: 100, countMonth: "2026-12", counterName: "العداد", reason: "تلف"})];
assert.strictEqual(app.isOverApprovalLimit(st5b.items[0], app.effectiveThresholds(st5b)), false);
st5b.settings.approvalValueLimit = 4000;
assert.strictEqual(app.isOverApprovalLimit(st5b.items[0], app.effectiveThresholds(st5b)), true);
// over both limits: recount first, then decision, approver differs from recounter
let st5c = app.emptyState();
st5c.items = [app.normalizeItem({code: "BOTH", name: "x", bookQty: 1000, countedQty: 900,
  unitCost: 100, countMonth: "2026-12", counterName: "العداد", reason: "تلف"})];
assert.strictEqual(app.recountStateOf(st5c.items[0], app.effectiveThresholds(st5c)), "pending");
assert.strictEqual(app.approveItem(st5c, "BOTH", "المعتمد", "2027-01-01").ok, false);
assert.strictEqual(app.escalateRecount(st5c, "BOTH", "accept_variance", "سبب", "المعتمد").ok, false);
assert.strictEqual(app.applyRecount(st5c, "BOTH", 905, "المراجع", "2027-01-01").ok, true);
assert.strictEqual(app.recountStateOf(st5c.items[0], app.effectiveThresholds(st5c)), "escalated");
assert.ok(app.breachType(app.calcVariance(st5c.items[0], app.effectiveThresholds(st5c)),
  app.effectiveThresholds(st5c)).includes("فوق حد اعتماد القيمة"));
assert.strictEqual(app.escalateRecount(st5c, "BOTH", "accept_variance", "سبب", "المراجع").ok, false);
assert.strictEqual(app.escalateRecount(st5c, "BOTH", "accept_variance", "سبب موثق", "المعتمد").ok, true);
assert.strictEqual(app.approveItem(st5c, "BOTH", "المعتمد", "2027-01-01").ok, true);
// third-count decision before any recount: next count is the extra count
let st5d = app.emptyState();
st5d.thresholds = {pct: 5, value: 10000};
st5d.items = [app.normalizeItem({code: "TC", name: "x", bookQty: 10000, countedQty: 9940,
  unitCost: 100, countMonth: "2026-12", counterName: "العداد", reason: "تلف"})];
assert.strictEqual(app.escalateRecount(st5d, "TC", "third_count", "عد إضافي", "المعتمد").ok, true);
assert.strictEqual(app.approveItem(st5d, "TC", "المعتمد", "2027-01-01").ok, false);
assert.strictEqual(app.applyRecount(st5d, "TC", 10000, "المراجع", "2027-01-01").ok, true);
assert.strictEqual(app.calcVariance(st5d.items[0], app.effectiveThresholds(st5d)).varianceValue, 0);
assert.strictEqual(app.approveItem(st5d, "TC", "المعتمد", "2027-01-01").ok, true);

// v5: overdue logic, repeat variance across months, no netting across locations
const repeatItems = [
  app.normalizeItem({code: "R1", name: "x", location: "مخزن أ", bookQty: 10, countedQty: 8,
    unitCost: 10, countMonth: "2026-11", investigationClass: "عجز غير مفسر",
    actionStatus: "مفتوح", actionDueDate: "2026-12-01"}),
  app.normalizeItem({code: "R1", name: "x", location: "مخزن ب", bookQty: 10, countedQty: 12,
    unitCost: 10, countMonth: "2026-12", investigationClass: "زيادة غير مفسرة",
    actionStatus: "تم", actionDueDate: "2026-12-01"}),
  app.normalizeItem({code: "R2", name: "y", location: "مخزن أ", bookQty: 5, countedQty: 5,
    unitCost: 10, countMonth: "2026-12", investigationClass: "خطأ عد"})];
const regR = app.investigationRegister(repeatItems, T, "2027-01-01");
assert.strictEqual(regR.rows.length, 3); // zero variance with a class stays in the register
assert.strictEqual(regR.repeatCodes.length, 1);
assert.strictEqual(regR.repeatCodes[0].code, "R1");
assert.strictEqual(regR.repeatCodes[0].months, 2);
assert.ok(regR.rows.filter(r => r.code === "R1").every(r => r.repeat && r.repeatMonths === 2));
assert.strictEqual(regR.rows.find(r => r.location === "مخزن أ").varianceValue, -20);
assert.strictEqual(regR.rows.find(r => r.location === "مخزن ب").varianceValue, 20);
assert.strictEqual(regR.check, 0);
assert.strictEqual(regR.overdueActions, 1); // open + due before today; done is not overdue
assert.strictEqual(app.investigationRegister(repeatItems, T, "2026-12-01").overdueActions, 0);

// v5: import new headers Arabic and English, numbered errors for bad values
let prev5 = app.importPreview([
  ["كود الصنف","اسم الصنف","الكمية في الدفاتر","الكمية المعدودة فعليا","تكلفة الوحدة",
   "تصنيف تحقيق الفرق","راجع مستندات الاستلام","راجع الصرف","الإجراء التصحيحي",
   "مسؤول الإجراء","تاريخ استحقاق الإجراء","حالة الإجراء"],
  ["I1","صنف",10,8,5,"خطأ عد","نعم","لا","تدريب العدادين","أمين المخزن","15/01/2027","مفتوح"],
  ["I2","صنف ثان",10,8,5,"تصنيف غلط","نعم","لا","","","","مفتوح"]], [], {});
assert.strictEqual(prev5.accepted.length, 1);
assert.strictEqual(prev5.accepted[0].investigationClass, "خطأ عد");
assert.strictEqual(prev5.accepted[0].docReceipt, true);
assert.strictEqual(prev5.accepted[0].docIssue, false);
assert.strictEqual(prev5.accepted[0].actionDueDate, "2027-01-15");
assert.strictEqual(prev5.accepted[0].actionStatus, "مفتوح");
assert.strictEqual(prev5.rejected.length, 1);
assert.strictEqual(prev5.rejected[0].row, 3);
assert.ok(prev5.rejected[0].errors.join(" ").includes("تصنيف تحقيق الفرق"));
prev5 = app.importPreview([
  ["code","name","bookQty","countedQty","unitCost","investigationClass","docReceipt",
   "docDamage","correctiveAction","actionOwner","actionDueDate","actionStatus"],
  ["I3","item",10,12,5,"unexplained surplus","yes","no","check returns","owner",
   "2027-02-01","open"]], [], {});
assert.strictEqual(prev5.accepted.length, 1);
assert.strictEqual(prev5.accepted[0].investigationClass, "زيادة غير مفسرة");
assert.strictEqual(prev5.accepted[0].docReceipt, true);
assert.strictEqual(prev5.accepted[0].actionStatus, "مفتوح");
assert.strictEqual(prev5.accepted[0].actionDueDate, "2027-02-01");
// shipped sample-data.csv carries investigation fields and same totals
const shipped5 = app.parseCsv(fs.readFileSync(process.argv[3], "utf8"));
assert.strictEqual(shipped5.find(i => i.code === "INV-003").investigationClass, "لسه بيتحقق");
assert.strictEqual(shipped5.find(i => i.code === "INV-003").actionDueDate, "2026-12-30");
assert.strictEqual(app.computeKpis(shipped5, T).totalVariance, -4047);
// CSV and Excel export round-trip preserve investigation fields and totals
const rt5 = app.parseCsv(app.toCsv(sample5.items));
assert.strictEqual(rt5.find(i => i.code === "INV-010").investigationClass, "تلف أو انخفاض قيمة");
assert.strictEqual(rt5.find(i => i.code === "INV-010").docDamage, true);
assert.strictEqual(rt5.find(i => i.code === "INV-001").actionOwner, "مسؤول المخزن (SAMPLE)");
assert.strictEqual(app.computeKpis(rt5, T).totalVariance, -4047);
const sheets5 = app.buildExportSheets(sample5.items, app.effectiveThresholds(sample5),
  app.DEFAULT_ACCOUNTS, "2027-01-01", sample5.settings);
const invSheet = sheets5.find(s => s.name === "تحقيق الفروق");
assert.ok(invSheet && sheets5.find(s => s.name === "ملخص تحقيق الفروق"));
assert.strictEqual(invSheet.rows[invSheet.totalRow][5], -4047);
assert.ok(sheets5.find(s => s.name === "ملخص").rows.some(r => r[1] === 5000));
const xml5 = app.buildExcelXml(sheets5, "2027-01-01");
assert.ok(xml5.includes("تحقيق الفروق") && xml5.includes("الإصدار 5 بتاريخ 01/01/2027"));
const back5 = app.importPreview(app.parseSpreadsheetMlRows(xml5), [], {});
assert.strictEqual(back5.accepted.length, 10);
assert.strictEqual(back5.rejected.length, 0);
assert.strictEqual(app.computeKpis(back5.accepted, T).totalVariance, -4047);
assert.strictEqual(back5.accepted.find(i => i.code === "INV-003").investigationClass, "لسه بيتحقق");
assert.strictEqual(back5.accepted.find(i => i.code === "INV-003").docUnit, true);
assert.strictEqual(back5.accepted.find(i => i.code === "INV-001").actionDueDate, "2027-01-05");
assert.strictEqual(back5.accepted.find(i => i.code === "INV-010").actionStatus, "تم");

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
            [node, str(harness), str(app_js), str(ROOT / "sample-data.csv"),
             str(ROOT / "tests" / "fixtures")],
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
        expected = ["Home", "لوحة المتابعة", "إدخال", "تقرير", "قيد التسوية", "جدول الجرد الدوري", "قائمة العد اليومية", "أسباب الفروق", "خطة الجرد الدوري", "قائمة إعادة العد", "العجز حسب الشهر", "تحقيق الفروق", "فحوصات", "شرح"]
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
              == ["حالة الصنف", "سبب الفرق", "كمية إعادة العد", "اسم المعتمد", "شهر الجرد", "تصنيف ABC"])
        from datetime import datetime as _dt
        check("entry month is a real date shown day/month/year",
              isinstance(entry["S7"].value, _dt) and entry["S7"].value.day == 1
              and entry["S7"].value.month == 12 and entry["S7"].number_format == "dd/mm/yyyy")
        check("entry last movement and flagged dates are real dd/mm/yyyy dates",
              isinstance(entry["X7"].value, _dt) and entry["X7"].number_format == "dd/mm/yyyy"
              and isinstance(entry["AA7"].value, _dt)
              and entry["AA7"].number_format == "dd/mm/yyyy")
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
              and "SUMPRODUCT(ABS(D4:D17))" in str(checks["D19"].value))
        check("entry v3 headers", [entry.cell(row=6, column=c).value for c in (22, 23, 24, 25, 26)]
              == ["مكان الصنف على الرف", "اسم من قام بإعادة العد", "تاريخ آخر حركة",
                  "سبب إضافي لعد الصنف", "حدث صرف أو استلام وقت العد؟"])
        pareto = wb["أسباب الفروق"]
        check("pareto formulas", "COUNTIFS" in str(pareto["B4"].value)
              and "SUMIFS" in str(pareto["C4"].value) and str(pareto["B17"].value) == "=SUM(B4:B16)")
        queue = wb["قائمة العد اليومية"]
        check("daily queue blind sheet formulas", "إدخال" in str(queue["A4"].value)
              and queue["G4"].value is None)
        check("entry v4 headers", [entry.cell(row=6, column=c).value for c in range(27, 35)]
              == ["تاريخ بدء الحاجة لإعادة العد", "تاريخ إعادة العد",
                  "قرار المعتمد عند بقاء الفرق", "ملاحظة قرار المعتمد",
                  "كمية العد الثالث", "اسم من قام بالعد الثالث",
                  "اسم صاحب قرار المعتمد", "تاريخ قرار المعتمد"])
        check("entry variance uses third count first", "AE7" in str(entry["I7"].value))
        plan_sheet = wb["خطة الجرد الدوري"]
        check("plan inputs seeded", plan_sheet["B3"].value == 5 and plan_sheet["B4"].value == 6)
        check("plan schedule + workload formulas",
              "COUNTIFS" in str(plan_sheet["E8"].value)
              and "INT(($I18-1)" in str(plan_sheet["J18"].value)
              and "COUNTIF($L$18:$L$47" in str(plan_sheet["I18"].value))
        recount_sheet = wb["قائمة إعادة العد"]
        check("recount queue state + priority formulas",
              "بانتظار قرار المعتمد" in str(recount_sheet["G4"].value)
              and "قبول الفرق كما هو" in str(recount_sheet["G4"].value)
              and "SUMPRODUCT" in str(recount_sheet["A4"].value)
              and "DATEVALUE" not in str(recount_sheet["H4"].value))
        trend_sheet = wb["العجز حسب الشهر"]
        from datetime import datetime as _dt2
        check("trend month is a real date with range formulas",
              isinstance(trend_sheet["A9"].value, _dt2)
              and trend_sheet["A9"].value.month == 12
              and trend_sheet["A9"].number_format == "dd/mm/yyyy"
              and "SUMIFS" in str(trend_sheet["D9"].value)
              and "EDATE" in str(trend_sheet["D9"].value)
              and str(trend_sheet["F16"].value) == "=SUM(F4:F15)"
              and "SUMIFS" in str(trend_sheet["D19"].value))
        abc_sheet_dates = wb["جدول الجرد الدوري"]
        plan_sheet_dates = wb["خطة الجرد الدوري"]
        check("abc and plan dates formatted dd/mm/yyyy",
              abc_sheet_dates["F6"].number_format == "dd/mm/yyyy"
              and abc_sheet_dates["G6"].number_format == "dd/mm/yyyy"
              and plan_sheet_dates["B5"].number_format == "dd/mm/yyyy"
              and plan_sheet_dates["B8"].number_format == "dd/mm/yyyy")
        iso_strings = [f"{ws.title}!{c.coordinate}"
                       for ws in wb.worksheets for row in ws.iter_rows() for c in row
                       if isinstance(c.value, str) and "2026-" in c.value]
        check("no ISO date text anywhere in workbook", not iso_strings, str(iso_strings))
        # realistic xlsx fixture: data sheet second, real Excel date cells
        fix = load_workbook(ROOT / "tests" / "fixtures" / "restaurant-inventory.xlsx")
        check("xlsx fixture sheets and real date cells",
              fix.sheetnames == ["ملخص", "بيانات الجرد"]
              and isinstance(fix["بيانات الجرد"]["J2"].value, _dt2)
              and fix["بيانات الجرد"]["J2"].number_format == "dd/mm/yyyy"
              and fix["بيانات الجرد"]["A5"].value == "الإجمالي")
        check("approval value limit setting seeded in entry B5",
              entry["B5"].value == 5000
              and entry["B5"].fill.fgColor.rgb.endswith("FFF2CC"))
        check("entry v5 investigation headers",
              [entry.cell(row=6, column=c).value for c in range(35, 46)]
              == ["تصنيف تحقيق الفرق", "راجع مستندات الاستلام", "راجع مستندات الصرف",
                  "راجع التحويلات", "راجع المرتجعات", "راجع وحدة القياس", "راجع التلف",
                  "الإجراء التصحيحي", "مسؤول الإجراء التصحيحي",
                  "تاريخ استحقاق الإجراء التصحيحي", "حالة الإجراء التصحيحي"])
        from datetime import datetime as _dt3
        check("entry investigation sample values and real due date",
              entry["AI9"].value == "لسه بيتحقق" and entry["AJ9"].value == "نعم"
              and isinstance(entry["AR9"].value, _dt3)
              and entry["AR9"].number_format == "dd/mm/yyyy"
              and entry["AS16"].value == "تم")
        inv_sheet = wb["تحقيق الفروق"]
        check("investigation detail before summary formulas",
              "COUNTIF" in str(inv_sheet["H4"].value)
              and "TODAY" in str(inv_sheet["M4"].value)
              and "$B$5" in str(inv_sheet["N4"].value)
              and "COUNTIFS" in str(inv_sheet["B37"].value)
              and "SUMIFS" in str(inv_sheet["C37"].value)
              and str(inv_sheet["C45"].value) == "=C43-C44"
              and inv_sheet["A36"].value == "خطأ عد"
              and inv_sheet["A43"].value == "الإجمالي")
        check("recount queue over-limit column formula",
              "$B$5" in str(recount_sheet["M4"].value)
              and "فوق حد اعتماد القيمة" in str(recount_sheet["F4"].value))
        # LibreOffice recalc: zero checks and no formula errors anywhere
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if soffice:
            lo_dir = Path(tmp) / "lo"
            lo_dir.mkdir()
            conv = subprocess.run(
                [soffice, "--headless", "--calc", "--convert-to", "xlsx",
                 "--outdir", str(lo_dir), str(out)],
                capture_output=True, text=True, timeout=180)
            check("LibreOffice recalc conversion runs", conv.returncode == 0,
                  conv.stderr[-300:])
            if conv.returncode == 0:
                recalc = load_workbook(lo_dir / out.name, data_only=True)
                formula_errors = [
                    f"{ws.title}!{c.coordinate}={c.value}"
                    for ws in recalc.worksheets for row in ws.iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("#")]
                check("LibreOffice recalc has no formula errors",
                      not formula_errors, ", ".join(formula_errors[:5]))
                lo_checks = recalc["فحوصات"]
                check("LibreOffice recalc checks all zero",
                      all(abs((lo_checks.cell(row=r, column=4).value or 0)) < 0.01
                          for r in range(4, 18))
                      and "صفر" in str(lo_checks["D19"].value))
                lo_inv = recalc["تحقيق الفروق"]
                check("LibreOffice investigation totals",
                      lo_inv["B43"].value == 9 and lo_inv["C43"].value == -4047
                      and lo_inv["C45"].value == 0 and lo_inv["B46"].value == 2
                      and lo_inv["B47"].value == 1)
        else:
            print("[SKIP] LibreOffice not available — recalc checks skipped")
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
