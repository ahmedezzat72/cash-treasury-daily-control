#!/usr/bin/env python3
"""Tests for SafeDay cash-treasury-daily-control suite (SAMPLE)."""
import csv
import importlib.util
import re
import shutil
import subprocess
import sys
import tempfile
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FAILURES = []
COUNT = 0


def check(name, cond, detail=""):
    global COUNT
    COUNT += 1
    if cond:
        print(f"  ok {COUNT:02d} {name}")
    else:
        FAILURES.append(name)
        print(f"  FAIL {COUNT:02d} {name} {detail}")


def approx(a, b, tol=0.005):
    return a is not None and abs(float(a) - b) <= tol


# ---------- files ----------
print("== files ==")
for name in ["index.html", "README.md", "preview.svg", "sample-data.csv",
             "build_workbook.py", "cash-treasury-daily-control.xlsx"]:
    check(f"exists {name}", (ROOT / name).is_file() and (ROOT / name).stat().st_size > 0)

html = (ROOT / "index.html").read_text(encoding="utf-8")
readme = (ROOT / "README.md").read_text(encoding="utf-8")
preview = (ROOT / "preview.svg").read_text(encoding="utf-8")

# ---------- web structure / responsive / honesty ----------
print("== web ==")
check("Arabic RTL", '<html lang="ar" dir="rtl">' in html)
check("viewport-fit=cover", "viewport-fit=cover" in html)
check("safe-area insets", "env(safe-area-inset-top)" in html and "safe-area-inset-bottom" in html)
check("no CDN / external scripts or styles",
      not re.search(r'<script[^>]+src=|<link[^>]+href=["\']https?://', html))
check("no page horizontal overflow guard", "overflow-x:hidden" in html)
check("tables scroll in containers", ".table-scroll{overflow-x:auto" in html)
check("touch targets >=44px", "min-height:44px" in html)
check("16px inputs on small/touch screens",
      html.count("font-size:16px") >= 2 and "pointer:coarse" in html)
check("responsive breakpoints", "@media (max-width:820px)" in html and "@media (max-width:640px)" in html)
check("fluid KPI/chart layout", "auto-fit,minmax" in html and "clamp(" in html)
check("print stylesheet", "@media print" in html)
check("localStorage save/load", "localStorage.getItem" in html and "localStorage.setItem" in html)
for el in ["btnExport", "btnExportExcel", "btnExportClosings", "btnExportPetty", "btnExportCustody", "btnTheme",
           "custodyForm", "custodyTable", "custodySummary", "countControlTable", "forecastForm", "forecastTable", "forecastWeekTable", "envelopeForm", "envelopeTable", "btnExportForecast",
           "cCountType", "cLastVoucherNo", "cUnpostedReceipts", "cUnpostedPayments",
           "cChequesInSafe", "cCustodyOutside", "cWitness", "cKeysSeals",
           "btnRevealCount", "settingsForm", "custodianTable", "followTable", "depositTable",
           "pettyFundForm", "pettyVoucherForm", "pettyFundTable", "pettyVoucherTable",
           "fileImport", "fileRestore",
           "btnBackup", "btnPrint", "btnReset", "btnClear", "importPreview", "btnApplyImport",
           "branchForm", "lockMonth", "btnLockMonth", "btnUnlockMonth", "handoverBody", "guide",
           "fBranch", "fDate", "fStatus", "closingForm", "txnForm", "denomGrid", "checklistItems"]:
    check(f"UI control #{el}", f'id="{el}"' in html)
check("CRUD actions present", all(s in html for s in
      ['data-act="edit-c"', 'data-act="del-c"', 'data-act="edit-t"', 'data-act="del-t"',
       'data-act="edit-cr"', 'data-act="del-cr"']))
check("closing equation stated",
      "الافتتاحي + المقبوضات − المدفوعات − التحويلات" in html)
check("denominations 200..0.5", "DENOMS = [200,100,50,20,10,5,1,0.5]" in html)
check("zero checks function", "function zeroChecks()" in html)
check("SAMPLE honesty in web", "SAMPLE" in html and "بمساعدة أدوات ذكاء اصطناعي" in html)
check("v2 empty start + optional SAMPLE", "emptyState" in html and "بداية من دون بيانات" in html and "استخدام بيانات SAMPLE التجريبية" in html)
check("v2 wipe double confirm type مسح", 'typed!=="مسح"' in html and "إعادة تهيئة / مسح كل البيانات" in html)
check("v2 import preview numbered errors", "importPreview" in html and "أخطاء مرقمة برقم الصف" in html and "rowsFromXlsx" in html)
check("v2 formatted Excel local no CDN", "buildExcelXml" in html and "exportSheets" in html and "exceljs" not in html.lower())
check("v2 JSON backup restore validated", "makeBackup" in html and "restoreBackup" in html)
check("v2 handover signatures notes", "renderHandover" in html and "cSupervisor" in html and "cReceiver" in html and "cVarianceNote" in html)
check("v2 month lock documented unlock", "lockedMonths" in html and "سبب فتح القفل" in html and "guardLocked" in html)
check("v2 validation", "validateClosingData" in html and "validateTxnData" in html and "validDate" in html)
check("v3 blind count verifier recount", all(x in html for x in ["blindRevealed","cVerifier","cRecount","إظهار المبلغ المتوقع والفرق بعد تثبيت العد"]))
check("v3 tolerance follow deposit", all(x in html for x in ["settingsOf","investigate","depositToBank","depositRows","custodianStats","followOwner"]))
check("v3 petty imprest", all(x in html for x in ["pettyCalc","pettyFunds","pettyVouchers","replenish-pf","perPayoutLimit"]))
check("v3 dark tabular focus 44", 'data-theme="dark"' in html and "safeday-theme" in html and ":focus-visible" in html and "tabular-nums" in html)
check("v5 backup version and migration", "version:5" in html and "forecastItems" in html and "envelopes" in html and "s.pettyFunds" in html
      and "s.custodyRequests" in html and "DEFAULT_SETTINGS" in html)
check("v4 cut off unposted adjusted separate accountability", all(x in html for x in
      ["lastVoucherNo", "unpostedReceipts", "unpostedPayments", "chequesInSafe",
       "custodyOutside", "adjustedExpected", "accountability", "countType",
       "witness", "keysSeals", "countControlTable"]))
check("v4 custody request register", all(x in html for x in
      ["custodyRequests", "validateCustodyRequestData", "custodyCalc",
       "custodyTotals", "derivedStatus", "overdue", "settledAmount"]))
check("v5 forecast scenarios envelopes", all(x in html for x in
      ["forecastCalc", "forecastOccurrences", "envelopeCalc", "safetyBuffer",
       "تاخير المقبوضات 7 ايام", "زيادة المدفوعات 10%", "غير موزع على هدف"]))
check("v4 detail count control before control summary",
      html.index('id="countControlTable"') < html.index('id="controlSummary"'))
check("no shadda in README", "\u0651" not in readme)
check("no shadda in web", "\u0651" not in html)
check("KPI overflow backlog fixed", "overflow-wrap:anywhere" in html and "tabular-nums" in html and "prefers-reduced-motion" in html)
check("author links", "https://ahmedezzat72.github.io/" in html
      and "https://github.com/ahmedezzat72" in html)
forbidden = ["POS", "Odoo", "SAP", "QuickBooks", "Xero", "Power BI", "PowerBI", "IFRS"]
check("no forbidden tool claims in web/README",
      not any(w in html or w in readme for w in forbidden),
      str([w for w in forbidden if w in html or w in readme]))

# JS syntax via node if available
node = shutil.which("node")
if node:
    script = re.search(r"<script>(.*?)</script>", html, re.S).group(1)
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as f:
        f.write(script); js_path = f.name
    res = subprocess.run([node, "--check", js_path], capture_output=True, text=True)
    check("inline JS parses (node --check)", res.returncode == 0, res.stderr[:300])
else:
    print("  skip node --check (node not available)")

# Node logic: pure core + seed/migration/import/backup extracted from real script
if node:
    script = re.search(r"<script>(.*?)</script>", html, re.S).group(1)
    harness = r"""
const fs=require('fs');let src=fs.readFileSync(process.argv[2],'utf8');
let store={};global.localStorage={getItem:k=>store[k]||null,setItem:(k,v)=>store[k]=v};
// stub DOM enough for top-level listeners/render: use vm with Proxy elements
const els={};
function el(id){if(!els[id])els[id]={id,value:'',textContent:'',innerHTML:'',hidden:false,disabled:false,style:{},dataset:{},
 classList:{add(){},remove(){}},addEventListener(){},querySelector(){return el(id+'-q')},scrollIntoView(){},focus(){},setSelectionRange(){},reset(){},setAttribute(){}};return els[id];}
global.document={getElementById:el,querySelectorAll:()=>[],addEventListener(){},documentElement:{dataset:{}}};
global.window={print(){}};global.confirm=()=>true;global.prompt=()=>'مسح';
const cut=src.indexOf('render();\n</script>'); // not present in extracted js
src=src.replace(/\nrender\(\);\s*$/,'\n');
const body=`
// seed totals unchanged
state=seed();let cs=state.closings.map(closingCalc);
console.log('receipts',state.txns.filter(t=>t.type==='مقبوضات').reduce((a,t)=>a+t.amount,0));
console.log('diffs',cs.map(k=>k.diff).join(','));
console.log('outside25',cs.filter(k=>k.investigate).length);
console.log('adjusted',cs.reduce((a,k)=>a+k.adjustedExpected,0),
  cs.reduce((a,k)=>a+k.unpostedReceipts,0),cs.reduce((a,k)=>a+k.unpostedPayments,0));
console.log('separate',cs.reduce((a,k)=>a+k.chequesInSafe,0),
  cs.reduce((a,k)=>a+k.custodyOutside,0),cs.reduce((a,k)=>a+k.accountability,0));
console.log('counttypes',state.closings.filter(c=>c.countType==='surprise').length,
  state.closings.filter(c=>c.countType==='handover').length,
  state.closings.filter(c=>!c.lastVoucherNo).length);
console.log('custody',custodyTotals().count,custodyTotals().amount,
  custodyTotals().settled,custodyTotals().remaining,custodyTotals().overdue.length,
  custodyTotals().overdueRemaining);
console.log('custodyvalid',
  validateCustodyRequestData({requester:'A',department:'D',purpose:'P',amount:100,
    requestDate:'2026-12-20',neededDate:'2026-12-21',dueDate:'2026-12-22',
    approver:'A',status:'approved',settledAmount:0}).length>0,
  validateCustodyRequestData({requester:'A',department:'D',purpose:'P',amount:100,
    requestDate:'2026-12-20',neededDate:'2026-12-21',dueDate:'2026-12-22',
    approver:'B',status:'paid',settledAmount:101}).length>0,
  validateCustodyRequestData({requester:'A',department:'D',purpose:'P',amount:100,
    requestDate:'2026-12-22',neededDate:'2026-12-21',dueDate:'2026-12-20',
    approver:'B',status:'paid',settledAmount:10}).length>0);
console.log('deposit',cs.reduce((a,k)=>a+k.depositToBank,0));
console.log('petty1',JSON.stringify(pettyCalc(state.pettyFunds[0])));
console.log('petty2diff',pettyCalc(state.pettyFunds[1]).diff,'replenish',pettyCalc(state.pettyFunds[1]).replenishment);
console.log('depositsPending',depositRows().length,depositRows().reduce((a,t)=>a+t.amount,0));
console.log('zero',zeroChecks().map(x=>Math.round(x[1]*100)/100).join(','));
console.log('custodians',custodianStats().length,custodianStats().reduce((a,m)=>a+m.net,0));
// migration v2
let v2={version:2,mode:'real',branches:{B1:'فرع'},closings:[{id:'C1',branch:'B1',date:'2026-12-01',opening:100,custodian:'أ',denoms:{'100':1},checklist:[true]}],txns:[],lockedMonths:[],auditLog:[]};
let mig=migrateState(JSON.parse(JSON.stringify(v2)));
console.log('mig',mig.version,mig.pettyFunds.length,mig.settings.tolerance,mig.closings[0].floatLeft,mig.closings[0].blindRevealed,
  mig.custodyRequests.length,mig.closings[0].countType,mig.closings[0].unpostedReceipts,mig.closings[0].chequesInSafe);
// migration v3 -> v4 keeps petty data and adds custody register
let v3=seed();v3.version=3;delete v3.custodyRequests;
v3.closings.forEach(c=>{delete c.lastVoucherNo;delete c.countType;delete c.chequesInSafe;});
let mig4=migrateState(JSON.parse(JSON.stringify(v3)));
console.log('mig4',mig4.version,mig4.pettyFunds.length,mig4.custodyRequests.length,
  mig4.closings[0].countType,mig4.closings[0].chequesInSafe);
// import petty + closing arabic/english, duplicate voucher rejected
state=seed();
let rows=[['record_type','date','branch','fund_name','custodian','fund_amount','per_payout_limit','counted_cash','voucher_no','payee','category','amount','receipt','approved_by'],
['petty_fund','','B1','عهدة اختبار','امين اختبار','1000','200','700','','','','','',''],
['petty_voucher','2026-12-24','B1','عهدة اختبار','','','','','PC-1','مستلم','نقل','300','نعم','مشرف'],
['petty_voucher','2026-12-24','B1','عهدة اختبار','','','','','PC-1','مستلم','نقل','10','نعم','مشرف']];
let imp=importPreview(rows);console.log('import',imp.accepted.length,imp.rejected.length,imp.rejected[0].row);
// import custody request + closing cut off fields, approver=requester rejected
state=seed();
let rows4=[['record_type','date','branch','amount','approved_by','custody_requester','department','custody_purpose','needed_date','due_date','custody_status','settled_amount','opening','custodian','last_voucher_no','unposted_receipts','unposted_payments','cheques_in_safe','custody_outside','count_type','witness','keys_seals'],
['custody_request','2026-12-24','','900','مشرف','طالب','قسم','غرض','2026-12-25','2026-12-27','معتمد','0','','','','','','','','','',''],
['custody_request','2026-12-24','','900','طالب','طالب','قسم','غرض','2026-12-25','2026-12-27','معتمد','0','','','','','','','','','',''],
['closing','2026-12-24','B1','','','','','','','','','','1000','امين','V-9','70','20','300','150','عد مفاجئ','شاهد','مفتاح وختم']];
let imp4=importPreview(rows4);
console.log('import4',imp4.accepted.length,imp4.rejected.length,imp4.rejected[0].row,
  imp4.accepted[1].data.countType,imp4.accepted[1].data.lastVoucherNo,
  imp4.accepted[1].data.chequesInSafe,imp4.accepted[0].data.status);
// v5 forecast + envelopes + scenario + validation + import
state=seed();let fc=forecastCalc();
console.log('forecast',fc.asOf,fc.opening,fc.totalIn,fc.totalOut,fc.ending,
  fc.lowest.week,fc.lowest.end,fc.firstBelow.week,fc.weeks.length);
let env=envelopeCalc();
console.log('envelopes',env.available,env.assigned,env.unassigned,env.target,env.remaining);
state.settings.forecastScenario='stress';let stress=forecastCalc();
console.log('stress',Math.round(stress.totalIn),Math.round(stress.totalOut),
  Math.round(stress.ending),Math.round(stress.lowest.end));
state.settings.forecastScenario='base';
console.log('forecastvalid',
  validateForecastData({branch:'B1',date:'2027-01-31',direction:'in',category:'X',
    amount:100,confidence:101,repeat:'monthly',repeats:2,status:'expected'}).length>0,
  validateEnvelopeData({branch:'B1',name:'X',target:100,assigned:101,
    dueDate:'2027-02-01',priority:'عالية'}).length>0,
  addMonthsISO('2027-01-31',1),addMonthsISO('2026-12-31',2));
state=seed();
let rows5=[['record_type','date','branch','category','amount','direction','confidence','repeat','repeats','forecast_status','forecast_owner','envelope_name','target','assigned','envelope_due','envelope_priority'],
['forecast_item','2027-01-06','B1','تحصيل اختبار','1000','داخل','50','اسبوعي','4','متوقع','مسؤول','','','','',''],
['envelope','','B1','','','','','','','','','هدف اختبار','2000','500','2027-01-20','عالية'],
['forecast_item','2027-01-06','B1','خطا','1000','داخل','150','اسبوعي','4','متوقع','مسؤول','','','','','']];
let imp5=importPreview(rows5);
console.log('import5',imp5.accepted.length,imp5.rejected.length,imp5.rejected[0].row,
  imp5.accepted[0].data.direction,imp5.accepted[1].data.assigned);
// backup v5 restore + foreign reject
state=seed();let bak=makeBackup();console.log('backup',bak.version,restoreBackup(JSON.parse(JSON.stringify(bak))).pettyFunds.length,
  restoreBackup(JSON.parse(JSON.stringify(bak))).custodyRequests.length,
  restoreBackup(JSON.parse(JSON.stringify(bak))).forecastItems.length,
  restoreBackup(JSON.parse(JSON.stringify(bak))).envelopes.length);
try{restoreBackup({app:'other',state:bak.state});console.log('foreign','accepted')}catch(e){console.log('foreign','rejected')}
// export sheets
console.log('sheets',exportSheets().map(x=>x.name).join('|'));
console.log('excelxml',buildExcelXml(exportSheets()).includes('العهدة النثرية'));
// dates + own Excel round-trip into empty state preserves totals
console.log('fmtdate',fmtDate('2026-12-21'),fmtMonth('2026-12'),
  excelDateToISO('21/12/2026'),excelDateToISO('2026-12-21'),
  excelDateToISO('46377'),excelDateToISO('٢١/١٢/٢٠٢٦'));
state=seed();
const rtXml=buildExcelXml(exportSheets());
console.log('xmltypes',rtXml.includes('ss:Type="DateTime"'),rtXml.includes('dd/mm/yyyy'),
  rtXml.includes('ss:Type="Number"'),rtXml.includes('بيانات للاستيراد'));
const rtRows=rowsFromSpreadsheetML(rtXml);
state=emptyState();
const rtPrev=importPreview(rtRows);
Object.assign(state.branches,rtPrev.newBranches);
rtPrev.accepted.forEach(x=>{if(x.kind==='closing')state.closings.push(x.data);
 else if(x.kind==='petty_fund')state.pettyFunds.push(x.data);
 else if(x.kind==='petty_voucher')state.pettyVouchers.push(x.data);
 else if(x.kind==='custody_request')state.custodyRequests.push(x.data);
 else if(x.kind==='forecast_item')state.forecastItems.push(x.data);
 else if(x.kind==='envelope')state.envelopes.push(x.data);
 else state.txns.push(x.data);});
const rtCs=state.closings.map(closingCalc);
console.log('roundtrip',rtPrev.accepted.length,rtPrev.rejected.length,
  state.closings.length,state.txns.length,state.pettyFunds.length,state.pettyVouchers.length,
  state.txns.filter(x=>x.type==='مقبوضات').reduce((a,x)=>a+x.amount,0),
  state.txns.filter(x=>x.type==='مدفوعات').reduce((a,x)=>a+x.amount,0),
  state.txns.filter(x=>x.type==='تحويلات صادرة').reduce((a,x)=>a+x.amount,0),
  rtCs.reduce((a,k)=>a+k.diff,0),rtCs.reduce((a,k)=>a+k.done,0),
  state.custodyRequests.length,custodyTotals().remaining,
  state.forecastItems.length,state.envelopes.length,forecastCalc().ending,envelopeCalc().unassigned,
  rtCs.reduce((a,k)=>a+k.accountability,0),
  Object.values(state.branches).join('|'));
`;
eval(src+body);
"""
    with tempfile.NamedTemporaryFile("w", suffix=".js", delete=False, encoding="utf-8") as f:
        f.write(harness); harness_path=f.name
    res=subprocess.run([node,harness_path,js_path],capture_output=True,text=True)
    out=res.stdout
    check("node logic harness runs",res.returncode==0,res.stderr[:500]+out[:500])
    for token in ["receipts 183250","outside25 2","deposit 54800","petty2diff -25 replenish 2085",
                  "adjusted 63800 50 50","separate 4300 1150 69250","counttypes 1 1 0",
                  "custody 4 9500 3300 6200 1 2500","custodyvalid true true true",
                  "depositsPending 3 46000","mig 5 0 25 1000 true 0 daily 0 0",
                  "mig4 5 2 0 daily 0",
                  "forecast 2026-12-24 16900 292500 183800 125600 2 7700 2 13",
                  "envelopes 16900 11500 5400 40000 28500",
                  "stress 270000 202180 84720 -20220",
                  "forecastvalid true true 2027-02-28 2027-02-28",
                  "import5 2 1 4 in 500","import 2 1 4","import4 2 1 3 surprise V-9 300 approved",
                  "backup 5 2 4 6 3","foreign rejected","excelxml true"]:
        check(f"node logic {token}",token in out,out)
    check("node dates DD/MM/YYYY + import formats",
          "fmtdate 21/12/2026 12/2026 2026-12-21 2026-12-21 2026-12-21 2026-12-21" in out, out)
    check("node Excel real date/number cells + import sheet",
          "xmltypes true true true true" in out, out)
    check("node own Excel export re-imports, totals preserved",
          "roundtrip 76 0 9 45 2 7 183250 48850 147000 0 43 4 6200 6 3 125600 5400 69250" in out
          and "فرع النيل — SAMPLE" in out, out)
    check("node export detail sheets before summary",
          "sheets بيانات للاستيراد|الإغلاقات اليومية" in out
          and out.index("اهداف توزيع النقدية") < out.index("|ملخص|"), out)
    check("node zero checks all zero",
          "zero " + ",".join(["0"] * 17) in out, out)

# ---------- seed math (single source: build_workbook.py) ----------
print("== seed math ==")
spec = importlib.util.spec_from_file_location("bw", ROOT / "build_workbook.py")
bw = importlib.util.module_from_spec(spec); spec.loader.exec_module(bw)

check("9 closings (3 branches x 3 days)", len(bw.ROWS) == 9)
check("45 transactions", len(bw.TXNS) == 45)
totals = defaultdict(float)
for _d, _b, typ, _cat, amt, _ref in bw.TXNS:
    totals[typ] += amt
check("receipts total 183,250", approx(totals["Receipts"], 183250), str(totals))
check("payments total 48,850", approx(totals["Payments"], 48850))
check("transfers total 147,000", approx(totals["Outgoing Transfers"], 147000))

diffs = []
raw_diffs = []
for row, extra in zip(bw.ROWS, bw.CLOSING_EXTRAS):
    b, d, opening, counted, r1, r2, p1, p2, tr, _m = row
    expected = opening + (r1 + r2) - (p1 + p2) - tr
    raw_diffs.append(counted - expected)
    diffs.append(counted - (expected + extra[1] - extra[2]))
    den = bw.seed_denoms(counted)
    check(f"denoms sum to counted {b} {d}",
          approx(sum(k * v for k, v in den.items()), counted))
check("raw diffs: 5 exact, 2x -50, 2x +50",
      raw_diffs.count(0) == 5 and raw_diffs.count(-50) == 2
      and raw_diffs.count(50) == 2, str(raw_diffs))
check("adjusted diffs: 7 exact, 1x -50, 1x +50",
      diffs.count(0) == 7 and diffs.count(-50) == 1 and diffs.count(50) == 1,
      str(diffs))
check("net adjusted difference 0.00", approx(sum(diffs), 0))
check("gross adjusted differences 100", approx(sum(abs(x) for x in diffs), 100))
check("separate cheques 4,300 / custody outside 1,150 / accountability 69,250",
      approx(sum(x[3] for x in bw.CLOSING_EXTRAS), 4300)
      and approx(sum(x[4] for x in bw.CLOSING_EXTRAS), 1150)
      and approx(sum(r[3] for r in bw.ROWS) + 4300 + 1150, 69250))
check("count types surprise 1 handover 1 daily 7, cut off complete",
      [x[5] for x in bw.CLOSING_EXTRAS].count("Surprise") == 1
      and [x[5] for x in bw.CLOSING_EXTRAS].count("Handover") == 1
      and all(x[0] for x in bw.CLOSING_EXTRAS))
check("custody requests 9,500 settled 3,300 remaining 6,200",
      approx(sum(x[3] for x in bw.CUSTODY_REQUESTS), 9500)
      and approx(sum(x[9] for x in bw.CUSTODY_REQUESTS), 3300)
      and approx(sum(x[3] - x[9] for x in bw.CUSTODY_REQUESTS), 6200))
# continuity + period flow
by_branch = defaultdict(list)
for row in bw.ROWS:
    by_branch[row[0]].append(row)
continuity = sum(abs(rows[i][2] - rows[i - 1][3])
                 for rows in by_branch.values() for i in range(1, len(rows)))
check("opening continuity gap 0", approx(continuity, 0))
first_open = sum(r[2] for r in bw.ROWS if str(r[1]) == "2026-12-21")
last_counted = sum(r[3] for r in bw.ROWS if str(r[1]) == "2026-12-23")
check("first opening 29,500 / last counted 16,900",
      approx(first_open, 29500) and approx(last_counted, 16900))
check("period flow zero with net unposted",
      approx(first_open + 183250 - 48850 - 147000 + sum(diffs)
             + sum(x[1] - x[2] for x in bw.CLOSING_EXTRAS) - last_counted, 0))
done = sum(5 - (0 if r[9] < 0 else 1) for r in bw.ROWS)
check("checklist 43/45 done", done == 43, str(done))

# web seed mirrors workbook seed rows
for token in ["15200,9300", "12550,7700", "2026-12-21", "2026-12-23"]:
    check(f"web seed contains {token}", token in html)

# ---------- CSV ----------
print("== csv ==")
with open(ROOT / "sample-data.csv", encoding="utf-8-sig") as f:
    rows = list(csv.DictReader(f))
check("csv Arabic headers + DD/MM/YYYY dates for web import",
      list(rows[0].keys())[:6] == ["نوع السجل", "التاريخ", "الفرع",
                                   "نوع الحركة", "الفئة", "المبلغ"]
      and all(re.fullmatch(r"\d\d/\d\d/\d\d\d\d", r["التاريخ"]) for r in rows))
check("csv 45 rows", len(rows) == 45)
csv_totals = defaultdict(float)
for r in rows:
    csv_totals[r["نوع الحركة"]] += float(r["المبلغ"])
check("csv totals match seed",
      approx(csv_totals["مقبوضات"], 183250) and approx(csv_totals["مدفوعات"], 48850)
      and approx(csv_totals["تحويلات صادرة"], 147000))
check("csv all SAMPLE", all("SAMPLE" in r["الفئة"] for r in rows))

# ---------- preview / readme ----------
print("== preview & readme ==")
check("preview labelled illustration not screenshot",
      "not a screenshot" in preview and "ليست لقطة شاشة" in preview)
check("preview SAMPLE values", all(v in preview for v in
      ["183,250", "48,850", "147,000", "0.00", "5,850", "6,000", "5,050"]))
check("readme Arabic + English summary",
      "English summary" in readme and "رقابة الخزينة اليومية" in readme)
check("readme homepage placeholder",
      "https://ahmedezzat72.github.io/cash-treasury-daily-control/" in readme)
check("readme description + topics",
      "Description:" in readme and "Topics:" in readme and "cash-management" in readme)
check("readme seed KPIs", all(v in readme for v in ["183,250", "48,850", "147,000", "43", "69,250", "6,200", "292,500", "125,600", "5,400"]))
check("readme honest scope", "بمساعدة أدوات ذكاء اصطناعي" in readme and "SAMPLE" in readme)

# ---------- workbook structure ----------
print("== workbook ==")
from openpyxl import load_workbook
wb = load_workbook(ROOT / "cash-treasury-daily-control.xlsx")
expected_sheets = ["Home", "Settings", "Daily Closings", "Treasury Transactions",
                   "Denomination Count", "Closing Checklist", "Handover Signatures",
                   "Count Control", "Variance and Deposit Follow Up",
                   "Petty Cash Funds", "Petty Cash Vouchers", "Custody Requests",
                   "Cash Forecast Items", "Forecast Occurrences",
                   "13 Week Forecast", "Cash Envelopes", "Summary", "Guide"]
check("18 English sheets Home first detail before Summary Guide last",
      wb.sheetnames == expected_sheets, str(wb.sheetnames))
check("home links to sheets", wb["Home"]["A5"].hyperlink is not None)
check("back to home link", wb["Daily Closings"]["H2"].hyperlink is not None)
check("navy title and teal header identity",
      "123F48" in str(wb["Home"]["A1"].fill.fgColor.rgb)
      and "17505A" in str(wb["Daily Closings"]["A3"].fill.fgColor.rgb))
for ws in wb.worksheets:
    check(f"English LTR + A4 fit: {ws.title}",
          not ws.sheet_view.rightToLeft
          and str(ws.page_setup.paperSize) == str(ws.PAPERSIZE_A4)
          and ws.page_setup.fitToWidth == 1)

close = wb["Daily Closings"]
check("closing input cell yellow", "FFF3B0" in str(close["A4"].fill.fgColor.rgb))
check("closing formula cell blue", "DCE9F7" in str(close["K4"].fill.fgColor.rgb))
check("closing receipts SUMIFS", "SUMIFS" in str(close["E4"].value))
check("closing counted SUMIFS from denom sheet",
      "SUMIFS" in str(close["L4"].value) and "Denomination Count" in str(close["L4"].value))
check("closing expected formula", str(close["H4"].value).endswith("D4+E4-F4-G4)"))
check("closing adjusted expected formula", str(close["K4"].value).endswith("H4+I4-J4)"))
check("closing variance vs adjusted formula", str(close["M4"].value).endswith("L4-K4)"))
check("closing accountability formula", str(close["P4"].value).endswith("L4+N4+O4)"))
check("closing checklist COUNTIFS", "COUNTIFS" in str(close["R4"].value))
check("spare closing rows carry formulas", "SUMIFS" in str(close["E33"].value))
check("freeze + filter on closings",
      close.freeze_panes == "A4" and close.auto_filter.ref is not None)
txn = wb["Treasury Transactions"]
check("txn spare rows exist (to row 93)", txn.max_row >= 93)
check("txn data validations", len(txn.data_validations.dataValidation) >= 3)
den = wb["Denomination Count"]
check("denom value formula", str(den["E4"].value).endswith("C4*D4)"))
check("denom spare rows carry formulas", "C147*D147" in str(den["E147"].value))
dash = wb["Summary"]
dash_formulas = " ".join(str(c.value) for row in dash.iter_rows() for c in row if c.value)
check("summary SUMIFS + COUNTIFS", "SUMIFS" in dash_formulas and "COUNTIFS" in dash_formulas)
all_formulas = " ".join(str(c.value) for ws in wb.worksheets
                        for row in ws.iter_rows() for c in row
                        if isinstance(c.value, str) and c.value.startswith("="))
check("no external links in formulas", "[" not in all_formulas and "http" not in all_formulas)
check("petty seed totals", approx(sum(f[4] for f in bw.PETTY_FUNDS), 8000)
      and approx(sum(v[5] for v in bw.PETTY_VOUCHERS if v[8] == "Open"), 3940))
check("petty fund formulas SUMIFS", "SUMIFS" in str(wb["Petty Cash Funds"]["G4"].value))
check("deposit proposed formula", "MAX(0,L4-Y4)" in str(close["Z4"].value))
cust = wb["Custody Requests"]
check("custody remaining formula", str(cust["K4"].value).endswith("D4-J4)"))
check("custody derived overdue formula",
      "Overdue" in str(cust["L4"].value) and "TODAY()" in str(cust["L4"].value))
check("forecast item weighted formula", "F4*G4/100" in str(wb["Cash Forecast Items"]["H4"].value))
check("occurrence monthly EDATE + weekly formula",
      "EDATE" in str(wb["Forecast Occurrences"]["C4"].value)
      and "+7*($B4-1)" in str(wb["Forecast Occurrences"]["C4"].value))
check("13 week SUMIFS by date and direction",
      "SUMIFS" in str(wb["13 Week Forecast"]["E4"].value)
      and "Forecast Occurrences" in str(wb["13 Week Forecast"]["E4"].value))
check("envelope remaining formula", str(wb["Cash Envelopes"]["E4"].value).endswith("C4-D4)"))
check("count control detail references closings",
      "Daily Closings" in str(wb["Count Control"]["J4"].value))

# ---------- LibreOffice recalculation ----------
print("== libreoffice recalc ==")
soffice = shutil.which("soffice") or shutil.which("libreoffice")
if soffice:
    with tempfile.TemporaryDirectory() as tmp:
        res = subprocess.run(
            [soffice, "--headless", "--calc", "--convert-to", "xlsx",
             "--outdir", tmp, str(ROOT / "cash-treasury-daily-control.xlsx")],
            capture_output=True, text=True, timeout=180)
        out = Path(tmp) / "cash-treasury-daily-control.xlsx"
        check("libreoffice converts workbook", res.returncode == 0 and out.is_file(),
              res.stderr[:300])
        if out.is_file():
            wb2 = load_workbook(out, data_only=True)
            c2 = wb2["Daily Closings"]
            got_diffs = [c2.cell(row=r, column=13).value for r in range(4, 13)]
            check("recalc closing diffs match seed",
                  all(approx(g, e) for g, e in zip(got_diffs, diffs)), str(got_diffs))
            got_exp = [c2.cell(row=r, column=8).value for r in range(4, 13)]
            check("recalc expected sum 63,800", approx(sum(got_exp), 63800), str(got_exp))
            got_cnt = [c2.cell(row=r, column=12).value for r in range(4, 13)]
            check("recalc counted sum 63,800", approx(sum(got_cnt), 63800), str(got_cnt))
            got_adj = [c2.cell(row=r, column=11).value for r in range(4, 13)]
            check("recalc adjusted expected sum 63,800",
                  approx(sum(got_adj), 63800), str(got_adj))
            got_acc = [c2.cell(row=r, column=16).value for r in range(4, 13)]
            check("recalc accountability sum 69,250",
                  approx(sum(got_acc), 69250), str(got_acc))
            d2 = wb2["Summary"]
            labels = {str(d2.cell(row=r, column=1).value): d2.cell(row=r, column=2).value
                      for r in range(1, d2.max_row + 1)}
            check("recalc KPI receipts 183,250", approx(labels.get("Total Receipts"), 183250),
                  str(labels.get("Total Receipts")))
            check("recalc KPI payments 48,850", approx(labels.get("Total Payments"), 48850))
            check("recalc KPI transfers 147,000",
                  approx(labels.get("Total Outgoing Transfers"), 147000))
            check("recalc exact/shortage/surplus after adjustment 7/1/1",
                  approx(labels.get("Exact Closings"), 7)
                  and approx(labels.get("Shortage Closings"), 1)
                  and approx(labels.get("Surplus Closings"), 1))
            check("recalc outside tolerance 2",
                  approx(labels.get("Variances Outside Tolerance"), 2),
                  str(labels.get("Variances Outside Tolerance")))
            check("recalc proposed deposit 54,800",
                  approx(labels.get("Proposed Deposit After Float Left"), 54800),
                  str(labels.get("Proposed Deposit After Float Left")))
            check("recalc petty replenishment 3,965",
                  approx(labels.get("Petty Cash Replenishment Required"), 3965),
                  str(labels.get("Petty Cash Replenishment Required")))
            check("recalc surprise 1 missing cut off 0",
                  approx(labels.get("Surprise Counts"), 1)
                  and approx(labels.get("Closings Missing Last Voucher No"), 0))
            check("recalc cheques 4,300 custody outside 1,150 accountability 69,250",
                  approx(labels.get("Cheques In Safe Separate"), 4300)
                  and approx(labels.get("Custody Outside Safe"), 1150)
                  and approx(labels.get("Total Accountability"), 69250))
            check("recalc custody remaining 6,200 overdue 1",
                  approx(labels.get("Custody Remaining"), 6200)
                  and approx(labels.get("Overdue Custody Requests"), 1),
                  str((labels.get("Custody Remaining"),
                       labels.get("Overdue Custody Requests"))))
            pf = wb2["Petty Cash Funds"]
            check("recalc petty diffs 0 / -25", approx(pf["I4"].value,0) and approx(pf["I5"].value,-25),str((pf["I4"].value,pf["I5"].value)))
            check("recalc forecast in/out/closing/lowest",
                  approx(labels.get("Forecast Weighted In 13 Weeks"), 292500)
                  and approx(labels.get("Forecast Weighted Out 13 Weeks"), 183800)
                  and approx(labels.get("Forecast Closing Week 13"), 125600)
                  and approx(labels.get("Lowest Forecast Closing Cash"), 7700),
                  str((labels.get("Forecast Weighted In 13 Weeks"),
                       labels.get("Forecast Weighted Out 13 Weeks"),
                       labels.get("Forecast Closing Week 13"),
                       labels.get("Lowest Forecast Closing Cash"))))
            check("recalc envelopes assigned/unassigned",
                  approx(labels.get("Cash Assigned to Goals"), 11500)
                  and approx(labels.get("Unassigned Cash"), 5400))
            check("recalc checklist 43 / 45",
                  str(labels.get("Checklist Items Complete")).replace(" ", "") == "43/45",
                  str(labels.get("Checklist Items Complete")))
            zero_labels = [k for k in labels if k and " - (" in k or
                           (k and k.startswith("Period Flow")) or
                           (k and k.startswith("Opening Continuity")) or
                           (k and k.startswith("Counted in Closings")) or
                           (k and k.startswith("Closing Receipts")) or
                           (k and k.startswith("Count Types")) or
                           (k and k.startswith("Checklist Complete")) or
                           (k and k.startswith("Cash Envelopes"))]
            zero_vals = [labels[k] for k in zero_labels
                         if isinstance(labels[k], (int, float))]
            check("recalc all zero-difference checks = 0.00",
                  len(zero_vals) >= 14 and all(approx(v, 0) for v in zero_vals),
                  str(list(zip(zero_labels, zero_vals))))
else:
    print("  skip libreoffice recalc (not available)")

print(f"\n{COUNT - len(FAILURES)}/{COUNT} tests passed")
if FAILURES:
    print("FAILED:", "; ".join(FAILURES))
    sys.exit(1)
print("ALL TESTS PASSED")

