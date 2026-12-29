#!/usr/bin/env python3
"""Build cash-treasury-daily-control.xlsx — SafeDay daily treasury control (SAMPLE).

12 Arabic RTL sheets, Home first and guide last. Yellow = input, blue = formula. No macros, no external links.
Usage: python3 build_workbook.py [output.xlsx]
"""
import sys
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name(
    "cash-treasury-daily-control.xlsx")

EMERALD = "064E3B"; GOLD = "C9A227"; IVORY = "F7F2E4"
YELLOW = PatternFill("solid", fgColor="FFF3B0")   # input
BLUE = PatternFill("solid", fgColor="DCE9F7")     # formula
HEAD = PatternFill("solid", fgColor=EMERALD)
TITLE_FILL = PatternFill("solid", fgColor=EMERALD)
THIN = Border(*[Side(style="thin", color="D8CBA3")] * 4)
HEAD_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=15)
BOLD = Font(name="Calibri", bold=True, size=11)
NORMAL = Font(name="Calibri", size=11)
MONEY = '#,##0.00'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)

BRANCHES = {"B1": "فرع النيل — SAMPLE", "B2": "فرع الجامعة — SAMPLE", "B3": "فرع السوق — SAMPLE"}
DENOMS = [200, 100, 50, 20, 10, 5, 1, 0.5]
CHECK_ITEMS = [
    "عد فئات النقدية بحضور أمين الخزينة",
    "مطابقة إيصالات المقبوضات والمدفوعات مع الحركات المسجلة",
    "إرفاق إشعار الإيداع البنكي / التحويل للخزنة الرئيسية",
    "اعتماد المشرف على الإغلاق وعلى أي عجز أو فائض",
    "إغلاق الخزنة وتسليم المفتاح / الختم للمسؤول التالي",
]
# [branch, date, opening, counted, r1, r2, p1, p2, transfer, missing_check_index]
ROWS = [
    ["B1", date(2026, 12, 21), 12000, 10200, 15200, 9300, 4100, 2200, 20000, -1],
    ["B2", date(2026, 12, 21), 8000, 7050, 9400, 5800, 2600, 1500, 12000, 3],
    ["B3", date(2026, 12, 21), 9500, 9100, 12300, 7500, 3400, 1800, 15000, -1],
    ["B1", date(2026, 12, 22), 10200, 7650, 16600, 10200, 4800, 2600, 22000, -1],
    ["B2", date(2026, 12, 22), 7050, 6650, 10800, 6600, 2400, 1400, 14000, -1],
    ["B3", date(2026, 12, 22), 9100, 6250, 13200, 8100, 3900, 2200, 18000, 2],
    ["B1", date(2026, 12, 23), 7650, 5850, 14300, 8800, 3700, 2200, 19000, -1],
    ["B2", date(2026, 12, 23), 6650, 6000, 9200, 5700, 2900, 1700, 11000, -1],
    ["B3", date(2026, 12, 23), 6250, 5050, 12550, 7700, 3450, 2000, 16000, -1],
]
CUSTODIANS = {"B1": "أمين خزينة أ — SAMPLE", "B2": "أمين خزينة ب — SAMPLE",
              "B3": "أمين خزينة ج — SAMPLE"}
TOLERANCE = 25
STANDARD_FLOAT = 1000
DROP_THRESHOLD = 15000
PETTY_FUNDS = [
    ("PF1", "B1", "عهدة مصروفات فرع النيل — SAMPLE", CUSTODIANS["B1"], 5000, 500, 3120),
    ("PF2", "B2", "عهدة مصروفات فرع الجامعة — SAMPLE", CUSTODIANS["B2"], 3000, 300, 915),
]
PETTY_VOUCHERS = [
    (date(2026,12,22),"PF1","PC-101","سائق — SAMPLE","مواصلات",650,"نعم","مشرف — SAMPLE","مفتوح",None),
    (date(2026,12,22),"PF1","PC-102","مورد أدوات — SAMPLE","أدوات مكتبية",480,"نعم","مشرف — SAMPLE","مفتوح",None),
    (date(2026,12,23),"PF1","PC-103","فني — SAMPLE","صيانة صغيرة",750,"لا","مشرف — SAMPLE","مفتوح",None),
    (date(2026,12,22),"PF2","PC-201","مورد — SAMPLE","ضيافة",420,"نعم","مشرف — SAMPLE","مفتوح",None),
    (date(2026,12,23),"PF2","PC-202","شركة نقل — SAMPLE","نقل",980,"نعم","مشرف — SAMPLE","مفتوح",None),
    (date(2026,12,23),"PF2","PC-203","مورد أدوات — SAMPLE","أدوات مكتبية",660,"لا","مشرف — SAMPLE","مفتوح",None),
    (date(2026,12,20),"PF1","PC-090","مورد — SAMPLE","أدوات مكتبية",300,"نعم","مشرف — SAMPLE","مستعاض",date(2026,12,21)),
]
FUND_FIRST, FUND_LAST = 4, 23
VOUCHER_FIRST, VOUCHER_LAST = 4, 63


def seed_denoms(counted):
    """Small bundle = 100; rest split 200/100/50. Sums exactly to counted."""
    rest = counted - 100
    n200 = int(rest * 0.68) // 200; rest -= n200 * 200
    n100 = int(rest * 0.70) // 100; rest -= n100 * 100
    return {200: n200, 100: n100, 50: rest // 50, 20: 2, 10: 3, 5: 4, 1: 5, 0.5: 10}


def seed_txns():
    txns = []
    for i, (b, d, _o, _c, r1, r2, p1, p2, tr, _m) in enumerate(ROWS):
        txns += [
            (d, b, "مقبوضات", "مبيعات نقدية SAMPLE", r1, f"REC-{101 + i * 5}"),
            (d, b, "مقبوضات", "تحصيل عملاء SAMPLE", r2, f"REC-{102 + i * 5}"),
            (d, b, "مدفوعات", "مصروفات تشغيل SAMPLE", p1, f"PAY-{201 + i * 5}"),
            (d, b, "مدفوعات", "مشتريات نقدية SAMPLE", p2, f"PAY-{202 + i * 5}"),
            (d, b, "تحويلات صادرة",
             "تحويل للخزنة الرئيسية SAMPLE" if i % 3 == 1 else "إيداع بنكي SAMPLE",
             tr, f"TRF-{301 + i * 5}"),
        ]
    return txns


TXNS = seed_txns()
# Sheet layout constants (data rows incl. spare rows for growth)
CLOSE_FIRST, CLOSE_LAST = 4, 33        # 30 closing rows (9 seed + 21 spare)
TXN_FIRST, TXN_LAST = 4, 93            # 90 txn rows (45 seed + 45 spare)
DEN_FIRST, DEN_LAST = 4, 147           # 144 denom rows (72 seed + 72 spare)
CHK_FIRST, CHK_LAST = 4, 93            # 90 checklist rows (45 seed + 45 spare)


def setup(ws, title, widths, landscape=False):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddHeader.center.text = "SafeDay — رقابة الخزينة اليومية (SAMPLE)"
    ws.oddFooter.center.text = "صفحة &P من &N"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(widths))
    c = ws.cell(row=1, column=1, value=title)
    c.font, c.fill, c.alignment = TITLE_FONT, TITLE_FILL, CENTER
    ws.row_dimensions[1].height = 30


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = HEAD_FONT, HEAD, CENTER, THIN
    ws.row_dimensions[row].height = 34
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(headers))}{row}"
    ws.freeze_panes = f"A{row + 1}"
    ws.print_title_rows = f"1:{row}"


def put(ws, r, c, value, fill=None, fmt=None, font=NORMAL, align=RIGHT):
    cell = ws.cell(row=r, column=c, value=value)
    cell.font, cell.alignment, cell.border = font, align, THIN
    if fill:
        cell.fill = fill
    if fmt:
        cell.number_format = fmt
    return cell


def build():
    wb = Workbook()

    # ---------- 1) شرح ----------
    ws = wb.active
    ws.title = "دليل الاستخدام"
    setup(ws, "SafeDay — رقابة الخزينة اليومية للفروع — الإصدار 3", [28, 95])
    lines = [
        ("الغرض", "إغلاق يومي لكل فرع: افتتاحي + مقبوضات − مدفوعات − تحويلات صادرة = متوقع، "
                   "يُقارن بالمعدود من عد الفئات، فيظهر العجز أو الفائض فورا مع قائمة إغلاق يعتمدها المشرف."),
        ("البيانات", "الويب يبدأ فارغا وبيانات SAMPLE تجريبية اختيارية مكتوب عليها SAMPLE بوضوح. هذا ملف Excel بيانات SAMPLE للتجربة، وبياناتك الفعلية مسؤوليتك ونسخها الاحتياطية."),
        ("التسليم وقفل الشهر", "ورقة التسليم والتوقيعات يجمع الأمين والمشرف والمستلم وسبب الفرق. قفل الشهر في الويب يمنع تعديل الشهر حتى فتح بسبب موثق."),
        ("الألوان", "الأصفر = إدخال يدوي. الأزرق = معادلة حية، لا تكتب فوقها."),
        ("الترتيب اليومي", "1) سجل حركات اليوم في «حركات الخزينة». 2) افتح صف الإغلاق (فرع × يوم) "
                           "في «إغلاقات يومية» بالافتتاحي. 3) عد الفئات في «عد الفئات». "
                           "4) أكمل «قائمة الإغلاق». 5) راجع الفرق والفحوصات في «لوحة وفحوصات»."),
        ("التحويلات", "التحويلات الصادرة = إيداع بنكي أو تحويل للخزنة الرئيسية وتخصم من المتوقع. "
                       "التحويل الوارد يسجل ضمن المقبوضات بفئته."),
        ("الاستمرارية", "افتتاحي اليوم لكل فرع = معدود أمس لنفس الفرع؛ فحص الفرق الصفري في اللوحة يثبت ذلك."),
        ("العجز والفائض", "الفرق = المعدود − المتوقع. السالب عجز والموجب فائض؛ كلاهما يحتاج تفسيرًا "
                           "واعتماد مشرف قبل أي قيد تسوية — النظام لا يسوي تلقائيًا."),
        ("بداية فترة جديدة", "انسخ الملف، امسح الصفوف الصفراء فقط (اترك الزرقاء)، وابدأ بافتتاحي = آخر معدود."),
        ("النطاق الصادق", "نموذج رقابة يومية تعليمي صممه محاسب وبني بمساعدة أدوات ذكاء اصطناعي؛ "
                           "ليس نظام خزينة مصرفيا ولا يغني عن مراجعة المحاسب."),
        ("العد من دون رؤية المتوقع والمراجعة", "عد النقدية قبل إظهار المتوقع، وسجل مراجعا ثانيا غير أمين الخزينة وإعادة عده أن تمت. الحد المسموح به للتصنيف فقط ولا يلغي الفرق."),
        ("النقدية المتبقية لليوم التالي والإيداع", "الإيداع المقترح = المعدود ناقص النقدية المتبقية لليوم التالي ولا يقل عن صفر. سجل رقم كيس الإيداع وتابع التحويل حتى يثبت ظهوره."),
        ("العهدة النثرية", "النقدية المعدودة + سندات مفتوحة = مبلغ العهدة الثابت. الاستعاضة = المبلغ الثابت ناقص المعدود، بعد مراجعة الإيصال وحد الصرف والمعتمد."),
        ("المؤلف", "Ahmed Ezzat Ahmed — محاسب، Cairo & Remote — https://ahmedezzat72.github.io/"),
    ]
    r = 3
    for k, v in lines:
        put(ws, r, 1, k, fill=PatternFill("solid", fgColor=IVORY), font=BOLD)
        put(ws, r, 2, v)
        ws.row_dimensions[r].height = 42
        r += 1

    # ---------- 2) إعدادات وفروع ----------
    ws = wb.create_sheet("إعدادات وفروع")
    setup(ws, "إعدادات وفروع وفئات (SAMPLE)", [22, 34, 22, 40])
    put(ws, 3, 1, "الفروع", font=BOLD)
    header_row(ws, 4, ["رمز الفرع", "اسم الفرع", "أمين الخزينة", "ملحوظة"])
    for i, (code, name) in enumerate(BRANCHES.items()):
        r = 5 + i
        put(ws, r, 1, code, YELLOW, align=CENTER)
        put(ws, r, 2, name, YELLOW)
        put(ws, r, 3, CUSTODIANS[code], YELLOW)
        put(ws, r, 4, "SAMPLE", YELLOW)
    put(ws, 9, 1, "فئات النقدية (ج)", font=BOLD)
    for i, d in enumerate(DENOMS):
        put(ws, 10 + i, 1, d, YELLOW, MONEY, align=CENTER)
        put(ws, 10 + i, 2, "فئة نقدية SAMPLE")
    put(ws, 9, 3, "أنواع الحركة", font=BOLD)
    for i, t in enumerate(["مقبوضات", "مدفوعات", "تحويلات صادرة"]):
        put(ws, 10 + i, 3, t, YELLOW, align=CENTER)
    put(ws, 14, 3, "حد مسموح به الفرق (ج)", font=BOLD)
    put(ws, 15, 3, TOLERANCE, YELLOW, MONEY, align=CENTER)
    put(ws, 15, 4, "تصنيف فقط، الفرق خارجه يحتاج متابعة ولا يسوى تلقائيا")
    put(ws, 16, 3, "النقدية المتبقية لليوم التالي الجاهزة (ج)", font=BOLD)
    put(ws, 17, 3, STANDARD_FLOAT, YELLOW, MONEY, align=CENTER)
    put(ws, 17, 4, "الإيداع المقترح = المعدود ناقص النقدية المتبقية لليوم التالي")
    put(ws, 18, 3, "حد تراكم النقدية قبل التحويل (ج)", font=BOLD)
    # value below seed dates area to avoid overlap in column C rows 19-21 labels in A/B only
    put(ws, 22, 3, DROP_THRESHOLD, YELLOW, MONEY, align=CENTER)
    put(ws, 22, 4, "تنبيه مراجعة التحويل للبنك أو الخزنة الرئيسية")
    put(ws, 19, 1, "فترة بيانات SAMPLE", font=BOLD)
    put(ws, 20, 1, "من", font=BOLD); put(ws, 20, 2, date(2026, 12, 21), YELLOW, "dd/mm/yyyy")
    put(ws, 21, 1, "إلى", font=BOLD); put(ws, 21, 2, date(2026, 12, 23), YELLOW, "dd/mm/yyyy")

    # ---------- 3) إغلاقات يومية ----------
    ws = wb.create_sheet("إغلاقات يومية")
    setup(ws, "الإغلاقات اليومية — فرع × يوم (أصفر إدخال / أزرق معادلة)",
          [12, 13, 24, 14, 14, 14, 14, 14, 14, 13, 14, 13, 22, 20, 20, 24, 24, 16, 18, 14, 16, 20, 14, 18, 20, 14, 16], landscape=True)
    put(ws, 2, 1, "المتوقع = الافتتاحي + المقبوضات − المدفوعات − التحويلات الصادرة · "
                  "المعدود من عد الفئات · الفرق = المعدود − المتوقع", font=BOLD)
    headers = ["رمز الفرع", "اليوم", "أمين الخزينة", "افتتاحي", "مقبوضات", "مدفوعات",
               "تحويلات صادرة", "متوقع", "معدود", "الفرق", "الحالة", "قائمة الإغلاق", "ملحوظة", "المشرف", "المستلم", "سبب الفرق", "ملحوظة التسليم",
               "الوردية", "الدرج", "النقدية المتبقية لليوم التالي", "الإيداع المقترح", "كيس الإيداع", "المراجع الثاني", "إعادة العد", "فرق إعادة العد", "تصنيف الفرق", "مسؤول المتابعة", "حالة المتابعة"]
    header_row(ws, 3, headers)
    for r in range(CLOSE_FIRST, CLOSE_LAST + 1):
        seed = ROWS[r - CLOSE_FIRST] if r - CLOSE_FIRST < len(ROWS) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 3, CUSTODIANS[seed[0]] if seed else None, YELLOW)
        put(ws, r, 4, seed[2] if seed else None, YELLOW, MONEY)
        # SUMIFS over transactions by branch+date+type
        for col, typ in [(5, "مقبوضات"), (6, "مدفوعات"), (7, "تحويلات صادرة")]:
            put(ws, r, col,
                f'=IF($A{r}="","",SUMIFS(\'حركات الخزينة\'!$E${TXN_FIRST}:$E${TXN_LAST},'
                f'\'حركات الخزينة\'!$B${TXN_FIRST}:$B${TXN_LAST},$A{r},'
                f'\'حركات الخزينة\'!$A${TXN_FIRST}:$A${TXN_LAST},$B{r},'
                f'\'حركات الخزينة\'!$C${TXN_FIRST}:$C${TXN_LAST},"{typ}"))',
                BLUE, MONEY)
        put(ws, r, 8, f'=IF($A{r}="","",D{r}+E{r}-F{r}-G{r})', BLUE, MONEY, BOLD)
        put(ws, r, 9,
            f'=IF($A{r}="","",SUMIFS(\'عد الفئات\'!$E${DEN_FIRST}:$E${DEN_LAST},'
            f'\'عد الفئات\'!$A${DEN_FIRST}:$A${DEN_LAST},$A{r},'
            f'\'عد الفئات\'!$B${DEN_FIRST}:$B${DEN_LAST},$B{r}))',
            BLUE, MONEY, BOLD)
        put(ws, r, 10, f'=IF($A{r}="","",I{r}-H{r})', BLUE, MONEY, BOLD)
        put(ws, r, 11,
            f'=IF($A{r}="","",IF(ROUND(J{r},2)=0,"مطابق ✓",IF(J{r}<0,"عجز","فائض")))',
            BLUE, align=CENTER)
        put(ws, r, 12,
            f'=IF($A{r}="","",COUNTIFS(\'قائمة الإغلاق\'!$A${CHK_FIRST}:$A${CHK_LAST},$A{r},'
            f'\'قائمة الإغلاق\'!$B${CHK_FIRST}:$B${CHK_LAST},$B{r},'
            f'\'قائمة الإغلاق\'!$D${CHK_FIRST}:$D${CHK_LAST},"نعم")&" / "&'
            f'COUNTIFS(\'قائمة الإغلاق\'!$A${CHK_FIRST}:$A${CHK_LAST},$A{r},'
            f'\'قائمة الإغلاق\'!$B${CHK_FIRST}:$B${CHK_LAST},$B{r}))',
            BLUE, align=CENTER)
        put(ws, r, 13, "إغلاق يومي SAMPLE" if seed else None, YELLOW)
        put(ws, r, 14, "مشرف — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 15, "مستلم تالي — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 16, None, YELLOW)
        put(ws, r, 17, "تسليم مفتاح وختم — SAMPLE" if seed else None, YELLOW)
        diff_seed = (seed[3] - (seed[2] + seed[4] + seed[5] - seed[6] - seed[7] - seed[8])) if seed else 0
        put(ws, r, 18, "وردية واحدة — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 19, "خزنة الفرع — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 20, STANDARD_FLOAT if seed else None, YELLOW, MONEY)
        put(ws, r, 21, f'=IF($A{r}="","",MAX(0,I{r}-T{r}))', BLUE, MONEY, BOLD)
        put(ws, r, 22, f"BAG-S{r-CLOSE_FIRST+1}" if seed else None, YELLOW, align=CENTER)
        put(ws, r, 23, "مراجع ثان — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 24, seed[3] if seed else None, YELLOW, MONEY)
        put(ws, r, 25, f'=IF(OR($A{r}="",W{r}=""),"",W{r}-I{r})', BLUE, MONEY)
        # note W is verifier; recount is X, fix formula below after write
        ws.cell(row=r, column=25).value = f'=IF(OR($A{r}="",X{r}=""),"",X{r}-I{r})'
        put(ws, r, 26, "قيد المراجعة" if seed and diff_seed else None, YELLOW)
        put(ws, r, 27, "مشرف — SAMPLE" if seed and diff_seed else None, YELLOW)
        put(ws, r, 28, ("قيد المراجعة" if diff_seed else "تم الحل") if seed else None, YELLOW, align=CENTER)
    ws.conditional_formatting.add(f"J{CLOSE_FIRST}:J{CLOSE_LAST}",
        CellIsRule(operator="lessThan", formula=["0"],
                   font=Font(color="B42318", bold=True),
                   fill=PatternFill("solid", fgColor="FDECEA")))
    ws.conditional_formatting.add(f"J{CLOSE_FIRST}:J{CLOSE_LAST}",
        CellIsRule(operator="greaterThan", formula=["0"],
                   font=Font(color="B54708", bold=True),
                   fill=PatternFill("solid", fgColor="FEF0C7")))
    dv = DataValidation(type="list", formula1='"B1,B2,B3"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"A{CLOSE_FIRST}:A{CLOSE_LAST}")

    # ---------- 4) حركات الخزينة ----------
    ws = wb.create_sheet("حركات الخزينة")
    setup(ws, "حركات الخزينة — مقبوضات / مدفوعات / تحويلات صادرة",
          [13, 12, 17, 30, 15, 16, 24, 18, 18, 26, 16], landscape=True)
    put(ws, 2, 1, "سجل كل حركة نقدية بفرعها ويومها؛ الإغلاق يجمعها تلقائيًا بـ SUMIFS.", font=BOLD)
    header_row(ws, 3, ["اليوم", "رمز الفرع", "النوع", "الفئة", "المبلغ (ج)", "المرجع", "ملحوظة", "مرجع المستند", "المعتمد", "حالة ظهور التحويل", "كيس الإيداع"])
    for r in range(TXN_FIRST, TXN_LAST + 1):
        seed = TXNS[r - TXN_FIRST] if r - TXN_FIRST < len(TXNS) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 3, seed[2] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 4, seed[3] if seed else None, YELLOW)
        put(ws, r, 5, seed[4] if seed else None, YELLOW, MONEY)
        put(ws, r, 6, seed[5] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 7, "SAMPLE" if seed else None, YELLOW)
        put(ws, r, 8, f"{seed[5]}-EV" if seed else None, YELLOW, align=CENTER)
        put(ws, r, 9, "مشرف — SAMPLE" if seed else None, YELLOW)
        is_transfer = seed and seed[2] == "تحويلات صادرة"
        put(ws, r, 10, ("في الطريق" if seed[0] >= date(2026,12,23) else "ظهر في البنك أو الخزنة الرئيسية") if is_transfer else None, YELLOW)
        put(ws, r, 11, f"BAG-S{(r-TXN_FIRST)//5+1}" if is_transfer else None, YELLOW, align=CENTER)
    dv = DataValidation(type="list", formula1='"B1,B2,B3"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"B{TXN_FIRST}:B{TXN_LAST}")
    dv = DataValidation(type="list", formula1='"مقبوضات,مدفوعات,تحويلات صادرة"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"C{TXN_FIRST}:C{TXN_LAST}")
    dv = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"E{TXN_FIRST}:E{TXN_LAST}")

    # ---------- 5) عد الفئات ----------
    ws = wb.create_sheet("عد الفئات")
    setup(ws, "عد فئات النقدية — كل إغلاق بفئاته الثماني",
          [12, 13, 16, 14, 16, 26], landscape=False)
    put(ws, 2, 1, "القيمة = الفئة × العدد · مجموع الإغلاق يذهب تلقائيًا إلى «معدود» في الإغلاقات.", font=BOLD)
    header_row(ws, 3, ["رمز الفرع", "اليوم", "الفئة (ج)", "العدد", "القيمة (ج)", "ملحوظة"])
    denom_rows = []
    for b, d, _o, counted, *_rest in ROWS:
        counts = seed_denoms(counted)
        for den in DENOMS:
            denom_rows.append((b, d, den, counts[den]))
    for r in range(DEN_FIRST, DEN_LAST + 1):
        seed = denom_rows[r - DEN_FIRST] if r - DEN_FIRST < len(denom_rows) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 3, seed[2] if seed else None, YELLOW, MONEY, align=CENTER)
        put(ws, r, 4, seed[3] if seed else None, YELLOW, '#,##0', align=CENTER)
        put(ws, r, 5, f'=IF($A{r}="","",C{r}*D{r})', BLUE, MONEY)
        put(ws, r, 6, "عد SAMPLE" if seed else None, YELLOW)
    dv = DataValidation(type="list", formula1='"B1,B2,B3"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"A{DEN_FIRST}:A{DEN_LAST}")
    dv = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"D{DEN_FIRST}:D{DEN_LAST}")

    # ---------- 6) قائمة الإغلاق ----------
    ws = wb.create_sheet("قائمة الإغلاق")
    setup(ws, "قائمة الإغلاق اليومي — خمسة بنود لكل إغلاق",
          [12, 13, 58, 12, 26], landscape=False)
    put(ws, 2, 1, "«نعم» = بند مكتمل. اكتمال القائمة يظهر في الإغلاقات واللوحة بـ COUNTIFS.", font=BOLD)
    header_row(ws, 3, ["رمز الفرع", "اليوم", "بند الإغلاق", "تم؟", "ملحوظة"])
    chk_rows = []
    for b, d, *_mid, missing in ROWS:
        for i, item in enumerate(CHECK_ITEMS):
            chk_rows.append((b, d, item, "لا" if i == missing else "نعم"))
    for r in range(CHK_FIRST, CHK_LAST + 1):
        seed = chk_rows[r - CHK_FIRST] if r - CHK_FIRST < len(chk_rows) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 3, seed[2] if seed else None, YELLOW)
        put(ws, r, 4, seed[3] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 5, "SAMPLE" if seed else None, YELLOW)
    dv = DataValidation(type="list", formula1='"B1,B2,B3"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"A{CHK_FIRST}:A{CHK_LAST}")
    dv = DataValidation(type="list", formula1='"نعم,لا"', allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"D{CHK_FIRST}:D{CHK_LAST}")
    ws.conditional_formatting.add(f"D{CHK_FIRST}:D{CHK_LAST}",
        CellIsRule(operator="equal", formula=['"لا"'],
                   font=Font(color="B42318", bold=True),
                   fill=PatternFill("solid", fgColor="FDECEA")))

    # ---------- 7) التسليم والتوقيعات ----------
    ws = wb.create_sheet("التسليم والتوقيعات")
    setup(ws, "محضر التسليم والتوقيعات — أمين ومشرف ومستلم",
          [12, 13, 24, 20, 20, 15, 15, 13, 24, 24, 18, 18, 18], landscape=True)
    put(ws, 2, 1, "يطبع ويوقع بعد عد الفئات واكمال قائمة الإغلاق واعتماد أي فرق.", font=BOLD)
    header_row(ws, 3, ["رمز الفرع", "اليوم", "أمين الخزينة", "المشرف", "المستلم", "متوقع", "معدود", "الفرق", "سبب الفرق", "ملحوظة التسليم", "توقيع الأمين", "توقيع المشرف", "توقيع المستلم"])
    for r in range(CLOSE_FIRST, CLOSE_LAST + 1):
        src = f"'إغلاقات يومية'!"
        put(ws, r, 1, f'=IF({src}A{r}="","",{src}A{r})', BLUE, align=CENTER)
        put(ws, r, 2, f'=IF({src}A{r}="","",{src}B{r})', BLUE, "dd/mm/yyyy", align=CENTER)
        for col, scol in [(3,"C"),(4,"N"),(5,"O"),(9,"P"),(10,"Q")]:
            put(ws, r, col, f'=IF({src}A{r}="","",{src}{scol}{r})', BLUE)
        for col, scol in [(6,"H"),(7,"I"),(8,"J")]:
            put(ws, r, col, f'=IF({src}A{r}="","",{src}{scol}{r})', BLUE, MONEY, BOLD)
        for col in (11,12,13):
            put(ws, r, col, None, YELLOW)

    # ---------- متابعة الفرق والإيداع ----------
    ws = wb.create_sheet("متابعة الفرق والإيداع")
    setup(ws, "متابعة الفرق والإيداع — الحد المسموح به لا يلغي الفرق", [12,13,24,14,16,18,20,16,14,16,18], landscape=True)
    put(ws, 2, 1, "خارج الحد المسموح به = قيمة الفرق من دون إشارة أكبر من حد الإعدادات. الإيداع المقترح من ورقة الإغلاقات.", font=BOLD)
    header_row(ws, 3, ["رمز الفرع","اليوم","أمين الخزينة","الفرق","داخل الحد المسموح به؟","تصنيف الفرق","مسؤول المتابعة","حالة المتابعة","النقدية المتبقية لليوم التالي","الإيداع المقترح","كيس الإيداع"])
    for r in range(CLOSE_FIRST, CLOSE_LAST+1):
        src = "'إغلاقات يومية'!"
        put(ws,r,1,f'=IF({src}A{r}="","",{src}A{r})',BLUE,align=CENTER)
        put(ws,r,2,f'=IF({src}A{r}="","",{src}B{r})',BLUE,"dd/mm/yyyy",align=CENTER)
        put(ws,r,3,f'=IF({src}A{r}="","",{src}C{r})',BLUE)
        put(ws,r,4,f'=IF({src}A{r}="","",{src}J{r})',BLUE,MONEY,BOLD)
        put(ws,r,5,f'=IF({src}A{r}="","",IF(ABS(D{r})<=\'إعدادات وفروع\'!$C$15,"نعم","لا — متابعة"))',BLUE,align=CENTER)
        for col,scol in [(6,"Z"),(7,"AA"),(8,"AB"),(11,"V")]:
            put(ws,r,col,f'=IF({src}A{r}="","",{src}{scol}{r})',BLUE)
        put(ws,r,9,f'=IF({src}A{r}="","",{src}T{r})',BLUE,MONEY)
        put(ws,r,10,f'=IF({src}A{r}="","",{src}U{r})',BLUE,MONEY,BOLD)
    put(ws, CLOSE_LAST+3, 1, "تحويلات لم يثبت ظهورها", font=BOLD)
    put(ws, CLOSE_LAST+4, 1, "عددها", font=BOLD)
    put(ws, CLOSE_LAST+4, 2, f'=COUNTIFS(\'حركات الخزينة\'!C{TXN_FIRST}:C{TXN_LAST},"تحويلات صادرة",\'حركات الخزينة\'!J{TXN_FIRST}:J{TXN_LAST},"في الطريق")+COUNTIFS(\'حركات الخزينة\'!C{TXN_FIRST}:C{TXN_LAST},"تحويلات صادرة",\'حركات الخزينة\'!J{TXN_FIRST}:J{TXN_LAST},"متأخر يحتاج متابعة")', BLUE, '#,##0', BOLD, CENTER)
    put(ws, CLOSE_LAST+5, 1, "قيمتها", font=BOLD)
    put(ws, CLOSE_LAST+5, 2, f'=SUMIFS(\'حركات الخزينة\'!E{TXN_FIRST}:E{TXN_LAST},\'حركات الخزينة\'!C{TXN_FIRST}:C{TXN_LAST},"تحويلات صادرة",\'حركات الخزينة\'!J{TXN_FIRST}:J{TXN_LAST},"في الطريق")+SUMIFS(\'حركات الخزينة\'!E{TXN_FIRST}:E{TXN_LAST},\'حركات الخزينة\'!C{TXN_FIRST}:C{TXN_LAST},"تحويلات صادرة",\'حركات الخزينة\'!J{TXN_FIRST}:J{TXN_LAST},"متأخر يحتاج متابعة")', BLUE, MONEY, BOLD, CENTER)

    # ---------- سندات العهدة (قبل العهدة لحساب SUMIFS) ----------
    ws = wb.create_sheet("سندات العهدة")
    setup(ws, "سندات صرف العهدة النثرية — المستعاض لا يحسب ثانية", [13,12,16,24,20,14,12,20,16,14], landscape=True)
    put(ws, 2, 1, "كل سند برقم لا يتكرر داخل نفس العهدة، مع إيصال ومعتمد وحالة.", font=BOLD)
    header_row(ws, 3, ["اليوم","رمز العهدة","رقم السند","المستلم","فئة المصروف","المبلغ (ج)","ايصال؟","المعتمد","الحالة","تاريخ الاستعاضة"])
    for r in range(VOUCHER_FIRST, VOUCHER_LAST+1):
        seed = PETTY_VOUCHERS[r-VOUCHER_FIRST] if r-VOUCHER_FIRST < len(PETTY_VOUCHERS) else None
        vals = list(seed) if seed else [None]*10
        put(ws,r,1,vals[0],YELLOW,"dd/mm/yyyy",align=CENTER); put(ws,r,2,vals[1],YELLOW,align=CENTER)
        put(ws,r,3,vals[2],YELLOW,align=CENTER); put(ws,r,4,vals[3],YELLOW); put(ws,r,5,vals[4],YELLOW)
        put(ws,r,6,vals[5],YELLOW,MONEY); put(ws,r,7,vals[6],YELLOW,align=CENTER); put(ws,r,8,vals[7],YELLOW)
        put(ws,r,9,vals[8],YELLOW,align=CENTER); put(ws,r,10,vals[9],YELLOW,"dd/mm/yyyy",align=CENTER)
    for formula, rng in [('"نعم,لا"',f"G{VOUCHER_FIRST}:G{VOUCHER_LAST}"),('"مفتوح,مستعاض"',f"I{VOUCHER_FIRST}:I{VOUCHER_LAST}")]:
        dv=DataValidation(type="list",formula1=formula,allow_blank=True);ws.add_data_validation(dv);dv.add(rng)

    # ---------- العهدة النثرية ----------
    ws = wb.create_sheet("العهدة النثرية")
    setup(ws, "عهدة المصروفات النثرية الثابتة — معدود + سندات مفتوحة = المبلغ الثابت", [12,12,34,24,15,15,16,15,14,16,14,14,14], landscape=True)
    put(ws, 2, 1, "المتوقع = المبلغ الثابت ناقص السندات المفتوحة · الفرق = المعدود ناقص المتوقع · الاستعاضة = المبلغ الثابت ناقص المعدود", font=BOLD)
    header_row(ws, 3, ["رمز العهدة","رمز الفرع","اسم العهدة","أمين العهدة","المبلغ الثابت","معدود","سندات مفتوحة","متوقع","الفرق","الاستعاضة","حد الصرف","بلا إيصال","فوق الحد"])
    for r in range(FUND_FIRST, FUND_LAST+1):
        seed = PETTY_FUNDS[r-FUND_FIRST] if r-FUND_FIRST < len(PETTY_FUNDS) else None
        put(ws,r,1,seed[0] if seed else None,YELLOW,align=CENTER); put(ws,r,2,seed[1] if seed else None,YELLOW,align=CENTER)
        put(ws,r,3,seed[2] if seed else None,YELLOW); put(ws,r,4,seed[3] if seed else None,YELLOW)
        put(ws,r,5,seed[4] if seed else None,YELLOW,MONEY); put(ws,r,6,seed[6] if seed else None,YELLOW,MONEY)
        put(ws,r,7,f'=IF($A{r}="","",SUMIFS(\'سندات العهدة\'!$F${VOUCHER_FIRST}:$F${VOUCHER_LAST},\'سندات العهدة\'!$B${VOUCHER_FIRST}:$B${VOUCHER_LAST},$A{r},\'سندات العهدة\'!$I${VOUCHER_FIRST}:$I${VOUCHER_LAST},"مفتوح"))',BLUE,MONEY)
        put(ws,r,8,f'=IF($A{r}="","",E{r}-G{r})',BLUE,MONEY,BOLD)
        put(ws,r,9,f'=IF($A{r}="","",F{r}-H{r})',BLUE,MONEY,BOLD)
        put(ws,r,10,f'=IF($A{r}="","",E{r}-F{r})',BLUE,MONEY,BOLD)
        put(ws,r,11,seed[5] if seed else None,YELLOW,MONEY)
        put(ws,r,12,f'=IF($A{r}="","",COUNTIFS(\'سندات العهدة\'!$B${VOUCHER_FIRST}:$B${VOUCHER_LAST},$A{r},\'سندات العهدة\'!$I${VOUCHER_FIRST}:$I${VOUCHER_LAST},"مفتوح",\'سندات العهدة\'!$G${VOUCHER_FIRST}:$G${VOUCHER_LAST},"لا"))',BLUE,'#,##0',align=CENTER)
        put(ws,r,13,f'=IF($A{r}="","",COUNTIFS(\'سندات العهدة\'!$B${VOUCHER_FIRST}:$B${VOUCHER_LAST},$A{r},\'سندات العهدة\'!$I${VOUCHER_FIRST}:$I${VOUCHER_LAST},"مفتوح",\'سندات العهدة\'!$F${VOUCHER_FIRST}:$F${VOUCHER_LAST},">"&K{r}))',BLUE,'#,##0',align=CENTER)

    # ---------- 8) لوحة وفحوصات ----------
    ws = wb.create_sheet("لوحة وفحوصات")
    setup(ws, "لوحة المؤشرات وفحوصات الفرق الصفري (SAMPLE)", [52, 20, 20, 34], landscape=True)
    C = f"'إغلاقات يومية'!"
    T = f"'حركات الخزينة'!"
    kpis = [
        ("عدد الإغلاقات (فرع × يوم)", f"=COUNTA({C}A{CLOSE_FIRST}:A{CLOSE_LAST})", '#,##0'),
        ("إجمالي المقبوضات", f'=SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}C{TXN_FIRST}:C{TXN_LAST},"مقبوضات")', MONEY),
        ("إجمالي المدفوعات", f'=SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}C{TXN_FIRST}:C{TXN_LAST},"مدفوعات")', MONEY),
        ("إجمالي التحويلات الصادرة", f'=SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}C{TXN_FIRST}:C{TXN_LAST},"تحويلات صادرة")', MONEY),
        ("مجموع المتوقع في الخزنات", f"=SUM({C}H{CLOSE_FIRST}:H{CLOSE_LAST})", MONEY),
        ("مجموع المعدود فعليًا", f"=SUM({C}I{CLOSE_FIRST}:I{CLOSE_LAST})", MONEY),
        ("صافي الفروق (معدود − متوقع)", f"=SUM({C}J{CLOSE_FIRST}:J{CLOSE_LAST})", MONEY),
        ("إغلاقات مطابقة تماما", f'=COUNTIFS({C}K{CLOSE_FIRST}:K{CLOSE_LAST},"مطابق ✓")', '#,##0'),
        ("إغلاقات بعجز", f'=COUNTIFS({C}K{CLOSE_FIRST}:K{CLOSE_LAST},"عجز")', '#,##0'),
        ("إغلاقات بفائض", f'=COUNTIFS({C}K{CLOSE_FIRST}:K{CLOSE_LAST},"فائض")', '#,##0'),
        ("فروق خارج الحد المسموح به", f'=COUNTIFS({C}J{CLOSE_FIRST}:J{CLOSE_LAST},">"&\'إعدادات وفروع\'!$C$15)+COUNTIFS({C}J{CLOSE_FIRST}:J{CLOSE_LAST},"<"&-\'إعدادات وفروع\'!$C$15)', '#,##0'),
        ("الإيداع المقترح بعد النقدية المتبقية لليوم التالي", f"=SUM({C}U{CLOSE_FIRST}:U{CLOSE_LAST})", MONEY),
        ("استعاضة عهد نثرية مطلوبة", f"=SUM('العهدة النثرية'!J{FUND_FIRST}:J{FUND_LAST})", MONEY),
        ("بنود قائمة إغلاق مكتملة",
         f'=COUNTIFS(\'قائمة الإغلاق\'!D{CHK_FIRST}:D{CHK_LAST},"نعم")&" / "&COUNTA(\'قائمة الإغلاق\'!C{CHK_FIRST}:C{CHK_LAST})', None),
    ]
    put(ws, 3, 1, "المؤشرات", font=BOLD)
    r = 4
    for label, formula, fmt in kpis:
        put(ws, r, 1, label)
        put(ws, r, 2, formula, BLUE, fmt, BOLD, CENTER)
        r += 1
    # branch summary
    r += 1
    put(ws, r, 1, "ملخص كل فرع", font=BOLD); r += 1
    header_row(ws, r, ["الفرع", "مقبوضات", "مدفوعات", "تحويلات صادرة"])
    # header_row sets freeze/filter for this sheet section; acceptable for dashboard
    r += 1
    for code, name in BRANCHES.items():
        put(ws, r, 1, f"{code} — {name}")
        for col, typ in [(2, "مقبوضات"), (3, "مدفوعات"), (4, "تحويلات صادرة")]:
            put(ws, r, col,
                f'=SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}B{TXN_FIRST}:B{TXN_LAST},"{code}",'
                f'{T}C{TXN_FIRST}:C{TXN_LAST},"{typ}")', BLUE, MONEY)
        r += 1
    # zero checks
    r += 1
    put(ws, r, 1, "فحوصات الفرق الصفري — يجب أن تظهر 0.00 دائما", font=BOLD); r += 1
    first_date = f"'إعدادات وفروع'!B20"
    last_date = f"'إعدادات وفروع'!B21"
    checks = [
        ("المتوقع − (افتتاحي + مقبوضات − مدفوعات − تحويلات)",
         f"=SUM({C}H{CLOSE_FIRST}:H{CLOSE_LAST})-(SUM({C}D{CLOSE_FIRST}:D{CLOSE_LAST})"
         f"+SUM({C}E{CLOSE_FIRST}:E{CLOSE_LAST})-SUM({C}F{CLOSE_FIRST}:F{CLOSE_LAST})"
         f"-SUM({C}G{CLOSE_FIRST}:G{CLOSE_LAST}))"),
        ("المعدود في الإغلاقات − مجموع عد الفئات",
         f"=SUM({C}I{CLOSE_FIRST}:I{CLOSE_LAST})-SUM('عد الفئات'!E{DEN_FIRST}:E{DEN_LAST})"),
        ("صافي الفروق − (المعدود − المتوقع)",
         f"=SUM({C}J{CLOSE_FIRST}:J{CLOSE_LAST})-(SUM({C}I{CLOSE_FIRST}:I{CLOSE_LAST})"
         f"-SUM({C}H{CLOSE_FIRST}:H{CLOSE_LAST}))"),
        ("حركة الفترة: أول افتتاحي + مقبوضات − مدفوعات − تحويلات + صافي الفروق − آخر معدود",
         f"=SUMIFS({C}D{CLOSE_FIRST}:D{CLOSE_LAST},{C}B{CLOSE_FIRST}:B{CLOSE_LAST},{first_date})"
         f"+SUM({C}E{CLOSE_FIRST}:E{CLOSE_LAST})-SUM({C}F{CLOSE_FIRST}:F{CLOSE_LAST})"
         f"-SUM({C}G{CLOSE_FIRST}:G{CLOSE_LAST})+SUM({C}J{CLOSE_FIRST}:J{CLOSE_LAST})"
         f"-SUMIFS({C}I{CLOSE_FIRST}:I{CLOSE_LAST},{C}B{CLOSE_FIRST}:B{CLOSE_LAST},{last_date})"),
        ("مقبوضات الإغلاقات − مقبوضات الحركات",
         f"=SUM({C}E{CLOSE_FIRST}:E{CLOSE_LAST})"
         f'-SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}C{TXN_FIRST}:C{TXN_LAST},"مقبوضات")'),
        ("استمرارية الافتتاحي: مجموع الافتتاحيات − (أول افتتاحي + معدود كل الأيام عدا الأخير)",
         f"=SUM({C}D{CLOSE_FIRST}:D{CLOSE_LAST})"
         f"-(SUMIFS({C}D{CLOSE_FIRST}:D{CLOSE_LAST},{C}B{CLOSE_FIRST}:B{CLOSE_LAST},{first_date})"
         f"+SUM({C}I{CLOSE_FIRST}:I{CLOSE_LAST})"
         f"-SUMIFS({C}I{CLOSE_FIRST}:I{CLOSE_LAST},{C}B{CLOSE_FIRST}:B{CLOSE_LAST},{last_date}))"),
        ("العهدة النثرية: الاستعاضة − (سندات مفتوحة − فرق العهدة)",
         f"=SUM('العهدة النثرية'!J{FUND_FIRST}:J{FUND_LAST})-(SUM('العهدة النثرية'!G{FUND_FIRST}:G{FUND_LAST})-SUM('العهدة النثرية'!I{FUND_FIRST}:I{FUND_LAST}))"),
        ("بنود قائمة مكتملة + غير مكتملة − كل البنود",
         f'=COUNTIFS(\'قائمة الإغلاق\'!D{CHK_FIRST}:D{CHK_LAST},"نعم")'
         f'+COUNTIFS(\'قائمة الإغلاق\'!D{CHK_FIRST}:D{CHK_LAST},"لا")'
         f"-COUNTA('قائمة الإغلاق'!C{CHK_FIRST}:C{CHK_LAST})"),
    ]
    for label, formula in checks:
        put(ws, r, 1, label)
        put(ws, r, 2, formula, BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 3, f'=IF(ROUND(B{r},2)=0,"0.00 ✓","لا يساوي صفرا")', BLUE, None, BOLD, CENTER)
        r += 1
    put(ws, r + 1, 1, "تنبيه: أي عجز أو فائض يفسر ويعتمد من المشرف قبل أي قيد تسوية.", font=BOLD)

    wb.move_sheet("سندات العهدة", offset=1)
    # ---------- الرئيسية أولا والدليل أخيرا ----------
    home = wb.create_sheet("الرئيسية", 0)
    setup(home, "SafeDay — الرئيسية — الإصدار 3", [34, 72])
    put(home, 3, 1, "ابدأ من هنا", font=BOLD)
    put(home, 3, 2, "ملف Excel SAMPLE للتجربة. الأصفر إدخال والأزرق معادلة. لا تكتب فوق الأزرق.")
    links = [
        ("إعدادات وفروع", "الفروع والحد المسموح به والنقدية المتبقية لليوم التالي وحد تراكم النقدية"),
        ("إغلاقات يومية", "فرع في يوم: متوقع ومعدود وفرق ونقدية متبقية لليوم التالي وإيداع مقترح ومراجع ثان"),
        ("حركات الخزينة", "مقبوضات ومدفوعات وتحويلات بمستند ومعتمد وحالة ظهور"),
        ("عد الفئات", "عد فئات النقدية فئة بعد فئة"),
        ("قائمة الإغلاق", "بنود الإغلاق اليومي"),
        ("التسليم والتوقيعات", "محضر تسليم الأمين والمشرف والمستلم"),
        ("متابعة الفرق والإيداع", "فروق خارج الحد المسموح به ومسؤول المتابعة وتحويلات لم يثبت ظهورها"),
        ("العهدة النثرية", "مبلغ ثابت ومعدود وسندات مفتوحة وفرق واستعاضة"),
        ("سندات العهدة", "سندات الصرف بالإيصال والمعتمد والحالة"),
        ("لوحة وفحوصات", "مؤشرات وفحوصات الفرق الصفري"),
        ("دليل الاستخدام", "شرح العمل اليومي والنطاق الصادق — آخر ورقة"),
    ]
    r = 5
    for name, desc in links:
        c = put(home, r, 1, name, fill=PatternFill("solid", fgColor=IVORY), font=BOLD)
        c.hyperlink = f"#'{name}'!A1"
        c.font = Font(name="Calibri", bold=True, color="064E3B", underline="single", size=11)
        put(home, r, 2, desc)
        home.row_dimensions[r].height = 30
        r += 1
    for ws in wb.worksheets:
        if ws.title != "الرئيسية":
            c = ws.cell(row=2, column=8, value="عودة للرئيسية")
            c.hyperlink = "#'الرئيسية'!A1"
            c.font = Font(name="Calibri", bold=True, color="064E3B", underline="single", size=11)
    wb.move_sheet("دليل الاستخدام", offset=len(wb.sheetnames))
    wb.active = wb["الرئيسية"]
    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "SafeDay — Cash Treasury Daily Control v3"
    wb.properties.description = ("Daily branch treasury control: denomination counts, receipts, "
                                 "payments, safe/bank transfers, shortages/surpluses, closing "
                                 "checklist and zero-difference checks. Fictional SAMPLE data.")
    wb.save(OUT)
    print(f"Wrote {OUT} ({len(wb.sheetnames)} sheets: {', '.join(wb.sheetnames)})")


if __name__ == "__main__":
    build()
