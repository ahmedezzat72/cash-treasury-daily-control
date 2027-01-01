#!/usr/bin/env python3
"""Build cash-treasury-daily-control.xlsx — SafeDay daily treasury control v5 (SAMPLE).

English companion workbook: Home first, detail sheets, Summary after the
details, Guide last. Navy/teal identity, yellow = input, blue = formula.
No macros, no external links.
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

NAVY = "123F48"; TEAL = "17505A"; LIGHT = "EDF5F3"
YELLOW = PatternFill("solid", fgColor="FFF3B0")   # input
BLUE = PatternFill("solid", fgColor="DCE9F7")     # formula
HEAD = PatternFill("solid", fgColor=TEAL)
TITLE_FILL = PatternFill("solid", fgColor=NAVY)
LIGHT_FILL = PatternFill("solid", fgColor=LIGHT)
THIN = Border(*[Side(style="thin", color="B9CFC9")] * 4)
HEAD_FONT = Font(name="Tajawal", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Tajawal", bold=True, color="FFFFFF", size=15)
BOLD = Font(name="Tajawal", bold=True, size=11)
NORMAL = Font(name="Tajawal", size=11)
MONEY = '#,##0.00'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

BRANCHES = {"B1": "Nile Branch — SAMPLE", "B2": "University Branch — SAMPLE",
            "B3": "Market Branch — SAMPLE"}
DENOMS = [200, 100, 50, 20, 10, 5, 1, 0.5]
CHECK_ITEMS = [
    "Denomination count in the custodian presence",
    "Receipt and payment vouchers matched to recorded transactions",
    "Bank deposit or main safe transfer slip attached",
    "Supervisor approval of the closing and any shortage or surplus",
    "Safe closed and key or seal handed to the next responsible person",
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
# [last voucher no, unposted receipts, unposted payments, cheques in safe,
#  custody outside safe, count type]
CLOSING_EXTRAS = [
    ["V-1021", 0, 0, 0, 0, "Daily"],
    ["V-2021", 0, 50, 2500, 0, "Daily"],
    ["V-3021", 0, 0, 0, 750, "Daily"],
    ["V-1022", 50, 0, 0, 0, "Daily"],
    ["V-2022", 0, 0, 0, 0, "Surprise"],
    ["V-3022", 0, 0, 0, 400, "Daily"],
    ["V-1023", 0, 0, 0, 0, "Daily"],
    ["V-2023", 0, 0, 1800, 0, "Daily"],
    ["V-3023", 0, 0, 0, 0, "Handover"],
]
CUSTODIANS = {"B1": "Custodian A — SAMPLE", "B2": "Custodian B — SAMPLE",
              "B3": "Custodian C — SAMPLE"}
TOLERANCE = 25
STANDARD_FLOAT = 1000
DROP_THRESHOLD = 15000
PETTY_FUNDS = [
    ("PF1", "B1", "Nile Branch Petty Cash — SAMPLE", CUSTODIANS["B1"], 5000, 500, 3120),
    ("PF2", "B2", "University Branch Petty Cash — SAMPLE", CUSTODIANS["B2"], 3000, 300, 915),
]
PETTY_VOUCHERS = [
    (date(2026, 12, 22), "PF1", "PC-101", "Driver — SAMPLE", "Transport", 650, "Yes", "Supervisor — SAMPLE", "Open", None),
    (date(2026, 12, 22), "PF1", "PC-102", "Supplies Vendor — SAMPLE", "Office Supplies", 480, "Yes", "Supervisor — SAMPLE", "Open", None),
    (date(2026, 12, 23), "PF1", "PC-103", "Technician — SAMPLE", "Small Repairs", 750, "No", "Supervisor — SAMPLE", "Open", None),
    (date(2026, 12, 22), "PF2", "PC-201", "Vendor — SAMPLE", "Hospitality", 420, "Yes", "Supervisor — SAMPLE", "Open", None),
    (date(2026, 12, 23), "PF2", "PC-202", "Transport Company — SAMPLE", "Transport", 980, "Yes", "Supervisor — SAMPLE", "Open", None),
    (date(2026, 12, 23), "PF2", "PC-203", "Supplies Vendor — SAMPLE", "Office Supplies", 660, "No", "Supervisor — SAMPLE", "Open", None),
    (date(2026, 12, 20), "PF1", "PC-090", "Vendor — SAMPLE", "Office Supplies", 300, "Yes", "Supervisor — SAMPLE", "Replenished", date(2026, 12, 21)),
]
# [requester, department, purpose, amount, request date, needed date, due date,
#  approver, status, settled amount]
CUSTODY_REQUESTS = [
    ("Purchasing Officer — SAMPLE", "Purchasing", "Operating supplies — SAMPLE", 4000,
     date(2026, 12, 20), date(2026, 12, 21), date(2026, 12, 22),
     "Supervisor — SAMPLE", "Paid", 1500),
    ("Maintenance Officer — SAMPLE", "Maintenance", "Urgent repair — SAMPLE", 2500,
     date(2026, 12, 22), date(2026, 12, 24), date(2026, 12, 28),
     "Supervisor — SAMPLE", "Approved", 0),
    ("Admin Officer — SAMPLE", "Administration", "Fees and services — SAMPLE", 1800,
     date(2026, 12, 19), date(2026, 12, 20), date(2026, 12, 22),
     "Supervisor — SAMPLE", "Settled", 1800),
    ("Sales Officer — SAMPLE", "Sales", "Travel expenses — SAMPLE", 1200,
     date(2026, 12, 23), date(2026, 12, 26), date(2026, 12, 30),
     None, "Requested", 0),
]
FORECAST_ITEMS = [
    ("FC1", "B1", date(2026, 12, 24), "In", "Sales Collections SAMPLE", 18000, 90, "Weekly", 13, "Expected", "Supervisor — SAMPLE"),
    ("FC2", "B2", date(2026, 12, 25), "In", "Customer Collections SAMPLE", 9000, 70, "Weekly", 13, "Expected", "Supervisor — SAMPLE"),
    ("FC3", "B1", date(2026, 12, 28), "Out", "Payroll SAMPLE", 22000, 100, "Monthly", 3, "Confirmed", "Supervisor — SAMPLE"),
    ("FC4", "B3", date(2027, 1, 1), "Out", "Rent SAMPLE", 12000, 100, "Monthly", 3, "Confirmed", "Supervisor — SAMPLE"),
    ("FC5", "B3", date(2026, 12, 26), "Out", "Purchases SAMPLE", 7000, 80, "Weekly", 13, "Expected", "Supervisor — SAMPLE"),
    ("FC6", "B2", date(2027, 1, 5), "Out", "Major Repairs SAMPLE", 15000, 60, "Once", 1, "Expected", "Supervisor — SAMPLE"),
]
ENVELOPES = [
    ("B1", "Upcoming Payroll SAMPLE", 22000, 5000, date(2026, 12, 28), "High"),
    ("B3", "Upcoming Rent SAMPLE", 12000, 4000, date(2027, 1, 1), "High"),
    ("B2", "Operating Reserve SAMPLE", 6000, 2500, date(2027, 1, 10), "Medium"),
]
FORECAST_FIRST, FORECAST_LAST = 4, 33
OCC_FIRST, OCC_LAST = 4, 203
ENV_FIRST, ENV_LAST = 4, 33
FUND_FIRST, FUND_LAST = 4, 23
VOUCHER_FIRST, VOUCHER_LAST = 4, 63
CUSTODY_FIRST, CUSTODY_LAST = 4, 33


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
            (d, b, "Receipts", "Cash Sales SAMPLE", r1, f"REC-{101 + i * 5}"),
            (d, b, "Receipts", "Customer Collections SAMPLE", r2, f"REC-{102 + i * 5}"),
            (d, b, "Payments", "Operating Expenses SAMPLE", p1, f"PAY-{201 + i * 5}"),
            (d, b, "Payments", "Cash Purchases SAMPLE", p2, f"PAY-{202 + i * 5}"),
            (d, b, "Outgoing Transfers",
             "Main Safe Transfer SAMPLE" if i % 3 == 1 else "Bank Deposit SAMPLE",
             tr, f"TRF-{301 + i * 5}"),
        ]
    return txns


TXNS = seed_txns()
CLOSE_FIRST, CLOSE_LAST = 4, 33        # 30 closing rows (9 seed + 21 spare)
TXN_FIRST, TXN_LAST = 4, 93            # 90 txn rows (45 seed + 45 spare)
DEN_FIRST, DEN_LAST = 4, 147           # 144 denom rows (72 seed + 72 spare)
CHK_FIRST, CHK_LAST = 4, 93            # 90 checklist rows (45 seed + 45 spare)


def setup(ws, title, widths, landscape=False):
    ws.sheet_view.rightToLeft = False
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.oddHeader.center.text = "SafeDay — Cash Treasury Daily Control v5 (SAMPLE)"
    ws.oddFooter.center.text = "Page &P of &N"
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
    ws.row_dimensions[row].height = 36
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(headers))}{row}"
    ws.freeze_panes = f"A{row + 1}"
    ws.print_title_rows = f"1:{row}"


def put(ws, r, c, value, fill=None, fmt=None, font=NORMAL, align=LEFT):
    cell = ws.cell(row=r, column=c, value=value)
    cell.font, cell.alignment, cell.border = font, align, THIN
    if fill:
        cell.fill = fill
    if fmt:
        cell.number_format = fmt
    return cell


def add_validation(ws, formula, rng, kind="list"):
    if kind == "list":
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
    elif kind == "decimal":
        dv = DataValidation(type="decimal", operator="greaterThan",
                            formula1=formula, allow_blank=True)
    else:
        dv = DataValidation(type="whole", operator="greaterThanOrEqual",
                            formula1=formula, allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(rng)


def build():
    wb = Workbook()

    # ---------- Home ----------
    home = wb.active
    home.title = "Home"
    setup(home, "SafeDay — Cash Treasury Daily Control v5 — Home", [38, 78])
    put(home, 3, 1, "Start here", font=BOLD)
    put(home, 3, 2, "English Excel companion with fictional SAMPLE data. "
                   "Yellow cells are inputs and blue cells are live formulas. "
                   "Detail sheets come first and Summary follows them. Guide is last.")
    links = [
        ("Settings", "Branches, denominations, tolerance, float left and cash build up limit"),
        ("Daily Closings", "One branch and day per row: expected, unposted items, adjusted expected, counted and variance"),
        ("Treasury Transactions", "Receipts, payments and outgoing transfers with evidence and arrival status"),
        ("Denomination Count", "Cash counted denomination by denomination"),
        ("Closing Checklist", "Five closing items for every branch day"),
        ("Handover Signatures", "Custodian, supervisor, receiver, witness, keys and seals"),
        ("Count Control", "Cut off and count control detail for every closing"),
        ("Variance and Deposit Follow Up", "Tolerance follow up, proposed deposit and transfers not yet appeared"),
        ("Petty Cash Funds", "Fixed imprest amount, counted cash, open vouchers and replenishment"),
        ("Petty Cash Vouchers", "Payout vouchers with receipt, approver and status"),
        ("Custody Requests", "Request, approval, payment, settlement due date and remaining balance"),
        ("Cash Forecast Items", "Expected in and out by expected date, confidence and repeat"),
        ("Forecast Occurrences", "Every repeated occurrence expanded by formula from forecast items"),
        ("13 Week Forecast", "Weekly opening, weighted in, weighted out, closing and safety buffer"),
        ("Cash Envelopes", "Counted cash assigned to named goals, unassigned cash shown plainly"),
        ("Summary", "KPI cards in table form, branch summary and zero difference checks"),
        ("Guide", "Daily workflow, formulas and honest scope — last sheet"),
    ]
    r = 5
    for name, desc in links:
        c = put(home, r, 1, name, fill=LIGHT_FILL, font=BOLD)
        c.hyperlink = f"#'{name}'!A1"
        c.font = Font(name="Tajawal", bold=True, color=TEAL, underline="single", size=11)
        put(home, r, 2, desc)
        home.row_dimensions[r].height = 30
        r += 1
    put(home, r + 1, 1, "Author", font=BOLD)
    put(home, r + 1, 2, "Ahmed Ezzat Ahmed — Accountant, Cairo & Remote — "
                        "https://ahmedezzat72.github.io/")

    # ---------- Settings ----------
    ws = wb.create_sheet("Settings")
    setup(ws, "Settings, Branches and Control Limits (SAMPLE)", [22, 36, 34, 48])
    put(ws, 3, 1, "Branches", font=BOLD)
    header_row(ws, 4, ["Branch Code", "Branch Name", "Custodian", "Note"])
    for i, (code, name) in enumerate(BRANCHES.items()):
        r = 5 + i
        put(ws, r, 1, code, YELLOW, align=CENTER)
        put(ws, r, 2, name, YELLOW)
        put(ws, r, 3, CUSTODIANS[code], YELLOW)
        put(ws, r, 4, "SAMPLE", YELLOW)
    put(ws, 9, 1, "Denominations (EGP)", font=BOLD)
    for i, d in enumerate(DENOMS):
        put(ws, 10 + i, 1, d, YELLOW, MONEY, align=CENTER)
        put(ws, 10 + i, 2, "Cash denomination SAMPLE")
    put(ws, 9, 3, "Transaction Types", font=BOLD)
    for i, t in enumerate(["Receipts", "Payments", "Outgoing Transfers"]):
        put(ws, 10 + i, 3, t, YELLOW, align=CENTER)
    put(ws, 14, 3, "Variance Tolerance (EGP)", font=BOLD)
    put(ws, 15, 3, TOLERANCE, YELLOW, MONEY, align=CENTER)
    put(ws, 15, 4, "Classification only. A variance outside tolerance stays open for follow up")
    put(ws, 16, 3, "Standard Float Left (EGP)", font=BOLD)
    put(ws, 17, 3, STANDARD_FLOAT, YELLOW, MONEY, align=CENTER)
    put(ws, 17, 4, "Proposed deposit = counted cash minus float left")
    put(ws, 18, 3, "Cash Build Up Limit (EGP)", font=BOLD)
    put(ws, 22, 3, DROP_THRESHOLD, YELLOW, MONEY, align=CENTER)
    put(ws, 22, 4, "Review transfer to bank or main safe above this counted cash")
    put(ws, 19, 1, "SAMPLE Period", font=BOLD)
    put(ws, 20, 1, "From", font=BOLD)
    put(ws, 20, 2, date(2026, 12, 21), YELLOW, "dd/mm/yyyy")
    put(ws, 21, 1, "To", font=BOLD)
    put(ws, 21, 2, date(2026, 12, 23), YELLOW, "dd/mm/yyyy")
    put(ws, 24, 1, "Forecast Start", font=BOLD)
    put(ws, 25, 1, date(2026, 12, 24), YELLOW, "dd/mm/yyyy", align=CENTER)
    put(ws, 25, 2, "First day of the 13 week forecast")
    put(ws, 24, 3, "Forecast Opening Cash (EGP)", font=BOLD)
    put(ws, 25, 3, 16900, YELLOW, MONEY, align=CENTER)
    put(ws, 25, 4, "Latest counted cash for every branch combined in SAMPLE")
    put(ws, 26, 3, "Safety Buffer (EGP)", font=BOLD)
    put(ws, 27, 3, 10000, YELLOW, MONEY, align=CENTER)
    put(ws, 27, 4, "A week closing below this needs action before spending")

    # ---------- Daily Closings ----------
    ws = wb.create_sheet("Daily Closings")
    widths = [12, 13, 24, 14, 14, 14, 16, 14, 16, 16, 16, 14, 17, 17, 16, 17,
              14, 13, 14, 15, 22, 30, 16, 20, 14, 16, 15, 22, 14, 17, 18, 20,
              16, 20, 20, 24, 24, 22]
    setup(ws, "Daily Closings — One Branch and Day per Row (Yellow Input / Blue Formula)",
          widths, landscape=True)
    put(ws, 2, 1, "Expected = Opening + Receipts - Payments - Outgoing Transfers. "
                  "Adjusted Expected = Expected + Unposted Receipts - Unposted Payments. "
                  "Variance = Counted - Adjusted Expected. Cheques and custody outside "
                  "the safe stay separate from counted cash.", font=BOLD)
    headers = ["Branch Code", "Date", "Custodian", "Opening", "Receipts", "Payments",
               "Outgoing Transfers", "Expected", "Unposted Receipts",
               "Unposted Payments", "Adjusted Expected", "Counted",
               "Variance After Adjustment", "Cheques In Safe Separate",
               "Custody Outside Safe", "Total Accountability", "Status", "Checklist",
               "Count Type", "Last Voucher No", "Witness", "Keys and Seals",
               "Shift", "Drawer", "Float Left", "Proposed Deposit", "Deposit Bag",
               "Second Verifier", "Recount", "Recount Difference", "Variance Category",
               "Follow Up Owner", "Follow Up Status", "Supervisor", "Receiver",
               "Variance Reason", "Handover Note", "Note"]
    header_row(ws, 3, headers)
    for r in range(CLOSE_FIRST, CLOSE_LAST + 1):
        idx = r - CLOSE_FIRST
        seed = ROWS[idx] if idx < len(ROWS) else None
        extra = CLOSING_EXTRAS[idx] if seed else [None, None, None, None, None, None]
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 3, CUSTODIANS[seed[0]] if seed else None, YELLOW)
        put(ws, r, 4, seed[2] if seed else None, YELLOW, MONEY)
        for col, typ in [(5, "Receipts"), (6, "Payments"), (7, "Outgoing Transfers")]:
            put(ws, r, col,
                f'=IF($A{r}="","",SUMIFS(\'Treasury Transactions\'!$E${TXN_FIRST}:$E${TXN_LAST},'
                f'\'Treasury Transactions\'!$B${TXN_FIRST}:$B${TXN_LAST},$A{r},'
                f'\'Treasury Transactions\'!$A${TXN_FIRST}:$A${TXN_LAST},$B{r},'
                f'\'Treasury Transactions\'!$C${TXN_FIRST}:$C${TXN_LAST},"{typ}"))',
                BLUE, MONEY)
        put(ws, r, 8, f'=IF($A{r}="","",D{r}+E{r}-F{r}-G{r})', BLUE, MONEY, BOLD)
        put(ws, r, 9, extra[1], YELLOW, MONEY)
        put(ws, r, 10, extra[2], YELLOW, MONEY)
        put(ws, r, 11, f'=IF($A{r}="","",H{r}+I{r}-J{r})', BLUE, MONEY, BOLD)
        put(ws, r, 12,
            f'=IF($A{r}="","",SUMIFS(\'Denomination Count\'!$E${DEN_FIRST}:$E${DEN_LAST},'
            f'\'Denomination Count\'!$A${DEN_FIRST}:$A${DEN_LAST},$A{r},'
            f'\'Denomination Count\'!$B${DEN_FIRST}:$B${DEN_LAST},$B{r}))',
            BLUE, MONEY, BOLD)
        put(ws, r, 13, f'=IF($A{r}="","",L{r}-K{r})', BLUE, MONEY, BOLD)
        put(ws, r, 14, extra[3], YELLOW, MONEY)
        put(ws, r, 15, extra[4], YELLOW, MONEY)
        put(ws, r, 16, f'=IF($A{r}="","",L{r}+N{r}+O{r})', BLUE, MONEY, BOLD)
        put(ws, r, 17,
            f'=IF($A{r}="","",IF(ROUND(M{r},2)=0,"Exact",IF(M{r}<0,"Shortage","Surplus")))',
            BLUE, align=CENTER)
        put(ws, r, 18,
            f'=IF($A{r}="","",COUNTIFS(\'Closing Checklist\'!$A${CHK_FIRST}:$A${CHK_LAST},$A{r},'
            f'\'Closing Checklist\'!$B${CHK_FIRST}:$B${CHK_LAST},$B{r},'
            f'\'Closing Checklist\'!$D${CHK_FIRST}:$D${CHK_LAST},"Yes")&" / "&'
            f'COUNTIFS(\'Closing Checklist\'!$A${CHK_FIRST}:$A${CHK_LAST},$A{r},'
            f'\'Closing Checklist\'!$B${CHK_FIRST}:$B${CHK_LAST},$B{r}))',
            BLUE, align=CENTER)
        put(ws, r, 19, extra[5], YELLOW, align=CENTER)
        put(ws, r, 20, extra[0], YELLOW, align=CENTER)
        put(ws, r, 21, "Count Witness — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 22, "Safe key and branch seal intact — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 23, "Single Shift — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 24, "Branch Safe — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 25, STANDARD_FLOAT if seed else None, YELLOW, MONEY)
        put(ws, r, 26, f'=IF($A{r}="","",MAX(0,L{r}-Y{r}))', BLUE, MONEY, BOLD)
        put(ws, r, 27, f"BAG-S{idx + 1}" if seed else None, YELLOW, align=CENTER)
        put(ws, r, 28, "Second Verifier — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 29, seed[3] if seed else None, YELLOW, MONEY)
        put(ws, r, 30, f'=IF(OR($A{r}="",AC{r}=""),"",AC{r}-L{r})', BLUE, MONEY)
        adj_diff = 0
        if seed:
            expected = seed[2] + seed[4] + seed[5] - seed[6] - seed[7] - seed[8]
            adj_diff = seed[3] - (expected + extra[1] - extra[2])
        put(ws, r, 31, "Under Review" if seed and adj_diff else None, YELLOW)
        put(ws, r, 32, "Supervisor — SAMPLE" if seed and adj_diff else None, YELLOW)
        put(ws, r, 33, ("Under Review" if adj_diff else "Resolved") if seed else None,
            YELLOW, align=CENTER)
        put(ws, r, 34, "Supervisor — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 35, "Next Receiver — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 36, "SAMPLE variance under review" if seed and adj_diff else None, YELLOW)
        put(ws, r, 37, "Key and seal handover — SAMPLE" if seed else None, YELLOW)
        put(ws, r, 38, "Daily closing SAMPLE" if seed else None, YELLOW)
    ws.conditional_formatting.add(f"M{CLOSE_FIRST}:M{CLOSE_LAST}",
        CellIsRule(operator="lessThan", formula=["0"],
                   font=Font(color="B42318", bold=True),
                   fill=PatternFill("solid", fgColor="FDECEA")))
    ws.conditional_formatting.add(f"M{CLOSE_FIRST}:M{CLOSE_LAST}",
        CellIsRule(operator="greaterThan", formula=["0"],
                   font=Font(color="B54708", bold=True),
                   fill=PatternFill("solid", fgColor="FEF0C7")))
    add_validation(ws, '"B1,B2,B3"', f"A{CLOSE_FIRST}:A{CLOSE_LAST}")
    add_validation(ws, '"Daily,Surprise,Handover"', f"S{CLOSE_FIRST}:S{CLOSE_LAST}")

    # ---------- Treasury Transactions ----------
    ws = wb.create_sheet("Treasury Transactions")
    setup(ws, "Treasury Transactions — Receipts, Payments and Outgoing Transfers",
          [13, 12, 19, 30, 15, 16, 24, 18, 20, 30, 16], landscape=True)
    put(ws, 2, 1, "Record every cash transaction by branch and day. "
                  "Daily Closings collects them with SUMIFS.", font=BOLD)
    header_row(ws, 3, ["Date", "Branch Code", "Type", "Category", "Amount (EGP)",
                       "Reference", "Note", "Evidence Ref", "Approved By",
                       "Transfer Arrival Status", "Deposit Bag"])
    for r in range(TXN_FIRST, TXN_LAST + 1):
        idx = r - TXN_FIRST
        seed = TXNS[idx] if idx < len(TXNS) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 3, seed[2] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 4, seed[3] if seed else None, YELLOW)
        put(ws, r, 5, seed[4] if seed else None, YELLOW, MONEY)
        put(ws, r, 6, seed[5] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 7, "SAMPLE" if seed else None, YELLOW)
        put(ws, r, 8, f"{seed[5]}-EV" if seed else None, YELLOW, align=CENTER)
        put(ws, r, 9, "Supervisor — SAMPLE" if seed else None, YELLOW)
        is_transfer = bool(seed and seed[2] == "Outgoing Transfers")
        put(ws, r, 10,
            ("In Transit" if seed[0] >= date(2026, 12, 23)
             else "Appeared in Bank or Main Safe") if is_transfer else None, YELLOW)
        put(ws, r, 11, f"BAG-S{idx // 5 + 1}" if is_transfer else None,
            YELLOW, align=CENTER)
    add_validation(ws, '"B1,B2,B3"', f"B{TXN_FIRST}:B{TXN_LAST}")
    add_validation(ws, '"Receipts,Payments,Outgoing Transfers"',
                   f"C{TXN_FIRST}:C{TXN_LAST}")
    add_validation(ws, "0", f"E{TXN_FIRST}:E{TXN_LAST}", kind="decimal")

    # ---------- Denomination Count ----------
    ws = wb.create_sheet("Denomination Count")
    setup(ws, "Denomination Count — Eight Denominations for Every Closing",
          [12, 13, 16, 14, 16, 26])
    put(ws, 2, 1, "Value = Denomination x Quantity. Each closing total flows "
                  "to Counted in Daily Closings.", font=BOLD)
    header_row(ws, 3, ["Branch Code", "Date", "Denomination (EGP)", "Quantity",
                       "Value (EGP)", "Note"])
    denom_rows = []
    for b, d, _o, counted, *_rest in ROWS:
        counts = seed_denoms(counted)
        for den in DENOMS:
            denom_rows.append((b, d, den, counts[den]))
    for r in range(DEN_FIRST, DEN_LAST + 1):
        idx = r - DEN_FIRST
        seed = denom_rows[idx] if idx < len(denom_rows) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 3, seed[2] if seed else None, YELLOW, MONEY, align=CENTER)
        put(ws, r, 4, seed[3] if seed else None, YELLOW, '#,##0', align=CENTER)
        put(ws, r, 5, f'=IF($A{r}="","",C{r}*D{r})', BLUE, MONEY)
        put(ws, r, 6, "Count SAMPLE" if seed else None, YELLOW)
    add_validation(ws, '"B1,B2,B3"', f"A{DEN_FIRST}:A{DEN_LAST}")
    add_validation(ws, "0", f"D{DEN_FIRST}:D{DEN_LAST}", kind="whole")

    # ---------- Closing Checklist ----------
    ws = wb.create_sheet("Closing Checklist")
    setup(ws, "Closing Checklist — Five Items for Every Closing",
          [12, 13, 62, 12, 26])
    put(ws, 2, 1, "Yes means the item is complete. Completion appears in "
                  "Daily Closings and Summary with COUNTIFS.", font=BOLD)
    header_row(ws, 3, ["Branch Code", "Date", "Checklist Item", "Done?", "Note"])
    chk_rows = []
    for b, d, *_mid, missing in ROWS:
        for i, item in enumerate(CHECK_ITEMS):
            chk_rows.append((b, d, item, "No" if i == missing else "Yes"))
    for r in range(CHK_FIRST, CHK_LAST + 1):
        idx = r - CHK_FIRST
        seed = chk_rows[idx] if idx < len(chk_rows) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 3, seed[2] if seed else None, YELLOW)
        put(ws, r, 4, seed[3] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 5, "SAMPLE" if seed else None, YELLOW)
    add_validation(ws, '"B1,B2,B3"', f"A{CHK_FIRST}:A{CHK_LAST}")
    add_validation(ws, '"Yes,No"', f"D{CHK_FIRST}:D{CHK_LAST}")
    ws.conditional_formatting.add(f"D{CHK_FIRST}:D{CHK_LAST}",
        CellIsRule(operator="equal", formula=['"No"'],
                   font=Font(color="B42318", bold=True),
                   fill=PatternFill("solid", fgColor="FDECEA")))

    # ---------- Handover Signatures ----------
    ws = wb.create_sheet("Handover Signatures")
    setup(ws, "Handover Signatures — Custodian, Supervisor and Receiver",
          [12, 13, 24, 20, 20, 14, 16, 14, 17, 16, 16, 17, 14, 15, 22, 30,
           18, 18, 18], landscape=True)
    put(ws, 2, 1, "Print and sign after the denomination count, checklist and "
                  "variance approval. Count type, cut off, witness, keys and seals "
                  "are part of the handover record.", font=BOLD)
    header_row(ws, 3, ["Branch Code", "Date", "Custodian", "Supervisor", "Receiver",
                       "Expected", "Adjusted Expected", "Counted",
                       "Variance After Adjustment", "Cheques Separate",
                       "Custody Outside Safe", "Total Accountability", "Count Type",
                       "Last Voucher No", "Witness", "Keys and Seals",
                       "Custodian Signature", "Supervisor Signature",
                       "Receiver Signature"])
    src = "'Daily Closings'!"
    ref_cols = [(3, "C"), (4, "AH"), (5, "AI"), (13, "S"), (14, "T"),
                (15, "U"), (16, "V")]
    money_cols = [(6, "H"), (7, "K"), (8, "L"), (9, "M"), (10, "N"),
                  (11, "O"), (12, "P")]
    for r in range(CLOSE_FIRST, CLOSE_LAST + 1):
        put(ws, r, 1, f'=IF({src}A{r}="","",{src}A{r})', BLUE, align=CENTER)
        put(ws, r, 2, f'=IF({src}A{r}="","",{src}B{r})', BLUE, "dd/mm/yyyy", align=CENTER)
        for col, scol in ref_cols:
            put(ws, r, col, f'=IF({src}A{r}="","",{src}{scol}{r})', BLUE)
        for col, scol in money_cols:
            put(ws, r, col, f'=IF({src}A{r}="","",{src}{scol}{r})', BLUE, MONEY, BOLD)
        for col in (17, 18, 19):
            put(ws, r, col, None, YELLOW)

    # ---------- Count Control ----------
    ws = wb.create_sheet("Count Control")
    setup(ws, "Count Control — Cut Off, Unposted Items and Separate Accountability",
          [12, 13, 20, 24, 14, 15, 14, 16, 16, 16, 14, 17, 16, 16, 17, 22, 30],
          landscape=True)
    put(ws, 2, 1, "Detail before summary. Review unposted items before judging "
                  "a variance. Cheques in the safe and custody outside the safe "
                  "are separate from counted cash and appear in Total "
                  "Accountability only.", font=BOLD)
    header_row(ws, 3, ["Branch Code", "Date", "Drawer", "Custodian", "Count Type",
                       "Last Voucher No", "Expected", "Unposted Receipts",
                       "Unposted Payments", "Adjusted Expected", "Counted",
                       "Variance After Adjustment", "Cheques Separate",
                       "Custody Outside Safe", "Total Accountability", "Witness",
                       "Keys and Seals"])
    for r in range(CLOSE_FIRST, CLOSE_LAST + 1):
        put(ws, r, 1, f'=IF({src}A{r}="","",{src}A{r})', BLUE, align=CENTER)
        put(ws, r, 2, f'=IF({src}A{r}="","",{src}B{r})', BLUE, "dd/mm/yyyy", align=CENTER)
        for col, scol in [(3, "X"), (4, "C"), (5, "S"), (6, "T"),
                          (16, "U"), (17, "V")]:
            put(ws, r, col, f'=IF({src}A{r}="","",{src}{scol}{r})', BLUE)
        for col, scol in [(7, "H"), (8, "I"), (9, "J"), (10, "K"), (11, "L"),
                          (12, "M"), (13, "N"), (14, "O"), (15, "P")]:
            put(ws, r, col, f'=IF({src}A{r}="","",{src}{scol}{r})', BLUE, MONEY, BOLD)

    # ---------- Variance and Deposit Follow Up ----------
    ws = wb.create_sheet("Variance and Deposit Follow Up")
    setup(ws, "Variance and Deposit Follow Up — Tolerance Does Not Clear a Variance",
          [12, 13, 24, 17, 18, 18, 20, 16, 14, 16, 15], landscape=True)
    put(ws, 2, 1, "Outside tolerance means the absolute variance is greater than "
                  "the Settings tolerance. Proposed deposit comes from Daily Closings.",
        font=BOLD)
    header_row(ws, 3, ["Branch Code", "Date", "Custodian",
                       "Variance After Adjustment", "Within Tolerance?",
                       "Variance Category", "Follow Up Owner", "Follow Up Status",
                       "Float Left", "Proposed Deposit", "Deposit Bag"])
    for r in range(CLOSE_FIRST, CLOSE_LAST + 1):
        put(ws, r, 1, f'=IF({src}A{r}="","",{src}A{r})', BLUE, align=CENTER)
        put(ws, r, 2, f'=IF({src}A{r}="","",{src}B{r})', BLUE, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 3, f'=IF({src}A{r}="","",{src}C{r})', BLUE)
        put(ws, r, 4, f'=IF({src}A{r}="","",{src}M{r})', BLUE, MONEY, BOLD)
        put(ws, r, 5,
            f'=IF({src}A{r}="","",IF(ABS(D{r})<=Settings!$C$15,"Yes","No — Follow Up"))',
            BLUE, align=CENTER)
        for col, scol in [(6, "AE"), (7, "AF"), (8, "AG"), (11, "AA")]:
            put(ws, r, col, f'=IF({src}A{r}="","",{src}{scol}{r})', BLUE)
        put(ws, r, 9, f'=IF({src}A{r}="","",{src}Y{r})', BLUE, MONEY)
        put(ws, r, 10, f'=IF({src}A{r}="","",{src}Z{r})', BLUE, MONEY, BOLD)
    put(ws, CLOSE_LAST + 3, 1, "Transfers Not Yet Appeared", font=BOLD)
    put(ws, CLOSE_LAST + 4, 1, "Count", font=BOLD)
    put(ws, CLOSE_LAST + 4, 2,
        f'=COUNTIFS(\'Treasury Transactions\'!C{TXN_FIRST}:C{TXN_LAST},"Outgoing Transfers",'
        f'\'Treasury Transactions\'!J{TXN_FIRST}:J{TXN_LAST},"In Transit")'
        f'+COUNTIFS(\'Treasury Transactions\'!C{TXN_FIRST}:C{TXN_LAST},"Outgoing Transfers",'
        f'\'Treasury Transactions\'!J{TXN_FIRST}:J{TXN_LAST},"Late — Follow Up")',
        BLUE, '#,##0', BOLD, CENTER)
    put(ws, CLOSE_LAST + 5, 1, "Value", font=BOLD)
    put(ws, CLOSE_LAST + 5, 2,
        f'=SUMIFS(\'Treasury Transactions\'!E{TXN_FIRST}:E{TXN_LAST},'
        f'\'Treasury Transactions\'!C{TXN_FIRST}:C{TXN_LAST},"Outgoing Transfers",'
        f'\'Treasury Transactions\'!J{TXN_FIRST}:J{TXN_LAST},"In Transit")'
        f'+SUMIFS(\'Treasury Transactions\'!E{TXN_FIRST}:E{TXN_LAST},'
        f'\'Treasury Transactions\'!C{TXN_FIRST}:C{TXN_LAST},"Outgoing Transfers",'
        f'\'Treasury Transactions\'!J{TXN_FIRST}:J{TXN_LAST},"Late — Follow Up")',
        BLUE, MONEY, BOLD, CENTER)

    # ---------- Petty Cash Funds ----------
    ws = wb.create_sheet("Petty Cash Funds")
    setup(ws, "Petty Cash Funds — Counted Cash + Open Vouchers = Fixed Imprest",
          [12, 12, 38, 24, 15, 15, 16, 15, 14, 16, 14, 14, 14], landscape=True)
    put(ws, 2, 1, "Expected Cash = Fixed Amount - Open Vouchers. "
                  "Difference = Counted - Expected Cash. "
                  "Replenishment = Fixed Amount - Counted.", font=BOLD)
    header_row(ws, 3, ["Fund Code", "Branch Code", "Fund Name", "Custodian",
                       "Fixed Amount", "Counted", "Open Vouchers", "Expected Cash",
                       "Difference", "Replenishment", "Payout Limit",
                       "No Receipt", "Over Limit"])
    for r in range(FUND_FIRST, FUND_LAST + 1):
        idx = r - FUND_FIRST
        seed = PETTY_FUNDS[idx] if idx < len(PETTY_FUNDS) else None
        put(ws, r, 1, seed[0] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 2, seed[1] if seed else None, YELLOW, align=CENTER)
        put(ws, r, 3, seed[2] if seed else None, YELLOW)
        put(ws, r, 4, seed[3] if seed else None, YELLOW)
        put(ws, r, 5, seed[4] if seed else None, YELLOW, MONEY)
        put(ws, r, 6, seed[6] if seed else None, YELLOW, MONEY)
        put(ws, r, 7,
            f'=IF($A{r}="","",SUMIFS(\'Petty Cash Vouchers\'!$F${VOUCHER_FIRST}:$F${VOUCHER_LAST},'
            f'\'Petty Cash Vouchers\'!$B${VOUCHER_FIRST}:$B${VOUCHER_LAST},$A{r},'
            f'\'Petty Cash Vouchers\'!$I${VOUCHER_FIRST}:$I${VOUCHER_LAST},"Open"))',
            BLUE, MONEY)
        put(ws, r, 8, f'=IF($A{r}="","",E{r}-G{r})', BLUE, MONEY, BOLD)
        put(ws, r, 9, f'=IF($A{r}="","",F{r}-H{r})', BLUE, MONEY, BOLD)
        put(ws, r, 10, f'=IF($A{r}="","",E{r}-F{r})', BLUE, MONEY, BOLD)
        put(ws, r, 11, seed[5] if seed else None, YELLOW, MONEY)
        put(ws, r, 12,
            f'=IF($A{r}="","",COUNTIFS(\'Petty Cash Vouchers\'!$B${VOUCHER_FIRST}:$B${VOUCHER_LAST},$A{r},'
            f'\'Petty Cash Vouchers\'!$I${VOUCHER_FIRST}:$I${VOUCHER_LAST},"Open",'
            f'\'Petty Cash Vouchers\'!$G${VOUCHER_FIRST}:$G${VOUCHER_LAST},"No"))',
            BLUE, '#,##0', align=CENTER)
        put(ws, r, 13,
            f'=IF($A{r}="","",COUNTIFS(\'Petty Cash Vouchers\'!$B${VOUCHER_FIRST}:$B${VOUCHER_LAST},$A{r},'
            f'\'Petty Cash Vouchers\'!$I${VOUCHER_FIRST}:$I${VOUCHER_LAST},"Open",'
            f'\'Petty Cash Vouchers\'!$F${VOUCHER_FIRST}:$F${VOUCHER_LAST},">"&K{r}))',
            BLUE, '#,##0', align=CENTER)

    # ---------- Petty Cash Vouchers ----------
    ws = wb.create_sheet("Petty Cash Vouchers")
    setup(ws, "Petty Cash Vouchers — Replenished Vouchers Are Not Counted Twice",
          [13, 12, 16, 28, 20, 14, 12, 22, 16, 16], landscape=True)
    put(ws, 2, 1, "Every voucher has a number unique within its fund, a receipt "
                  "flag, an approver and a status.", font=BOLD)
    header_row(ws, 3, ["Date", "Fund Code", "Voucher No", "Payee", "Category",
                       "Amount (EGP)", "Receipt?", "Approved By", "Status",
                       "Replenished Date"])
    for r in range(VOUCHER_FIRST, VOUCHER_LAST + 1):
        idx = r - VOUCHER_FIRST
        seed = PETTY_VOUCHERS[idx] if idx < len(PETTY_VOUCHERS) else None
        vals = list(seed) if seed else [None] * 10
        put(ws, r, 1, vals[0], YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 2, vals[1], YELLOW, align=CENTER)
        put(ws, r, 3, vals[2], YELLOW, align=CENTER)
        put(ws, r, 4, vals[3], YELLOW)
        put(ws, r, 5, vals[4], YELLOW)
        put(ws, r, 6, vals[5], YELLOW, MONEY)
        put(ws, r, 7, vals[6], YELLOW, align=CENTER)
        put(ws, r, 8, vals[7], YELLOW)
        put(ws, r, 9, vals[8], YELLOW, align=CENTER)
        put(ws, r, 10, vals[9], YELLOW, "dd/mm/yyyy", align=CENTER)
    add_validation(ws, '"Yes,No"', f"G{VOUCHER_FIRST}:G{VOUCHER_LAST}")
    add_validation(ws, '"Open,Replenished"', f"I{VOUCHER_FIRST}:I{VOUCHER_LAST}")

    # ---------- Custody Requests ----------
    ws = wb.create_sheet("Custody Requests")
    setup(ws, "Custody Requests — Request, Approval, Payment and Settlement",
          [30, 20, 34, 14, 14, 14, 14, 24, 14, 15, 15, 16], landscape=True)
    put(ws, 2, 1, "Status flow: Requested, Approved, Paid, Settled. A paid "
                  "request with a remaining balance after its due date shows "
                  "Overdue in Derived Status. The approver must differ from "
                  "the requester. Remaining = Amount - Settled Amount.", font=BOLD)
    header_row(ws, 3, ["Requester", "Department", "Purpose", "Amount (EGP)",
                       "Request Date", "Needed Date", "Due Date", "Approver",
                       "Status", "Settled Amount", "Remaining", "Derived Status"])
    for r in range(CUSTODY_FIRST, CUSTODY_LAST + 1):
        idx = r - CUSTODY_FIRST
        seed = CUSTODY_REQUESTS[idx] if idx < len(CUSTODY_REQUESTS) else None
        vals = list(seed) if seed else [None] * 10
        put(ws, r, 1, vals[0], YELLOW)
        put(ws, r, 2, vals[1], YELLOW)
        put(ws, r, 3, vals[2], YELLOW)
        put(ws, r, 4, vals[3], YELLOW, MONEY)
        put(ws, r, 5, vals[4], YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 6, vals[5], YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 7, vals[6], YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 8, vals[7], YELLOW)
        put(ws, r, 9, vals[8], YELLOW, align=CENTER)
        put(ws, r, 10, vals[9], YELLOW, MONEY)
        put(ws, r, 11, f'=IF($A{r}="","",D{r}-J{r})', BLUE, MONEY, BOLD)
        put(ws, r, 12,
            f'=IF($A{r}="","",IF(AND(I{r}="Paid",K{r}>0,TODAY()>G{r}),"Overdue",I{r}))',
            BLUE, align=CENTER)
    add_validation(ws, '"Requested,Approved,Paid,Settled"',
                   f"I{CUSTODY_FIRST}:I{CUSTODY_LAST}")
    ws.conditional_formatting.add(f"L{CUSTODY_FIRST}:L{CUSTODY_LAST}",
        CellIsRule(operator="equal", formula=['"Overdue"'],
                   font=Font(color="B42318", bold=True),
                   fill=PatternFill("solid", fgColor="FDECEA")))
    ws.conditional_formatting.add(f"K{CUSTODY_FIRST}:K{CUSTODY_LAST}",
        CellIsRule(operator="lessThan", formula=["0"],
                   font=Font(color="B42318", bold=True),
                   fill=PatternFill("solid", fgColor="FDECEA")))


    # ---------- Cash Forecast Items ----------
    ws = wb.create_sheet("Cash Forecast Items")
    setup(ws, "Cash Forecast Items — Expected Date, Confidence and Repeat",
          [10, 10, 14, 10, 30, 14, 12, 15, 12, 10, 13, 24], landscape=True)
    put(ws, 2, 1, "Weighted Amount = Amount x Confidence %. Only Expected and "
                  "Confirmed items enter Forecast Occurrences. Done and "
                  "Cancelled stay visible and are excluded there.", font=BOLD)
    header_row(ws, 3, ["Item ID", "Branch", "Expected Date", "In or Out",
                       "Category", "Amount (EGP)", "Confidence %",
                       "Weighted Amount", "Repeat", "Occurrences",
                       "Status", "Owner"])
    for r in range(FORECAST_FIRST, FORECAST_LAST + 1):
        idx = r - FORECAST_FIRST
        seed = FORECAST_ITEMS[idx] if idx < len(FORECAST_ITEMS) else None
        vals = list(seed) if seed else [None] * 11
        put(ws, r, 1, vals[0], YELLOW, align=CENTER)
        put(ws, r, 2, vals[1], YELLOW, align=CENTER)
        put(ws, r, 3, vals[2], YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 4, vals[3], YELLOW, align=CENTER)
        put(ws, r, 5, vals[4], YELLOW)
        put(ws, r, 6, vals[5], YELLOW, MONEY)
        put(ws, r, 7, vals[6], YELLOW, '#,##0', align=CENTER)
        put(ws, r, 8, f'=IF($A{r}="","",F{r}*G{r}/100)', BLUE, MONEY, BOLD)
        put(ws, r, 9, vals[7], YELLOW, align=CENTER)
        put(ws, r, 10, vals[8], YELLOW, '#,##0', align=CENTER)
        put(ws, r, 11, vals[9], YELLOW, align=CENTER)
        put(ws, r, 12, vals[10], YELLOW)
    add_validation(ws, '"In,Out"', f"D{FORECAST_FIRST}:D{FORECAST_LAST}")
    add_validation(ws, '"Once,Weekly,Monthly"', f"I{FORECAST_FIRST}:I{FORECAST_LAST}")
    add_validation(ws, '"Expected,Confirmed,Done,Cancelled"',
                   f"K{FORECAST_FIRST}:K{FORECAST_LAST}")

    # ---------- Forecast Occurrences ----------
    ws = wb.create_sheet("Forecast Occurrences")
    setup(ws, "Forecast Occurrences — Repeated Items Expanded by Formula",
          [12, 13, 14, 10, 30, 15, 13], landscape=True)
    put(ws, 2, 1, "One row per occurrence. Item ID and Occurrence No are the "
                  "only inputs here. Date, direction, category and weighted "
                  "amount look up Cash Forecast Items, so editing an item "
                  "updates every occurrence. Weekly adds 7 days and Monthly "
                  "uses EDATE, which keeps month ends correct.", font=BOLD)
    header_row(ws, 3, ["Item ID", "Occurrence No", "Date", "In or Out",
                       "Category", "Weighted Amount", "Status"])
    occ_rows = []
    for item in FORECAST_ITEMS:
        for n in range(1, item[8] + 1):
            occ_rows.append((item[0], n))
    FI = "'Cash Forecast Items'!"
    for r in range(OCC_FIRST, OCC_LAST + 1):
        idx = r - OCC_FIRST
        seed = occ_rows[idx] if idx < len(occ_rows) else (None, None)
        put(ws, r, 1, seed[0], YELLOW, align=CENTER)
        put(ws, r, 2, seed[1], YELLOW, '#,##0', align=CENTER)
        m = f"MATCH($A{r},{FI}$A${FORECAST_FIRST}:$A${FORECAST_LAST},0)"
        put(ws, r, 3,
            f'=IF($A{r}="","",IF(INDEX({FI}$I${FORECAST_FIRST}:$I${FORECAST_LAST},{m})="Weekly",'
            f'INDEX({FI}$C${FORECAST_FIRST}:$C${FORECAST_LAST},{m})+7*($B{r}-1),'
            f'IF(INDEX({FI}$I${FORECAST_FIRST}:$I${FORECAST_LAST},{m})="Monthly",'
            f'EDATE(INDEX({FI}$C${FORECAST_FIRST}:$C${FORECAST_LAST},{m}),$B{r}-1),'
            f'INDEX({FI}$C${FORECAST_FIRST}:$C${FORECAST_LAST},{m}))))',
            BLUE, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 4, f'=IF($A{r}="","",INDEX({FI}$D${FORECAST_FIRST}:$D${FORECAST_LAST},{m}))',
            BLUE, align=CENTER)
        put(ws, r, 5, f'=IF($A{r}="","",INDEX({FI}$E${FORECAST_FIRST}:$E${FORECAST_LAST},{m}))', BLUE)
        put(ws, r, 6,
            f'=IF($A{r}="","",IF(OR(INDEX({FI}$K${FORECAST_FIRST}:$K${FORECAST_LAST},{m})="Expected",'
            f'INDEX({FI}$K${FORECAST_FIRST}:$K${FORECAST_LAST},{m})="Confirmed"),'
            f'INDEX({FI}$H${FORECAST_FIRST}:$H${FORECAST_LAST},{m}),0))',
            BLUE, MONEY)
        put(ws, r, 7, f'=IF($A{r}="","",INDEX({FI}$K${FORECAST_FIRST}:$K${FORECAST_LAST},{m}))',
            BLUE, align=CENTER)

    # ---------- 13 Week Forecast ----------
    ws = wb.create_sheet("13 Week Forecast")
    setup(ws, "13 Week Cash Forecast — Detail Weeks Before Summary",
          [10, 14, 14, 17, 16, 16, 15, 17, 20], landscape=True)
    put(ws, 2, 1, "Opening cash and safety buffer come from Settings. "
                  "Weighted in and out sum Forecast Occurrences inside each "
                  "week. Scenario work stays in the web app and never "
                  "changes these base items.", font=BOLD)
    header_row(ws, 3, ["Week", "From", "To", "Opening Cash", "Weighted In",
                       "Weighted Out", "Net", "Closing Cash", "Safety Buffer"])
    OCC = "'Forecast Occurrences'!"
    for w in range(13):
        r = 4 + w
        put(ws, r, 1, w + 1, BLUE, '#,##0', BOLD, CENTER)
        put(ws, r, 2, f"=Settings!$A$25+{w * 7}", BLUE, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 3, f"=B{r}+6", BLUE, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 4, "=Settings!$C$25" if w == 0 else f"=H{r - 1}", BLUE, MONEY)
        put(ws, r, 5,
            f'=SUMIFS({OCC}$F${OCC_FIRST}:$F${OCC_LAST},{OCC}$D${OCC_FIRST}:$D${OCC_LAST},"In",'
            f'{OCC}$C${OCC_FIRST}:$C${OCC_LAST},">="&B{r},{OCC}$C${OCC_FIRST}:$C${OCC_LAST},"<="&C{r})',
            BLUE, MONEY)
        put(ws, r, 6,
            f'=SUMIFS({OCC}$F${OCC_FIRST}:$F${OCC_LAST},{OCC}$D${OCC_FIRST}:$D${OCC_LAST},"Out",'
            f'{OCC}$C${OCC_FIRST}:$C${OCC_LAST},">="&B{r},{OCC}$C${OCC_FIRST}:$C${OCC_LAST},"<="&C{r})',
            BLUE, MONEY)
        put(ws, r, 7, f"=E{r}-F{r}", BLUE, MONEY, BOLD)
        put(ws, r, 8, f"=D{r}+G{r}", BLUE, MONEY, BOLD)
        put(ws, r, 9, f'=IF(H{r}<Settings!$C$27,"Below Safety Buffer","Above Safety Buffer")',
            BLUE, align=CENTER)
    ws.conditional_formatting.add("I4:I16",
        CellIsRule(operator="equal", formula=['"Below Safety Buffer"'],
                   font=Font(color="B42318", bold=True),
                   fill=PatternFill("solid", fgColor="FDECEA")))

    # ---------- Cash Envelopes ----------
    ws = wb.create_sheet("Cash Envelopes")
    setup(ws, "Cash Envelopes — Counted Cash Assigned to Named Goals",
          [10, 32, 15, 15, 16, 14, 14, 12], landscape=True)
    put(ws, 2, 1, "Assigning cash to a goal does not move it. Unassigned "
                  "Cash in Summary = Forecast Opening Cash - Assigned. A "
                  "negative unassigned amount means more was assigned than "
                  "the counted cash available.", font=BOLD)
    header_row(ws, 3, ["Branch", "Goal", "Target (EGP)", "Assigned (EGP)",
                       "Remaining for Goal", "Coverage %", "Needed Date",
                       "Priority"])
    for r in range(ENV_FIRST, ENV_LAST + 1):
        idx = r - ENV_FIRST
        seed = ENVELOPES[idx] if idx < len(ENVELOPES) else None
        vals = list(seed) if seed else [None] * 6
        put(ws, r, 1, vals[0], YELLOW, align=CENTER)
        put(ws, r, 2, vals[1], YELLOW)
        put(ws, r, 3, vals[2], YELLOW, MONEY)
        put(ws, r, 4, vals[3], YELLOW, MONEY)
        put(ws, r, 5, f'=IF($B{r}="","",C{r}-D{r})', BLUE, MONEY, BOLD)
        put(ws, r, 6, f'=IF($B{r}="","",IF(C{r}=0,0,D{r}/C{r}*100))',
            BLUE, '#,##0.0', align=CENTER)
        put(ws, r, 7, vals[4], YELLOW, "dd/mm/yyyy", align=CENTER)
        put(ws, r, 8, vals[5], YELLOW, align=CENTER)
    add_validation(ws, '"High,Medium,Low"', f"H{ENV_FIRST}:H{ENV_LAST}")

    # ---------- Summary (after all detail sheets) ----------
    ws = wb.create_sheet("Summary")
    setup(ws, "Summary — KPI Cards, Branch Totals and Zero Difference Checks (SAMPLE)",
          [58, 22, 22, 34], landscape=True)
    C = "'Daily Closings'!"
    T = "'Treasury Transactions'!"
    CR = "'Custody Requests'!"
    kpis = [
        ("Closings (branch x day)", f"=COUNTA({C}A{CLOSE_FIRST}:A{CLOSE_LAST})", '#,##0'),
        ("Total Receipts", f'=SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}C{TXN_FIRST}:C{TXN_LAST},"Receipts")', MONEY),
        ("Total Payments", f'=SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}C{TXN_FIRST}:C{TXN_LAST},"Payments")', MONEY),
        ("Total Outgoing Transfers", f'=SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}C{TXN_FIRST}:C{TXN_LAST},"Outgoing Transfers")', MONEY),
        ("Total Expected Cash", f"=SUM({C}H{CLOSE_FIRST}:H{CLOSE_LAST})", MONEY),
        ("Unposted Receipts", f"=SUM({C}I{CLOSE_FIRST}:I{CLOSE_LAST})", MONEY),
        ("Unposted Payments", f"=SUM({C}J{CLOSE_FIRST}:J{CLOSE_LAST})", MONEY),
        ("Total Adjusted Expected Cash", f"=SUM({C}K{CLOSE_FIRST}:K{CLOSE_LAST})", MONEY),
        ("Total Counted Cash", f"=SUM({C}L{CLOSE_FIRST}:L{CLOSE_LAST})", MONEY),
        ("Net Variance After Adjustment", f"=SUM({C}M{CLOSE_FIRST}:M{CLOSE_LAST})", MONEY),
        ("Exact Closings", f'=COUNTIFS({C}Q{CLOSE_FIRST}:Q{CLOSE_LAST},"Exact")', '#,##0'),
        ("Shortage Closings", f'=COUNTIFS({C}Q{CLOSE_FIRST}:Q{CLOSE_LAST},"Shortage")', '#,##0'),
        ("Surplus Closings", f'=COUNTIFS({C}Q{CLOSE_FIRST}:Q{CLOSE_LAST},"Surplus")', '#,##0'),
        ("Variances Outside Tolerance",
         f'=COUNTIFS({C}M{CLOSE_FIRST}:M{CLOSE_LAST},">"&Settings!$C$15)'
         f'+COUNTIFS({C}M{CLOSE_FIRST}:M{CLOSE_LAST},"<"&-Settings!$C$15)', '#,##0'),
        ("Surprise Counts", f'=COUNTIFS({C}S{CLOSE_FIRST}:S{CLOSE_LAST},"Surprise")', '#,##0'),
        ("Closings Missing Last Voucher No",
         f'=COUNTA({C}A{CLOSE_FIRST}:A{CLOSE_LAST})-COUNTA({C}T{CLOSE_FIRST}:T{CLOSE_LAST})', '#,##0'),
        ("Cheques In Safe Separate", f"=SUM({C}N{CLOSE_FIRST}:N{CLOSE_LAST})", MONEY),
        ("Custody Outside Safe", f"=SUM({C}O{CLOSE_FIRST}:O{CLOSE_LAST})", MONEY),
        ("Total Accountability", f"=SUM({C}P{CLOSE_FIRST}:P{CLOSE_LAST})", MONEY),
        ("Proposed Deposit After Float Left", f"=SUM({C}Z{CLOSE_FIRST}:Z{CLOSE_LAST})", MONEY),
        ("Petty Cash Replenishment Required",
         f"=SUM('Petty Cash Funds'!J{FUND_FIRST}:J{FUND_LAST})", MONEY),
        ("Custody Requests", f"=COUNTA({CR}A{CUSTODY_FIRST}:A{CUSTODY_LAST})", '#,##0'),
        ("Custody Request Amount", f"=SUM({CR}D{CUSTODY_FIRST}:D{CUSTODY_LAST})", MONEY),
        ("Custody Settled Amount", f"=SUM({CR}J{CUSTODY_FIRST}:J{CUSTODY_LAST})", MONEY),
        ("Custody Remaining", f"=SUM({CR}K{CUSTODY_FIRST}:K{CUSTODY_LAST})", MONEY),
        ("Overdue Custody Requests",
         f'=COUNTIFS({CR}L{CUSTODY_FIRST}:L{CUSTODY_LAST},"Overdue")', '#,##0'),
        ("Forecast Weighted In 13 Weeks", "=SUM('13 Week Forecast'!E4:E16)", MONEY),
        ("Forecast Weighted Out 13 Weeks", "=SUM('13 Week Forecast'!F4:F16)", MONEY),
        ("Forecast Closing Week 13", "='13 Week Forecast'!H16", MONEY),
        ("Lowest Forecast Closing Cash", "=MIN('13 Week Forecast'!H4:H16)", MONEY),
        ("Weeks Below Safety Buffer",
         '=COUNTIFS(\'13 Week Forecast\'!I4:I16,"Below Safety Buffer")', '#,##0'),
        ("Cash Assigned to Goals", f"=SUM('Cash Envelopes'!D{ENV_FIRST}:D{ENV_LAST})", MONEY),
        ("Unassigned Cash",
         f"=Settings!$C$25-SUM('Cash Envelopes'!D{ENV_FIRST}:D{ENV_LAST})", MONEY),
        ("Checklist Items Complete",
         f'=COUNTIFS(\'Closing Checklist\'!D{CHK_FIRST}:D{CHK_LAST},"Yes")&" / "'
         f'&COUNTA(\'Closing Checklist\'!C{CHK_FIRST}:C{CHK_LAST})', None),
    ]
    put(ws, 3, 1, "KPI Cards", font=BOLD)
    r = 4
    for label, formula, fmt in kpis:
        put(ws, r, 1, label, fill=LIGHT_FILL)
        put(ws, r, 2, formula, BLUE, fmt, BOLD, CENTER)
        r += 1
    r += 1
    put(ws, r, 1, "Branch Summary", font=BOLD)
    r += 1
    header_row(ws, r, ["Branch", "Receipts", "Payments", "Outgoing Transfers"])
    r += 1
    for code, name in BRANCHES.items():
        put(ws, r, 1, f"{code} — {name}")
        for col, typ in [(2, "Receipts"), (3, "Payments"), (4, "Outgoing Transfers")]:
            put(ws, r, col,
                f'=SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}B{TXN_FIRST}:B{TXN_LAST},"{code}",'
                f'{T}C{TXN_FIRST}:C{TXN_LAST},"{typ}")', BLUE, MONEY)
        r += 1
    r += 1
    put(ws, r, 1, "Zero Difference Checks — every result must show 0.00", font=BOLD)
    r += 1
    first_date = "Settings!B20"
    last_date = "Settings!B21"
    checks = [
        ("Expected - (Opening + Receipts - Payments - Outgoing Transfers)",
         f"=SUM({C}H{CLOSE_FIRST}:H{CLOSE_LAST})-(SUM({C}D{CLOSE_FIRST}:D{CLOSE_LAST})"
         f"+SUM({C}E{CLOSE_FIRST}:E{CLOSE_LAST})-SUM({C}F{CLOSE_FIRST}:F{CLOSE_LAST})"
         f"-SUM({C}G{CLOSE_FIRST}:G{CLOSE_LAST}))"),
        ("Adjusted Expected - (Expected + Unposted Receipts - Unposted Payments)",
         f"=SUM({C}K{CLOSE_FIRST}:K{CLOSE_LAST})-(SUM({C}H{CLOSE_FIRST}:H{CLOSE_LAST})"
         f"+SUM({C}I{CLOSE_FIRST}:I{CLOSE_LAST})-SUM({C}J{CLOSE_FIRST}:J{CLOSE_LAST}))"),
        ("Total Accountability - (Counted + Cheques Separate + Custody Outside Safe)",
         f"=SUM({C}P{CLOSE_FIRST}:P{CLOSE_LAST})-(SUM({C}L{CLOSE_FIRST}:L{CLOSE_LAST})"
         f"+SUM({C}N{CLOSE_FIRST}:N{CLOSE_LAST})+SUM({C}O{CLOSE_FIRST}:O{CLOSE_LAST}))"),
        ("Counted in Closings - Denomination Count Total",
         f"=SUM({C}L{CLOSE_FIRST}:L{CLOSE_LAST})"
         f"-SUM('Denomination Count'!E{DEN_FIRST}:E{DEN_LAST})"),
        ("Net Variance - (Counted - Adjusted Expected)",
         f"=SUM({C}M{CLOSE_FIRST}:M{CLOSE_LAST})-(SUM({C}L{CLOSE_FIRST}:L{CLOSE_LAST})"
         f"-SUM({C}K{CLOSE_FIRST}:K{CLOSE_LAST}))"),
        ("Period Flow: First Opening + Receipts - Payments - Transfers "
         "+ Net Variance + Net Unposted - Last Counted",
         f"=SUMIFS({C}D{CLOSE_FIRST}:D{CLOSE_LAST},{C}B{CLOSE_FIRST}:B{CLOSE_LAST},{first_date})"
         f"+SUM({C}E{CLOSE_FIRST}:E{CLOSE_LAST})-SUM({C}F{CLOSE_FIRST}:F{CLOSE_LAST})"
         f"-SUM({C}G{CLOSE_FIRST}:G{CLOSE_LAST})+SUM({C}M{CLOSE_FIRST}:M{CLOSE_LAST})"
         f"+SUM({C}I{CLOSE_FIRST}:I{CLOSE_LAST})-SUM({C}J{CLOSE_FIRST}:J{CLOSE_LAST})"
         f"-SUMIFS({C}L{CLOSE_FIRST}:L{CLOSE_LAST},{C}B{CLOSE_FIRST}:B{CLOSE_LAST},{last_date})"),
        ("Closing Receipts - Transaction Receipts",
         f"=SUM({C}E{CLOSE_FIRST}:E{CLOSE_LAST})"
         f'-SUMIFS({T}E{TXN_FIRST}:E{TXN_LAST},{T}C{TXN_FIRST}:C{TXN_LAST},"Receipts")'),
        ("Opening Continuity: Total Openings - (First Opening + Counted "
         "on All Days Except the Last)",
         f"=SUM({C}D{CLOSE_FIRST}:D{CLOSE_LAST})"
         f"-(SUMIFS({C}D{CLOSE_FIRST}:D{CLOSE_LAST},{C}B{CLOSE_FIRST}:B{CLOSE_LAST},{first_date})"
         f"+SUM({C}L{CLOSE_FIRST}:L{CLOSE_LAST})"
         f"-SUMIFS({C}L{CLOSE_FIRST}:L{CLOSE_LAST},{C}B{CLOSE_FIRST}:B{CLOSE_LAST},{last_date}))"),
        ("Petty Cash: Replenishment - (Open Vouchers - Fund Difference)",
         f"=SUM('Petty Cash Funds'!J{FUND_FIRST}:J{FUND_LAST})"
         f"-(SUM('Petty Cash Funds'!G{FUND_FIRST}:G{FUND_LAST})"
         f"-SUM('Petty Cash Funds'!I{FUND_FIRST}:I{FUND_LAST}))"),
        ("Custody Requests: Remaining - (Request Amount - Settled Amount)",
         f"=SUM({CR}K{CUSTODY_FIRST}:K{CUSTODY_LAST})"
         f"-(SUM({CR}D{CUSTODY_FIRST}:D{CUSTODY_LAST})"
         f"-SUM({CR}J{CUSTODY_FIRST}:J{CUSTODY_LAST}))"),
        ("Count Types: Daily + Surprise + Handover - All Closings",
         f'=COUNTIFS({C}S{CLOSE_FIRST}:S{CLOSE_LAST},"Daily")'
         f'+COUNTIFS({C}S{CLOSE_FIRST}:S{CLOSE_LAST},"Surprise")'
         f'+COUNTIFS({C}S{CLOSE_FIRST}:S{CLOSE_LAST},"Handover")'
         f"-COUNTA({C}A{CLOSE_FIRST}:A{CLOSE_LAST})"),
        ("13 Week Forecast: Closing Week 13 - (Opening + Weighted In - Weighted Out)",
         "='13 Week Forecast'!H16-(Settings!$C$25+SUM('13 Week Forecast'!E4:E16)"
         "-SUM('13 Week Forecast'!F4:F16))"),
        ("Cash Envelopes: Assigned + Remaining for Goals - Target",
         f"=SUM('Cash Envelopes'!D{ENV_FIRST}:D{ENV_LAST})"
         f"+SUM('Cash Envelopes'!E{ENV_FIRST}:E{ENV_LAST})"
         f"-SUM('Cash Envelopes'!C{ENV_FIRST}:C{ENV_LAST})"),
        ("Checklist Complete + Incomplete - All Checklist Items",
         f'=COUNTIFS(\'Closing Checklist\'!D{CHK_FIRST}:D{CHK_LAST},"Yes")'
         f'+COUNTIFS(\'Closing Checklist\'!D{CHK_FIRST}:D{CHK_LAST},"No")'
         f"-COUNTA('Closing Checklist'!C{CHK_FIRST}:C{CHK_LAST})"),
    ]
    for label, formula in checks:
        put(ws, r, 1, label)
        put(ws, r, 2, formula, BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 3, f'=IF(ROUND(B{r},2)=0,"0.00 OK","Not zero")',
            BLUE, None, BOLD, CENTER)
        r += 1
    put(ws, r + 1, 1, "Note: any shortage or surplus is explained and approved "
                      "by the supervisor before any adjustment entry.", font=BOLD)

    # ---------- Guide (last) ----------
    ws = wb.create_sheet("Guide")
    setup(ws, "Guide — SafeDay Cash Treasury Daily Control v5", [34, 96])
    lines = [
        ("Purpose", "Close every branch day in one record: opening, receipts, "
                    "payments, outgoing transfers, denomination count, variance "
                    "after unposted items, checklist and handover signatures."),
        ("Formulas", "Expected = Opening + Receipts - Payments - Outgoing Transfers. "
                     "Adjusted Expected = Expected + Unposted Receipts - Unposted "
                     "Payments. Variance = Counted - Adjusted Expected."),
        ("Cut Off", "Record the last voucher number at cut off. Before judging a "
                    "variance, review unposted receipts and unposted payments "
                    "and any custody held outside the safe."),
        ("Separate Items", "Cheques inside the safe are counted separately and "
                           "never added to counted cash. Custody outside the safe "
                           "is shown separately. Total Accountability = Counted + "
                           "Cheques Separate + Custody Outside Safe, for "
                           "accountability only."),
        ("Count Types", "Daily, Surprise and Handover counts each carry an "
                        "independent witness who is not the custodian. Count "
                        "every drawer separately, never combined. Record keys "
                        "and seals at handover."),
        ("Daily Order", "1) Record transactions. 2) Open the branch day closing. "
                        "3) Count denominations before revealing expected cash. "
                        "4) Record cut off and unposted items. 5) Complete the "
                        "checklist. 6) Review Count Control, then Summary checks."),
        ("Transfers", "Outgoing Transfers are bank deposits or main safe transfers "
                      "and reduce expected cash. Incoming transfers are recorded "
                      "as Receipts with their category. Follow every transfer "
                      "until it appears, with evidence, approver and deposit bag."),
        ("Float and Deposit", "Proposed Deposit = Counted - Float Left, never "
                              "below zero. Deposit the excess the same day where "
                              "the branch policy requires it."),
        ("Tolerance", "Tolerance classifies a variance only. It never clears or "
                      "settles it. Outside tolerance needs an owner, a follow up "
                      "date in the web app and a clear status."),
        ("Petty Cash", "Counted Cash + Open Vouchers = Fixed Imprest Amount. "
                       "Replenishment = Fixed Amount - Counted Cash, after "
                       "reviewing receipts, payout limit and approver. A "
                       "replenished voucher is never counted twice."),
        ("Custody Requests", "Requested, Approved, Paid, then Settled by the due "
                             "date. The approver differs from the requester. "
                             "Remaining = Amount - Settled Amount. Paid and "
                             "unsettled after the due date shows Overdue."),
        ("13 Week Forecast", "Record expected in and out by the date cash is "
                             "really expected, with an honest confidence %. "
                             "Weighted Amount = Amount x Confidence %. Review "
                             "the lowest closing cash and the first week below "
                             "the safety buffer before approving large spending. "
                             "This is a manual forecast from your items, not a "
                             "bank connection or a promise that amounts arrive."),
        ("Cash Envelopes", "Give counted cash a named job: payroll, rent, "
                           "reserve or deposit. Unassigned cash is shown "
                           "plainly. Negative unassigned cash means goals were "
                           "assigned more than the counted cash available."),
        ("Continuity", "Opening cash for a branch day equals the previous counted "
                       "cash for the same branch. Summary zero checks prove it."),
        ("New Period", "Copy the file, clear yellow input cells only, keep blue "
                       "formulas, and start with opening cash equal to the last "
                       "counted cash."),
        ("Honest Scope", "Accountant designed daily treasury control model with "
                         "fictional SAMPLE data, built with AI assistance for "
                         "code. Not a banking system and no substitute for "
                         "supervisor approval and accountant review."),
        ("Author", "Ahmed Ezzat Ahmed — Accountant, Cairo & Remote — "
                   "https://ahmedezzat72.github.io/"),
    ]
    r = 3
    for k, v in lines:
        put(ws, r, 1, k, fill=LIGHT_FILL, font=BOLD)
        put(ws, r, 2, v)
        ws.row_dimensions[r].height = 46
        r += 1

    # Back to Home link on every sheet except Home
    for sheet in wb.worksheets:
        if sheet.title != "Home":
            c = sheet.cell(row=2, column=8, value="Back to Home")
            c.hyperlink = "#'Home'!A1"
            c.font = Font(name="Tajawal", bold=True, color=TEAL,
                          underline="single", size=11)
    wb.active = wb["Home"]
    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "SafeDay — Cash Treasury Daily Control v5"
    wb.properties.description = (
        "Daily branch treasury control: cut off last voucher number, unposted "
        "items and adjusted expected cash, denomination counts, cheques and "
        "custody outside the safe kept separate, 13 week cash forecast with "
        "confidence weighting and cash envelopes, daily surprise and handover "
        "counts with witness and keys and seals, custody requests, petty cash "
        "imprest and zero difference checks. Fictional SAMPLE data.")
    wb.save(OUT)
    print(f"Wrote {OUT} ({len(wb.sheetnames)} sheets: {', '.join(wb.sheetnames)})")


if __name__ == "__main__":
    build()
