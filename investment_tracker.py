"""
Investment Tracker Excel Generator — v2
5 Friends | Jul 2026 – Jun 2027
Investment ROI : 4% per year  (= 4/12 % per month ≈ 0.3333 %/month)
Loan ROI       : 1% per month (fixed)
Lock-in        : 6 months
Late Fee       : Rs 100 (after 8th of month)
Loan tabs      : 3-EMI, 6-EMI, 9-EMI, 12-EMI (separate sheets)
"""

from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference, LineChart, Series
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule

wb = Workbook()

# ─── COLOUR PALETTE ──────────────────────────────────────────────────────────
C_NAVY  = "1F3864"
C_GOLD  = "C9A227"
C_GREEN = "1E8449"
C_LBLUE = "D6E4F7"
C_WHITE = "FFFFFF"
C_LGREY = "F2F2F2"
C_DGREY = "4A4A4A"
C_RULE  = "FFF2CC"
C_LOCK  = "FCE4D6"

def fill(hex_col):
    return PatternFill("solid", fgColor=hex_col)

def thin_border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def center(wrap=False):
    return Alignment(horizontal="center", vertical="center", wrap_text=wrap)

def hleft():
    return Alignment(horizontal="left", vertical="center", wrap_text=True)

MONTHS = [
    "Jul-26","Aug-26","Sep-26","Oct-26","Nov-26","Dec-26",
    "Jan-27","Feb-27","Mar-27","Apr-27","May-27","Jun-27"
]
FRIENDS      = ["A","B","C","D","E"]
DEFAULT_INV  = {"A":10000,"B":10000,"C":10000,"D":5000,"E":5000}
ANNUAL_ROI   = 0.04            # 4% per year
ROI_M        = ANNUAL_ROI / 12  # ≈ 0.3333% per month  (investment)
LOAN_ROI_M   = 0.01            # 1% per month          (loan)
LATE_FEE     = 100
LOCK_MONTHS  = 6
INV          = DEFAULT_INV.copy()
YELLOW_FILL  = fill("FFFF99")

# ─── HELPERS ─────────────────────────────────────────────────────────────────
def rule_header(ws, row, text, span="A:B"):
    a, b = span.split(":")
    ws.merge_cells(f"{a}{row}:{b}{row}")
    c = ws.cell(row, 1, text)
    c.fill = fill(C_NAVY)
    c.font = Font(bold=True, color=C_WHITE, size=12)
    c.alignment = center(wrap=True)
    ws.row_dimensions[row].height = 22

def rule_row(ws, row, label, detail, bg=C_RULE):
    la = ws.cell(row, 1, label)
    la.fill = fill(bg); la.font = Font(bold=True, color=C_NAVY, size=10)
    la.border = thin_border(); la.alignment = hleft()
    lb = ws.cell(row, 2, detail)
    lb.fill = fill(bg); lb.font = Font(color=C_DGREY, size=10)
    lb.border = thin_border(); lb.alignment = hleft()
    ws.row_dimensions[row].height = 30

def hdr_cell(ws, row, col, text, bg=C_NAVY, fg=C_WHITE, sz=10, wrap=True):
    c = ws.cell(row, col, text)
    c.fill = fill(bg); c.font = Font(bold=True, color=fg, size=sz)
    c.alignment = center(wrap=wrap); c.border = thin_border()
    return c

def data_cell(ws, row, col, val, bg=C_WHITE, nfmt=None, bold=False):
    c = ws.cell(row, col, val)
    c.fill = fill(bg); c.font = Font(color=C_DGREY, size=10, bold=bold)
    c.border = thin_border(); c.alignment = center()
    if nfmt: c.number_format = nfmt
    return c

# ─── SHEET 1 : RULES & FORMULAS ──────────────────────────────────────────────
ws_r = wb.active
ws_r.title = "Rules and Formulas"
ws_r.sheet_view.showGridLines = False
ws_r.column_dimensions["A"].width = 34
ws_r.column_dimensions["B"].width = 70

ws_r.merge_cells("A1:B1")
t = ws_r.cell(1,1,"  FRIENDS INVESTMENT TRACKER  --  RULES & FORMULA GUIDE")
t.fill = fill(C_GOLD); t.font = Font(bold=True, color=C_NAVY, size=14)
t.alignment = center(); ws_r.row_dimensions[1].height = 32

r = 3
rule_header(ws_r, r, "INVESTMENT RULES")
r+=1; rule_row(ws_r, r, "Members",
    "A, B, C -- Rs 10,000/month  |  D, E -- Rs 5,000/month  (edit Config sheet to change amounts)")
r+=1; rule_row(ws_r, r, "Start Date", "July 2026  to  June 2027  (12-month projection)")
r+=1; rule_row(ws_r, r, "Total Monthly Pool", "Rs 40,000 / month  (A+B+C = 30,000  +  D+E = 10,000)")
r+=1; rule_row(ws_r, r, "Investment ROI Rate",
    "4% per year  =  4/12 % per month  =  0.3333 % per month\n"
    "Monthly Interest = Opening Balance x (4/12)%\n"
    "Closing Balance  = Opening Balance + Monthly Investment + Monthly Interest")
r+=1; rule_row(ws_r, r, "Lock-in Period",
    "6 months from date of first investment.  Withdrawals / Loans NOT permitted before lock-in ends.")
r+=1; rule_row(ws_r, r, "Payment Due Date", "Investments are due by the 8th of every month.")
r+=1; rule_row(ws_r, r, "Late Payment Penalty",
    "Rs 100 flat fee if investment is received AFTER the 8th of the month.")

r+=2; rule_header(ws_r, r, "STATEMENT STATUS")
r+=1; rule_row(ws_r, r, "Paid",
    "Payment received -- row turns GREEN.  No late fee if paid on or before 8th.")
r+=1; rule_row(ws_r, r, "Pending",
    "Payment not yet received -- row turns RED.  Rs 100 late fee applies after 8th.")

r+=2; rule_header(ws_r, r, "LOAN / WITHDRAWAL RULES")
r+=1; rule_row(ws_r, r, "Eligibility",
    "Member must have completed the 6-month lock-in period before requesting a loan.", bg=C_LOCK)
r+=1; rule_row(ws_r, r, "Loan Amount Limit",
    "Maximum loan = member's corpus balance at the time of request.", bg=C_LOCK)
r+=1; rule_row(ws_r, r, "Loan Interest Rate",
    "Fixed 1% per month on outstanding balance  (separate from investment ROI).", bg=C_LOCK)
r+=1; rule_row(ws_r, r, "EMI Structure",
    "Principal portion = Loan Amount / Number of EMIs  (equal principal, not equal EMI)\n"
    "Interest portion  = Outstanding Balance x 1%\n"
    "EMI = Principal portion + Interest portion\n"
    "Example (Rs 1,00,000 / 3 EMI):\n"
    "  EMI 1: Principal = 33,333  Interest = 1,000  Total = 34,333\n"
    "  EMI 2: Principal = 33,333  Interest =   667  Total = 34,000\n"
    "  EMI 3: Principal = 33,334  Interest =   333  Total = 33,667", bg=C_LOCK)
r+=1; rule_row(ws_r, r, "EMI Late Payment",
    "Rs 100 late fee applies if EMI is not paid by the 8th of the due month.", bg=C_LOCK)
r+=1; rule_row(ws_r, r, "Loan Tabs Available",
    "4 separate sheets: 3-EMI, 6-EMI, 9-EMI, 12-EMI -- choose the tab matching required tenure.", bg=C_LOCK)

r+=2; rule_header(ws_r, r, "KEY FORMULAS HIGHLIGHTED")
r+=1; rule_row(ws_r, r, "Monthly Investment Interest",
    "= Opening Balance x (4 / 12 / 100)  i.e. 0.3333 % of balance", bg=C_LGREY)
r+=1; rule_row(ws_r, r, "Closing Balance",
    "= Opening Balance + Monthly Contribution + Monthly Interest", bg=C_LGREY)
r+=1; rule_row(ws_r, r, "Cumulative Interest",
    "= Running SUM of all monthly interest earned to date", bg=C_LGREY)
r+=1; rule_row(ws_r, r, "Annual ROI %",
    "= (Total Interest Earned / Total Amount Invested) x 100", bg=C_LGREY)
r+=1; rule_row(ws_r, r, "Loan EMI Principal",
    "= Loan Amount / Number of EMIs  (equal for all EMIs)", bg=C_LGREY)
r+=1; rule_row(ws_r, r, "Loan EMI Interest",
    "= Outstanding Balance x 1%  (reduces each period)", bg=C_LGREY)
r+=1; rule_row(ws_r, r, "Loan EMI Total",
    "= Principal Portion + Interest Portion", bg=C_LGREY)
r+=1; rule_row(ws_r, r, "Late Fee Trigger",
    "= IF(Status = Pending, Rs 100, 0)  -- mark manually after 8th of month", bg=C_LGREY)

# ─── SHEET 2 : CONFIG ────────────────────────────────────────────────────────
ws_cfg = wb.create_sheet("Config")
ws_cfg.sheet_view.showGridLines = False
ws_cfg.column_dimensions["A"].width = 36
ws_cfg.column_dimensions["B"].width = 18
ws_cfg.column_dimensions["C"].width = 40

ws_cfg.merge_cells("A1:C1")
h = ws_cfg.cell(1,1,"  CONFIGURATION  --  Edit yellow cells only")
h.fill = fill(C_GOLD); h.font = Font(bold=True, color=C_NAVY, size=13)
h.alignment = center(); ws_cfg.row_dimensions[1].height = 28

for ci, hd in enumerate(["Parameter","Value","Notes"], 1):
    hdr_cell(ws_cfg, 3, ci, hd)

cfg_data = [
    ("Annual Investment ROI (%)",         4.0,    "4% per year -- drives member ledgers"),
    ("Monthly Investment ROI (%)",        round(4/12,6), "= Annual ROI / 12  (0.3333 %)"),
    ("Loan Interest Rate (%/month)",      1.0,    "Fixed 1% per month on outstanding loan"),
    ("Late Fee (Rs)",                     100,    "Flat Rs 100 if payment after 8th of month"),
    ("Lock-in Months",                    6,      "Minimum holding before withdrawal/loan"),
    ("Member A -- Monthly Investment (Rs)", 10000, "Edit to change"),
    ("Member B -- Monthly Investment (Rs)", 10000, "Edit to change"),
    ("Member C -- Monthly Investment (Rs)", 10000, "Edit to change"),
    ("Member D -- Monthly Investment (Rs)",  5000, "Edit to change"),
    ("Member E -- Monthly Investment (Rs)",  5000, "Edit to change"),
    ("Start Month",                       "July 2026", "First investment month"),
    ("Duration (months)",                 12,     "Projection period"),
]
for ri, (lbl, val, note) in enumerate(cfg_data, 4):
    c1 = ws_cfg.cell(ri, 1, lbl)
    c1.font = Font(bold=True, color=C_DGREY, size=10)
    c1.border = thin_border(); c1.alignment = hleft()

    vc = ws_cfg.cell(ri, 2, val)
    vc.fill = YELLOW_FILL; vc.font = Font(bold=True, color=C_NAVY, size=10)
    vc.border = thin_border(); vc.alignment = center()
    if isinstance(val, float): vc.number_format = "0.000000"
    elif isinstance(val, int) and ri >= 9: vc.number_format = "#,##0"

    nc = ws_cfg.cell(ri, 3, note)
    nc.font = Font(color=C_DGREY, size=9, italic=True)
    nc.border = thin_border(); nc.alignment = hleft()
    ws_cfg.row_dimensions[ri].height = 20

# ─── SHEET 3–7 : INDIVIDUAL MEMBER LEDGERS ───────────────────────────────────
member_sheets   = {}
final_balances  = {}
total_interests = {}
member_closings = {m: [0.0]*12 for m in FRIENDS}

def make_member_sheet(member, inv_amount):
    ws = wb.create_sheet(f"Member {member}")
    ws.sheet_view.showGridLines = False

    col_widths = [5, 10, 16, 14, 16, 16, 12, 10, 12, 16]
    for ci, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    # Title
    ws.merge_cells("A1:J1")
    tit = ws.cell(1,1,f"MEMBER {member}  --  INVESTMENT LEDGER  (Jul 2026 to Jun 2027)")
    tit.fill = fill(C_NAVY); tit.font = Font(bold=True, color=C_WHITE, size=13)
    tit.alignment = center(); ws.row_dimensions[1].height = 28

    # Sub-header band
    ws.merge_cells("A2:J2")
    sub = ws.cell(2,1,
        f"Monthly Contribution: Rs {inv_amount:,.0f}  |  "
        f"Investment ROI: 4%/year (0.3333%/month)  |  "
        f"Lock-in: 6 months  |  Late Fee: Rs 100 (after 8th)")
    sub.fill = fill(C_LBLUE); sub.font = Font(color=C_NAVY, size=10, italic=True)
    sub.alignment = center(); ws.row_dimensions[2].height = 18

    # Column headers
    hdrs = ["#","Month","Opening\nBalance (Rs)","Investment\n(Rs)",
            "Interest\n(4%/yr)","Closing\nBalance (Rs)",
            "Status","Late Fee\n(Rs)","Lock-in","Cumul.\nInterest (Rs)"]
    for ci, hd in enumerate(hdrs, 1):
        hdr_cell(ws, 3, ci, hd, bg=C_GOLD, fg=C_NAVY)
    ws.row_dimensions[3].height = 40

    # Status dropdown
    dv = DataValidation(type="list", formula1='"Paid,Pending"', allow_blank=False)
    dv.sqref = "G4:G15"
    ws.add_data_validation(dv)

    opening      = 0.0
    cum_interest = 0.0

    for mi, month in enumerate(MONTHS):
        row      = 4 + mi
        interest = round(opening * ROI_M, 2)
        closing  = opening + inv_amount + interest
        cum_interest += interest
        is_lock  = mi < LOCK_MONTHS
        bg       = C_LOCK if is_lock else (C_LGREY if mi % 2 == 0 else C_WHITE)
        ws.row_dimensions[row].height = 20

        cells = [
            (1,  mi+1,        "#,##0"),
            (2,  month,       None),
            (3,  opening,     "#,##0.00"),
            (4,  inv_amount,  "#,##0.00"),
            (5,  interest,    "#,##0.00"),
            (6,  closing,     "#,##0.00"),
            (7,  "Paid",      None),
            (8,  0,           "#,##0"),
            (9,  "Locked" if is_lock else "Free", None),
            (10, cum_interest,"#,##0.00"),
        ]
        for ci, val, nfmt in cells:
            data_cell(ws, row, ci, val, bg=bg, nfmt=nfmt)

        member_closings[member][mi] = closing
        opening = closing

    # Conditional formatting
    g_fill = PatternFill("solid", fgColor="C6EFCE")
    g_font = Font(bold=True, color="1E8449")
    r_fill = PatternFill("solid", fgColor="FFC7CE")
    r_font = Font(bold=True, color="9C0006")
    o_fill = PatternFill("solid", fgColor="FCE4D6")
    o_font = Font(bold=True, color="9C0006")

    ws.conditional_formatting.add("G4:G15",
        FormulaRule(formula=['$G4="Paid"'], fill=g_fill, font=g_font))
    ws.conditional_formatting.add("G4:G15",
        FormulaRule(formula=['$G4="Pending"'], fill=r_fill, font=r_font))
    ws.conditional_formatting.add("H4:H15",
        FormulaRule(formula=['$H4>0'], fill=r_fill, font=r_font))
    ws.conditional_formatting.add("I4:I15",
        FormulaRule(formula=['$I4="Locked"'], fill=o_fill, font=o_font))

    # Proper final calc
    op = 0.0; tot_int = 0.0
    for _ in range(12):
        i2 = round(op * ROI_M, 2)
        tot_int += i2
        op = op + inv_amount + i2
    fb = op

    # Summary table
    sr = 18
    ws.merge_cells(f"A{sr}:J{sr}")
    sh = ws.cell(sr, 1, f"SUMMARY -- MEMBER {member}")
    sh.fill = fill(C_NAVY); sh.font = Font(bold=True, color=C_WHITE, size=11)
    sh.alignment = center(); ws.row_dimensions[sr].height = 22

    total_inv = inv_amount * 12
    rows_s = [
        ("Total Invested (12 months)",      f"Rs {total_inv:,.2f}"),
        ("Total Interest Earned (4%/yr)",   f"Rs {tot_int:,.2f}"),
        ("Final Corpus (Closing Balance)",  f"Rs {fb:,.2f}"),
        ("Effective Annual Return",         f"{(tot_int/total_inv*100):.4f}%  (~4% p.a.)"),
        ("Lock-in Release Month",           "December 2026 (after 6th investment)"),
    ]
    for si, (lbl, val) in enumerate(rows_s):
        rr = sr + 1 + si
        lc = ws.cell(rr, 1, lbl)
        lc.fill = fill(C_RULE); lc.font = Font(bold=True, color=C_NAVY, size=10)
        lc.border = thin_border(); lc.alignment = hleft()
        ws.merge_cells(f"A{rr}:E{rr}")
        vc = ws.cell(rr, 6, val)
        vc.fill = fill(C_RULE); vc.font = Font(bold=True, color=C_GREEN, size=10)
        vc.border = thin_border(); vc.alignment = center()
        ws.merge_cells(f"F{rr}:J{rr}")
        ws.row_dimensions[rr].height = 20

    ws.freeze_panes = "C4"
    member_sheets[member] = ws
    return ws, fb, tot_int

for mem in FRIENDS:
    ws_m, fb, ti = make_member_sheet(mem, INV[mem])
    final_balances[mem]  = fb
    total_interests[mem] = ti

# ─── SHEET 8 : MASTER SUMMARY + CHARTS ──────────────────────────────────────
ws_s = wb.create_sheet("Master Summary")
ws_s.sheet_view.showGridLines = False

for ci, w in enumerate([4,10,14,14,14,12,12,14,14], 1):
    ws_s.column_dimensions[get_column_letter(ci)].width = w

ws_s.merge_cells("A1:I1")
h = ws_s.cell(1,1,"MASTER INVESTMENT SUMMARY  --  ALL MEMBERS  |  Jul 2026 to Jun 2027")
h.fill = fill(C_NAVY); h.font = Font(bold=True, color=C_WHITE, size=13)
h.alignment = center(); ws_s.row_dimensions[1].height = 30

ws_s.merge_cells("A2:I2")
ws_s.cell(2,1,
    "Pool: Rs 40,000/month  |  Investment ROI: 4%/year (0.3333%/month)  |  "
    "Loan ROI: 1%/month  |  Lock-in: 6 months")
ws_s.cell(2,1).fill = fill(C_LBLUE)
ws_s.cell(2,1).font = Font(color=C_NAVY, size=10, italic=True)
ws_s.cell(2,1).alignment = center()
ws_s.row_dimensions[2].height = 18

# Monthly table header
for ci, hd in enumerate(["#","Month","A","B","C","D","E","Pool Invested","Pool Closing"], 1):
    hdr_cell(ws_s, 3, ci, hd, bg=C_GOLD, fg=C_NAVY)
ws_s.row_dimensions[3].height = 28

for mi, month in enumerate(MONTHS):
    row = 4 + mi
    bg  = C_LGREY if mi % 2 == 0 else C_WHITE
    ws_s.row_dimensions[row].height = 20
    pool_inv     = sum(INV[m] for m in FRIENDS)
    pool_closing = sum(member_closings[m][mi] for m in FRIENDS)
    vals = [mi+1, month] + [member_closings[m][mi] for m in FRIENDS] + [pool_inv, pool_closing]
    fmts = ["#,##0",None,"#,##0.00","#,##0.00","#,##0.00","#,##0.00","#,##0.00","#,##0.00","#,##0.00"]
    for ci, (val, nfmt) in enumerate(zip(vals, fmts), 1):
        data_cell(ws_s, row, ci, val, bg=bg, nfmt=nfmt)

# Grand total row
gr = 17
ws_s.merge_cells(f"A{gr}:B{gr}")
ws_s.cell(gr,1,"GRAND TOTAL").fill = fill(C_NAVY)
ws_s.cell(gr,1).font = Font(bold=True, color=C_WHITE, size=10)
ws_s.cell(gr,1).alignment = center(); ws_s.cell(gr,1).border = thin_border()

total_pool_invested = sum(INV[m]*12 for m in FRIENDS)
total_interest_all  = sum(total_interests.values())
total_pool_closing  = sum(final_balances.values())

for ci, mem in enumerate(FRIENDS, 3):
    data_cell(ws_s, gr, ci, final_balances[mem], bg=C_GOLD, nfmt="#,##0.00", bold=True)
data_cell(ws_s, gr, 8, total_pool_invested, bg=C_GOLD, nfmt="#,##0.00", bold=True)
data_cell(ws_s, gr, 9, total_pool_closing,  bg=C_GOLD, nfmt="#,##0.00", bold=True)
ws_s.row_dimensions[gr].height = 22

# Interest summary
ir = 19
ws_s.merge_cells(f"A{ir}:I{ir}")
ih = ws_s.cell(ir,1,"INTEREST ACCUMULATED  --  PER MEMBER & OVERALL")
ih.fill = fill(C_GOLD); ih.font = Font(bold=True, color=C_NAVY, size=11)
ih.alignment = center(); ws_s.row_dimensions[ir].height = 22

for ci, hd in enumerate(["Member","Monthly Inv.","Total Invested",
                          "Total Interest","Final Balance","ROI %"], 1):
    hdr_cell(ws_s, ir+1, ci, hd)
ws_s.row_dimensions[ir+1].height = 20

for mi2, mem in enumerate(FRIENDS):
    rr  = ir + 2 + mi2
    inv = INV[mem]; ti = total_interests[mem]; fb = final_balances[mem]
    bg2 = C_LGREY if mi2 % 2 == 0 else C_WHITE
    for ci, (val, nfmt) in enumerate(zip(
        [f"Member {mem}", inv, inv*12, ti, fb, f"{ti/(inv*12)*100:.4f}%"],
        [None,"#,##0.00","#,##0.00","#,##0.00","#,##0.00",None]
    ), 1):
        data_cell(ws_s, rr, ci, val, bg=bg2, nfmt=nfmt)
    ws_s.row_dimensions[rr].height = 20

tr = ir + 7
for ci, (val, nfmt) in enumerate(zip(
    ["OVERALL TOTAL", sum(INV.values()), total_pool_invested,
     total_interest_all, total_pool_closing,
     f"{total_interest_all/total_pool_invested*100:.4f}%"],
    [None,"#,##0.00","#,##0.00","#,##0.00","#,##0.00",None]
), 1):
    c = ws_s.cell(tr, ci, val)
    c.fill = fill(C_GREEN); c.font = Font(bold=True, color=C_WHITE, size=10)
    c.border = thin_border(); c.alignment = center()
    if nfmt: c.number_format = nfmt
ws_s.row_dimensions[tr].height = 22

# ─── CHART 1 : Monthly Closing Balance (Bar) ─────────────────────────────────
chart_row = tr + 3

# Chart source data → columns K onwards
ws_s.cell(2, 11, "Month")
for ci2, mem in enumerate(FRIENDS, 12):
    ws_s.cell(2, ci2, f"Member {mem}")
for mi2, month in enumerate(MONTHS):
    ws_s.cell(3+mi2, 11, month)
    for ci2, mem in enumerate(FRIENDS, 12):
        ws_s.cell(3+mi2, ci2, member_closings[mem][mi2])

bar = BarChart()
bar.type = "col"; bar.grouping = "clustered"
bar.title = "Monthly Closing Balance per Member"
bar.y_axis.title = "Balance (Rs)"; bar.x_axis.title = "Month"
bar.width = 24; bar.height = 14

cats = Reference(ws_s, min_col=11, min_row=3, max_row=14)
for ci2 in range(5):
    ser = Series(Reference(ws_s, min_col=12+ci2, min_row=2, max_row=14), title_from_data=True)
    bar.append(ser)
bar.set_categories(cats)
ws_s.add_chart(bar, f"A{chart_row}")

# ─── CHART 2 : Cumulative Interest (Line) ────────────────────────────────────
cum_int_data = {}
for mem in FRIENDS:
    ci_cum = 0.0; op = 0.0; acc = []
    for _ in range(12):
        i2 = round(op * ROI_M, 2)
        ci_cum += i2
        op = op + INV[mem] + i2
        acc.append(round(ci_cum, 2))
    cum_int_data[mem] = acc

ws_s.cell(2, 18, "Month")
for ci2, mem in enumerate(FRIENDS, 19):
    ws_s.cell(2, ci2, f"{mem} Cumul.Int")
for mi2 in range(12):
    ws_s.cell(3+mi2, 18, MONTHS[mi2])
    for ci2, mem in enumerate(FRIENDS, 19):
        ws_s.cell(3+mi2, ci2, cum_int_data[mem][mi2])

line = LineChart()
line.title = "Cumulative Interest Earned per Member"
line.y_axis.title = "Interest (Rs)"; line.x_axis.title = "Month"
line.width = 24; line.height = 14; line.smooth = True

cats2 = Reference(ws_s, min_col=18, min_row=3, max_row=14)
for ci2 in range(5):
    ser2 = Series(Reference(ws_s, min_col=19+ci2, min_row=2, max_row=14), title_from_data=True)
    line.append(ser2)
line.set_categories(cats2)
ws_s.add_chart(line, f"K{chart_row}")
ws_s.freeze_panes = "C4"

# ─── SHEETS 9–12 : LOAN / EMI TABS (3, 6, 9, 12 EMI) ────────────────────────
EMI_OPTIONS = [3, 6, 9, 12]

def make_loan_sheet(n_emi):
    title = f"Loan - {n_emi} EMI"
    ws = wb.create_sheet(title)
    ws.sheet_view.showGridLines = False

    col_widths = [8, 12, 18, 18, 18, 18, 18, 12, 10]
    col_labels  = ["A","B","C","D","E","F","G","H","I"]
    for ltr, w in zip(col_labels, col_widths):
        ws.column_dimensions[ltr].width = w

    # Title banner
    ws.merge_cells("A1:I1")
    t = ws.cell(1,1, f"LOAN REPAYMENT -- {n_emi} EQUAL MONTHLY INSTALLMENTS  |  Loan ROI: 1%/month")
    t.fill = fill(C_NAVY); t.font = Font(bold=True, color=C_WHITE, size=13)
    t.alignment = center(); ws.row_dimensions[1].height = 28

    # Rule banner
    ws.merge_cells("A2:I2")
    sub = ws.cell(2,1,
        "Principal = Loan Amount / Number of EMIs  (equal)  |  "
        "Interest  = Outstanding Balance x 1%  |  "
        "EMI = Principal + Interest  |  Late Fee: Rs 100 if paid after 8th")
    sub.fill = fill(C_LBLUE); sub.font = Font(color=C_NAVY, size=10, italic=True)
    sub.alignment = center(); ws.row_dimensions[2].height = 18

    # ── INPUT SECTION ──
    ws.merge_cells("A3:I3")
    inp_hdr = ws.cell(3,1,"LOAN INPUT  (Edit yellow cells)")
    inp_hdr.fill = fill(C_GOLD); inp_hdr.font = Font(bold=True, color=C_NAVY, size=11)
    inp_hdr.alignment = center(); ws.row_dimensions[3].height = 20

    inputs = [
        ("Borrowing Member",     "A",      "Name of member taking the loan"),
        ("Loan Amount (Rs)",     100000,   "Enter loan amount -- max = member corpus"),
        ("Loan Start Month",     "Jan-27", "Month of first EMI (post lock-in)"),
        ("Loan ROI (%/month)",   1.0,      "Fixed at 1% per month on outstanding balance"),
        ("Number of EMIs",       n_emi,    f"Fixed at {n_emi} for this sheet"),
    ]
    for ri, (lbl, val, note) in enumerate(inputs, 4):
        c1 = ws.cell(ri, 1, lbl)
        c1.font = Font(bold=True, color=C_NAVY, size=10)
        c1.border = thin_border(); c1.alignment = hleft()

        vc = ws.cell(ri, 2, val)
        if ri == 8:  # Number of EMIs -- not editable
            vc.fill = fill(C_LGREY)
        else:
            vc.fill = YELLOW_FILL
        vc.font = Font(bold=True, color=C_NAVY, size=10)
        vc.border = thin_border(); vc.alignment = center()
        if isinstance(val, (int, float)) and lbl.startswith("Loan Amount"):
            vc.number_format = "#,##0.00"
        elif isinstance(val, float):
            vc.number_format = "0.00"

        nc = ws.cell(ri, 3, note)
        nc.font = Font(color=C_DGREY, size=9, italic=True)
        nc.border = thin_border(); nc.alignment = hleft()
        ws.merge_cells(f"C{ri}:I{ri}")
        ws.row_dimensions[ri].height = 20

    # ── EMI SCHEDULE ──
    sr = 10
    ws.merge_cells(f"A{sr}:I{sr}")
    sch_hdr = ws.cell(sr, 1,
        f"EMI REPAYMENT SCHEDULE  --  {n_emi} EMI  (Example: Rs 1,00,000 loan)")
    sch_hdr.fill = fill(C_GOLD); sch_hdr.font = Font(bold=True, color=C_NAVY, size=11)
    sch_hdr.alignment = center(); ws.row_dimensions[sr].height = 20

    hdrs = ["EMI #","Month","Opening\nBalance (Rs)","Principal\nPortion (Rs)",
            "Interest\n(1%/month)","EMI Amount\n(Rs)","Closing\nBalance (Rs)","Status","Late Fee\n(Rs)"]
    for ci, hd in enumerate(hdrs, 1):
        hdr_cell(ws, sr+1, ci, hd)
    ws.row_dimensions[sr+1].height = 40

    # Status dropdown
    dv = DataValidation(type="list", formula1='"Paid,Pending"', allow_blank=False)
    dv.sqref = f"H{sr+2}:H{sr+n_emi+1}"
    ws.add_data_validation(dv)

    # Compute schedule
    loan_amt    = 100000.0
    principal_e = loan_amt / n_emi          # equal principal per EMI
    outstanding = loan_amt
    total_int_loan = 0.0; total_emi = 0.0

    for ei in range(n_emi):
        er = sr + 2 + ei
        # last EMI: absorb rounding
        prin = round(principal_e, 2) if ei < n_emi-1 else round(outstanding, 2)
        interest  = round(outstanding * LOAN_ROI_M, 2)
        emi_total = round(prin + interest, 2)
        closing   = round(outstanding - prin, 2)
        total_int_loan += interest
        total_emi      += emi_total

        bg = C_LGREY if ei % 2 == 0 else C_WHITE
        for ci, (val, nfmt) in enumerate(zip(
            [ei+1, MONTHS[ei] if ei < 12 else f"Month {ei+1}",
             outstanding, prin, interest, emi_total, closing, "Paid", 0],
            ["#,##0",None,"#,##0.00","#,##0.00","#,##0.00","#,##0.00","#,##0.00",None,"#,##0"]
        ), 1):
            data_cell(ws, er, ci, val, bg=bg, nfmt=nfmt)
        ws.row_dimensions[er].height = 20
        outstanding = closing

    # Totals row
    tr2 = sr + 2 + n_emi
    ws.merge_cells(f"A{tr2}:C{tr2}")
    tc = ws.cell(tr2, 1, "TOTAL")
    tc.fill = fill(C_NAVY); tc.font = Font(bold=True, color=C_WHITE, size=10)
    tc.alignment = center(); tc.border = thin_border()
    for ci, (val, nfmt) in enumerate(zip(
        [loan_amt, round(total_int_loan,2), round(total_emi,2)],
        ["#,##0.00","#,##0.00","#,##0.00"]
    ), 4):
        c2 = ws.cell(tr2, ci, val)
        c2.fill = fill(C_GOLD); c2.font = Font(bold=True, color=C_NAVY, size=10)
        c2.border = thin_border(); c2.alignment = center()
        c2.number_format = nfmt
    ws.row_dimensions[tr2].height = 22

    # Cost summary box
    sb = tr2 + 2
    ws.merge_cells(f"A{sb}:I{sb}")
    ws.cell(sb,1,"LOAN COST SUMMARY").fill = fill(C_GOLD)
    ws.cell(sb,1).font = Font(bold=True, color=C_NAVY, size=10)
    ws.cell(sb,1).alignment = center(); ws.row_dimensions[sb].height = 20

    summary_rows = [
        ("Loan Amount",                f"Rs {loan_amt:,.2f}"),
        ("Total Interest Paid",        f"Rs {total_int_loan:,.2f}"),
        ("Total Amount Repaid",        f"Rs {total_emi:,.2f}"),
        (f"Cost of Loan over {n_emi} months",
         f"{total_int_loan/loan_amt*100:.2f}%  of principal"),
        ("Lock-in Condition",          "Loan allowed only after 6-month lock-in (Jan 2027 onwards)"),
    ]
    for si, (lbl, val) in enumerate(summary_rows):
        rr2 = sb + 1 + si
        lc = ws.cell(rr2, 1, lbl)
        lc.fill = fill(C_RULE); lc.font = Font(bold=True, color=C_NAVY, size=10)
        lc.border = thin_border(); lc.alignment = hleft()
        ws.merge_cells(f"A{rr2}:D{rr2}")
        vc2 = ws.cell(rr2, 5, val)
        vc2.fill = fill(C_RULE); vc2.font = Font(bold=True, color=C_GREEN, size=10)
        vc2.border = thin_border(); vc2.alignment = center()
        ws.merge_cells(f"E{rr2}:I{rr2}")
        ws.row_dimensions[rr2].height = 20

    # Conditional formatting
    g_fill2 = PatternFill("solid", fgColor="C6EFCE"); g_font2 = Font(bold=True, color="1E8449")
    r_fill2 = PatternFill("solid", fgColor="FFC7CE"); r_font2 = Font(bold=True, color="9C0006")
    rng = f"H{sr+2}:H{sr+n_emi+1}"
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$H{sr+2}="Paid"'], fill=g_fill2, font=g_font2))
    ws.conditional_formatting.add(rng,
        FormulaRule(formula=[f'$H{sr+2}="Pending"'], fill=r_fill2, font=r_font2))
    ws.conditional_formatting.add(f"I{sr+2}:I{sr+n_emi+1}",
        FormulaRule(formula=[f'$I{sr+2}>0'], fill=r_fill2, font=r_font2))

    ws.freeze_panes = f"A{sr+2}"
    return ws

for n in EMI_OPTIONS:
    make_loan_sheet(n)

# ─── SHEET ORDER ─────────────────────────────────────────────────────────────
desired = [
    "Rules and Formulas", "Config",
    "Member A","Member B","Member C","Member D","Member E",
    "Master Summary",
    "Loan - 3 EMI","Loan - 6 EMI","Loan - 9 EMI","Loan - 12 EMI",
]
wb._sheets.sort(key=lambda s: desired.index(s.title) if s.title in desired else 99)

# ─── SAVE ────────────────────────────────────────────────────────────────────
out_path = "Friends_Investment_Tracker_2026_27.xlsx"
wb.save(out_path)
print(f"[OK]  Saved: {out_path}")
print(f"      Investment ROI : 4% / year  ({round(4/12,6)}% / month)")
print(f"      Loan ROI       : 1% / month")
print(f"      Loan tabs      : 3-EMI, 6-EMI, 9-EMI, 12-EMI")
