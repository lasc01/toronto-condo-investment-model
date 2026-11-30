"""Builds the Toronto condo 10-year investment model (Excel) with openpyxl.
Every number in the workbook is a live formula driven by the Assumptions tab.
Run: python src/build_model.py
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as CL

F = "Arial"
NAVY = "1F3864"
f_base = Font(name=F, size=10)
f_bold = Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=15, bold=True, color=NAVY)
f_sub = Font(name=F, size=10, italic=True, color="595959")
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
f_in = Font(name=F, size=10, color="0000FF")
f_inb = Font(name=F, size=10, color="0000FF", bold=True)
f_link = Font(name=F, size=10, color="008000")
f_note = Font(name=F, size=9, italic=True, color="595959")
fill_hdr = PatternFill("solid", fgColor=NAVY)
fill_sec = PatternFill("solid", fgColor="D9E1F2")
fill_key = PatternFill("solid", fgColor="FFFF00")
fill_in = PatternFill("solid", fgColor="FFF2CC")
fill_kpi = PatternFill("solid", fgColor="F2F2F2")
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
topline = Border(top=Side(style="thin", color="000000"))
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center")

CUR = '$#,##0;($#,##0);"-"'
CUR2 = '$#,##0.00;($#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
MULT = '0.00"x";(0.00"x");"-"'
NUM = '#,##0;(#,##0);"-"'
YR = '0'

wb = Workbook()

def style_ws(ws):
    ws.sheet_view.showGridLines = False

def put(ws, ref, val, font=f_base, fmt=None, fill=None, align=None, border=None):
    c = ws[ref]
    if font is f_note and isinstance(val, str) and val.startswith("="):
        val = "Calc: " + val[1:].strip()
    c.value = val
    c.font = font
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if align: c.alignment = align
    if border: c.border = border
    return c

def section(ws, row, text, c1=1, c2=8):
    for c in range(c1, c2 + 1):
        ws.cell(row=row, column=c).fill = fill_hdr
    cell = ws.cell(row=row, column=c1, value=text)
    cell.font = f_hdr

# =====================================================================
# ASSUMPTIONS
# =====================================================================
A = wb.active
A.title = "Assumptions"
style_ws(A)
A.column_dimensions["A"].width = 46
for col, w in zip("BCDEF", [16, 14, 14, 14, 3]):
    A.column_dimensions[col].width = w
A.column_dimensions["G"].width = 95

put(A, "A1", "Toronto Condo Investment: Assumptions & Scenario Inputs", f_title)
put(A, "A2", "Blue = hardcoded input (edit these). Black = formula. Yellow fill = key assumption. Every other tab recalculates from this sheet.", f_sub)

AS = {}  # key -> absolute ref e.g. Assumptions!$B$4

def arow(r, key, label, val, fmt, note="", is_input=True, key_fill=False):
    put(A, f"A{r}", label)
    c = put(A, f"B{r}", val, f_in if is_input else f_base, fmt)
    if is_input:
        c.fill = fill_key if key_fill else fill_in
    c.border = box
    if note:
        put(A, f"G{r}", note, f_note, align=Alignment(wrap_text=False, vertical="top"))
    AS[key] = f"Assumptions!$B${r}"

section(A, 4, "1. PROPERTY & ACQUISITION", 1, 7)
arow(5, "price", "Purchase price (CAD)", 1000000, CUR, "Input provided by investor.", key_fill=True)
arow(6, "dp_pct", "Down payment (% of price)", 0.20, PCT, "Input provided. 20% down = conventional (uninsured) mortgage; no CMHC premium.", key_fill=True)
arow(7, "dp", "Down payment ($)", "=B5*B6", CUR, "= Price x Down %", False)
arow(8, "loan", "Mortgage principal ($)", "=B5-B7", CUR, "= Price - Down payment", False)
arow(9, "ltv", "Loan-to-value", "=B8/B5", PCT, "= Loan / Price (80% per brief)", False)
arow(10, "olt", "Ontario Land Transfer Tax ($)",
     "=MIN(B5,55000)*0.005+MAX(0,MIN(B5,250000)-55000)*0.01+MAX(0,MIN(B5,400000)-250000)*0.015+MAX(0,MIN(B5,2000000)-400000)*0.02+MAX(0,B5-2000000)*0.025",
     CUR, "Ontario LTT brackets: 0.5% to $55k; 1.0% to $250k; 1.5% to $400k; 2.0% to $2M; 2.5% above. Investor buyer, so no first-time buyer refund.", False)
arow(11, "mltt", "Toronto Municipal Land Transfer Tax ($)",
     "=MIN(B5,55000)*0.005+MAX(0,MIN(B5,250000)-55000)*0.01+MAX(0,MIN(B5,400000)-250000)*0.015+MAX(0,MIN(B5,2000000)-400000)*0.02+MAX(0,B5-2000000)*0.025",
     CUR, "Toronto MLTT mirrors provincial brackets up to $3M (higher luxury tiers above $3M not modelled). Toronto buyers pay both taxes.", False)
arow(12, "legal", "Legal, title insurance, inspection, adjustments ($)", 2500, CUR, "Estimate. Adjust to lawyer's quote.")
arow(13, "nrst_pct", "Non-resident taxes (% of price)", 0, PCT,
     "0% for Canadian citizen/PR. Foreign buyer: Ontario NRST 25% + Toronto MNRST 10% = 35%. NOTE: federal ban on non-Canadians buying EXISTING homes in CMAs proposed to run to 1 Jan 2029 (Budget 2026).")
arow(14, "nrst", "Non-resident taxes ($)", "=B5*B13", CUR, "= Price x NRST %", False)
arow(15, "closing", "Total acquisition costs ($)", "=B10+B11+B12+B14", CUR, "= Ontario LTT + Toronto MLTT + legal/other + non-resident taxes", False)
arow(16, "equity0", "TOTAL INITIAL EQUITY (Year 0 outflow)", "=B7+B15", CUR, "= Down payment + acquisition costs", False)
A["A16"].font = f_bold; A["B16"].font = f_bold

section(A, 18, "2. FINANCING", 1, 7)
arow(19, "r1", "Mortgage rate, initial term (annual nominal)", 0.06, PCT2, "Input provided (6%). Context: best insured 5-yr fixed ~4.44% (Nov 2026); uninsured rental financing prices higher. 6% is a prudent, slightly conservative assumption.", key_fill=True)
arow(20, "spread", "Rate change at renewal (+/- vs initial rate)", 0.0, PCT2, "Renewal-risk lever. Canadian mortgages renew every 1-5 yrs; set e.g. +1.00% to stress a higher-rate renewal in Year 6.")
arow(21, "r2", "Mortgage rate after renewal", "=B19+B20", PCT2, "= Initial rate + renewal change", False)
arow(22, "amort", "Amortization (years)", 30, NUM, "Input provided. 30-yr amortization permitted on uninsured mortgages.", key_fill=True)
arow(23, "term", "Initial term (years)", 5, NUM, "Standard 5-year fixed term. Rate resets to row 21 after this year.")
arow(24, "comp", "Compounding (1 = Canadian semi-annual, 0 = monthly)", 1, NUM, "Canadian fixed-rate mortgages compound semi-annually by law (Interest Act). Set 0 for monthly compounding (US-style).")
arow(25, "rm1", "Effective monthly rate, initial term", "=IF(B24=1,(1+B19/2)^(1/6)-1,B19/12)", '0.00000%', "= (1 + r/2)^(1/6) - 1 if semi-annual, else r/12", False)
arow(26, "rm2", "Effective monthly rate, after renewal", "=IF(B24=1,(1+B21/2)^(1/6)-1,B21/12)", '0.00000%', "Same conversion on renewal rate", False)
arow(27, "pmt1", "Monthly mortgage payment, initial term", "=PMT(B25,B22*12,-B8)", CUR2, "= PMT(monthly rate, amortization x 12, -loan)", False)
arow(28, "bal_term", "Loan balance at end of initial term", "=-FV(B25,B23*12,-B27,B8)", CUR, "= -FV(monthly rate, term x 12, -payment, loan)", False)
arow(29, "pmt2", "Monthly mortgage payment after renewal", "=PMT(B26,(B22-B23)*12,-B28)", CUR2, "= PMT(renewal monthly rate, remaining amortization x 12, -balance at renewal)", False)

section(A, 31, "3. OPERATIONS", 1, 7)
arow(32, "rent", "Monthly rent, Year 1 ($)", 4000, CUR, "Input provided. Context: TRREB Q4-2025 avg 3-bed condo lease $3,777/mo; $4,000 implies a large 2-bed+den/3-bed unit in a prime building. Verify with comparable leases.", key_fill=True)
arow(33, "vac", "Vacancy & credit loss (% of gross rent)", 0.10, PCT, "Input provided (10%). Conservative vs Urbanation GTHA purpose-built vacancy of 5.4% (Q1-2026); also absorbs turnover downtime and leasing incentives.", key_fill=True)
arow(34, "opex_method", "Opex method (1 = % of EGI, 2 = itemized bottom-up)", 1, NUM, "1 follows the brief (25% of EGI). Switch to 2 to run the itemized Toronto cost stack below. See Exec Summary: this choice materially changes returns.")
arow(35, "opex_pct", "Operating expenses (% of effective rental income)", 0.25, PCT, "Input provided (25%). Used when method = 1.", key_fill=True)
put(A, "A36", "Itemized operating costs (used when method = 2):", f_bold)
arow(37, "fee", "   Condo maintenance fee ($/month)", 880, CUR, "Estimate: ~1,100 sf x $0.80/sf. Rule of thumb cited by Property.ca: $0.75-$0.85/sf is reasonable for Toronto.")
arow(38, "ptax", "   Property tax ($/year)", 6200, CUR, "Estimate: Toronto 2025 residential total rate 0.754% x MPAC assessed value (assumed ~$820k; MPAC still uses 2016 valuations). Check the actual tax bill.")
arow(39, "ins", "   Landlord insurance ($/year)", 600, CUR, "Estimate.")
arow(40, "rm", "   Repairs, maintenance & reserve ($/year)", 1200, CUR, "Estimate: in-suite appliances, paint, turnover repairs.")
arow(41, "mgmt", "   Leasing/management (% of EGI)", 0.04, PCT, "Estimate: ~half a month's rent per year (leasing fee on 2-year average tenancy).")
arow(42, "opex_g", "   Growth in fixed costs (% per year)", 0.03, PCT, "Condo fees historically rise faster than CPI.")
arow(43, "itemY1", "   Itemized Year-1 opex ($)", "=B37*12+B38+B39+B40+B41*B32*12*(1-B33)", CUR, "= fee x 12 + tax + insurance + R&M + mgmt% x Year-1 EGI", False)
arow(44, "itemY1pct", "   Itemized Year-1 opex as % of EGI", "=B43/(B32*12*(1-B33))", PCT, "Compare with the 25% brief assumption.", False)

section(A, 46, "4. EXIT & RETURN HURDLE", 1, 7)
arow(47, "hold", "Holding period (years, 1-10)", 10, NUM, "Input provided (10). Model grid supports exit in any year 1-10.", key_fill=True)
arow(48, "sell", "Selling costs (% of sale price)", 0.05, PCT, "Estimate: realtor commission (~4% + HST) plus legal/discharge.")
arow(49, "hurdle", "Hurdle / discount rate (levered equity)", 0.07, PCT, "Benchmark: ~4.5% risk-free-ish GIC/bond alternative + illiquidity & leverage premium. Adjust to your cost of capital.")
arow(50, "scen", "ACTIVE SCENARIO (Bear / Base / Bull)", "Base", None, "Drop-down. Drives the Model and Amortization tabs. Dashboard always shows all three.", key_fill=True)
A["B50"].alignment = center
dv = DataValidation(type="list", formula1='"Bear,Base,Bull"', allow_blank=False)
A.add_data_validation(dv); dv.add("B50")

section(A, 52, "5. APPRECIATION & RENT SCENARIOS (research-justified; see Research tab)", 1, 7)
hdrs = ["Driver", "Bear", "Base", "Bull", "ACTIVE"]
for i, h in enumerate(hdrs):
    c = A.cell(row=53, column=1 + i, value=h); c.font = f_bold; c.fill = fill_sec; c.border = box
    if i: c.alignment = center
A.cell(row=53, column=7, value="Justification (summary)").font = f_bold
A.cell(row=53, column=7).fill = fill_sec

scen_rows = [
    (54, "app1", "Price appreciation, Year 1 (2027)", [-0.07, -0.02, 0.00], PCT,
     "TD: GTA condo prices fall a further 2-3% in 2027 (Q4/Q4), trough late 2027. RBC: condo declines 'possibly into 2027'. Bull assumes trough already in (Oct-2026 m/m firming)."),
    (55, "app2", "Price appreciation, Year 2 (2028)", [-0.04, 0.025, 0.04], PCT,
     "TD: prices 'trend higher in earnest' in 2028. CMHC baseline: +14% off trough over ~2 yrs. Bear = 1990s-style drawn-out slump (no 2028 recovery)."),
    (56, "app3", "Price appreciation, Years 3-10 (2029-2036)", [0.01, 0.035, 0.05], PCT,
     "TD long-run ~3%/yr (income growth). +0.5% for supply cliff (Urbanation: near-zero completions by 2029, launches at 35-yr low). Bull ~ 2011-2025 TRREB condo CAGR (4.8%). Bear ~ half of inflation (real decline)."),
    (57, "rg2", "Rent growth, Year 2", [-0.02, 0.015, 0.03], PCT,
     "Urbanation: condo rent declines narrowed to -1.3% y/y (Q2-26); 'rents have likely found their floor'. Year-1 rent fixed at $4,000 per brief."),
    (58, "rg3", "Rent growth, Years 3-10", [0.015, 0.025, 0.035], PCT,
     "Base ~ CPI+0.5% as completions dry up and PR transitions (380k/yr + up to 200k TR-to-PR) rebuild demand. Bear: weak population growth (TR cap <5% of pop.)."),
]
for r, key, label, vals, fmt, note in scen_rows:
    put(A, f"A{r}", label)
    for j, v in enumerate(vals):
        c = A.cell(row=r, column=2 + j, value=v); c.font = f_in; c.fill = fill_in; c.number_format = fmt; c.border = box
    c = A.cell(row=r, column=6 - 1 + 0, value=None)
    act = A.cell(row=r, column=5, value=f"=INDEX(B{r}:D{r},MATCH($B$50,$B$53:$D$53,0))")
    act.font = f_bold; act.number_format = fmt; act.border = box; act.fill = fill_kpi
    put(A, f"G{r}", note, f_note)
    AS[key] = f"Assumptions!$E${r}"
    for j, s in enumerate(["bear", "base", "bull"]):
        AS[f"{key}_{s}"] = f"Assumptions!${CL(2+j)}${r}"
put(A, "A59", "Implied 10-year price CAGR")
for j in range(4):
    col = CL(2 + j)
    c = A.cell(row=59, column=2 + j, value=f"=((1+{col}54)*(1+{col}55)*(1+{col}56)^8)^(1/10)-1")
    c.number_format = PCT2; c.font = f_bold; c.border = box
put(A, "G59", "= [(1+Y1) x (1+Y2) x (1+Y3-10)^8]^(1/10) - 1. Compare: TRREB GTA condo avg Q4-2011 $336,748 to Q4-2025 $652,945 = 4.8%/yr (includes 2016-22 boom).", f_note)
put(A, "A60", "Implied Year-10 value ($)")
for j in range(4):
    col = CL(2 + j)
    c = A.cell(row=60, column=2 + j, value=f"=$B$5*(1+{col}54)*(1+{col}55)*(1+{col}56)^8")
    c.number_format = CUR; c.border = box
A.freeze_panes = "B4"

# =====================================================================
# MODEL
# =====================================================================
M = wb.create_sheet("Model")
style_ws(M)
M.column_dimensions["A"].width = 40
M.column_dimensions["B"].width = 52
for i in range(3, 14):
    M.column_dimensions[CL(i)].width = 13
put(M, "A1", "10-Year Investment Model (active scenario)", f_title)
M["A2"] = '="Scenario: "&Assumptions!$B$50&"  |  Price "&TEXT(Assumptions!$B$5,"$#,##0")&"  |  Rate "&TEXT(Assumptions!$B$19,"0.00%")&"  |  Hold "&Assumptions!$B$47&" yrs"'
M["A2"].font = f_sub
YC = [CL(i) for i in range(3, 14)]  # C..M => year 0..10
Y1 = YC[1:]

def mrow(r, label, logic, f0, fn, fmt=CUR, bold=False, f1=None):
    """f0: formula for year 0 col (or None); fn: lambda col,prev -> formula for years 1..10; f1 optional override for year 1."""
    put(M, f"A{r}", label, f_bold if bold else f_base)
    put(M, f"B{r}", logic, f_note)
    if f0 is not None:
        c = M[f"C{r}"]; c.value = f0; c.number_format = fmt; c.font = f_bold if bold else f_base
    for k, col in enumerate(Y1):
        prev = YC[k]
        v = f1(col, prev) if (f1 and k == 0) else fn(col, prev)
        c = M[f"{col}{r}"]; c.value = v; c.number_format = fmt
        c.font = f_bold if bold else f_base
        if bold: c.border = topline

def msec(r, text):
    for c in range(1, 14):
        M.cell(row=r, column=c).fill = fill_sec
    M.cell(row=r, column=1, value=text).font = f_bold

# header rows
for c in range(1, 14):
    M.cell(row=4, column=c).fill = fill_hdr
put(M, "A4", "Line item", f_hdr); put(M, "B4", "Formula logic", f_hdr)
for k, col in enumerate(YC):
    c = M[f"{col}4"]; c.value = f"Year {k}"; c.font = f_hdr; c.alignment = center
put(M, "A5", "Year index"); put(M, "B5", "t", f_note)
put(M, "A6", "Calendar year"); put(M, "B6", "Purchase at end-2026; Year 1 = 2027", f_note)
put(M, "A7", "Held flag (1 = owned during year)"); put(M, "B7", "= IF(t <= Holding period, 1, 0)", f_note)
for k, col in enumerate(YC):
    M[f"{col}5"] = k; M[f"{col}5"].font = f_base; M[f"{col}5"].alignment = center
    M[f"{col}6"] = 2026 + k; M[f"{col}6"].number_format = YR; M[f"{col}6"].alignment = center; M[f"{col}6"].font = f_base
    if k:
        M[f"{col}7"] = f"=IF({col}5<={AS['hold']},1,0)"; M[f"{col}7"].font = f_base; M[f"{col}7"].alignment = center

msec(9, "PROPERTY VALUE")
mrow(10, "Appreciation rate", "Y1 / Y2 / Y3-10 rate of active scenario", None,
     lambda c, p: f"=IF({c}5=1,{AS['app1']},IF({c}5=2,{AS['app2']},{AS['app3']}))", PCT)
mrow(11, "Property value (end of year)", "= Prior value x (1 + appreciation)", f"={AS['price']}",
     lambda c, p: f"={p}11*(1+{c}10)")
mrow(12, "Cumulative appreciation ($)", "= Value - Purchase price", None,
     lambda c, p: f"={c}11-{AS['price']}")

msec(14, "RENTAL INCOME")
mrow(15, "Rent growth", "Yr1 = given rent; Yr2 / Yr3+ growth from scenario", None,
     lambda c, p: f"=IF({c}5=2,{AS['rg2']},{AS['rg3']})", PCT, f1=lambda c, p: "=0")
mrow(16, "Monthly rent", "= Prior monthly rent x (1 + rent growth)", None,
     lambda c, p: f"={p}16*(1+{c}15)", CUR, f1=lambda c, p: f"={AS['rent']}")
mrow(17, "Gross potential rent (annual)", "= Monthly rent x 12 x Held flag", None,
     lambda c, p: f"={c}16*12*{c}7")
mrow(18, "Less: vacancy & credit loss", "= -Gross rent x Vacancy %", None,
     lambda c, p: f"=-{c}17*{AS['vac']}")
mrow(19, "Effective rental income (EGI)", "= Gross rent + vacancy loss", None,
     lambda c, p: f"={c}17+{c}18", bold=True)

msec(21, "OPERATING EXPENSES & NOI")
mrow(22, "Operating expenses", "Method 1: EGI x Opex %. Method 2: fixed costs x (1+g)^(t-1) + Mgmt% x EGI", None,
     lambda c, p: (f"=-IF({AS['opex_method']}=1,{c}19*{AS['opex_pct']},"
                   f"(({AS['fee']}*12+{AS['ptax']}+{AS['ins']}+{AS['rm']})*(1+{AS['opex_g']})^({c}5-1)+{AS['mgmt']}*{c}19)*{c}7)"))
mrow(23, "Opex as % of EGI", "= -Opex / EGI", None,
     lambda c, p: f"=IFERROR(-{c}22/{c}19,0)", PCT)
mrow(24, "Net Operating Income (NOI)", "= EGI + Opex (opex shown negative)", None,
     lambda c, p: f"={c}19+{c}22", bold=True)

msec(26, "DEBT SERVICE (annual summary of monthly amortization)")
mrow(27, "Mortgage rate in year", "= Initial rate if t <= term, else renewal rate", None,
     lambda c, p: f"=IF({c}5<={AS['term']},{AS['r1']},{AS['r2']})", PCT2)
mrow(28, "Opening loan balance", "= Prior year closing balance", None,
     lambda c, p: f"={p}33")
mrow(29, "Monthly payment", "= Initial-term PMT, or re-amortized PMT after renewal", None,
     lambda c, p: f"=IF({c}5<={AS['term']},{AS['pmt1']},{AS['pmt2']})", CUR2)
mrow(30, "Interest paid", "= Total payments - principal repaid", None,
     lambda c, p: f"={c}29*12-{c}31")
mrow(31, "Principal repaid", "= Opening balance - closing balance", None,
     lambda c, p: f"={c}28-{c}33")
mrow(32, "Total debt service (if held)", "= -(Monthly payment x 12) x Held flag", None,
     lambda c, p: f"=-{c}29*12*{c}7", bold=True)
mrow(33, "Closing loan balance", "= -FV(monthly rate in year, 12, -payment, opening balance)", f"={AS['loan']}",
     lambda c, p: f"=-FV(IF({c}5<={AS['term']},{AS['rm1']},{AS['rm2']}),12,-{c}29,{c}28)")

msec(35, "CASH FLOW")
mrow(36, "Net Operating Income", "= NOI", None, lambda c, p: f"={c}24")
mrow(37, "Less: debt service", "= Total debt service", None, lambda c, p: f"={c}32")
mrow(38, "Annual before-tax cash flow", "= NOI - debt service", None, lambda c, p: f"={c}36+{c}37", bold=True)
mrow(39, "Cumulative operating cash flow", "= Prior cumulative + annual cash flow", 0, lambda c, p: f"={p}39+{c}38")
mrow(40, "Debt service coverage ratio (DSCR)", "= NOI / debt service", None,
     lambda c, p: f"=IFERROR({c}36/-{c}37,0)", MULT)

msec(42, "EQUITY BUILD-UP")
mrow(43, "Property value", "= Property value", f"=C11", lambda c, p: f"={c}11")
mrow(44, "Less: loan balance", "= -Closing balance", f"=-C33", lambda c, p: f"=-{c}33")
mrow(45, "Total equity (value - loan)", "= Value - loan balance", f"=C43+C44", lambda c, p: f"={c}43+{c}44", bold=True)
mrow(46, "  of which: original down payment", "= Down payment", f"={AS['dp']}", lambda c, p: f"={AS['dp']}")
mrow(47, "  of which: cumulative principal paydown", "= Original loan - closing balance", 0, lambda c, p: f"={AS['loan']}-{c}33")
mrow(48, "  of which: cumulative appreciation", "= Value - purchase price", 0, lambda c, p: f"={c}11-{AS['price']}")
mrow(49, "Check (should be 0)", "= Equity - (down + paydown + appreciation)", f"=ROUND(C45-C46-C47-C48,2)", lambda c, p: f"=ROUND({c}45-{c}46-{c}47-{c}48,2)", NUM)

msec(51, "EXIT (sale in holding-period year)")
mrow(52, "Gross sale price", "= Value if t = Hold, else 0", None, lambda c, p: f"=IF({c}5={AS['hold']},{c}11,0)")
mrow(53, "Less: selling costs", "= -Sale price x Selling cost %", None, lambda c, p: f"=-{c}52*{AS['sell']}")
mrow(54, "Less: mortgage payout", "= -Closing balance if t = Hold", None, lambda c, p: f"=-IF({c}5={AS['hold']},{c}33,0)")
mrow(55, "Net sale proceeds", "= Sale - costs - payout", None, lambda c, p: f"=SUM({c}52:{c}54)", bold=True)

msec(57, "LEVERED EQUITY CASH FLOWS")
mrow(58, "Equity cash flow (for IRR)", "Yr0 = -(down + closing costs); Yr t = cash flow + net sale proceeds", f"=-{AS['equity0']}",
     lambda c, p: f"={c}38+{c}55", bold=True)
mrow(59, "Cumulative net position", "= Prior + equity cash flow (cash-in-hand view)", "=C58", lambda c, p: f"={p}59+{c}58")

mrow(60, "Unlevered cash flow (all-cash basis)", "Yr0 = -(price + closing); Yr t = NOI + net sale before debt", f"=-({AS['price']}+{AS['closing']})",
     lambda c, p: f"={c}24+{c}52*(1-{AS['sell']})")
msec(61, "RETURN METRICS")
MET = {}
def met(r, key, label, formula, fmt, logic):
    put(M, f"A{r}", label, f_bold)
    c = put(M, f"C{r}", formula, f_bold, fmt, border=box); c.fill = fill_kpi
    put(M, f"D{r}", logic, f_note)
    MET[key] = f"Model!$C${r}"
met(62, "irr", "Levered IRR", "=IFERROR(IRR(C58:M58,IF(SUM(C58:M58)<0,-0.2,0.05)),\"n/m\")", PCT2, "= IRR(Year 0 ... Year 10 equity cash flows)")
met(63, "npv", "NPV at hurdle rate", f"=C58+NPV({AS['hurdle']},D58:M58)", CUR, "= Yr0 + NPV(hurdle, Yr1..Yr10)")
met(64, "invested", "Total cash invested (initial + negative cash flows)", '=-SUMIF(C58:M58,"<0")', CUR, "= -SUMIF(equity cash flows < 0)")
met(65, "returned", "Total cash returned", '=SUMIF(C58:M58,">0")', CUR, "= SUMIF(equity cash flows > 0)")
met(66, "profit", "Net profit (total return, $)", "=SUM(C58:M58)", CUR, "= Sum of all equity cash flows")
met(67, "totret", "Total return on cash invested", "=IFERROR(C66/C64,0)", PCT, "= Net profit / cash invested")
met(68, "em", "Equity multiple", "=IFERROR(C65/C64,0)", MULT, "= Cash returned / cash invested")
met(69, "cumcf", "Cumulative operating cash flow over hold", f"=INDEX(D39:M39,{AS['hold']})", CUR, "Sum of annual NOI less debt service")
met(70, "eq_exit", "Equity at exit (value - loan, before selling costs)", f"=INDEX(D45:M45,{AS['hold']})", CUR, "")
met(71, "nsp", "Net sale proceeds at exit", "=SUM(D55:M55)", CUR, "")
met(72, "cap", "Year-1 cap rate (NOI / price)", f"=D24/{AS['price']}", PCT2, "Unlevered yield")
met(73, "coc", "Year-1 cash-on-cash", f"=D38/{AS['equity0']}", PCT2, "= Yr1 cash flow / initial equity")
met(74, "dscr", "Year-1 DSCR", "=D40", MULT, "Lenders typically want >= 1.10-1.20x on rentals")
met(75, "be_rent", "Break-even monthly rent (Year 1, cash flow = 0)",
    f"=IF({AS['opex_method']}=1,-D32/(12*(1-{AS['vac']})*(1-{AS['opex_pct']})),(-D32+{AS['fee']}*12+{AS['ptax']}+{AS['ins']}+{AS['rm']})/(12*(1-{AS['vac']})*(1-{AS['mgmt']})))",
    CUR, "Rent needed to cover opex + mortgage at the given vacancy")
met(76, "req_val_h", "Exit value required to earn hurdle IRR",
    f"=((-(C58*(1+{AS['hurdle']})^{AS['hold']}+SUMPRODUCT(D38:M38,(1+{AS['hurdle']})^({AS['hold']}-D5:M5),D7:M7)))+INDEX(D33:M33,{AS['hold']}))/(1-{AS['sell']})",
    CUR, "Closed-form: future value of all outflows at hurdle + loan payout, grossed up for selling costs")
met(77, "req_cagr_h", "Implied annual appreciation needed for hurdle IRR", f"=(C76/{AS['price']})^(1/{AS['hold']})-1", PCT2, "= (Required value / price)^(1/hold) - 1")
met(78, "req_val_0", "Exit value required to break even (IRR = 0%)",
    f"=((-(C58+SUMPRODUCT(D38:M38,D7:M7)))+INDEX(D33:M33,{AS['hold']}))/(1-{AS['sell']})", CUR, "Recover every dollar invested, zero return")
met(79, "req_cagr_0", "Implied annual appreciation needed to break even", f"=(C78/{AS['price']})^(1/{AS['hold']})-1", PCT2, "")
met(80, "uirr", "Unlevered IRR (property-level return)", "=IFERROR(IRR(C60:M60,0.03),\"n/m\")", PCT2, "Return with no mortgage. Compare with the mortgage rate.")
met(81, "spread", "Leverage spread (unlevered IRR - mortgage rate)", f"=IFERROR(C80-{AS['r1']},0)", PCT2, "Negative = borrowing destroys value (negative leverage)")
M.freeze_panes = "C5"

# =====================================================================
# AMORTIZATION (annual, full 30 yrs)
# =====================================================================
AM = wb.create_sheet("Amortization")
style_ws(AM)
put(AM, "A1", "Mortgage Amortization Schedule (annual, full amortization)", f_title)
put(AM, "A2", "Monthly payments aggregated to annual totals. Canadian semi-annual compounding per Assumptions!B24. Rate resets after initial term.", f_sub)
heads = ["Year", "Calendar", "Rate", "Opening balance", "Monthly payment", "Annual payments", "Interest", "Principal", "Closing balance", "Cum. principal", "Cum. interest", "In hold?"]
for i, h in enumerate(heads):
    c = AM.cell(row=4, column=1 + i, value=h); c.font = f_hdr; c.fill = fill_hdr; c.alignment = center
    AM.column_dimensions[CL(1 + i)].width = 15
for y in range(1, 31):
    r = 4 + y
    AM[f"A{r}"] = y; AM[f"B{r}"] = 2026 + y
    AM[f"C{r}"] = f"=IF(A{r}<={AS['term']},{AS['r1']},{AS['r2']})"
    AM[f"D{r}"] = f"={AS['loan']}" if y == 1 else f"=I{r-1}"
    AM[f"E{r}"] = f"=IF(A{r}<={AS['term']},{AS['pmt1']},{AS['pmt2']})"
    AM[f"F{r}"] = f"=E{r}*12"
    AM[f"I{r}"] = f"=MAX(0,-FV(IF(A{r}<={AS['term']},{AS['rm1']},{AS['rm2']}),12,-E{r},D{r}))"
    AM[f"H{r}"] = f"=D{r}-I{r}"
    AM[f"G{r}"] = f"=F{r}-H{r}"
    AM[f"J{r}"] = f"=H{r}" if y == 1 else f"=J{r-1}+H{r}"
    AM[f"K{r}"] = f"=G{r}" if y == 1 else f"=K{r-1}+G{r}"
    AM[f"L{r}"] = f'=IF(A{r}<={AS["hold"]},"Yes","")'
    for col, fmt in zip("ABCDEFGHIJKL", [NUM, YR, PCT2, CUR, CUR2, CUR, CUR, CUR, CUR, CUR, CUR, None]):
        c = AM[f"{col}{r}"]; c.font = f_base; c.border = box
        if fmt: c.number_format = fmt
        if col in "ABL": c.alignment = center
put(AM, "A36", "Totals (30 years)", f_bold)
for col in "FGH":
    c = put(AM, f"{col}36", f"=SUM({col}5:{col}34)", f_bold, CUR)
put(AM, "A37", "Totals (holding period)", f_bold)
for col in "FGH":
    put(AM, f"{col}37", f'=SUMIF($L$5:$L$34,"Yes",{col}5:{col}34)', f_bold, CUR)
AM.conditional_formatting.add("A5:L34", CellIsRule(operator="equal", formula=['"Yes"'], fill=PatternFill("solid", fgColor="E2EFDA")))
AM.freeze_panes = "A5"

# =====================================================================
# SENSITIVITY (axis inputs) + SENS_CALC (engine)
# =====================================================================
S = wb.create_sheet("Sensitivity")
SC = wb.create_sheet("Sens_Calc")
style_ws(S); style_ws(SC)
S.column_dimensions["A"].width = 34
for i in range(2, 12):
    S.column_dimensions[CL(i)].width = 12
put(S, "A1", "Sensitivity Analysis: Interest Rate x Appreciation / Depreciation", f_title)
put(S, "A2", "Flat appreciation applied every year (overrides scenario path). Both mortgage terms set to the tested rate. All other inputs from Assumptions. Blue axis values are editable.", f_sub)

rates = [0.05, 0.055, 0.06, 0.065, 0.07]
apps = [-0.02, -0.01, 0.0, 0.01, 0.02, 0.03, 0.04, 0.05]
opexs = [0.25, 0.30, 0.35, 0.40, 0.45]

# engine layout
sc_heads = ["Case", "Mortgage rate", "Appreciation (flat)", "Opex % (blank = model)", "Monthly rate", "Monthly pmt", "Annual debt service"] + \
           [f"CF Yr{t}" for t in range(1, 11)] + ["Loan bal @ exit", "Value @ exit", "Net sale proceeds"] + \
           [f"Equity CF Yr{t}" for t in range(0, 11)] + ["IRR", "Equity @ exit", "Net profit", "Yr1 cash flow"]
for i, h in enumerate(sc_heads):
    c = SC.cell(row=3, column=1 + i, value=h); c.font = f_hdr; c.fill = fill_hdr; c.alignment = Alignment(wrap_text=True, horizontal="center")
    SC.column_dimensions[CL(1 + i)].width = 12
put(SC, "A1", "Sensitivity engine: one full 10-year levered cash-flow run per row (feeds the Sensitivity tab). Do not edit.", f_bold)
SC.row_dimensions[3].height = 40
# column indices
cCF = 8  # H = CF yr1
cBAL, cVAL, cNSP = 18, 19, 20  # R S T
cE0 = 21  # U..AE
cIRR, cEQ, cPROF, cY1 = 32, 33, 34, 35

def sc_row(r, rate_ref, app_ref, opex_ref, label):
    SC.cell(row=r, column=1, value=label)
    SC.cell(row=r, column=2, value=f"={rate_ref}").number_format = PCT2
    SC.cell(row=r, column=3, value=f"={app_ref}").number_format = PCT
    SC.cell(row=r, column=4, value=(f"={opex_ref}" if opex_ref else None)).number_format = PCT
    SC.cell(row=r, column=5, value=f"=IF({AS['comp']}=1,(1+B{r}/2)^(1/6)-1,B{r}/12)").number_format = '0.0000%'
    SC.cell(row=r, column=6, value=f"=PMT(E{r},{AS['amort']}*12,-{AS['loan']})").number_format = CUR2
    SC.cell(row=r, column=7, value=f"=F{r}*12").number_format = CUR
    for t in range(1, 11):
        mc = Y1[t - 1]
        col = CL(cCF + t - 1)
        noi = f"IF($D{r}=\"\",Model!{mc}$24,Model!{mc}$19*(1-$D{r}))"
        SC[f"{col}{r}"] = f"=({noi}-$G{r})*Model!{mc}$7"
        SC[f"{col}{r}"].number_format = CUR
    SC.cell(row=r, column=cBAL, value=f"=-FV(E{r},{AS['hold']}*12,-F{r},{AS['loan']})").number_format = CUR
    SC.cell(row=r, column=cVAL, value=f"={AS['price']}*(1+C{r})^{AS['hold']}").number_format = CUR
    SC.cell(row=r, column=cNSP, value=f"={CL(cVAL)}{r}*(1-{AS['sell']})-{CL(cBAL)}{r}").number_format = CUR
    SC.cell(row=r, column=cE0, value=f"=-{AS['equity0']}").number_format = CUR
    for t in range(1, 11):
        col = CL(cE0 + t)
        cf = CL(cCF + t - 1)
        SC[f"{col}{r}"] = f"={cf}{r}+IF({t}={AS['hold']},{CL(cNSP)}{r},0)"
        SC[f"{col}{r}"].number_format = CUR
    e0, e10 = CL(cE0), CL(cE0 + 10)
    SC.cell(row=r, column=cIRR, value=f"=IFERROR(IRR({e0}{r}:{e10}{r},IF(SUM({e0}{r}:{e10}{r})<0,-0.2,0.05)),\"n/m\")").number_format = PCT2
    SC.cell(row=r, column=cEQ, value=f"={CL(cVAL)}{r}-{CL(cBAL)}{r}").number_format = CUR
    SC.cell(row=r, column=cPROF, value=f"=SUM({e0}{r}:{e10}{r})").number_format = CUR
    SC.cell(row=r, column=cY1, value=f"=H{r}").number_format = CUR
    for c in range(1, cY1 + 1):
        SC.cell(row=r, column=c).font = f_base

# Sensitivity axis cells
def grid(top, title, subtitle, row_vals, row_label, row_fmt, metric_col, metric_fmt, block_start):
    """Writes a 5 x 8 grid with axis inputs; engine rows block_start.. block_start+39"""
    put(S, f"A{top}", title, Font(name=F, size=11, bold=True, color=NAVY))
    put(S, f"A{top+1}", subtitle, f_note)
    put(S, f"A{top+2}", f"{row_label} ↓ / Appreciation →", f_bold)
    S[f"A{top+2}"].fill = fill_sec
    for j, a in enumerate(apps):
        c = S.cell(row=top + 2, column=2 + j, value=a); c.font = f_inb; c.number_format = '+0.0%;-0.0%;0.0%'; c.alignment = center; c.fill = fill_sec; c.border = box
    refs = []
    for i, rv in enumerate(row_vals):
        rr = top + 3 + i
        c = S.cell(row=rr, column=1, value=rv); c.font = f_inb; c.number_format = row_fmt; c.alignment = center; c.fill = fill_sec; c.border = box
        for j in range(len(apps)):
            er = block_start + i * len(apps) + j
            refs.append((rr, j, er))
            c = S.cell(row=rr, column=2 + j, value=f"=Sens_Calc!{CL(metric_col)}{er}")
            c.number_format = metric_fmt; c.alignment = center; c.border = box; c.font = f_base
    rng = f"B{top+3}:{CL(1+len(apps))}{top+2+len(row_vals)}"
    return rng, refs

ENG1 = 5   # rate x app (model opex)
ENG2 = ENG1 + 40 + 2  # opex x app (base rate)
rng1, refs1 = grid(4, "Table 1. Levered IRR: mortgage rate vs annual appreciation",
                   "Red = negative IRR (capital loss). Amber = positive but below hurdle. Green = clears hurdle (Assumptions!B49).",
                   rates, "Mortgage rate", '0.0%', cIRR, PCT, ENG1)
rng2, refs2 = grid(14, "Table 2. Equity at exit (value - loan balance, before selling costs): mortgage rate vs appreciation",
                   "Compare with total initial equity on the Dashboard. Shows how much equity the 10-year hold actually builds.",
                   rates, "Mortgage rate", '0.0%', cEQ, CUR, ENG1)
rng3, refs3 = grid(24, "Table 3. Net profit over hold ($, all equity cash flows summed): mortgage rate vs appreciation",
                   "Negative = investor loses money in nominal dollars after funding 10 years of negative cash flow.",
                   rates, "Mortgage rate", '0.0%', cPROF, CUR, ENG1)
rng4, refs4 = grid(34, "Table 4. Levered IRR: operating-expense ratio vs appreciation (at Assumptions mortgage rate)",
                   "Stress test of the 25%-of-EGI opex assumption. A realistic itemized Toronto cost stack runs ~40-45% (see Assumptions!B44).",
                   opexs, "Opex % of EGI", '0%', cIRR, PCT, ENG2)
# Year-1 cash flow by rate (1D)
put(S, "A44", "Table 5. Year-1 before-tax cash flow by mortgage rate (monthly and annual)", Font(name=F, size=11, bold=True, color=NAVY))
put(S, "A45", "Mortgage rate", f_bold); put(S, "A46", "Annual cash flow", f_bold); put(S, "A47", "Monthly cash flow", f_bold); put(S, "A48", "Year-1 DSCR", f_bold)
for i, rv in enumerate(rates):
    col = CL(2 + i)
    er = ENG1 + i * len(apps)
    S[f"{col}45"] = f"={CL(1)}{7+i}"; S[f"{col}45"].number_format = '0.0%'; S[f"{col}45"].font = f_bold; S[f"{col}45"].alignment = center
    S[f"{col}46"] = f"=Sens_Calc!{CL(cY1)}{er}"; S[f"{col}46"].number_format = CUR
    S[f"{col}47"] = f"={col}46/12"; S[f"{col}47"].number_format = CUR
    S[f"{col}48"] = f"=IFERROR(Model!$D$24/Sens_Calc!G{er},0)"; S[f"{col}48"].number_format = MULT
    for rr in (45, 46, 47, 48):
        S[f"{col}{rr}"].border = box; S[f"{col}{rr}"].alignment = center

# engine rows referencing axis
for (rr, j, er) in refs1:
    sc_row(er, f"Sensitivity!$A${rr}", f"Sensitivity!{CL(2+j)}$6", None, "Rate x App")
for (rr, j, er) in refs4:
    sc_row(er, AS['r1'], f"Sensitivity!{CL(2+j)}$36", f"Sensitivity!$A${rr}", "Opex x App")
put(SC, f"A{ENG2-1}", "Block 2: Opex ratio x appreciation (at Assumptions rate)", f_bold)
put(SC, f"A{ENG1-1}", "Block 1: Mortgage rate x appreciation (model opex)", f_bold)
SC.freeze_panes = "B4"

# conditional formats
red_fill = PatternFill("solid", fgColor="F8CBAD")
amber_fill = PatternFill("solid", fgColor="FFE699")
green_fill = PatternFill("solid", fgColor="C6EFCE")
for rng in (rng1, rng4):
    S.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], fill=red_fill, font=Font(name=F, color="9C0006", bold=True)))
    S.conditional_formatting.add(rng, CellIsRule(operator="between", formula=["0", f"{AS['hurdle']}-0.000001"], fill=amber_fill))
    S.conditional_formatting.add(rng, CellIsRule(operator="greaterThanOrEqual", formula=[AS['hurdle']], fill=green_fill))
S.conditional_formatting.add(rng2, ColorScaleRule(start_type="min", start_color="F8CBAD", mid_type="percentile", mid_value=50, mid_color="FFFFFF", end_type="max", end_color="C6EFCE"))
S.conditional_formatting.add(rng3, CellIsRule(operator="lessThan", formula=["0"], fill=red_fill, font=Font(name=F, color="9C0006", bold=True)))
S.conditional_formatting.add(rng3, CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=green_fill))
S.conditional_formatting.add("B46:F47", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))
put(S, "A50", "Reading the tables: the base case (6.0%, ~3% appreciation) sits in the amber/red band. Every cell left of +2% at 6% loses money or barely breaks even, which is the downside the investor must underwrite.", f_note)
S.freeze_panes = "B4"

# =====================================================================
# SCENARIO_CALC: three parallel runs (Bear / Base / Bull)
# =====================================================================
SN = wb.create_sheet("Scenario_Calc")
style_ws(SN)
SN.column_dimensions["A"].width = 34
for i in range(2, 14):
    SN.column_dimensions[CL(i)].width = 13
put(SN, "A1", "Scenario engine: Bear / Base / Bull run side by side (debt and operating inputs shared with Model)", f_bold)
SCN = {}
start = 3
for s_i, s in enumerate(["bear", "base", "bull"]):
    top = start + s_i * 16
    for c in range(1, 14):
        SN.cell(row=top, column=c).fill = fill_hdr
    SN.cell(row=top, column=1, value=f"{s.upper()} CASE").font = f_hdr
    for k, col in enumerate(YC):
        c = SN[f"{col}{top}"]; c.value = f"Year {k}"; c.font = f_hdr; c.alignment = center
    lab = ["Appreciation", "Property value", "Monthly rent", "EGI", "Opex", "NOI", "Debt service", "Cash flow", "Cumulative cash flow",
           "Loan balance", "Equity (value - loan)", "Net sale proceeds", "Equity cash flow (IRR)"]
    R = {n: top + 1 + i for i, n in enumerate(lab)}
    for n, rr in R.items():
        SN[f"A{rr}"] = n; SN[f"A{rr}"].font = f_base
    SN[f"C{R['Property value']}"] = f"={AS['price']}"
    SN[f"C{R['Cumulative cash flow']}"] = 0
    SN[f"C{R['Loan balance']}"] = f"={AS['loan']}"
    SN[f"C{R['Equity (value - loan)']}"] = f"=C{R['Property value']}-C{R['Loan balance']}"
    SN[f"C{R['Equity cash flow (IRR)']}"] = f"=-{AS['equity0']}"
    for k, col in enumerate(Y1):
        p = YC[k]
        SN[f"{col}{R['Appreciation']}"] = f"=IF(Model!{col}$5=1,{AS['app1_'+s]},IF(Model!{col}$5=2,{AS['app2_'+s]},{AS['app3_'+s]}))"
        SN[f"{col}{R['Property value']}"] = f"={p}{R['Property value']}*(1+{col}{R['Appreciation']})"
        if k == 0:
            SN[f"{col}{R['Monthly rent']}"] = f"={AS['rent']}"
        else:
            SN[f"{col}{R['Monthly rent']}"] = f"={p}{R['Monthly rent']}*(1+IF(Model!{col}$5=2,{AS['rg2_'+s]},{AS['rg3_'+s]}))"
        SN[f"{col}{R['EGI']}"] = f"={col}{R['Monthly rent']}*12*(1-{AS['vac']})*Model!{col}$7"
        SN[f"{col}{R['Opex']}"] = (f"=-IF({AS['opex_method']}=1,{col}{R['EGI']}*{AS['opex_pct']},"
                                   f"(({AS['fee']}*12+{AS['ptax']}+{AS['ins']}+{AS['rm']})*(1+{AS['opex_g']})^(Model!{col}$5-1)+{AS['mgmt']}*{col}{R['EGI']})*Model!{col}$7)")
        SN[f"{col}{R['NOI']}"] = f"={col}{R['EGI']}+{col}{R['Opex']}"
        SN[f"{col}{R['Debt service']}"] = f"=Model!{col}$32"
        SN[f"{col}{R['Cash flow']}"] = f"={col}{R['NOI']}+{col}{R['Debt service']}"
        SN[f"{col}{R['Cumulative cash flow']}"] = f"={p}{R['Cumulative cash flow']}+{col}{R['Cash flow']}"
        SN[f"{col}{R['Loan balance']}"] = f"=Model!{col}$33"
        SN[f"{col}{R['Equity (value - loan)']}"] = f"={col}{R['Property value']}-{col}{R['Loan balance']}"
        SN[f"{col}{R['Net sale proceeds']}"] = f"=IF(Model!{col}$5={AS['hold']},{col}{R['Property value']}*(1-{AS['sell']})-{col}{R['Loan balance']},0)"
        SN[f"{col}{R['Equity cash flow (IRR)']}"] = f"={col}{R['Cash flow']}+{col}{R['Net sale proceeds']}"
    for n, rr in R.items():
        for col in YC:
            c = SN[f"{col}{rr}"]; c.font = f_base
            c.number_format = PCT if n == "Appreciation" else CUR
    SCN[s] = R
    # metrics to the right
    mtop = top + 1
    mets = [
        ("IRR", f"=IFERROR(IRR(C{R['Equity cash flow (IRR)']}:M{R['Equity cash flow (IRR)']},IF(SUM(C{R['Equity cash flow (IRR)']}:M{R['Equity cash flow (IRR)']})<0,-0.2,0.05)),\"n/m\")", PCT2),
        ("NPV @ hurdle", f"=C{R['Equity cash flow (IRR)']}+NPV({AS['hurdle']},D{R['Equity cash flow (IRR)']}:M{R['Equity cash flow (IRR)']})", CUR),
        ("Net profit", f"=SUM(C{R['Equity cash flow (IRR)']}:M{R['Equity cash flow (IRR)']})", CUR),
        ("Cash invested", f'=-SUMIF(C{R["Equity cash flow (IRR)"]}:M{R["Equity cash flow (IRR)"]},"<0")', CUR),
        ("Equity multiple", f'=IFERROR(SUMIF(C{R["Equity cash flow (IRR)"]}:M{R["Equity cash flow (IRR)"]},">0")/O{mtop+3},0)', MULT),
        ("Exit value", f"=INDEX(D{R['Property value']}:M{R['Property value']},{AS['hold']})", CUR),
        ("Equity at exit", f"=INDEX(D{R['Equity (value - loan)']}:M{R['Equity (value - loan)']},{AS['hold']})", CUR),
        ("Cumulative cash flow", f"=INDEX(D{R['Cumulative cash flow']}:M{R['Cumulative cash flow']},{AS['hold']})", CUR),
        ("10-yr price CAGR", f"=(O{mtop+5}/{AS['price']})^(1/{AS['hold']})-1", PCT2),
        ("Net sale proceeds", f"=SUM(D{R['Net sale proceeds']}:M{R['Net sale proceeds']})", CUR),
    ]
    SCN[s + "_m"] = {}
    for i, (n, fml, fmt) in enumerate(mets):
        SN[f"N{mtop+i}"] = n; SN[f"N{mtop+i}"].font = f_bold
        SN[f"O{mtop+i}"] = fml; SN[f"O{mtop+i}"].number_format = fmt; SN[f"O{mtop+i}"].font = f_bold
        SCN[s + "_m"][n] = f"Scenario_Calc!$O${mtop+i}"
SN.column_dimensions["N"].width = 20; SN.column_dimensions["O"].width = 15

# =====================================================================
# DASHBOARD
# =====================================================================
D = wb.create_sheet("Dashboard", 0)
style_ws(D)
D.column_dimensions["A"].width = 2
for col, w in zip("BCDEFGHIJ", [34, 21, 3, 34, 21, 3, 14, 16, 16]):
    D.column_dimensions[col].width = w
put(D, "B1", "Toronto Condo Investment: Summary Dashboard", f_title)
D["B2"] = '="Active scenario: "&Assumptions!$B$50&"   |   CAD "&TEXT(Assumptions!$B$5,"#,##0")&" purchase, "&TEXT(Assumptions!$B$6,"0%")&" down, "&TEXT(Assumptions!$B$19,"0.00%")&" rate, "&Assumptions!$B$22&"-yr amortization, "&Assumptions!$B$47&"-yr hold"'
D["B2"].font = f_sub

def kpi(r, col_l, col_v, label, ref, fmt, note=None):
    put(D, f"{col_l}{r}", label, f_base, fill=fill_kpi, border=box)
    c = put(D, f"{col_v}{r}", f"={ref}", f_bold, fmt, fill=fill_kpi, border=box)
    c.alignment = Alignment(horizontal="right")

for c in range(2, 7):
    D.cell(row=4, column=c).fill = fill_hdr
D["B4"] = "RETURNS (active scenario)"; D["B4"].font = f_hdr
D["E4"] = "CASH FLOW & RISK (active scenario)"; D["E4"].font = f_hdr
kpi(5, "B", "C", "Levered IRR", MET["irr"], PCT2)
kpi(6, "B", "C", "NPV at hurdle rate", MET["npv"], CUR)
kpi(7, "B", "C", "Net profit over hold", MET["profit"], CUR)
kpi(8, "B", "C", "Equity multiple", MET["em"], MULT)
kpi(9, "B", "C", "Total return on cash invested", MET["totret"], PCT)
kpi(10, "B", "C", "Total initial equity (Year 0)", AS["equity0"], CUR)
kpi(11, "B", "C", "Total cash invested (incl. cash shortfalls)", MET["invested"], CUR)
kpi(12, "B", "C", "Equity at exit (value - loan)", MET["eq_exit"], CUR)
kpi(13, "B", "C", "Net sale proceeds", MET["nsp"], CUR)
kpi(5, "E", "F", "Year-1 cap rate (unlevered yield)", MET["cap"], PCT2)
kpi(6, "E", "F", "Year-1 cash-on-cash", MET["coc"], PCT2)
kpi(7, "E", "F", "Year-1 annual cash flow", "Model!$D$38", CUR)
kpi(8, "E", "F", "Year-1 monthly cash flow", "Model!$D$38/12", CUR)
kpi(9, "E", "F", "Cumulative operating cash flow", MET["cumcf"], CUR)
kpi(10, "E", "F", "Year-1 DSCR", MET["dscr"], MULT)
kpi(11, "E", "F", "Break-even monthly rent (Yr 1)", MET["be_rent"], CUR)
kpi(12, "E", "F", "Appreciation needed to break even (p.a.)", MET["req_cagr_0"], PCT2)
kpi(13, "E", "F", "Appreciation needed for hurdle IRR (p.a.)", MET["req_cagr_h"], PCT2)
kpi(14, "B", "C", "Unlevered IRR (all-cash)", MET["uirr"], PCT2)
kpi(14, "E", "F", "Leverage spread (unlevered IRR - rate)", MET["spread"], PCT2)
D.conditional_formatting.add("F14", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))
D.conditional_formatting.add("C5:C9", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))
D.conditional_formatting.add("F6:F9", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))
D.conditional_formatting.add("F10", CellIsRule(operator="lessThan", formula=["1"], font=Font(name=F, color="C00000", bold=True)))

# Scenario comparison
for c in range(2, 7):
    D.cell(row=15, column=c).fill = fill_hdr
D["B15"] = "SCENARIO COMPARISON (always live, independent of drop-down)"; D["B15"].font = f_hdr
hdr = ["Metric", "Bear", "", "Base", "Bull"]
# Use columns B (label) C (Bear) E? Simpler: B label, C bear, E base label? -> use H.. for table instead
D["B15"].value = "SCENARIO COMPARISON (always live, independent of drop-down)"
cols = {"bear": "C", "base": "E", "bull": "F"}
# layout: B label, C Bear, D blank, E Base?? keep clean: use B,C,E,F with headers
put(D, "B16", "Metric", f_bold, fill=fill_sec, border=box)
put(D, "C16", "Bear", f_bold, fill=fill_sec, border=box, align=center)
put(D, "E16", "Base", f_bold, fill=fill_sec, border=box, align=center)
put(D, "F16", "Bull", f_bold, fill=fill_sec, border=box, align=center)
rowsdef = [
    ("Appreciation Yr1 / Yr2 / Yr3-10", None, None),
    ("10-yr price CAGR", "10-yr price CAGR", PCT2),
    ("Exit value", "Exit value", CUR),
    ("Levered IRR", "IRR", PCT2),
    ("NPV at hurdle", "NPV @ hurdle", CUR),
    ("Net profit", "Net profit", CUR),
    ("Equity multiple", "Equity multiple", MULT),
    ("Equity at exit", "Equity at exit", CUR),
    ("Cumulative operating cash flow", "Cumulative cash flow", CUR),
]
for i, (lab, key, fmt) in enumerate(rowsdef):
    r = 17 + i
    put(D, f"B{r}", lab, f_base, border=box)
    for s, col in cols.items():
        if key is None:
            v = f'=TEXT({AS["app1_"+s]},"+0.0%;-0.0%")&" / "&TEXT({AS["app2_"+s]},"+0.0%;-0.0%")&" / "&TEXT({AS["app3_"+s]},"+0.0%;-0.0%")'
            put(D, f"{col}{r}", v, f_base, border=box, align=center)
        else:
            put(D, f"{col}{r}", f"={SCN[s+'_m'][key]}", f_bold if key == "IRR" else f_base, fmt, border=box, align=Alignment(horizontal="right"))
D.conditional_formatting.add("C20:F23", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))

# Chart data block (helper, visible) at H4
put(D, "H4", "Chart data (linked to Model)", f_hdr, fill=fill_hdr)
D["I4"].fill = fill_hdr; D["J4"].fill = fill_hdr
put(D, "H5", "Year", f_bold, fill=fill_sec); put(D, "I5", "Total equity", f_bold, fill=fill_sec); put(D, "J5", "Cumulative CF", f_bold, fill=fill_sec)
put(D, "K5", "Net position", f_bold, fill=fill_sec)
D.column_dimensions["K"].width = 16
for k, col in enumerate(YC):
    r = 6 + k
    D[f"H{r}"] = f'="Yr "&Model!{col}$5'; D[f"H{r}"].font = f_link
    D[f"I{r}"] = f"=Model!{col}$45"; D[f"I{r}"].number_format = CUR; D[f"I{r}"].font = f_link
    D[f"J{r}"] = f"=Model!{col}$39"; D[f"J{r}"].number_format = CUR; D[f"J{r}"].font = f_link
    D[f"K{r}"] = f"=Model!{col}$59"; D[f"K{r}"].number_format = CUR; D[f"K{r}"].font = f_link
put(D, "H18", "Equity components", f_bold, fill=fill_sec)
put(D, "I18", "Down payment", f_bold, fill=fill_sec); put(D, "J18", "Principal paydown", f_bold, fill=fill_sec); put(D, "K18", "Appreciation", f_bold, fill=fill_sec)
for k, col in enumerate(YC):
    r = 19 + k
    D[f"H{r}"] = f'="Yr "&Model!{col}$5'; D[f"H{r}"].font = f_link
    D[f"I{r}"] = f"=Model!{col}$46"; D[f"J{r}"] = f"=Model!{col}$47"; D[f"K{r}"] = f"=Model!{col}$48"
    for cc in "IJK":
        D[f"{cc}{r}"].number_format = CUR; D[f"{cc}{r}"].font = f_link

def finish_chart(ch):
    ch.roundedCorners = False
    if ch.legend is not None:
        ch.legend.overlay = False
        ch.legend.position = "b"
    ch.x_axis.delete = False
    ch.x_axis.tickLblPos = "low"
    ch.y_axis.delete = False

lc = LineChart()
lc.title = "Equity growth vs cumulative cash flow (active scenario)"
lc.y_axis.title = "CAD"
lc.x_axis.title = "Year"
lc.y_axis.number_format = '$#,##0'
data = Reference(D, min_col=9, max_col=11, min_row=5, max_row=16)
lc.add_data(data, titles_from_data=True)
lc.set_categories(Reference(D, min_col=8, min_row=6, max_row=16))
colors = ["1F3864", "C00000", "70AD47"]
for sser, colr in zip(lc.series, colors):
    sser.graphicalProperties.line.solidFill = colr
    sser.graphicalProperties.line.width = 28000
    sser.smooth = False
lc.height = 9; lc.width = 22
finish_chart(lc)
lc.title.overlay = False
D.add_chart(lc, "B28")

bc = BarChart()
bc.type = "col"; bc.grouping = "stacked"; bc.overlap = 100
bc.title = "Equity build-up: down payment + principal paydown + appreciation"
bc.y_axis.number_format = '$#,##0'
bc.add_data(Reference(D, min_col=9, max_col=11, min_row=18, max_row=29), titles_from_data=True)
bc.set_categories(Reference(D, min_col=8, min_row=19, max_row=29))
for sser, colr in zip(bc.series, ["8EA9DB", "1F3864", "70AD47"]):
    sser.graphicalProperties.solidFill = colr
bc.height = 9; bc.width = 22
finish_chart(bc)
bc.title.overlay = False
D.add_chart(bc, "B47")

put(D, "B26", "Charts: line chart plots total equity (value minus loan), cumulative operating cash flow, and net cash position (all money in and out, including the Year-0 equity). Stacked chart decomposes equity.", f_note)

# =====================================================================
import os
HERE = os.path.dirname(os.path.abspath(__file__))
exec(open(os.path.join(HERE, "research_and_summary.py")).read())
wb._sheets = [wb["Dashboard"], wb["Exec_Summary"], wb["Research"], wb["Assumptions"], wb["Model"], wb["Amortization"], wb["Sensitivity"], wb["Scenario_Calc"], wb["Sens_Calc"]]
OUT = os.path.join(HERE, "..", "model", "Toronto_Condo_10yr_Investment_Model.xlsx")
wb.save(OUT)
print(f"Saved {OUT}. Open in Excel (or run LibreOffice recalculation) to compute formulas.")
