"""Generate the Excel workbook. Every calculation is a live formula."""
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from src.returns import CASES, Deal

D, NAMES, OUT = Deal(), list(CASES), "model/growth_equity_returns.xlsx"
NAVY, PALE = PatternFill("solid", fgColor="1F3A5F"), PatternFill("solid", fgColor="E8EEF5")
YELLOW = PatternFill("solid", fgColor="FFFF00")
M, P, X, Y = '#,##0.0;(#,##0.0);"-"', '0.0%;(0.0%);"-"', '0.0"x"', '0.00"x"'
wb = Workbook()


def sheet(name, title, widths, note=""):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    for col, w in zip("ABCDEFGHIJ", widths):
        ws.column_dimensions[col].width = w
    ws["A1"], ws["A2"] = title, note
    ws["A1"].font = Font(name="Arial", size=14, bold=True, color="1F3A5F")
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="595959")
    ws.page_setup.orientation, ws.page_setup.fitToHeight = "landscape", 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def put(ws, ref, v, fmt=None, kind=None, bold=False):
    c = ws[ref]
    c.value = v
    colour = "000000"
    if kind == "input":
        colour = "0000FF"
    elif isinstance(v, str) and v.startswith("=") and "!" in v and not any(o in v[1:] for o in "+*/(-"):
        colour = "008000"
    c.font = Font(name="Arial", size=10, bold=bold, color=colour)
    if fmt:
        c.number_format, c.alignment = fmt, Alignment(horizontal="right")
    elif ref[0] in "CEG":
        c.alignment = Alignment(indent=1)  # notes sit beside numbers
    return c


def head(ws, row, labels):
    for i, v in enumerate(labels):
        c = ws.cell(row, i + 1, v)
        c.font, c.fill = Font(name="Arial", size=10, bold=True, color="FFFFFF"), NAVY
        c.alignment = Alignment(horizontal="left" if i == 0 else "right")


def total(ws, row, last):
    for i in range(1, last + 1):
        c = ws.cell(row, i)
        c.font = Font(name="Arial", size=10, bold=True, color=c.font.color if c.value is not None else "000000")
        c.border = Border(top=Side(style="thin"))


# ---------------------------------------------------------------- Assumptions
S = sheet("Summary", "Growth equity returns model", [34, 15, 15, 15, 4, 13, 13], "Fictional company, £m. Educational only. Change the case on the Assumptions tab.")
A = sheet("Assumptions", "Assumptions", [36, 12, 12, 12, 12, 12, 70], "Blue = input you can change. Yellow = main levers. All figures are illustrative.")
head(A, 4, ["Deal and operating inputs", "Value"]); A["G4"] = "Rationale"
A["G4"].font, A["G4"].fill = Font(name="Arial", size=10, bold=True, color="FFFFFF"), NAVY
rows = [
    ("LTM revenue (£m)", D.revenue, M, "Established SME, past the start-up stage"),
    ("LTM EBITDA margin", D.margin, P, "Profitable, with room to scale"),
    ("Net debt before deal (£m)", D.net_debt, M, "Light leverage, under 1x EBITDA"),
    ("Entry EV / EBITDA", D.entry_multiple, X, "Illustrative mid-market services multiple"),
    ("Primary investment (£m)", D.primary, M, "New shares. Cash goes into the company to fund growth"),
    ("Secondary investment (£m)", D.secondary, M, "Existing shares. Cash goes to selling shareholders"),
    ("D&A (% revenue)", D.da_pct, P, "Asset-light business"),
    ("Capex (% revenue)", D.capex_pct, P, "Slightly above D&A because the company is growing"),
    ("Working capital (% revenue change)", D.nwc_pct, P, "Growth ties up cash in receivables"),
    ("Corporation tax rate", D.tax_rate, P, "UK main rate"),
    ("Interest rate on net debt", D.interest_rate, P, "Applied to opening net debt. No income assumed on cash"),
    ("Management option pool at exit", D.option_pool, P, "Dilutes every shareholder at exit"),
    ("Exit year (3, 4 or 5)", D.exit_year, "0", "Patient minority capital, so the base is the longest hold"),
    ("1x preference (1 = on, 0 = off)", 0, "0", "Non-participating: investor takes the better of money back or its share"),
    ("Selected case", "Base", "@", "Drives Summary, Sensitivities and Value bridge"),
]
for i, (l, v, f, why) in enumerate(rows, 5):
    put(A, f"A{i}", l); put(A, f"B{i}", v, f, "input"); put(A, f"G{i}", why)
for r in (8, 17, 18, 19):
    A[f"B{r}"].fill = YELLOW
for ref, lst in (("B17", "3,4,5"), ("B18", "0,1"), ("B19", ",".join(NAMES))):
    dv = DataValidation(type="list", formula1=f'"{lst}"', showErrorMessage=True); A.add_data_validation(dv); dv.add(ref)
head(A, 22, ["Revenue growth by case", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"])
for i, n in enumerate(NAMES):
    put(A, f"A{23+i}", n)
    for c, g in zip("BCDEF", CASES[n].growth):
        put(A, f"{c}{23+i}", g, P, "input")
put(A, "A26", "Growth spend, all cases (£m)")
for c, g in zip("BCDEF", D.growth_spend):
    put(A, f"{c}26", g, M, "input")
put(A, "G23", "Money is spent but the growth does not arrive")
put(A, "G24", "Growth plan delivers, slowing as the business gets bigger")
put(A, "G25", "Plan beats expectations")
put(A, "G26", "What the primary cash pays for. Same in every case; treated as not tax deductible")
head(A, 29, ["Exit by case"] + NAMES)
put(A, "A30", "EBITDA margin in year 5"); put(A, "A31", "Exit EV / EBITDA")
for c, n in zip("BCD", NAMES):
    put(A, f"{c}30", CASES[n].final_margin, P, "input"); put(A, f"{c}31", CASES[n].exit_multiple, X, "input")
put(A, "G30", "Margin moves in a straight line from today's level")
put(A, "G31", "Base assumes no multiple expansion, so returns must come from growth")
put(A, "A33", "Selected case number"); put(A, "B33", '=MATCH(B19,B29:D29,0)', "0")
A.freeze_panes = "B5"

# ------------------------------------------------------------------- Forecast
F = sheet("Forecast", "Five-year forecast (£m)", [36] + [12] * 6, "All three cases run at once.")
LINES = ["Revenue growth", "Revenue", "EBITDA margin", "EBITDA", "D&A", "Interest", "Tax", "Capex",
         "Change in working capital", "Growth spend", "Free cash flow", "Closing net debt / (cash)"]
START = {}
for k, n in enumerate(NAMES):
    h = 4 + k * 15
    START[n] = h
    head(F, h, [n + " case", "LTM / close", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"])
    r = {l: h + 1 + i for i, l in enumerate(LINES)}
    for l in LINES:
        put(F, f"A{r[l]}", l)
    put(F, f"B{r['Revenue']}", "=Assumptions!B5", M)
    put(F, f"B{r['EBITDA margin']}", "=Assumptions!B6", P)
    put(F, f"B{r['EBITDA']}", f"=B{r['Revenue']}*B{r['EBITDA margin']}", M)
    put(F, f"B{r[LINES[-1]]}", "=Assumptions!B7-Assumptions!B9", M)
    for t, c in enumerate("CDEFG", 1):
        p, a = chr(ord(c) - 1), "BCDEF"[t - 1]
        g = lambda l, col=c: f"{col}{r[l]}"
        f = {
            "Revenue growth": (f"=Assumptions!{a}{23+k}", P),
            "Revenue": (f"={g('Revenue',p)}*(1+{g('Revenue growth')})", M),
            "EBITDA margin": (f"={g('EBITDA margin',p)}+(Assumptions!${'BCD'[k]}$30-Assumptions!$B$6)/5", P),
            "EBITDA": (f"={g('Revenue')}*{g('EBITDA margin')}", M),
            "D&A": (f"=-{g('Revenue')}*Assumptions!$B$11", M),
            "Interest": (f"=-MAX({g(LINES[-1],p)},0)*Assumptions!$B$15", M),
            "Tax": (f"=-MAX({g('EBITDA')}+{g('D&A')}+{g('Interest')},0)*Assumptions!$B$14", M),
            "Capex": (f"=-{g('Revenue')}*Assumptions!$B$12", M),
            "Change in working capital": (f"=-({g('Revenue')}-{g('Revenue',p)})*Assumptions!$B$13", M),
            "Growth spend": (f"=-Assumptions!{a}$26", M),
            "Free cash flow": (f"={g('EBITDA')}+SUM({g('Interest')}:{g('Growth spend')})", M),
            LINES[-1]: (f"={g(LINES[-1],p)}-{g('Free cash flow')}", M),
        }
        for l, (v, fm) in f.items():
            put(F, g(l), v, fm)
    total(F, r["Free cash flow"], 7)
F.freeze_panes = "B4"

# ----------------------------------------------------------------------- Deal
E = sheet("Deal", "Entry valuation and structure (£m)", [40, 14, 60])
head(E, 4, ["Pricing the round", "£m", "How it works"])
E["C4"].alignment = Alignment(horizontal="left", indent=1)
deal = [
    ("LTM EBITDA", "=Assumptions!B5*Assumptions!B6", M, "Revenue x margin"),
    ("Entry EV / EBITDA", "=Assumptions!B8", X, "Agreed price"),
    ("Enterprise value", "=B5*B6", M, "Value of the whole business"),
    ("Less: net debt", "=-Assumptions!B7", M, "Lenders are paid before shareholders"),
    ("Pre-money equity", "=B7+B8", M, "What the shares are worth before new money"),
    ("Plus: primary", "=Assumptions!B9", M, "Only new money into the company adds value"),
    ("Post-money equity", "=B9+B10", M, "Secondary is excluded: those shares just change hands"),
    ("Total investment", "=Assumptions!B9+Assumptions!B10", M, "Primary + secondary"),
    ("Investor stake", "=B12/B11", P, "Total investment / post-money equity"),
]
for i, (l, v, f, why) in enumerate(deal, 5):
    put(E, f"A{i}", l); put(E, f"B{i}", v, f); put(E, f"C{i}", why)
for r in (9, 11, 13):
    total(E, r, 2)
head(E, 16, ["Sources and uses", "£m"])
for i, (l, v) in enumerate([("Source: investor", "=B12"), ("Use: growth cash into company", "=Assumptions!B9"),
                            ("Use: paid to selling shareholders", "=Assumptions!B10"), ("Total uses", "=B18+B19")], 17):
    put(E, f"A{i}", l); put(E, f"B{i}", v, M)
total(E, 20, 2)

# -------------------------------------------------------------------- Returns
R = sheet("Returns", "Exit and investor returns (£m)", [44, 14, 14, 14])
head(R, 4, ["At exit"] + NAMES)
labels = ["Exit EBITDA", "Exit EV / EBITDA", "Exit enterprise value", "Less net debt / plus net cash", "Exit equity before floor",
          "Exit equity", "Investor stake", "Option pool", "As-converted proceeds", "Preference value (1x)",
          "Investor proceeds", "Money multiple (MOIC)", "IRR"]
for i, l in enumerate(labels, 5):
    put(R, f"A{i}", l)
put(R, "A20", "MOIC without preference"); put(R, "A21", "MOIC with 1x preference")
put(R, "A24", "Return the money (1.0x)"); put(R, "A25", "Double the money (2.0x)"); put(R, "A26", "Triple the money (3.0x)")
head(R, 19, ["What the preference is worth"] + NAMES); head(R, 23, ["Exit multiple needed (as-converted) to"] + NAMES)
for c, n in zip("BCD", NAMES):
    h = START[n]
    f = [(f"=INDEX(Forecast!C{h+4}:G{h+4},Assumptions!$B$17)", M), (f"=Assumptions!{c}31", X), (f"={c}5*{c}6", M),
         (f"=-INDEX(Forecast!C{h+12}:G{h+12},Assumptions!$B$17)", M), (f"={c}7+{c}8", M), (f"=MAX({c}9,0)", M),
         ("=Deal!$B$13", P), ("=Assumptions!$B$16", P), (f"={c}10*{c}11*(1-{c}12)", M), (f"=MIN(Deal!$B$12,{c}10)", M),
         (f"=IF(Assumptions!$B$18=1,MAX({c}13,{c}14),{c}13)", M), (f"={c}15/Deal!$B$12", Y),
         (f"={c}16^(1/Assumptions!$B$17)-1", P)]
    for i, (v, fm) in enumerate(f, 5):
        put(R, f"{c}{i}", v, fm)
    put(R, f"{c}20", f"={c}13/Deal!$B$12", Y); put(R, f"{c}21", f"=MAX({c}13,{c}14)/Deal!$B$12", Y)
    for r, t in ((24, 1), (25, 2), (26, 3)):
        put(R, f"{c}{r}", f"=({t}*Deal!$B$12/({c}11*(1-{c}12))-{c}8)/{c}5", X)
for r in (10, 15, 16, 17):
    total(R, r, 4)
R.freeze_panes = "B5"

# -------------------------------------------------------------- Sensitivities
T = sheet("Sensitivities", "Sensitivities", [22] + [12] * 5)
put(T, "A2", '="Selected case: "&Assumptions!B19')
put(T, "A3", "Selected exit multiple"); put(T, "B3", "=INDEX(Returns!B6:D6,Assumptions!B33)", X)
put(T, "A4", "Exit EBITDA (£m)"); put(T, "B4", "=INDEX(Returns!B5:D5,Assumptions!B33)", M)
put(T, "A5", "Exit net debt (£m)"); put(T, "B5", "=-INDEX(Returns!B8:D8,Assumptions!B33)", M)
put(T, "A6", "Row offset for case"); put(T, "B6", "=(Assumptions!B33-1)*15", "0")


def grid(top, title, mode, irr):
    head(T, top, [title] + [""] * 5)
    put(T, f"A{top+1}", "Exit multiple across")
    for j, c in enumerate("BCDEF"):
        put(T, f"{c}{top+1}", f"=$B$3+{j-2}", X, bold=True).fill = PALE
    n = 5 if mode == "entry" else 3
    for i in range(n):
        r = top + 2 + i
        if mode == "entry":
            put(T, f"A{r}", f"=Assumptions!$B$8+{i-2}", '"Entry "0.0"x"', bold=True)
        else:
            put(T, f"A{r}", i + 3, '"Exit year "0', bold=True)
        T[f"A{r}"].fill = PALE
        for c in "BCDEF":
            if mode == "entry":
                stake = f"Deal!$B$12/(Deal!$B$5*$A{r}-Assumptions!$B$7+Assumptions!$B$9)"
                eq, yr = f"MAX($B$4*{c}${top+1}-$B$5,0)", "Assumptions!$B$17"
            else:
                stake, yr = "Deal!$B$13", f"$A{r}"
                eq = f"MAX(INDEX(Forecast!$C$8:$G$46,1+$B$6,$A{r})*{c}${top+1}-INDEX(Forecast!$C$16:$G$46,1+$B$6,$A{r}),0)"
            conv = f"{eq}*{stake}*(1-Assumptions!$B$16)"
            moic = f"MAX({conv},IF(Assumptions!$B$18=1,MIN(Deal!$B$12,{eq}),0))/Deal!$B$12"
            put(T, f"{c}{r}", f"=({moic})^(1/{yr})-1" if irr else f"={moic}", P if irr else Y)


grid(8, "MOIC: entry vs exit", "entry", False); grid(17, "IRR: entry vs exit", "entry", True)
grid(26, "MOIC: year vs exit", "year", False); grid(33, "IRR: year vs exit", "year", True)
red, green = PatternFill("solid", bgColor="F8D7DA"), PatternFill("solid", bgColor="D4EDDA")
for a, lo, hi in (("B10:F14", 1, 2), ("B28:F30", 1, 2), ("B19:F23", 0, 0.2), ("B35:F37", 0, 0.2)):
    T.conditional_formatting.add(a, CellIsRule(operator="lessThan", formula=[str(lo)], fill=red))
    T.conditional_formatting.add(a, CellIsRule(operator="greaterThanOrEqual", formula=[str(hi)], fill=green))
put(T, "A40", "Red = loses money. Green = at least 2.0x or 20% IRR.")

# --------------------------------------------------------------- Value bridge
V = sheet("Value bridge", "Where the investor's gain comes from (£m)", [40, 14, 14, 14, 58])
head(V, 4, ["Driver"] + NAMES + ["Meaning"])
V["E4"].alignment = Alignment(horizontal="left", indent=1)
names = [("EBITDA growth", "More profit, valued at the entry multiple"), ("Multiple change", "Buyer pays more or less per £ of profit"),
         ("Net debt change", "Cash generated after paying for growth"), ("Option pool", "Management's share of exit equity"),
         ("Preference and floor", "Downside protection, only when it applies"), ("Total gain / (loss)", "Proceeds less investment")]
for i, (l, w) in enumerate(names, 5):
    put(V, f"A{i}", l); put(V, f"E{i}", w)
for c in "BCD":
    f = [f"=Deal!$B$13*(Returns!{c}5-Deal!$B$5)*Deal!$B$6", f"=Deal!$B$13*(Returns!{c}6-Deal!$B$6)*Returns!{c}5",
         f"=Deal!$B$13*((Assumptions!$B$7-Assumptions!$B$9)+Returns!{c}8)", f"=-Deal!$B$13*Returns!{c}12*Returns!{c}10",
         f"=Returns!{c}15-Returns!{c}13+Deal!$B$13*(Returns!{c}10-Returns!{c}9)", f"=SUM({c}5:{c}9)"]
    for i, v in enumerate(f, 5):
        put(V, f"{c}{i}", v, M)
total(V, 10, 4)

# --------------------------------------------------------------------- Checks
C = sheet("Checks", "Model checks", [52, 12])
head(C, 4, ["Check", "Result"])
tests = [("Sources equal uses", "ABS(Deal!B17-Deal!B20)<0.0001"),
         ("Stake is a minority (under 50%)", "Deal!B13<0.5"),
         ("Growth spend equals primary investment", "ABS(SUM(Assumptions!B26:F26)-Assumptions!B9)<0.0001"),
         ("Bridge equals proceeds less investment, all cases", "SUMPRODUCT(ABS('Value bridge'!B10:D10-Returns!B15:D15+Deal!B12))<0.0001"),
         ("Downside below base below upside", "AND(Returns!B16<=Returns!C16,Returns!C16<=Returns!D16)"),
         ("Base case has no multiple expansion", "Assumptions!C31<=Assumptions!B8"),
         ("Sensitivity centre equals returns tab", "ABS(Sensitivities!D12-INDEX(Returns!B16:D16,Assumptions!B33))<0.0001"),
         ("Exit-year table equals returns tab", "ABS(INDEX(Sensitivities!D28:D30,Assumptions!B17-2)-INDEX(Returns!B16:D16,Assumptions!B33))<0.0001")]
for i, (l, t) in enumerate(tests, 5):
    fail = "REVIEW" if "expansion" in l else "ERROR"  # a judgement flag, not a broken model
    put(C, f"A{i}", l); put(C, f"B{i}", f'=IF({t},"OK","{fail}")', "@")
put(C, "A14", "Overall", bold=True); put(C, "B14", '=IF(COUNTIF(B5:B12,"ERROR")=0,"OK","ERROR")', "@", bold=True)
C.conditional_formatting.add("B5:B14", CellIsRule(operator="equal", formula=['"OK"'], fill=green))
C.conditional_formatting.add("B5:B14", CellIsRule(operator="equal", formula=['"ERROR"'], fill=red))

# -------------------------------------------------------------------- Summary
head(S, 4, ["Selected case", "Result"])
i = "Assumptions!$B$33"
for r, (l, v, f) in enumerate([("Case", "=Assumptions!B19", "@"), ("Investment (£m)", "=Deal!B12", M), ("Stake", "=Deal!B13", P),
        ("Proceeds (£m)", f"=INDEX(Returns!B15:D15,{i})", M), ("MOIC", f"=INDEX(Returns!B16:D16,{i})", Y),
        ("IRR", f"=INDEX(Returns!B17:D17,{i})", P), ("Model checks", "=Checks!B14", "@")], 5):
    put(S, f"A{r}", l); put(S, f"B{r}", v, f, bold=True)
head(S, 14, ["All cases"] + NAMES)
for r, (l, row, f) in enumerate([("Exit EBITDA (£m)", 5, M), ("Exit equity (£m)", 10, M), ("Proceeds (£m)", 15, M), ("MOIC", 16, Y),
                                 ("IRR", 17, P), ("MOIC with 1x preference", 21, Y)], 15):
    put(S, f"A{r}", l)
    for c in "BCD":
        put(S, f"{c}{r}", f"=Returns!{c}{row}", f)
ch = BarChart(); ch.type, ch.style, ch.height, ch.width = "col", 10, 7.5, 15
ch.title, ch.legend, ch.roundedCorners, ch.gapWidth = "Money multiple by case", None, False, 90
ch.add_data(Reference(S, min_col=2, max_col=4, min_row=18), from_rows=True, titles_from_data=False)
ch.set_categories(Reference(S, min_col=2, max_col=4, min_row=14))
ch.series[0].graphicalProperties.solidFill = "2A78D6"
ch.dataLabels = DataLabelList(); ch.dataLabels.showVal = True
for a in ("showSerName", "showCatName", "showLegendKey"):
    setattr(ch.dataLabels, a, False)
ch.title.overlay = False; ch.x_axis.delete = False; ch.y_axis.delete = False
ch.y_axis.majorGridlines = None; ch.y_axis.scaling.min = 0
S.add_chart(ch, "A23")

del wb["Sheet"]
wb.save(OUT)
print("saved", OUT)
