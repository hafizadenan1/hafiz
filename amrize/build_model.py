"""Build the Amrize (AMRZ) L/S financial model.

Usage: python3 build_model.py <scenario 1|2|3> <out.xlsx> [scenario_values.json]
All projections are live formulas driven by the Drivers tab (scenario selector Drivers!C4). $M unless stated.
"""
import json
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

SCEN = int(sys.argv[1]) if len(sys.argv) > 1 else 2
OUT = sys.argv[2] if len(sys.argv) > 2 else "AMRZ_model.xlsx"
SCEN_VALUES = json.load(open(sys.argv[3])) if len(sys.argv) > 3 else None

YEARS = list(range(2022, 2032))
COL = {y: get_column_letter(3 + i) for i, y in enumerate(YEARS)}  # 2022->C ... 2031->L
HIST = [2022, 2023, 2024, 2025]
FWD = [2027, 2028, 2029, 2030, 2031]
LASTC = 12

FONT = "Times New Roman"


def F(**k):
    return Font(name=FONT, size=k.pop("size", 10), **k)


HDR, SEC = PatternFill("solid", fgColor="0B2545"), PatternFill("solid", fgColor="DCE6F1")
INP, KEY = PatternFill("solid", fgColor="FFF2CC"), PatternFill("solid", fgColor="E2EFDA")
NUM, NUM1 = '#,##0;(#,##0);"–"', '#,##0.0;(#,##0.0);"–"'
PCT, EPS, MULT = '0.0%;(0.0%);"–"', '$0.00;($0.00);"–"', '0.0"x"'

wb = Workbook()
wb.remove(wb.active)
ROW = {}


def sheet(name, title, sub, widths=None):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 50
    ws.column_dimensions["B"].width = 11
    for c in range(3, 13):
        ws.column_dimensions[get_column_letter(c)].width = 11.5
    for k, v in (widths or {}).items():
        ws.column_dimensions[k].width = v
    ws["A1"], ws["A2"] = title, sub
    ws["A1"].font, ws["A2"].font = F(size=14, bold=True, color="0B2545"), F(size=9, italic=True, color="555555")
    ROW[name] = {}
    return ws


def put(ws, ref, v, fmt=None, bold=False, fill=None, wrap=False, note=False):
    c = ws[ref]
    c.value = v
    isf = isinstance(v, str) and v.startswith("=")
    color = ("008000" if "!" in v else "000000") if isf else (
        "0000FF" if isinstance(v, (int, float)) and not isinstance(v, bool) else "000000")
    c.font = F(size=9, italic=True, color="555555") if note else F(bold=bold, color=color)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if wrap:
        c.alignment = Alignment(wrap_text=True, vertical="top")
    return c


def header(ws, r, cells, first="$M"):
    for i, v in enumerate([first] + cells):
        c = ws.cell(row=r, column=1 + i, value=v)
        c.font, c.fill = F(bold=True, color="FFFFFF"), HDR
        c.alignment = Alignment(horizontal="left" if i == 0 else "center", wrap_text=True, vertical="center")


def years(ws, r, first="$M"):
    header(ws, r, [""] + [f"{y}{'A' if y in HIST else 'E'}" for y in YEARS], first)


def section(ws, r, text, n=LASTC):
    ws.cell(row=r, column=1, value=text)
    for c in range(1, n + 1):
        ws.cell(row=r, column=c).fill = SEC
        ws.cell(row=r, column=c).font = F(bold=True)


def line(ws, r, key, label, vals, fmt=NUM, unit="", bold=False, fill=None):
    """vals: dict year->value, or callable(year, col, prevcol)->value/None"""
    if key:
        ROW[ws.title][key] = r
    put(ws, f"A{r}", label, bold=bold)
    if unit:
        put(ws, f"B{r}", unit, note=True)
    for y in YEARS:
        v = vals.get(y) if isinstance(vals, dict) else vals(y, COL[y], COL.get(y - 1))
        if v is not None:
            put(ws, f"{COL[y]}{r}", v, fmt, bold=bold, fill=fill)


def X(sh, key, c):
    return f"'{sh}'!{c}{ROW[sh][key]}"


def h(a, f, proj=2026):
    """history list a (for 2022..) then formula f from proj year"""
    d = dict(zip(YEARS, a))
    return lambda y, c, p: d.get(y) if y < proj else f(y, c, p)


# =============================================================== Summary placeholder (first tab)
sm = sheet("Summary", "Amrize Ltd (NYSE/SIX: AMRZ) – L/S Model Summary",
           "Priced 24-Dec-2026 at $45.87 (last trade; feed marked stale). Live scenario set on Drivers!C4.")

# =============================================================== Drivers
D = "Drivers"
dr = sheet(D, "Drivers & Scenario Control",
           "Blue = input. Change C4 (1=Bear, 2=Base, 3=Bull) and every tab recalculates. For operating drivers the 2026E column is the Q4'26 YoY assumption.",
           {"N": 95})
put(dr, "A4", "SCENARIO SELECTOR (1=Bear, 2=Base, 3=Bull)", bold=True)
put(dr, "C4", SCEN, fill=INP)
put(dr, "D4", '=CHOOSE(C4,"BEAR","BASE","BULL")', bold=True)
put(dr, "A5", "Probability weights (Bear / Base / Bull)")
for c, v in zip("CDE", (.30, .50, .20)):
    put(dr, f"{c}5", v, PCT, fill=INP)
years(dr, 7, "Driver")
put(dr, "N7", "Rationale / evidence", bold=True)
DRV = [
    ("Volume & price", None),
    ("cem_vol", "Cement volume growth", PCT, [-.03, -.02, -.01, 0, .005, .01], [-.01, 0, .005, .01, .01, .01], [.01, .015, .015, .015, .015, .015],
     "9M'26 +3.6% but Q3 -4.2% (10-Q). USGS: US shipments +4.3% in 8M'26; imports +25.4% YoY in Aug-26 (secondary aggregator). Eagle Q3 volume slightly up."),
    ("cem_px", "Cement price growth", PCT, [.005, 0, .01, .02, .02, .02], [.015, .015, .02, .025, .025, .025], [.02, .03, .03, .03, .03, .03],
     "AMRZ Q3 +1.8% cc. Peers weaker: Eagle net price slightly down to $154.58/t; CRH Americas cement price -2% (mix/residential). This is the most contested BM input."),
    ("agg_vol", "Aggregates volume growth", PCT, [-.01, -.01, 0, .005, .01, .01], [0, .01, .01, .015, .015, .015], [.01, .02, .02, .02, .02, .02],
     "9M'26 +4.9% incl. PB Materials (closed Feb-26); Q3 -0.2%. CRH aggregates +2% in Q3."),
    ("agg_px", "Aggregates price growth", PCT, [.045, .03, .03, .03, .03, .03], [.06, .05, .045, .04, .04, .04], [.07, .06, .055, .05, .045, .045],
     "Q3'26 +6.9% cc. CRH +5% in Q3; Vulcan guides mid- to high-single-digit for 2027."),
    ("dst_vol", "Downstream & other volume growth", PCT, [-.02, -.02, -.01, 0, .005, .01], [0, 0, .005, .01, .01, .01], [.015, .015, .02, .02, .02, .02],
     "Ready-mix, asphalt, paving, services. Q3 hurt by weather. 2027 carries ~7 months of Rapid Redi-Mix (not separately disclosed, so not added)."),
    ("dst_px", "Downstream & other price growth", PCT, [.02, .015, .015, .02, .02, .02], [.03, .025, .025, .025, .025, .025], [.04, .035, .03, .03, .03, .03],
     "Includes surcharges ($23M group-wide in Q3'26)."),
    ("be_vol", "Building Envelope volume growth", PCT, [-.01, -.02, 0, .01, .015, .015], [.015, .01, .02, .025, .025, .025], [.03, .03, .03, .03, .03, .03],
     "Commercial re-roof resilient; shingles weak (Owens Corning roofing sales -16% in Q3'26). Carlisle CCM +9% organic in the same quarter, so BE is not taking share."),
    ("be_px", "Building Envelope price growth", PCT, [.01, .010, .005, .010, .010, .010], [.015, .025, .015, .015, .015, .015], [.02, .035, .020, .018, .015, .015],
     "Prices were still LOWER YoY over 9M'26; increases phased in during Q3. Company moved price-cost positivity to 2027."),
    ("Cost & margin", None),
    ("bm_inf", "BM cash-cost inflation (gross, before ASPIRE)", PCT, [None, .032, .026, .024, .023, .023], [None, .030, .028, .027, .027, .027], [None, .030, .029, .028, .028, .028],
     "Q3'26 costs were a -$97M group EBITDA headwind on ~$2.7B of cost. 10-Q: inflation expected to continue into 2027."),
    ("be_inf", "BE cash-cost inflation (gross, before ASPIRE)", PCT, [None, .030, .012, .012, .012, .012], [None, .020, .015, .015, .015, .015], [None, .018, .015, .015, .015, .015],
     "Petroleum-derived inputs + freight. Carlisle calls it 'timing, not structural'; expects parity exiting 2026. AMRZ is a step behind."),
    ("aspire_ret", "ASPIRE savings retained (not competed away)", PCT, [None, .30, .30, .30, .30, .30], [None, .60, .60, .60, .60, .60], [None, .90, .90, .90, .90, .90],
     "Target $250M through 2028; $80M in 2026. But 2026 EBITDA is ~flat DESPITE the $80M, so gross savings are not the same as margin."),
    ("bm_q4m", "BM Q4'26 EBITDA margin", PCT, [.300] + [None] * 5, [.314] + [None] * 5, [.322] + [None] * 5,
     "Solves to FY26 guidance ($2.95-3.05B). Q4'25 was $705M as reported incl. $36M insurance."),
    ("be_q4m", "BE Q4'26 EBITDA margin", PCT, [.160] + [None] * 5, [.176] + [None] * 5, [.188] + [None] * 5,
     "Q4'25 $130M as reported (~18.7%). Company expects price-cost to improve sequentially vs Q3."),
    ("oneoff", "One-off / excluded costs", NUM, [35, 80, 50, 40, 40, 40], [20, 45, 30, 25, 25, 25], [15, 30, 20, 20, 20, 20],
     "2023-25 averaged $126M per year: the 'one-offs' recur. 9M'26 $64M. 2026E column is Q4 only."),
    ("Cash, tax & capital", None),
    ("tax", "Tax rate", PCT, [.24, .25, .25, .25, .25, .25], [.235, .24, .24, .24, .24, .24], [.23, .23, .23, .23, .23, .23],
     "2026 adjusted tax-rate guide raised from 21-23% to 23-25%."),
    ("capex", "Capex % revenue", PCT, [.073, .068, .065, .063, .063, .063], [.073, .070, .067, .065, .065, .065], [.073, .070, .067, .065, .065, .065],
     "2026 guide ~$900M (7.3%). FY24 5.5%, FY25 6.7%."),
    ("da", "D&A % revenue", PCT, [.0830, .083, .084, .084, .083, .083], [.0828, .082, .081, .080, .079, .078], [.0825, .081, .079, .078, .077, .076],
     "9M'26 $757M (8.0%); Q4 run-rate ~$265M."),
    ("buyback", "Share repurchases ($M)", NUM, [1000, 200, 300, 400, 500, 500], [1000, 700, 900, 1000, 1100, 1200], [1000, 1200, 1300, 1400, 1500, 1600],
     "$1.0B programme completed 28-Oct-26. NO new authorisation yet. Tax Matters Agreement limits buybacks to a Rev. Proc. 96-30 safe harbour until 23-Jun-27."),
    ("rep_g", "Repurchase price growth p.a.", PCT, [None, -.05, 0, .03, .05, .05], [None, .05, .08, .08, .08, .08], [None, .15, .12, .10, .08, .08],
     "Average annual buyback price, rolled from the entry price."),
    ("Exit", None),
    ("x_ev", "Exit EV/EBITDA (NTM, lease-adjusted)", MULT, [None, None, None, 7.5, None, None], [None, None, None, 9.25, None, None], [None, None, None, 10.5, None, None],
     "Entry ~9.3x NTM. CRH ~10x, Eagle ~9.4x, Knife River ~9x, Owens Corning ~8.5x on 2026E/TTM (Comps tab)."),
    ("x_pe", "Exit P/E (NTM)", MULT, [None, None, None, 13.0, None, None], [None, None, None, 16.0, None, None], [None, None, None, 18.0, None, None],
     "Entry ~18x 2027E. Base assumes the multiple FALLS as earnings normalise."),
]
r = 8
LIVE = {}
for d in DRV:
    if d[1] is None:
        section(dr, r, d[0])
        r += 1
        continue
    key, lab, fmt, be, ba, bu, why = d
    for i, (nm, arr) in enumerate((("Bear", be), ("Base", ba), ("Bull", bu))):
        put(dr, f"A{r+i}", f"   {lab} – {nm}")
        for y, v in zip(range(2026, 2032), arr):
            if v is not None:
                put(dr, f"{COL[y]}{r+i}", v, fmt, fill=INP)
    put(dr, f"A{r+3}", f"{lab} – LIVE", bold=True)
    for y, v in zip(range(2026, 2032), ba):
        if v is not None:
            c = COL[y]
            put(dr, f"{c}{r+3}", f"=CHOOSE($C$4,{c}{r},{c}{r+1},{c}{r+2})", fmt, bold=True, fill=KEY)
    put(dr, f"N{r+3}", why, note=True)
    LIVE[key] = r + 3
    r += 4
section(dr, r, "Scenario-independent inputs")
r += 1
FIX = {}
for key, lab, v, fmt, why in [
    ("price", "Share price ($)", 45.87, EPS, "Liqn Connect quote 24-Dec-2026 19:37 UTC (marked stale; prior close 45.85)"),
    ("sh_out", "Shares outstanding, Dec-26 (M)", 530.6, NUM1, "544.43M registered after 17-Dec-26 cancellation less 13.79M spin treasury shares = 530.6M (derived)"),
    ("sh_avg26", "Diluted average shares FY26 (M)", 547, NUM1, "9M'26 ~551.5M (NI/EPS) and ~533M in Q4 (derived)"),
    ("claims", "Lease + pension claims in EV ($M)", 671, NUM, "Finance leases $487M + pension/OPEB $242M x (1-24%)"),
    ("incr_bm", "BM incremental EBITDA margin on volume", .45, PCT, "Analyst: high fixed-cost kilns. Q3'26 bridge: -$69M volume revenue cost -$38M EBITDA (55%)"),
    ("incr_be", "BE incremental EBITDA margin on volume", .33, PCT, "Analyst"),
    ("aspire27", "ASPIRE gross savings 2027 ($M)", 85, NUM, "$250M target less $80M in 2026, split evenly 2027/28"),
    ("aspire28", "ASPIRE gross savings 2028 ($M)", 85, NUM, "as above"),
    ("aspire_bm", "ASPIRE share to Building Materials", .65, PCT, "Analyst; split not disclosed"),
    ("corp_g", "Corporate cost growth", .03, PCT, "2026 guide ~$200M"),
    ("sga", "SG&A % revenue", .091, PCT, "9M'26 9.1%; presentation split only, does not affect EBITDA"),
    ("ar", "Receivables % revenue", .095, PCT, "YE25 9.4%"), ("inv", "Inventory % revenue", .127, PCT, "YE25 12.6%"),
    ("ap", "Payables % revenue", .128, PCT, "YE25 12.9%"),
    ("rate", "Cost of senior notes", .051, PCT, "10-Q weighted average 5.1%"),
    ("int_oth", "Other interest: seasonal CP, leases, fees ($M)", 90, NUM, "Calibrated to 2026 net interest guide of ~$340M"),
    ("cash_y", "Yield on opening cash", .03, PCT, "Analyst"), ("mincash", "Minimum cash ($M)", 400, NUM, "Analyst; CP draws if breached"),
    ("lease_new", "New finance leases, non-cash ($M/yr)", 115, NUM, "Offsets $106M principal paid in 2025. Real capex sits above reported capex"),
    ("lease_pay", "Finance lease principal paid ($M/yr)", 106, NUM, "10-K FY25 cash flow statement"),
    ("sbc", "Share-based compensation ($M/yr)", 40, NUM, "9M'26 $29M"), ("amort", "Intangible amortisation ($M/yr)", 144, NUM, "10-Q: $108M in 9M'26, annualised"),
    ("deftax", "Deferred tax ($M/yr)", 45, NUM, "FY25 $78M"), ("othcash", "Other operating cash leakage ($M/yr)", 35, NUM, "Pension, warranty and environmental cash above expense"),
    ("div_g", "Dividend growth p.a.", .05, PCT, "Analyst; $0.44 regular in 2026"),
    ("wacc", "WACC", .088, PCT, "Analyst: Ke ~9.7%, after-tax Kd ~3.9%, ~15% debt"), ("g", "Terminal growth", .025, PCT, "Analyst"),
]:
    put(dr, f"A{r}", lab)
    put(dr, f"C{r}", v, fmt, fill=INP)
    put(dr, f"N{r}", why, note=True)
    FIX[key] = f"Drivers!$C${r}"
    r += 1
dr.freeze_panes = "C8"


def L(key, c):
    return f"Drivers!{c}{LIVE[key]}"


# =============================================================== 2026 Bridge
B = "2026 Bridge"
b = sheet(B, "FY2026 Bridge: nine months reported + Q4 estimate vs guidance",
          "9M figures from 10-Q (acc. 0002035989-26-000090). FY25 as reported in 10-K; 9M'25 as revised, so derived Q4'25 differs by ~$21M of revenue from the Q4'25 release.")
header(b, 4, ["", "FY25A", "9M'25A", "9M'26A", "Q4'25 (derived)", "Q4'26 YoY", "Q4'26E", "FY26E", "Guide low", "Guide high", "In range?"])
b.row_dimensions[4].height = 30
G = COL[2026]
rows = [("cem", "Cement revenue", 4389, 3332, 3530, f"=(1+{L('cem_vol',G)})*(1+{L('cem_px',G)})-1"),
        ("agg", "Aggregates & other construction materials", 4665, 3474, 3679,
         f"=0.4*((1+{L('agg_vol',G)})*(1+{L('agg_px',G)})-1)+0.6*((1+{L('dst_vol',G)})*(1+{L('dst_px',G)})-1)"),
        ("int", "Interproduct", -540, -413, -420, None), ("be", "Building Envelope", 3301, 2604, 2656, f"=(1+{L('be_vol',G)})*(1+{L('be_px',G)})-1")]
for i, (k, lab, fy, n25, n26, yoy) in enumerate(rows):
    rr = 5 + i
    ROW[B][k] = rr
    put(b, f"A{rr}", lab)
    for c, v in zip("CDE", (fy, n25, n26)):
        put(b, f"{c}{rr}", v, NUM)
    put(b, f"F{rr}", f"=C{rr}-D{rr}", NUM)
    put(b, f"G{rr}", yoy or "=G5", PCT)
    put(b, f"H{rr}", f"=F{rr}*(1+G{rr})", NUM)
    put(b, f"I{rr}", f"=E{rr}+H{rr}", NUM)
ROW[B]["rev"] = 9
put(b, "A9", "Total revenue", bold=True)
for c in "CDEFHI":
    put(b, f"{c}9", f"=SUM({c}5:{c}8)", NUM, bold=True)
put(b, "G9", "=H9/F9-1", PCT)
eb = [("bm", "Building Materials EBITDA", 2485, 1799, 1898, 705, f"=SUM(H5:H7)*{L('bm_q4m',G)}"),
      ("bee", "Building Envelope EBITDA", 732, 586, 499, 130, f"=H8*{L('be_q4m',G)}"),
      ("corp", "Unallocated corporate", -210, -154, -144, -56, -56)]
for i, (k, lab, fy, n25, n26, q, e) in enumerate(eb):
    rr = 11 + i
    ROW[B][k] = rr
    put(b, f"A{rr}", lab)
    for c, v in zip("CDEFH", (fy, n25, n26, q, e)):
        put(b, f"{c}{rr}", v, NUM)
    put(b, f"G{rr}", f"=H{rr}/F{rr}-1", PCT)
    put(b, f"I{rr}", f"=E{rr}+H{rr}", NUM)
ROW[B]["ebitda"] = 14
put(b, "A14", "Adjusted EBITDA", bold=True)
for c in "CDEFHI":
    put(b, f"{c}14", f"=SUM({c}11:{c}13)", NUM, bold=True)
put(b, "G14", "=H14/F14-1", PCT)
for rr, lo, hi in ((9, 12200, 12400), (14, 2950, 3050)):
    put(b, f"J{rr}", lo, NUM)
    put(b, f"K{rr}", hi, NUM)
    put(b, f"L{rr}", f'=IF(AND(I{rr}>=J{rr},I{rr}<=K{rr}),"yes","OUT")', bold=True)
for rr, lab, num, den in ((16, "BM margin", "{c}11", "SUM({c}5:{c}7)"), (17, "BE margin", "{c}12", "{c}8"), (18, "Group margin", "{c}14", "{c}9")):
    put(b, f"A{rr}", lab)
    for c in "CDEFHI":
        put(b, f"{c}{rr}", "=" + num.format(c=c) + "/" + den.format(c=c), PCT)
section(b, 20, "Guidance path for FY2026 (company 8-Ks)")
header(b, 21, ["", "Rev low", "Rev high", "EBITDA low", "EBITDA high", "EBITDA mid", "Cut vs Feb"], "Date")
for i, (d, a1, a2, a3, a4) in enumerate((("Feb & Apr 2026", 12290, 12520, 3250, 3340), ("6-Aug-2026", 12500, 12700, 3100, 3200), ("28-Oct-2026", 12200, 12400, 2950, 3050))):
    rr = 22 + i
    put(b, f"A{rr}", d)
    for c, v in zip("CDEF", (a1, a2, a3, a4)):
        put(b, f"{c}{rr}", v, NUM)
    put(b, f"G{rr}", f"=AVERAGE(E{rr}:F{rr})", NUM)
    put(b, f"H{rr}", f"=G{rr}/G$22-1", PCT)
section(b, 27, "Q3'26 EBITDA bridge, YoY (Q3 release) – price covered 80% of cost before ASPIRE")
for i, (n, v) in enumerate((("Q3'25 Adj. EBITDA", 1074), ("Volume", -38), ("Price", 78), ("Surcharges", 23), ("ASPIRE savings", 23), ("Cost inflation", -97), ("M&A, FX & other", 13))):
    put(b, f"A{28+i}", n)
    put(b, f"C{28+i}", v, NUM)
put(b, "A35", "Q3'26 Adj. EBITDA (reported 1,076)", bold=True)
put(b, "C35", "=SUM(C28:C34)", NUM, bold=True)
put(b, "D28", "Release rounds the last bar to +14; Q3'25 base of 1,074 reflects the revised segment figures.", note=True)

# =============================================================== Segment build
S = "Segment Build"
s = sheet(S, "Segment Build: revenue = volume x price; EBITDA = price – cost + volume + ASPIRE",
          "The model's engine. History from 10-K / Form 10. Cement tons restated in FY25 10-K (22.6M/22.4M vs 25M/26M in Form 10), so tons start in 2024.")
years(s, 4)
section(s, 5, "Building Materials revenue")
B_ = lambda k: f"='{B}'!I{ROW[B][k]}"


def gvp(v, p):
    return lambda y, c, pc: None


line(s, 6, "cem", "Cement", h([4027, 4561, 4481, 4389], lambda y, c, p: B_("cem") if y == 2026 else f"={p}6*(1+{L('cem_vol',c)})*(1+{L('cem_px',c)})"))
line(s, 7, "aggt", "Aggregates tons (M)", lambda y, c, p: {2024: 119.8, 2025: 118.9}.get(y) if y < 2026 else (
    f"=92.3+(118.9-92.3/1.049)*(1+{L('agg_vol',c)})" if y == 2026 else f"={p}7*(1+{L('agg_vol',c)})"), NUM1)
line(s, 8, "aggp", "Aggregates price ($/ton)", lambda y, c, p: {2024: 13.35, 2025: 14.06, 2026: 14.87}.get(y) if y < 2027 else f"={p}8*(1+{L('agg_px',c)})", EPS)
line(s, 9, "aggr", "Aggregates revenue (tons x price)", lambda y, c, p: f"={c}7*{c}8" if y >= 2024 else None)
line(s, 10, "dst", "Downstream & other (ready-mix, asphalt, services)", lambda y, c, p: None if y < 2024 else (f"={c}11-{c}9" if y <= 2026 else f"={p}10*(1+{L('dst_vol',c)})*(1+{L('dst_px',c)})"))
line(s, 11, "agg", "Aggregates & other construction materials", h([4276, 4671, 4446, 4665], lambda y, c, p: B_("agg") if y == 2026 else f"={c}9+{c}10"))
line(s, 12, "int", "Interproduct", h([-579, -668, -598, -540], lambda y, c, p: B_("int") if y == 2026 else f"={p}12*{c}6/{p}6"))
line(s, 13, "bm", "Building Materials revenue", lambda y, c, p: f"={c}6+{c}11+{c}12", bold=True)
line(s, 14, None, "growth", lambda y, c, p: f"={c}13/{p}13-1" if p else None, PCT)
section(s, 16, "Building Envelope revenue")
line(s, 17, "be", "Building Envelope revenue", h([3002, 3113, 3375, 3301], lambda y, c, p: B_("be") if y == 2026 else f"={p}17*(1+{L('be_vol',c)})*(1+{L('be_px',c)})"), bold=True)
line(s, 18, None, "growth", lambda y, c, p: f"={c}17/{p}17-1" if p else None, PCT)
line(s, 19, "rev", "Total revenue", lambda y, c, p: f"={c}13+{c}17", bold=True, fill=KEY)
line(s, 20, None, "growth", lambda y, c, p: f"={c}19/{p}19-1" if p else None, PCT)
section(s, 22, "Building Materials EBITDA bridge")
P27 = lambda f: (lambda y, c, p: f(y, c, p) if y >= 2027 else None)
asp = lambda y, share, c: f"={ {2027: FIX['aspire27'], 2028: FIX['aspire28']}[y] }*{share}*{L('aspire_ret',c)}" if y in (2027, 2028) else 0
line(s, 23, None, "Prior-year EBITDA", P27(lambda y, c, p: f"={p}30"))
line(s, 24, "bm_p", "+ Price", P27(lambda y, c, p: f"=({p}6+{p}12)*{L('cem_px',c)}+{p}9*{L('agg_px',c)}+{p}10*{L('dst_px',c)}"))
line(s, 25, "bm_v", "+ Volume (x incremental margin)", P27(lambda y, c, p: f"=(({p}6+{p}12)*{L('cem_vol',c)}+{p}9*{L('agg_vol',c)}+{p}10*{L('dst_vol',c)})*{FIX['incr_bm']}"))
line(s, 26, "bm_c", "– Cost inflation on cash cost base", P27(lambda y, c, p: f"=-({p}13-{p}30)*{L('bm_inf',c)}"))
line(s, 27, "bm_a", "+ ASPIRE savings retained", P27(lambda y, c, p: asp(y, FIX['aspire_bm'], c)))
line(s, 28, "bm_n", "Net price-cost incl. ASPIRE", P27(lambda y, c, p: f"={c}24+{c}26+{c}27"))
line(s, 30, "bme", "Building Materials EBITDA", h([2049, 2314, 2552, 2485], lambda y, c, p: B_("bm") if y == 2026 else f"=SUM({c}23:{c}27)"), bold=True)
line(s, 31, "bmm", "margin", lambda y, c, p: f"={c}30/{c}13", PCT)
section(s, 33, "Building Envelope EBITDA bridge")
line(s, 34, None, "Prior-year EBITDA", P27(lambda y, c, p: f"={p}41"))
line(s, 35, "be_p", "+ Price", P27(lambda y, c, p: f"={p}17*{L('be_px',c)}"))
line(s, 36, "be_v", "+ Volume (x incremental margin)", P27(lambda y, c, p: f"={p}17*{L('be_vol',c)}*{FIX['incr_be']}"))
line(s, 37, "be_c", "– Cost inflation on cash cost base", P27(lambda y, c, p: f"=-({p}17-{p}41)*{L('be_inf',c)}"))
line(s, 38, "be_a", "+ ASPIRE savings retained", P27(lambda y, c, p: asp(y, f"(1-{FIX['aspire_bm']})", c)))
line(s, 39, "be_n", "Net price-cost incl. ASPIRE", P27(lambda y, c, p: f"={c}35+{c}37+{c}38"))
line(s, 41, "bee", "Building Envelope EBITDA", h([662, 685, 770, 732], lambda y, c, p: B_("bee") if y == 2026 else f"=SUM({c}34:{c}38)"), bold=True)
line(s, 42, "bem", "margin", lambda y, c, p: f"={c}41/{c}17", PCT)
line(s, 44, "corp", "Unallocated corporate", h([-112, -155, -141, -210], lambda y, c, p: B_("corp") if y == 2026 else f"={p}44*(1+{FIX['corp_g']})"))
line(s, 45, "ebitda", "Adjusted EBITDA", lambda y, c, p: f"={c}30+{c}41+{c}44", bold=True, fill=KEY)
line(s, 46, "mgn", "margin", lambda y, c, p: f"={c}45/{c}19", PCT)
section(s, 48, "Return on segment assets (EBITDA / year-end segment assets; 2026 uses 30-Sep-26 assets, seasonally high)")
line(s, 49, None, "BM segment assets", {2024: 14306, 2025: 14993, 2026: 16088})
line(s, 50, None, "BE segment assets", {2024: 6987, 2025: 6959, 2026: 7383})
line(s, 51, "roa_bm", "BM EBITDA / assets", lambda y, c, p: f"={c}30/{c}49" if y in (2024, 2025, 2026) else None, PCT)
line(s, 52, "roa_be", "BE EBITDA / assets", lambda y, c, p: f"={c}41/{c}50" if y in (2024, 2025, 2026) else None, PCT)

# =============================================================== Revenue model
RV = "Revenue Model"
rv = sheet(RV, "Revenue Model: product, geography, end market", "Product lines link to Segment Build. Geography is projected at its 2025 share of revenue (shown for exposure, not a driver).")
years(rv, 4)
section(rv, 5, "By product line")
for i, (k, n) in enumerate((("cem", "Cement"), ("aggr", "Aggregates (tons x price)"), ("dst", "Downstream & other"), ("int", "Interproduct"), ("be", "Building Envelope"))):
    line(rv, 6 + i, k, n, lambda y, c, p, k=k: f"='{S}'!{c}{ROW[S][k]}" if (y >= 2024 or k not in ("aggr", "dst")) else None)
line(rv, 11, "agg", "Aggregates & other (combined, pre-2024 detail)", lambda y, c, p: f"='{S}'!{c}{ROW[S]['agg']}" if y < 2024 else None)
line(rv, 12, "tot", "Total revenue", lambda y, c, p: f"=SUM({c}6:{c}11)", bold=True)
line(rv, 13, "chk", "check vs Segment Build", lambda y, c, p: f"=ROUND({c}12-'{S}'!{c}{ROW[S]['rev']},3)")
section(rv, 15, "Growth by product line")
for i, (k, n) in enumerate((("cem", "Cement"), ("aggr", "Aggregates"), ("dst", "Downstream & other"), ("be", "Building Envelope"))):
    line(rv, 16 + i, None, n, lambda y, c, p, k=k: f"={c}{ROW[RV][k]}/{p}{ROW[RV][k]}-1" if y >= 2025 else None, PCT)
section(rv, 21, "By region (customer location)")
geo = [("Central", 3592, 3806, 3623), ("South", 3291, 3165, 3529), ("Great Lakes", 2591, 2632, 2424), ("Northeast", 1964, 1939, 1879), ("Pacific", 1303, 1260, 1334), ("Eliminations", -1064, -1098, -974)]
for i, g in enumerate(geo):
    line(rv, 22 + i, None, g[0], lambda y, c, p, g=g, i=i: {2023: g[1], 2024: g[2], 2025: g[3]}.get(y) if y < 2026 else f"={c}$12*$F{22+i}/$F$12")
line(rv, 28, None, "Total", lambda y, c, p: f"=SUM({c}22:{c}27)" if y >= 2023 else None, bold=True)
section(rv, 30, "By country")
for i, g in enumerate((("United States", 8986, 9026, 9111), ("Canada", 2691, 2678, 2675), ("Other (Jamaica etc.)", 0, 0, 29))):
    line(rv, 31 + i, None, g[0], lambda y, c, p, g=g, i=i: {2023: g[1], 2024: g[2], 2025: g[3]}.get(y) if y < 2026 else f"={c}$12*$F{31+i}/$F$12")
section(rv, 35, "By end market, 2025 (10-K)")
for i, (n, v) in enumerate((("Commercial", .51), ("Infrastructure", .28), ("Residential", .21), ("of which repair & refurbishment", .43))):
    put(rv, f"A{36+i}", n)
    put(rv, f"F{36+i}", v, PCT)

# =============================================================== Income statement
I = "Income Statement"
ic = sheet(I, "Income Statement", "FY22-24 Form 10/A and 10-K; FY25 as reported in the 10-K (before the 2026 immaterial revision). Presentation split of COGS is a plug; EBITDA is the driver.")
years(ic, 4)
sg = lambda k: (lambda y, c, p: f"='{S}'!{c}{ROW[S][k]}")
line(ic, 5, "rev", "Revenue", sg("rev"), bold=True)
line(ic, 6, None, "growth", lambda y, c, p: f"={c}5/{p}5-1" if p else None, PCT)
line(ic, 7, "cogs", "Cost of revenues", h([-8254, -8908, -8634, -8781], lambda y, c, p: f"={c}12-{c}5-{c}9-{c}10-{c}11"))
line(ic, 8, "gp", "Gross profit", lambda y, c, p: f"={c}5+{c}7")
line(ic, 9, "sga", "SG&A", h([-752, -898, -944, -1128], lambda y, c, p: f"=-{c}5*{FIX['sga']}"))
line(ic, 10, None, "Gain on disposals", h([36, 32, 71, 15], lambda y, c, p: 15))
line(ic, 11, None, "Impairments", h([-57, -15, -2, -15], lambda y, c, p: 0))
line(ic, 12, "ebit", "Operating income", h([None] * 4, lambda y, c, p: f"={c}20-{c}21-{c}22"), bold=True)
for y in HIST:
    put(ic, f"{COL[y]}12", f"=SUM({COL[y]}8:{COL[y]}11)", NUM, bold=True)
line(ic, 13, "int", "Interest expense, net", h([-248, -549, -512, -413, -340], lambda y, c, p: f"=-'Debt'!{c}20", 2027))
line(ic, 14, None, "Other non-operating", h([9, -36, -55, 4, 3], lambda y, c, p: 0, 2027))
line(ic, 15, "pbt", "Pre-tax income", lambda y, c, p: f"=SUM({c}12:{c}14)", bold=True)
line(ic, 16, "tax", "Income tax", h([-366, -361, -368, -326], lambda y, c, p: f"=-{c}15*{L('tax',c)}"))
line(ic, 17, None, "Equity-method income", h([13, 13, 13, 11], lambda y, c, p: 10))
line(ic, 18, "ni", "Net income (incl. noncontrolling interests)", lambda y, c, p: f"=SUM({c}15:{c}17)", bold=True)
line(ic, 19, None, "effective tax rate", lambda y, c, p: f"=-{c}16/{c}15", PCT)
line(ic, 20, "ebitda", "Adjusted EBITDA", sg("ebitda"), bold=True, fill=KEY)
line(ic, 21, "da", "D&A, depletion & accretion", h([788, 851, 889, 914], lambda y, c, p: f"={c}5*{L('da',c)}"))
line(ic, 22, "one", "Excluded costs (acquisition, litigation, restructuring, spin, impairment)", h([112, 105, 97, 187], lambda y, c, p: f"=64+{L('oneoff',c)}" if y == 2026 else f"={L('oneoff',c)}"))
line(ic, 23, "rchk", "check: EBITDA – D&A – excluded = operating income", lambda y, c, p: f"=ROUND({c}20-{c}21-{c}22-{c}12,0)")
line(ic, 24, None, "Adj. EBITDA margin", lambda y, c, p: f"={c}20/{c}5", PCT)
section(ic, 26, "Per share")
line(ic, 27, "sh", "Diluted average shares (M)", h([553.1, 553.1, 553.1, 553.6], lambda y, c, p: f"={FIX['sh_avg26']}" if y == 2026 else f"=AVERAGE({p}28,{c}28)"), NUM1)
line(ic, 28, "shye", "Year-end shares (M)", h([553.1, 553.1, 553.1, 553.1], lambda y, c, p: f"={FIX['sh_out']}" if y == 2026 else f"={p}28-{L('buyback',c)}/{c}29+0.5"), NUM1)
line(ic, 29, "rp", "Average repurchase price ($)", lambda y, c, p: {2026: 44.55}.get(y) if y < 2027 else (f"={FIX['price']}*(1+{L('rep_g',c)})" if y == 2027 else f"={p}29*(1+{L('rep_g',c)})"), EPS)
line(ic, 30, "eps", "Diluted EPS (GAAP)", h([2.00, 1.73, 2.30, 2.14], lambda y, c, p: f"={c}18/{c}27"), EPS)
line(ic, 31, "adjni", "Adjusted net income", h([None, None, None, None], lambda y, c, p: f"={c}18+{c}22*(1-{L('tax',c)})"))
line(ic, 32, "aeps", "Adjusted EPS", h([None, None, 2.44, 2.40], lambda y, c, p: f"={c}31/{c}27"), EPS, bold=True, fill=KEY)
line(ic, 33, None, "growth", lambda y, c, p: f"={c}32/{p}32-1" if y >= 2025 else None, PCT)
line(ic, 34, "dps", "Regular dividend per share ($)", {2025: 0} | {2026: .44} | {y: f"={COL[y-1]}34*(1+{FIX['div_g']})" for y in FWD}, EPS)
line(ic, 35, None, "Special dividend per share ($)", {2026: .44} | {y: 0 for y in FWD}, EPS)

# =============================================================== Debt
Dt = "Debt"
db = sheet(Dt, "Debt, liquidity and interest", "Notes from 10-Q Note 10. Maturities assumed refinanced at par; commercial paper is the plug if cash falls below the minimum. Interest runs on opening balances (no circularity).")
years(db, 4)
line(db, 5, None, "Senior notes, opening", P27(lambda y, c, p: f"={p}8"))
line(db, 6, None, "– Scheduled maturities", P27(lambda y, c, p: {2027: -700, 2028: -700, 2030: -1000, 2031: -50}.get(y, 0)))
line(db, 7, None, "+ Refinancing", P27(lambda y, c, p: f"=-{c}6"))
line(db, 8, "notes", "Senior notes, closing (carrying)", h([None, None, None, 5269, 4944], lambda y, c, p: f"=SUM({c}5:{c}7)", 2027), bold=True)
line(db, 10, "pre", "Cash before commercial paper", lambda y, c, p: None if y < 2026 else f"='Balance Sheet'!{p}6+'Cash Flow'!{c}34-{p}11")
line(db, 11, "cp", "Commercial paper, closing", h([None, None, None, 0], lambda y, c, p: f"=MAX(0,{FIX['mincash']}-{c}10)"))
line(db, 12, "cash", "Cash, closing", h([None, None, None, 1922], lambda y, c, p: f"={c}10+{c}11"))
line(db, 13, "nd", "Net debt (company definition)", lambda y, c, p: f"={c}8+{c}11-{c}12" if y >= 2025 else None, bold=True)
line(db, 14, "lev", "Net debt / Adj. EBITDA", lambda y, c, p: f"={c}13/'{I}'!{c}20" if y >= 2025 else None, MULT)
line(db, 15, "head", "EBITDA cushion to 3.75x covenant", lambda y, c, p: f"=1-({c}13/3.75)/'{I}'!{c}20" if y >= 2025 else None, PCT)
line(db, 17, None, "Interest on notes", P27(lambda y, c, p: f"={p}8*{FIX['rate']}"))
line(db, 18, None, "Seasonal CP, leases, fees", P27(lambda y, c, p: f"={FIX['int_oth']}+{p}11*0.043"))
line(db, 19, None, "Interest income", P27(lambda y, c, p: f"=-{p}12*{FIX['cash_y']}"))
line(db, 20, "int", "Net interest", P27(lambda y, c, p: f"=SUM({c}17:{c}19)"), bold=True)
line(db, 21, None, "EBITDA / net interest", P27(lambda y, c, p: f"='{I}'!{c}20/{c}20"), MULT)
section(db, 23, "Capital structure at 30-Sep-2026")
header(db, 24, ["", "$M", "Coupon", "Maturity"], "Instrument")
for i, (n, a, cp, m) in enumerate((("Commercial paper ($2B programme)", 904, .0421, "short"), ("4.60% notes", 700, .046, "Apr-2027"), ("4.70% notes", 700, .047, "2028"),
                                   ("4.95% notes", 1000, .0495, "2030"), ("7.65% private placement", 50, .0765, "2031"), ("4.20% notes", 50, .042, "2033"), ("5.40% notes", 1000, .054, "2035"),
                                   ("7.13% notes", 445, .0713, "2036"), ("6.88% notes", 191, .0688, "2039"), ("6.50% notes", 239, .065, "2043"), ("4.75% notes", 554, .0475, "2046"))):
    put(db, f"A{25+i}", n)
    put(db, f"C{25+i}", a, NUM)
    put(db, f"D{25+i}", cp, '0.00%')
    put(db, f"E{25+i}", m)
put(db, "A36", "Total principal / weighted coupon", bold=True)
put(db, "C36", "=SUM(C25:C35)", NUM, bold=True)
put(db, "D36", "=SUMPRODUCT(C25:C35,D25:D35)/C36", '0.00%')
put(db, "A37", "Undrawn $2.0B revolver; covenant max net leverage 3.75x; rated Baa1/BBB+.", note=True)

# =============================================================== Cash flow
Cf = "Cash Flow"
cf = sheet(Cf, "Cash Flow", "FY22-25 reported. Free cash flow is shown after finance-lease principal as well, because leases fund part of the fleet.")
years(cf, 4)
BS = "'Balance Sheet'!"
line(cf, 5, "ni", "Net income", lambda y, c, p: f"='{I}'!{c}18")
line(cf, 6, None, "D&A, depletion & accretion", lambda y, c, p: f"='{I}'!{c}21")
line(cf, 7, None, "Share-based compensation", h([4, 5, 6, 14, 36], lambda y, c, p: f"={FIX['sbc']}", 2027))
line(cf, 8, None, "Deferred tax", h([66, 11, -35, 78, 60], lambda y, c, p: f"={FIX['deftax']}", 2027))
line(cf, 9, None, "Gains on disposals", h([-36, -32, -71, -15], lambda y, c, p: f"=-'{I}'!{c}10"))
line(cf, 10, "nwc", "Change in receivables, inventory, payables", h([None, -30, 93, 86], lambda y, c, p: f"=-({BS}{c}7-{BS}{p}7)-({BS}{c}8-{BS}{p}8)+({BS}{c}19-{BS}{p}19)"))
line(cf, 11, None, "Other operating items", h([None, None, None, None, -180], lambda y, c, p: f"=-{FIX['othcash']}", 2027))
line(cf, 12, "cfo", "Cash from operations", h([1988, 2036, 2282, 2208], lambda y, c, p: f"=SUM({c}5:{c}11)"), bold=True)
put(cf, "C11", "=C12-SUM(C5:C10)", NUM)
for y in (2023, 2024, 2025):
    put(cf, f"{COL[y]}11", f"={COL[y]}12-SUM({COL[y]}5:{COL[y]}10)", NUM)
line(cf, 14, "capex", "Capital expenditure", h([-488, -630, -642, -788], lambda y, c, p: f"=-'{I}'!{c}5*{L('capex',c)}"))
line(cf, 15, None, "Disposal & insurance proceeds", h([42, 49, 93, 43], lambda y, c, p: 30))
line(cf, 16, "fcf", "Free cash flow (company definition)", lambda y, c, p: f"={c}12+{c}14+{c}15", bold=True, fill=KEY)
line(cf, 17, None, "Finance lease principal", h([None, -55, -82, -106], lambda y, c, p: f"=-{FIX['lease_pay']}"))
line(cf, 18, "fcfl", "Free cash flow after leases", lambda y, c, p: f"={c}16+{c}17", bold=True)
line(cf, 19, None, "FCF after leases / Adj. EBITDA", lambda y, c, p: f"={c}18/'{I}'!{c}20", PCT)
line(cf, 20, None, "FCF after leases per share ($)", lambda y, c, p: f"={c}18/'{I}'!{c}27", EPS)
line(cf, 22, None, "Acquisitions", h([-2033, -1607, -249, -86, -467], lambda y, c, p: 0, 2027))
line(cf, 23, None, "Net transfers / related-party / other investing", h([None, 143, -714, 379], lambda y, c, p: 0))
line(cf, 24, None, "Dividends", h([0, 0, 0, 0, -422], lambda y, c, p: f"=-('{I}'!{c}34+'{I}'!{c}35)*'{I}'!{c}27", 2027))
line(cf, 25, None, "Share repurchases", h([0, 0, 0, 0], lambda y, c, p: f"=-{L('buyback',c)}"))
line(cf, 26, None, "Change in senior notes / long-term debt", h([None, 1137, -42, -1198, -325], lambda y, c, p: f"='{Dt}'!{c}8-'{Dt}'!{p}8", 2027))
line(cf, 27, None, "Change in commercial paper", h([0, -335, -101, -129], lambda y, c, p: f"='{Dt}'!{c}11-'{Dt}'!{p}11"))
line(cf, 28, None, "FX and other", h([None, None, None, None], lambda y, c, p: 0))
for y, v in ((2023, 756), (2024, 478), (2025, 337)):
    c = COL[y]
    put(cf, f"{c}28", f"={c}30-{c}18-SUM({c}22:{c}27)", NUM)
line(cf, 30, "chg", "Net change in cash", lambda y, c, p: {2023: 756, 2024: 478, 2025: 337}.get(y) if y < 2026 else f"={c}18+SUM({c}22:{c}28)", bold=True)
line(cf, 32, None, "Memo: capex + lease principal / D&A", lambda y, c, p: f"=-({c}14+{c}17)/{c}6" if y >= 2023 else None, PCT)
line(cf, 34, "prcp", "Memo: cash flow before commercial paper", lambda y, c, p: f"={c}18+SUM({c}22:{c}26)+{c}28" if y >= 2026 else None)

# =============================================================== Balance sheet
Bs = "Balance Sheet"
bs = sheet(Bs, "Balance Sheet", "FY23/24 as reported; FY25 is the 31-Dec-25 balance as REVISED in the Q3'26 10-Q (equity $133M lower than the 10-K).")
years(bs, 4)
section(bs, 5, "Assets")
b0 = lambda a: [None] + a
line(bs, 6, "cash", "Cash", h(b0([1107, 1585, 1922]), lambda y, c, p: f"='{Dt}'!{c}12"))
line(bs, 7, "ar", "Receivables (incl. related party)", h(b0([1249, 1069, 1113]), lambda y, c, p: f"='{I}'!{c}5*{FIX['ar']}"))
line(bs, 8, "inv", "Inventories", h(b0([1307, 1452, 1490]), lambda y, c, p: f"='{I}'!{c}5*{FIX['inv']}"))
line(bs, 9, None, "Prepaid & related-party notes", h(b0([276, 675, 88]), lambda y, c, p: f"={p}9"))
line(bs, 10, "ppe", "PP&E, net", h(b0([7620, 7534, 7936]), lambda y, c, p: f"={p}10-'{Cf}'!{c}14+{FIX['lease_new']}-('{I}'!{c}21-{FIX['amort']})-('{Cf}'!{c}15-'{I}'!{c}10)" + (f"-'{Cf}'!{c}22*0.76" if y == 2026 else "")))
line(bs, 11, "gw", "Goodwill", h(b0([8970, 8917, 9044]), lambda y, c, p: f"={p}11-'{Cf}'!{c}22*0.16"))
line(bs, 12, "intg", "Intangibles", h(b0([1884, 1832, 1728]), lambda y, c, p: f"={p}12-{FIX['amort']}-'{Cf}'!{c}22*0.08"))
line(bs, 13, None, "Operating lease ROU", h(b0([450, 547, 615]), lambda y, c, p: f"={p}13"))
line(bs, 14, None, "Other noncurrent assets (incl. equity affiliates)", h(b0([184, 194, 273]), lambda y, c, p: f"={p}14"))
line(bs, 15, "ta", "Total assets", lambda y, c, p: f"=SUM({c}6:{c}14)" if y >= 2023 else None, bold=True)
section(bs, 18, "Liabilities & equity")
line(bs, 19, "ap", "Payables (incl. related party)", h(b0([1344, 1374, 1530]), lambda y, c, p: f"='{I}'!{c}5*{FIX['ap']}"))
line(bs, 20, None, "Commercial paper", h(b0([0, 0, 0]), lambda y, c, p: f"='{Dt}'!{c}11"))
line(bs, 21, None, "Senior notes & related-party debt", h(b0([8772, 8632, 5269]), lambda y, c, p: f"='{Dt}'!{c}8"))
line(bs, 22, None, "Operating lease liabilities", h(b0([473, 535, 636]), lambda y, c, p: f"={p}22"))
line(bs, 23, None, "Other current liabilities", h(b0([831, 893, 886]), lambda y, c, p: f"={p}23"))
line(bs, 24, None, "Deferred tax", h(b0([998, 936, 1042]), lambda y, c, p: f"={p}24+'{Cf}'!{c}8"))
line(bs, 25, None, "Other noncurrent liabilities (leases, ARO, pension, warranty)", h(b0([1426, 1521, 1725]), lambda y, c, p: f"={p}25+{FIX['lease_new']}+'{Cf}'!{c}17+'{Cf}'!{c}11"))
line(bs, 26, "tl", "Total liabilities", lambda y, c, p: f"=SUM({c}19:{c}25)" if y >= 2023 else None, bold=True)
line(bs, 27, "eq", "Total equity", h(b0([9203, 9914, 13121]), lambda y, c, p: f"={p}27+'{Cf}'!{c}5+'{Cf}'!{c}7+'{Cf}'!{c}24+'{Cf}'!{c}25"), bold=True)
line(bs, 28, None, "Total liabilities & equity", lambda y, c, p: f"={c}26+{c}27" if y >= 2023 else None, bold=True)
line(bs, 29, "chk", "BALANCE CHECK (must be 0)", lambda y, c, p: f"=ROUND({c}15-{c}28,3)" if y >= 2023 else None, bold=True)
section(bs, 31, "Returns on capital")
line(bs, 32, "nopat", "Adjusted NOPAT", lambda y, c, p: f"=('{I}'!{c}20-'{I}'!{c}21)*(1-{L('tax',c) if y>=2026 else 0.235})" if y >= 2025 else None)
line(bs, 33, "ic", "Invested capital (equity + net debt)", lambda y, c, p: f"={c}27+'{Dt}'!{c}13" if y >= 2025 else None)
line(bs, 34, "roic", "ROIC, all capital", lambda y, c, p: f"={c}32/{c}33" if y >= 2025 else None, PCT, bold=True)
line(bs, 35, "roict", "ROIC, excluding goodwill & intangibles", lambda y, c, p: f"={c}32/({c}33-{c}11-{c}12)" if y >= 2025 else None, PCT)

# =============================================================== Returns
R = "Returns (3Y)"
rt = sheet(R, "Three-Year Returns: buy 24-Dec-2026, exit Dec-2029", "Exit on NTM (2030E) numbers. Average of EV/EBITDA and P/E methods. Lease and pension claims are deducted on both entry and exit.", {"D": 14})
q = lambda y: COL[y]
ret = [
    ("Entry price ($)", f"={FIX['price']}", EPS), ("Entry market cap ($M)", f"=C5*{FIX['sh_out']}", NUM),
    ("Net debt, Dec-26E ($M)", f"='{Dt}'!{q(2026)}13", NUM), ("Lease & pension claims ($M)", f"={FIX['claims']}", NUM), ("Entry EV ($M)", "=SUM(C6:C8)", NUM),
    ("Entry EV / 2026E EBITDA", f"=C9/'{I}'!{q(2026)}20", MULT), ("Entry EV / 2027E EBITDA", f"=C9/'{I}'!{q(2027)}20", MULT),
    ("Entry P/E 2027E (adjusted)", f"=C5/'{I}'!{q(2027)}32", MULT), ("FCF-after-leases yield 2027E", f"='{Cf}'!{q(2027)}18/C6", PCT),
    ("EV using 30-Sep-26 net debt of $5,549M / 2026E EBITDA", f"=(C6+5549+C8)/'{I}'!{q(2026)}20", MULT), (None,) * 3,
    ("2030E Adj. EBITDA ($M)", f"='{I}'!{q(2030)}20", NUM), ("Exit EV/EBITDA", f"={L('x_ev',q(2029))}", MULT), ("Net debt, Dec-29E ($M)", f"='{Dt}'!{q(2029)}13", NUM),
    ("Shares, Dec-29E (M)", f"='{I}'!{q(2029)}28", NUM1), ("Exit price: EV/EBITDA method ($)", "=(C16*C17-C18-C8)/C19", EPS),
    ("2030E adjusted EPS ($)", f"='{I}'!{q(2030)}32", EPS), ("Exit P/E", f"={L('x_pe',q(2029))}", MULT), ("Exit price: P/E method ($)", "=C21*C22", EPS),
    ("Exit price used (average of methods)", "=AVERAGE(C20,C23)", EPS), ("Dividends received 2027-29 ($/sh)", f"=SUM('{I}'!{q(2027)}34:{q(2029)}34)", EPS),
    ("Total value at exit ($/sh)", "=C24+C25", EPS), ("Multiple of money", "=C26/C5", '0.00"x"'), ("3-year IRR", "=IRR(C41:F41)", PCT),
    ("Adj. EBITDA CAGR 2026-30", f"=('{I}'!{q(2030)}20/'{I}'!{q(2026)}20)^(1/4)-1", PCT), ("EPS CAGR 2026-2030 (what you must underwrite)", f"=('{I}'!{q(2030)}32/'{I}'!{q(2026)}32)^(1/4)-1", PCT),
]
for i, (n, f_, fm) in enumerate(ret):
    if n:
        put(rt, f"A{5+i}", n, bold=n in ("3-year IRR", "Exit price used (average of methods)"))
        put(rt, f"C{5+i}", f_, fm, bold=n == "3-year IRR", fill=KEY if n in ("3-year IRR", "Exit price used (average of methods)") else None)
section(rt, 38, "Cash flows per share", 7)
header(rt, 40, ["", "Dec-26", "Dec-27", "Dec-28", "Dec-29"], "$ per share")
put(rt, "A41", "Investor cash flow")
put(rt, "C41", "=-C5", EPS)
for c, y in zip("DEF", (2027, 2028, 2029)):
    put(rt, f"{c}41", f"='{I}'!{q(y)}34" + ("+C24" if y == 2029 else ""), EPS)
section(rt, 43, "Value attribution of price change ($ per share, EV/EBITDA method)", 7)
at = [("EBITDA growth", f"=(C16-'{I}'!{q(2027)}20)*C11/{FIX['sh_out']}"), ("Multiple change", f"=(C17-C11)*C16/{FIX['sh_out']}"),
      ("Net debt change", f"=(C7-C18)/{FIX['sh_out']}"), ("Share count shrink", f"=C20-(C20*C19/{FIX['sh_out']})")]
for i, (n, f_) in enumerate(at):
    put(rt, f"A{44+i}", n)
    put(rt, f"C{44+i}", f_, EPS)
put(rt, "A48", "Total (ties to exit less entry, EV/EBITDA method)", bold=True)
put(rt, "C48", "=SUM(C44:C47)", EPS, bold=True)
put(rt, "D48", "=ROUND(C48-(C20-C5),2)", EPS)
put(rt, "E48", "<- check, must be 0", note=True)
section(rt, 50, "3-year IRR (approx., dividends at exit): exit EV/EBITDA vs change in 2030E EBITDA", 9)
put(rt, "A51", "2030E EBITDA vs live scenario  →", note=True)
for j, m in enumerate((-.15, -.10, -.05, 0, .05, .10)):
    put(rt, f"{get_column_letter(3+j)}51", m, '+0%;-0%;0%', fill=INP)
for i, m in enumerate((7.5, 8.25, 9.25, 10.0, 11.0)):
    put(rt, f"B{52+i}", m, MULT, fill=INP)
    for j in range(6):
        c = get_column_letter(3 + j)
        put(rt, f"{c}{52+i}", f"=((($C$16*(1+{c}$51)*$B{52+i}-$C$18-$C$8)/$C$19+$C$25)/$C$5)^(1/3)-1", PCT)

# =============================================================== Price implied
PI = "Price-Implied"
pi = sheet(PI, "What the price already assumes", "Solves for the 2030E EBITDA needed to earn a target IRR from today's price, given an exit multiple. Uses the live scenario's Dec-29 net debt and share count.")
header(pi, 4, ["Target IRR", "8.0x", "8.75x", "9.25x", "10.0x", "11.0x"], "Required 2030E Adj. EBITDA ($M)")
for j, m in enumerate((8, 8.75, 9.25, 10, 11)):
    put(pi, f"{get_column_letter(3+j)}5", m, MULT, fill=INP)
put(pi, "A5", "Exit EV/EBITDA  →", note=True)
for i, m in enumerate((.08, .10, .12, .15, .20)):
    for base, fm in ((6, NUM), (14, PCT), (22, PCT)):
        put(pi, f"B{base+i}", m if base == 6 else f"=B{6+i}", PCT, fill=INP if base == 6 else None)
    for j in range(5):
        c = get_column_letter(3 + j)
        put(pi, f"{c}{6+i}", f"=((({FIX['price']}*(1+$B{6+i})^3-'{R}'!$C$25)*'{R}'!$C$19)+'{R}'!$C$18+'{R}'!$C$8)/{c}$5", NUM)
        put(pi, f"{c}{14+i}", f"=({c}{6+i}/'{I}'!${q(2026)}$20)^(1/4)-1", PCT)
        put(pi, f"{c}{22+i}", f"={c}{6+i}/'{I}'!${q(2030)}$20-1", PCT)
section(pi, 13, "Implied EBITDA CAGR 2026-30", 8)
section(pi, 21, "Required EBITDA vs live scenario (positive = you need MORE than the scenario delivers)", 8)

section(pi, 29, "Maximum entry price for a target 3-year IRR (live scenario, dividends treated as received at exit)", 8)
for i, m in enumerate((.10, .12, .15, .20)):
    put(pi, f"B{30+i}", m, PCT, fill=INP)
    put(pi, f"C{30+i}", f"='{R}'!$C$26/(1+B{30+i})^3", EPS, bold=True)
    put(pi, f"D{30+i}", f"=C{30+i}/{FIX['price']}-1", PCT)
put(pi, "E30", "<- vs today's price", note=True)

# =============================================================== DCF
Dc = "DCF Inputs"
dc = sheet(Dc, "DCF", "Unlevered FCF after finance-lease principal and after treating stock comp as a cash cost. Valued at Dec-2026.")
years(dc, 4)
f5 = lambda f: (lambda y, c, p: f(y, c, p) if y >= 2027 else None)
line(dc, 5, None, "Adj. EBITDA", f5(lambda y, c, p: f"='{I}'!{c}20"))
line(dc, 6, None, "– Excluded costs", f5(lambda y, c, p: f"=-'{I}'!{c}22"))
line(dc, 7, None, "– Tax on operating income", f5(lambda y, c, p: f"=-'{I}'!{c}12*{L('tax',c)}"))
line(dc, 8, None, "– Capex, net of disposals", f5(lambda y, c, p: f"='{Cf}'!{c}14+'{Cf}'!{c}15"))
line(dc, 9, None, "– Finance lease principal", f5(lambda y, c, p: f"='{Cf}'!{c}17"))
line(dc, 10, None, "– Working capital & other", f5(lambda y, c, p: f"='{Cf}'!{c}10+'{Cf}'!{c}11+'{Cf}'!{c}8"))
line(dc, 11, "u", "Unlevered free cash flow", f5(lambda y, c, p: f"=SUM({c}5:{c}10)"), bold=True)
line(dc, 12, "t", "Discount period (years, mid-year)", f5(lambda y, c, p: y - 2026 - .5), NUM1)
line(dc, 13, None, "PV", f5(lambda y, c, p: f"={c}11/(1+{FIX['wacc']})^{c}12"))
a, z = COL[2027], COL[2031]
for i, (n, f_, fm) in enumerate([
    ("WACC", f"={FIX['wacc']}", PCT), ("Terminal growth", f"={FIX['g']}", PCT), ("Sum of PV 2027-31", f"=SUM({a}13:{z}13)", NUM),
    ("Terminal value at 2031 (Gordon)", f"={z}11*(1+C17)/(C16-C17)", NUM), ("PV of terminal value", "=C19/(1+C16)^5", NUM), ("Enterprise value", "=C18+C20", NUM),
    ("Terminal value % of EV", "=C20/C21", PCT), ("Implied TV / 2031E EBITDA", f"=C19/{z}5", MULT), ("– Net debt Dec-26E", f"=-'{Dt}'!{q(2026)}13", NUM),
    ("– Pension claim after tax (leases already in cash flow)", "=-242*(1-0.24)", NUM), ("Equity value", "=C21+C24+C25", NUM), ("Shares (M)", f"={FIX['sh_out']}", NUM1),
    ("DCF value per share ($)", "=C26/C27", EPS), ("vs price", f"=C28/{FIX['price']}-1", PCT)]):
    put(dc, f"A{16+i}", n, bold=n.startswith("DCF value"))
    put(dc, f"C{16+i}", f_, fm, bold=n.startswith("DCF value"), fill=KEY if n.startswith("DCF value") else None)
section(dc, 32, "Value per share: WACC vs terminal growth", 8)
for j, m in enumerate((.015, .02, .025, .03, .035)):
    put(dc, f"{get_column_letter(3+j)}33", m, PCT, fill=INP)
for i, m in enumerate((.078, .083, .088, .093, .098)):
    put(dc, f"B{34+i}", m, PCT, fill=INP)
    for j in range(5):
        c = get_column_letter(3 + j)
        put(dc, f"{c}{34+i}", f"=(SUMPRODUCT(${a}$11:${z}$11,(1+$B{34+i})^(-${a}$12:${z}$12))+${z}$11*(1+{c}$33)/($B{34+i}-{c}$33)/(1+$B{34+i})^5+$C$24+$C$25)/$C$27", EPS)

# =============================================================== Comps
Cm = "Comps"
cm = sheet(Cm, "Trading comparables at 24-Dec-2026 prices", "Net debt at 30-Sep-26 for everyone (all seasonal). EBITDA = 2026 guidance midpoint or derived as noted. Leases/pensions excluded for all, so multiples are ~0.2x lower than on the Returns tab.",
           {"A": 30, "M": 90})
header(cm, 4, ["Ticker", "Price", "Shares (M)", "Mkt cap", "Net debt", "EV", "2026E EBITDA", "EV/EBITDA", "2026E Rev", "Margin", "ND/EBITDA"], "Company")
CMP = [
    ("Amrize", "AMRZ", 45.87, 530.6, 5549, 3000, 12300, "Guidance midpoint 28-Oct-26. Shares after December cancellation."),
    ("CRH", "CRH", 89.10, 665.23, "=15000+8500", "=7900+0.75*(8500/11.5-175)", 39500, "Guide $7.8-8.0B incl. Q4 Arcosa; adds 9 months of Arcosa at $8.5B/11.5x less $175M synergies (derived). $8.5B purchase price added to $15.0B Sep net debt. Revenue is my estimate."),
    ("Eagle Materials", "EXP", 171.00, 30.40, 1533, 719, 2339, "TTM Sep-26 adjusted EBITDA and net debt (company). Revenue TTM derived. Cement + wallboard."),
    ("Vulcan", "VMC", 286.70, 128.34, 4508, 2400, 7850, "Company: approximately $2.4B FY26. Revenue my estimate. Aggregates."),
    ("Martin Marietta", "MLM", 565.69, 71.12, "=12823-140", "=2475+786*0.64", 9000, "Guide midpoint $2.475B + pre-close share of Lhoist NA 2025 EBITDA of $786M (closed 21-Aug-26). Pro forma revenue my estimate."),
    ("Knife River", "KNF", 53.02, 56.76, "=1553-118", 490, 3400, "Guide $475-505M."),
    ("Carlisle", "CSL", 399.68, 38.65, "=2893-547", 1263, 5304, "9M'26 24.3% margin + Q4 guide (high-single-digit growth, flat margin) (derived). Closest listed peer to Building Envelope."),
    ("Owens Corning", "OC", 130.89, 77.13, "=4789+102-179", "=1518+2100*0.11", 9610, "9M'26 $1,518M + Q4 guide midpoint. Shingles, insulation, doors."),
]
for i, (n, t, px, shs, nd, e, rev, why) in enumerate(CMP):
    rr = 5 + i
    ROW[Cm][t] = rr
    put(cm, f"A{rr}", n, bold=i == 0)
    put(cm, f"B{rr}", t)
    for c, v, fm in (("C", px, '$#,##0.00'), ("D", shs, NUM1), ("E", f"=C{rr}*D{rr}", NUM), ("F", nd, NUM), ("G", f"=E{rr}+F{rr}", NUM), ("H", e, NUM), ("I", f"=G{rr}/H{rr}", MULT), ("J", rev, NUM), ("K", f"=H{rr}/J{rr}", PCT), ("L", f"=F{rr}/H{rr}", MULT)):
        put(cm, f"{c}{rr}", v, fm, bold=c == "I")
    put(cm, f"M{rr}", why, note=True)
for i, (n, f_) in enumerate((("Maximum", "MAX(I6:I12)"), ("75th percentile", "QUARTILE(I6:I12,3)"), ("Median", "MEDIAN(I6:I12)"), ("25th percentile", "QUARTILE(I6:I12,1)"), ("Minimum", "MIN(I6:I12)"),
                             ("Cementitious / integrated average (CRH, EXP, KNF)", "AVERAGE(I6,I7,I10)"), ("Aggregates pure-play average (VMC, MLM)", "AVERAGE(I8,I9)"), ("Roofing / envelope average (CSL, OC)", "AVERAGE(I11,I12)"))):
    put(cm, f"A{14+i}", n)
    put(cm, f"I{14+i}", "=" + f_, MULT, bold=True)
section(cm, 24, "Q3'26 operating read-across", 12)
header(cm, 25, ["", "Rev YoY", "EBITDA YoY", "Margin", "Margin chg (bp)"], "Roofing")
for i, (n, a1, a2, a3, a4) in enumerate((("Amrize Building Envelope", .036, -.146, .196, -410), ("Carlisle CCM (commercial roofing)", .084, .010, .282, -200), ("Carlisle CWT (weatherproofing)", .094, .135, .180, 60), ("Owens Corning Roofing (shingles)", -.16, -.293, .29, -500))):
    put(cm, f"A{26+i}", n)
    for c, v, fm in zip("CDEF", (a1, a2, a3, a4), (PCT, PCT, PCT, '#,##0;-#,##0')):
        put(cm, f"{c}{26+i}", v, fm)
section(cm, 32, "Transactions (EV / EBITDA, as announced)", 12)
header(cm, 33, ["", "EV ($M)", "EBITDA", "Multiple"], "Deal")
for i, (n, ev, e, why) in enumerate((
    ("LafargeHolcim / Firestone BP (2021)", 3400, 270, "2020 EBITDA; 9.0x incl. $110M synergies. This asset IS Building Envelope."),
    ("CRH / Arcosa (2026)", 8500, "=8500/11.5-175", "11.5x incl. $175M synergies per CRH; pre-synergy derived. Aggregates + energy structures."),
    ("Martin Marietta / Lhoist NA (2026)", 13500, 786, "Headline value on 2025 EBITDA; ~15x incl. synergies. Lime."),
    ("Quikrete / Summit (2025)", 11500, 985, "Midpoint of Summit's own 2024 outlook $970M-1.0B. Cement + aggregates: closest whole-company precedent."),
    ("QXO / Kodiak (2026)", 2250, 211, "Distributor."),
    ("TopBuild / Progressive Roofing (2025)", 810, 89, "9.1x TTM per company. Commercial roofing installer."))):
    rr = 34 + i
    put(cm, f"A{rr}", n)
    put(cm, f"C{rr}", ev, NUM)
    put(cm, f"D{rr}", e, NUM)
    put(cm, f"E{rr}", f"=C{rr}/D{rr}", MULT, bold=True)
    put(cm, f"M{rr}", why, note=True)

# =============================================================== SOTP
So = "SOTP & Breakup"
so = sheet(So, "Sum of the parts, and what a Building Envelope sale is really worth", "2027E EBITDA of the live scenario. Aggregates EBITDA is NOT disclosed: the margin is my assumption and the largest unknown here.", {"H": 70})
Y = q(2027)
header(so, 4, ["", "2027E EBITDA", "Multiple", "EV", "$/share"], "A. Sum of the parts")
put(so, "A5", "Assumed aggregates EBITDA margin")
put(so, "C5", .33, PCT, fill=INP)
put(so, "H5", "[Guessing] VMC/MLM run higher at ~$22-23/ton; AMRZ sells at ~$15/ton with a large Canadian base.", note=True)
parts = [("Aggregates", f"='{S}'!{Y}9*C5", 14, "Discount to VMC/MLM at 17-18x for lower price/ton, integration and Canada"),
         ("Cement & downstream", f"='{S}'!{Y}30-C6", 8.5, "Below CRH/EXP: cyclical, import-exposed"),
         ("Building Envelope", f"='{S}'!{Y}41", 11, "Between OC 8.5x and CSL 14x; Firestone was bought at 12.6x pre-synergy"),
         ("Corporate costs", f"='{S}'!{Y}44", 9.5, "Blended")]
for i, (n, f_, m, why) in enumerate(parts):
    rr = 6 + i
    put(so, f"A{rr}", n)
    put(so, f"C{rr}", f_, NUM)
    put(so, f"D{rr}", m, MULT, fill=INP)
    put(so, f"E{rr}", f"=C{rr}*D{rr}", NUM)
    put(so, f"F{rr}", f"=E{rr}/{FIX['sh_out']}", EPS)
    put(so, f"H{rr}", why, note=True)
put(so, "A10", "Enterprise value", bold=True)
put(so, "C10", "=SUM(C6:C9)", NUM, bold=True)
put(so, "D10", "=E10/C10", MULT, bold=True)
put(so, "E10", "=SUM(E6:E9)", NUM, bold=True)
put(so, "A11", "– Net debt Dec-26E and claims")
put(so, "E11", f"=-'{R}'!C7-'{R}'!C8", NUM)
put(so, "A12", "SOTP value per share, before tax, dis-synergies and time", bold=True)
put(so, "F12", f"=(E10+E11)/{FIX['sh_out']}", EPS, bold=True, fill=KEY)
put(so, "A13", "vs price")
put(so, "F13", f"=F12/{FIX['price']}-1", PCT)
section(so, 15, "B. Selling Building Envelope: does the deal itself create value?", 8)
bk = [("BE EBITDA sold (2027E)", f"='{S}'!{Y}41", NUM, 0, ""), ("Sale multiple", 11, MULT, 1, "Move this: 9x / 11x / 13x"), ("Gross proceeds", "=C16*C17", NUM, 0, ""),
      ("Assumed tax basis", 4500, NUM, 1, "[Guessing] Undisclosed. ~$6B paid for Firestone, Malarkey, Duro-Last; part amortised for tax"), ("Tax rate on gain", .24, PCT, 1, ""), ("Tax leakage", "=-MAX(0,C18-C19)*C20", NUM, 0, ""),
      ("Deal costs (1.0%)", "=-C18*0.01", NUM, 0, ""), ("Net proceeds", "=C18+C21+C22", NUM, 0, ""), ("Stranded corporate cost (EBITDA)", 40, NUM, 1, "~20% of corporate cost"),
      ("RemainCo 2027E EBITDA", f"='{S}'!{Y}30+'{S}'!{Y}44-C24", NUM, 0, ""), ("Group multiple today (NTM)", f"='{R}'!C11", MULT, 0, ""), ("RemainCo multiple", "=C26", MULT, 0, "Set equal to today's: isolates the DEAL from the RE-RATING"),
      ("Equity value after sale", f"=C25*C27+C23-'{R}'!C7-'{R}'!C8", NUM, 0, ""), ("Value per share", f"=C28/{FIX['sh_out']}", EPS, 0, ""), ("Value created by the sale itself ($/share)", f"=C29-{FIX['price']}", EPS, 0, "Close to zero: the case for a breakup rests on the re-rating"),
      ("Each 1.0x of RemainCo re-rating ($/share)", f"=C25/{FIX['sh_out']}", EPS, 0, "This is the lever"),
      ("BE share of total assets (30-Sep-26)", "=7383/24355", PCT, 0, "TMA s.4.2(b)(iv): cannot sell OR AGREE TO sell >20% of consolidated gross assets before 23-Jun-2027 without ruling, opinion or Holcim consent. The test is FAIR value at Jun-25 (my estimate 20-24%); book is a proxy. Exhibit A, which lists the protected businesses, is not in the public filing")]
for i, (n, f_, fm, inp, why) in enumerate(bk):
    put(so, f"A{16+i}", n, bold="created" in n)
    put(so, f"C{16+i}", f_, fm, bold="created" in n, fill=INP if inp else (KEY if "created" in n else None))
    if why:
        put(so, f"H{16+i}", why, note=True)
section(so, 34, "Value per share after a BE sale: BE sale multiple (across) vs RemainCo multiple (down)", 8)
for j, m in enumerate((9, 10, 11, 12, 13)):
    put(so, f"{get_column_letter(3+j)}35", m, MULT, fill=INP)
for i, m in enumerate((8.5, 9.25, 10, 11, 12)):
    put(so, f"B{36+i}", m, MULT, fill=INP)
    for j in range(5):
        c = get_column_letter(3 + j)
        put(so, f"{c}{36+i}", f"=($C$25*$B{36+i}+$C$16*{c}$35*0.99-MAX(0,$C$16*{c}$35-$C$19)*$C$20-'{R}'!$C$7-'{R}'!$C$8)/{FIX['sh_out']}", EPS)

section(so, 43, "C. The lever that needs no tax ruling: re-leverage and buy back", 8)
lv = [("Target net debt / 2027E EBITDA", 2.0, MULT, 1, "Covenant 3.75x; Baa1/BBB+. The rating agencies, not the covenant, are the constraint"),
      ("Capacity versus Dec-27E net debt ($M)", f"=C44*'{I}'!{Y}20-'{Dt}'!{Y}13", NUM, 0, "On top of the buyback already in the scenario"),
      ("Repurchase price ($)", 50, EPS, 1, ""), ("Shares retired (M)", "=C45/C46", NUM1, 0, "Must stay inside the Rev. Proc. 96-30 safe harbour (<20% of stock, open market) before 23-Jun-27"),
      ("Pre-tax cost of new debt", .055, PCT, 1, ""), ("2027E adjusted EPS, as modelled", f"='{I}'!{Y}32", EPS, 0, ""),
      ("2027E adjusted EPS, pro forma full year", f"=('{I}'!{Y}31-C45*C48*(1-{L('tax',Y)}))/('{I}'!{Y}27-C47)", EPS, 0, ""), ("Accretion", "=C50/C49-1", PCT, 0, "Financial engineering, not operating improvement")]
for i, (n, f_, fm, inp, why) in enumerate(lv):
    put(so, f"A{44+i}", n)
    put(so, f"C{44+i}", f_, fm, fill=INP if inp else None)
    if why:
        put(so, f"H{44+i}", why, note=True)

# =============================================================== Governance & calendar
Gv = "Activism & Governance"
gv = sheet(Gv, "Elliott, governance flags and the legal clock", "Company items from SEC filings. Elliott items from press search extracts (original articles not reachable from this session).", {"A": 18, "B": 16, "C": 95, "D": 42})
header(gv, 4, ["Type", "Item", "Source"], "Date")
for i, rw in enumerate([
    ("22-Dec-2026", "Activist", "Elliott discloses 3.26% (~$790-800M). Says strengths 'not fully reflected'; will engage with board. No demand for seats, sale or breakup.", "Press extracts (Reuters-sourced)"),
    ("20-Jan-2027", "Clock", "Last day to request an agenda item for the 2027 AGM (90 days before ~20-Apr; needs 0.5% of capital)", "Proxy 0001140361-26-009219; Articles"),
    ("Feb-2027", "Clock", "Q4'26 results and FY27 guidance (estimated date)", "Prior-year pattern"),
    ("22-Feb-2027", "Clock", "Rule 14a-19 director nominee notice deadline", "Proxy"),
    ("~20-Apr-2027", "Clock", "2027 AGM. All directors elected annually under Swiss law. 5% of capital can call an EGM (Elliott 3.26% alone cannot)", "Proxy; Articles Art. 11"),
    ("Apr-2027", "Clock", "$700M 4.60% notes mature", "10-Q"),
    ("23-Jun-2027", "Clock", "End of two-year Restricted Period: until then no agreement to sell >20% of gross assets, no merger, no 40% ownership change, buybacks only in safe harbour, without ruling / unqualified opinion / Holcim consent", "Tax Matters Agreement s.4.2, 0001140361-25-023352"),
    ("AGM 2028", "Clock", "20% cap on registered and voted shares lapses unless renewed. Removing it earlier needs two-thirds of votes", "Articles Art. 5bis, 10"),
    ("Jun-2030", "Clock", "Five-year Swiss items: three senior staff in Zug, 40% of board meetings in Switzerland", "TMA s.4.2(b)(vii)"),
    ("10-Feb-2026", "Flag", "Audit committee chair Theresa Drew leaves the board (effective 11-Feb-26)", "8-K"),
    ("19-Feb-2026", "Flag (benign)", "Auditor moves from EY Switzerland to EY US. No disagreements; administrative after the spin", "8-K 20-Feb-26"),
    ("01-Apr-2026", "Flag", "CFO #2: Baris Oran replaces Ian Johnston", "8-K 0001140361-26-012350"),
    ("24-Aug-2026", "Flag", "CFO #3: Samuel Poletti replaces Oran after ~5 months ('personal reasons')", "8-K 0001140361-26-034208"),
    ("01-Sep-2026", "Flag", "Chief accounting officer: Hoffman to Nielsen", "8-K 0001140361-26-035332"),
    ("11-Sep-2026", "Flag", "President of Building Envelope: Gosa to Gross", "8-K 0001140361-26-036349"),
    ("30-Sep-2026", "Flag", "Material weakness NOT remediated; disclosure controls not effective. Prior periods revised for extended-warranty and other errors (immaterial individually, material if booked in 2026)", "10-Q 0002035989-26-000090 Note 23, Item 4"),
    ("Standing", "Flag", "Combined Chairman & CEO (Jenisch). Bonus: EBITDA growth 40%, cash 25%, revenue 20%, HSE 15%. PSU: EPS growth 50%, rTSR 50%. No return-on-capital metric", "Proxy"),
    ("Register", "Holders", "UBS 6.9%, Schmidheiny family 6.8%, Vanguard ~5.4% (Mar-26 proxy). Elliott needs the Swiss register, not just index funds", "Proxy; 13D/13G"),
]):
    for c, v in zip("ABCD", rw):
        put(gv, f"{c}{5+i}", v, wrap=True)

# =============================================================== KPI map
Km = "KPI & Driver Map"
km = sheet(Km, "What to track, and what would change the view", "Threshold = the level at which I would act, not a forecast.", {"A": 38, "B": 30, "C": 34, "D": 34, "E": 46})
header(km, 4, ["Latest", "Bull trigger", "Bear trigger", "Where it hits the model"], "KPI")
for i, rw in enumerate([
    ("BE EBITDA margin", "19.6% Q3'26 (-410bp)", ">21% by Q2'27", "<18% in Q1/Q2'27 after price rises", "Drivers: be_px vs be_inf"),
    ("Gap to Carlisle CCM margin change", "-410bp vs -200bp", "Gap closes to <100bp", "Gap widens: share or cost problem", "Segment Build rows 34-41"),
    ("Cement price, constant currency", "+1.8% Q3'26", ">3% after spring increases", "Negative (Eagle, CRH already soft)", "1pt = ~$40M EBITDA (net of interproduct)"),
    ("Cement volume", "-4.2% Q3'26", "Positive ex-weather", "Second quarter below -3%", "1pt = ~$18M EBITDA"),
    ("US cement imports (USGS)", "+25% YoY Aug-26", "Falling YoY", "Rising into H1'27", "Cement price"),
    ("Q4'26 cash from operations", "$222M for 9M'26", ">$1.8B in Q4", "<$1.5B: receivables stuck", "Debt and returns; YE leverage 1.4x vs 1.8x"),
    ("Control remediation", "Not remediated", "Clean opinion in FY26 10-K", "Adverse ICFR opinion or new revision", "Multiple"),
    ("New buyback authorisation", "None since 28-Oct-26", ">=$1B with FY26 results", "Silence, or large M&A instead", "Drivers: buyback"),
    ("ASPIRE retained", "$73M YTD, EBITDA +$22M YTD", "Margin up by >50% of savings", "Savings again fully absorbed", "Drivers: aspire_ret"),
    ("Elliott next step", "Statement only", "Letter naming RemainCo re-rating, disclosure, pay", "Quiet settlement, no capital-allocation change", "SOTP & Breakup"),
]):
    for c, v in zip("ABCDE", rw):
        put(km, f"{c}{5+i}", v, wrap=True)

# =============================================================== Scenarios
Sc = "Scenarios"
sc = sheet(Sc, "Scenario comparison (values pasted from three full recalculations)", "Static snapshot: re-run run_scenarios.py after changing any driver.")
header(sc, 4, ["Year", "Bear", "Base", "Bull", "Prob-wtd"], "Metric")
if SCEN_VALUES:
    for i, v in enumerate(SCEN_VALUES["rows"]):
        rr = 5 + i
        put(sc, f"A{rr}", v["name"])
        put(sc, f"B{rr}", v["year"], note=True)
        for c, x in zip("CDE", v["vals"]):
            put(sc, f"{c}{rr}", x, v["fmt"])
            sc[f"{c}{rr}"].font = F()
        put(sc, f"F{rr}", f"=SUMPRODUCT(C{rr}:E{rr},Drivers!$C$5:$E$5)", v["fmt"], bold=True)
    for i, n in enumerate(SCEN_VALUES["notes"]):
        put(sc, f"A{7+len(SCEN_VALUES['rows'])+i}", n, note=True)

# =============================================================== Summary
YS = list(range(2024, 2032))
header(sm, 4, [f"{y}{'A' if y in HIST else 'E'}" for y in YS], "$M")
put(sm, "A3", '="Live scenario: "&Drivers!D4', bold=True)
items = [("Revenue", I, 5, NUM), ("growth", I, 6, PCT), ("Building Materials EBITDA", S, 30, NUM), ("Building Envelope EBITDA", S, 41, NUM), ("Building Envelope margin", S, 42, PCT),
         ("Adj. EBITDA", I, 20, NUM), ("margin", I, 24, PCT), ("Adj. EPS", I, 32, EPS), ("Free cash flow (company definition)", Cf, 16, NUM), ("Free cash flow after leases", Cf, 18, NUM),
         ("Net debt", Dt, 13, NUM), ("Net debt / EBITDA", Dt, 14, MULT), ("ROIC, all capital", Bs, 34, PCT)]
for i, (n, sh, rr, fm) in enumerate(items):
    put(sm, f"A{5+i}", n, bold=n in ("Revenue", "Adj. EBITDA", "Adj. EPS"))
    for j, y in enumerate(YS):
        if y == 2024 and sh in (Dt, Bs):
            continue
        put(sm, f"{get_column_letter(2+j)}{5+i}", f"='{sh}'!{COL[y]}{rr}", fm)
section(sm, 20, "Valuation (live scenario)", 9)
val = [("Price ($)", f"={FIX['price']}", EPS), ("Entry EV / 2027E EBITDA", f"='{R}'!C11", MULT), ("P/E 2027E", f"='{R}'!C12", MULT), ("FCF-after-leases yield 2027E", f"='{R}'!C13", PCT),
       ("Exit price Dec-29 ($)", f"='{R}'!C24", EPS), ("3-year IRR", f"='{R}'!C28", PCT), ("DCF value per share ($)", f"='{Dc}'!C28", EPS), ("SOTP per share, gross ($)", f"='{So}'!F12", EPS), ("Value created by a BE sale itself ($/sh)", f"='{So}'!C30", EPS)]
for i, (n, f_, fm) in enumerate(val):
    put(sm, f"A{21+i}", n)
    put(sm, f"B{21+i}", f_, fm)
section(sm, 32, "Integrity checks", 9)
chk = [("Balance sheet balances (sum of absolute differences)", f"=SUMPRODUCT(ABS('{Bs}'!D29:L29))"), ("EBITDA reconciles to operating income, all years", f"=SUMPRODUCT(ABS('{I}'!C23:L23))"),
       ("Product revenue ties to segment revenue", f"=SUMPRODUCT(ABS('{RV}'!C13:L13))"), ("Returns attribution ties", f"=ABS('{R}'!D48)"),
       ("Cash on balance sheet ties to cash flow, 2026-31", f"=ROUND(SUMPRODUCT(ABS('{Bs}'!G6:L6-'{Bs}'!F6:K6-'{Cf}'!G30:L30)),2)")]
for i, (n, f_) in enumerate(chk):
    put(sm, f"A{33+i}", n)
    put(sm, f"B{33+i}", f_, '0.00', bold=True)
put(sm, "A38", "FY26E inside guidance: revenue / EBITDA")
put(sm, "B38", f"='{B}'!L9", bold=True)
put(sm, "C38", f"='{B}'!L14", bold=True)
put(sm, "A40", "Colour code: blue on yellow = input; green = link to another tab; black = calculation.", note=True)

for ws in wb.worksheets:
    if ws.title not in (D,):
        ws.freeze_panes = "B5"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
