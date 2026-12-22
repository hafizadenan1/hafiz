"""Build the Zoetis (ZTS) L/S financial model.

Usage: python3 build_model.py <scenario 1|2|3> <out.xlsx> [scenario_values.json]
All projections are live formulas driven by the Drivers tab (scenario selector Drivers!C4).
"""
import json
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

SCEN = int(sys.argv[1]) if len(sys.argv) > 1 else 2
OUT = sys.argv[2] if len(sys.argv) > 2 else "ZTS_model.xlsx"
SCEN_VALUES = json.load(open(sys.argv[3])) if len(sys.argv) > 3 else None

YEARS = list(range(2021, 2032))
COL = {y: get_column_letter(3 + i) for i, y in enumerate(YEARS)}  # 2021->C ... 2031->M
HIST = [2021, 2022, 2023, 2024, 2025]
PROJ = [2027, 2028, 2029, 2030, 2031]
E26 = 2026

FONT = "Times New Roman"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_HDR = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name=FONT, size=14, bold=True, color="0B2545")
F_INPUT = Font(name=FONT, size=10, color="0000FF")  # blue = hard-coded input
F_LINK = Font(name=FONT, size=10, color="008000")  # green = link to other sheet
F_NOTE = Font(name=FONT, size=9, italic=True, color="555555")
FILL_HDR = PatternFill("solid", fgColor="0B2545")
FILL_SEC = PatternFill("solid", fgColor="DCE6F1")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_KEY = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="999999")

wb = Workbook()
wb.remove(wb.active)


def sheet(name, widths=None):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 46
    ws.column_dimensions["B"].width = 12
    for y in YEARS:
        ws.column_dimensions[COL[y]].width = 11
    for k, v in (widths or {}).items():
        ws.column_dimensions[k].width = v
    return ws


def title(ws, text, sub=None):
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    if sub:
        ws["A2"] = sub
        ws["A2"].font = F_NOTE


def year_header(ws, row, first="", note="$M"):
    ws.cell(row=row, column=1, value=first).font = F_HDR
    ws.cell(row=row, column=2, value=note).font = F_HDR
    for c in range(1, 14):
        ws.cell(row=row, column=c).fill = FILL_HDR
    for y in YEARS:
        cell = ws[f"{COL[y]}{row}"]
        cell.value = f"{y}{'A' if y in HIST else 'E'}"
        cell.font = F_HDR
        cell.alignment = Alignment(horizontal="center")


def section(ws, row, text):
    ws.cell(row=row, column=1, value=text).font = F_BOLD
    for c in range(1, 14):
        ws.cell(row=row, column=c).fill = FILL_SEC


def put(ws, ref, value, fmt=None, font=None, fill=None, bold=False):
    c = ws[ref]
    c.value = value
    if font is not None:
        c.font = font
    elif isinstance(value, str) and value.startswith("="):
        c.font = F_LINK if "!" in value else F_BASE
    elif isinstance(value, (int, float)):
        c.font = F_INPUT
    else:
        c.font = F_BASE
    if bold:
        c.font = Font(name=FONT, size=10, bold=True, color=c.font.color)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


def label(ws, row, text, unit="", bold=False, indent=0):
    c = ws.cell(row=row, column=1, value=("   " * indent) + text)
    c.font = F_BOLD if bold else F_BASE
    if unit:
        ws.cell(row=row, column=2, value=unit).font = F_NOTE


NUM = '#,##0;(#,##0);"–"'
NUM1 = '#,##0.0;(#,##0.0);"–"'
PCT = '0.0%;(0.0%);"–"'
EPS = '$0.00;($0.00);"–"'
MULT = '0.0"x"'

# ---------------------------------------------------------------- Drivers
dr = sheet("Drivers", {"N": 60})
title(dr, "Drivers & Scenario Control",
      "Blue = input. Change Drivers!C4 (1=Bear, 2=Base, 3=Bull) and every tab recalculates. Live row = CHOOSE(selector).")
put(dr, "A4", "SCENARIO SELECTOR (1=Bear, 2=Base, 3=Bull)", font=F_BOLD)
put(dr, "C4", SCEN, fill=FILL_INPUT)
put(dr, "D4", '=CHOOSE(C4,"BEAR","BASE","BULL")', font=F_BOLD)
put(dr, "A5", "Probability weights (Bear / Base / Bull)", font=F_BASE)
for c, v in zip("CDE", [0.30, 0.50, 0.20]):
    put(dr, f"{c}5", v, PCT, fill=FILL_INPUT)
year_header(dr, 7, "Driver", "unit")
LIVE = {}
DRIVERS = [
    # key, label, unit, bear, base, bull, rationale  (values 2027..2031; % as decimals)
    ("us_visits", "US vet visit growth (all-in, ex price)", "%",
     [-.03, -.025, -.015, -.01, -.01], [-.02, -.01, -.005, 0, .005], [-.01, 0, .01, .01, .01],
     "IDEXX 10-K FY25: US same-store clinical visits -2% in 2025, similar expected 2026; Carbon Arc vet txns -5.3% YoY Q3'26"),
    ("us_price", "US CA price/mix (net of gross-to-net)", "%",
     [-.01, 0, .01, .015, .015], [.01, .02, .025, .025, .025], [.02, .03, .03, .035, .035],
     "10-Q Q3'26: price -1% (lower net price realisation). 10-Ks: price +5%/+6%/+4% in 2023/24/25. Carbon Arc ticket -2% Q3'26"),
    ("us_comp", "US CA competitive share loss (derm/paras)", "%",
     [-.05, -.035, -.02, -.01, -.005], [-.03, -.02, -.01, -.005, 0], [-.015, -.005, 0, 0, 0],
     "Elanco Q3'26 8-K: Zenrelia +7pt US JAK share YoY, Credelio Quattro +9pt; Befrena full launch Q1'27"),
    ("us_channel", "US CA compliance uplift from home delivery/e-com", "%",
     [.002] * 5, [.003] * 5, [.005] * 5,
     "Analyst estimate. ZTS 10-K: online/retail 'may increase pet owner compliance' but retailer buying power risks margin"),
    ("intl_mkt", "Intl CA underlying market growth", "%",
     [.03, .03, .035, .04, .04], [.045, .05, .05, .055, .055], [.055, .06, .06, .06, .06],
     "Q3'26 Intl paras +10% (Simparica Trio), OA pain +13%; derm -20%"),
    ("intl_comp", "Intl CA competitive drag (derm)", "%",
     [-.03, -.025, -.015, -.005, 0], [-.02, -.01, -.005, 0, 0], [-.01, -.005, 0, 0, 0],
     "10-Q Q3'26: Intl CA flat organic; key dermatology down; Zenrelia approved in EU/Japan/Canada/Australia (Elanco 10-K)"),
    ("us_ls", "US Livestock growth", "%",
     [.01, .01, .015, .02, .02], [.025, .025, .03, .03, .03], [.035] * 5,
     "Q3'26 US LS +5% (cattle, swine, poultry vaccines); cattle cycle risk"),
    ("intl_ls", "Intl Livestock growth", "%",
     [.02, .025, .03, .03, .03], [.04, .045, .045, .045, .045], [.055] * 5,
     "Q3'26 Intl LS +9% (cattle, Norway fish)"),
    ("other_g", "Contract mfg / human health / other growth", "%", [.02] * 5, [.02] * 5, [.02] * 5, ""),
    ("pos_adj", "Pipeline PoS adjustment (execution), pp", "pp",
     [-.25] * 5, [0] * 5, [0] * 5, "Bear haircuts every program 25pp"),
    ("ai_pos", "AI: PoS uplift on pipeline, pp", "pp",
     [0] * 5, [0] * 5, [.05] * 5, "AI-assisted target selection / trial design. Only Bull credits it"),
    ("ai_shift", "AI: launch acceleration for 2029+ programs (yrs)", "yrs",
     [0] * 5, [0] * 5, [1] * 5, "Dossier prep + design cycle compression. FDA CVM ambition 10->5 yrs"),
    ("gm", "Gross margin (adj.)", "%",
     [.705, .705, .708, .71, .71], [.713, .715, .718, .72, .722], [.718, .722, .725, .728, .73],
     "FY25 adj. COGS 28.1% (Q4'25 8-K); FY26 guide ~29%; US segment GM 82.2% vs Intl 68.9% (Q3'26)"),
    ("sga", "SG&A % revenue", "%",
     [.273, .270, .268, .266, .265], [.266, .262, .258, .255, .253], [.263, .258, .253, .25, .248],
     "Bear: promo / DTC spend to defend Apoquel & Simparica"),
    ("rd", "R&D % revenue (pre-AI savings)", "%", [.074] * 5, [.074] * 5, [.074] * 5, "10-K: R&D $698M FY25; FY26 guide adj. $705-715M (~7.6%)"),
    ("ai_rd_bps", "AI: R&D + G&A efficiency (bps of revenue)", "%",
     [0] * 5, [0, .0005, .001, .0015, .002], [0, .001, .002, .003, .004],
     "Analyst estimate; ZTS 10-K says AI used to 'improve research efficiency' - not quantified"),
    ("capex", "Capex % revenue", "%", [.06, .058, .056, .054, .052], [.06, .058, .056, .054, .052],
     [.06, .058, .056, .054, .052], "Antibody capacity build largely done"),
    ("bb_pct", "Buyback % of post-dividend FCF (rest repays debt)", "%", [.6] * 5, [.6] * 5, [.6] * 5, ""),
    ("px_g", "Share price drift used to price buybacks", "%", [0] * 5, [.10] * 5, [.18] * 5, ""),
    ("dps_g", "DPS growth", "%", [.03] * 5, [.05] * 5, [.07] * 5, ""),
    ("exit_pe", "Exit P/E on NTM EPS (Dec-29, on 2030E)", "x", [11] * 5, [15] * 5, [19] * 5,
     "Analyst judgement. At $80.15 the stock trades ~12.7x FY26 guide adj. EPS midpoint"),
    ("exit_ev", "Exit EV/EBITDA on NTM (Dec-29)", "x", [8.5] * 5, [11] * 5, [14] * 5, "Analyst judgement"),
]
r = 8
for key, lab, unit, bear, base, bull, why in DRIVERS:
    section(dr, r, lab)
    dr.cell(row=r, column=14, value=why).font = F_NOTE
    fmt = PCT if unit in ("%", "pp") else ("0.0" if unit != "x" else MULT)
    for i, (nm, vals) in enumerate([("Bear", bear), ("Base", base), ("Bull", bull)]):
        rr = r + 1 + i
        label(dr, rr, nm, unit, indent=1)
        for y, v in zip(PROJ, vals):
            put(dr, f"{COL[y]}{rr}", v, fmt, fill=FILL_INPUT)
    rr = r + 4
    label(dr, rr, "Live", unit, bold=True, indent=1)
    for y in PROJ:
        c = COL[y]
        put(dr, f"{c}{rr}", f"=CHOOSE($C$4,{c}{r+1},{c}{r+2},{c}{r+3})", fmt, bold=True, fill=FILL_KEY)
    LIVE[key] = rr
    r += 6


def D(key, y):
    return f"Drivers!{COL[y]}{LIVE[key]}"


# ---------------------------------------------------------------- Pipeline & AI
pp = sheet("Pipeline & AI", {"B": 14, "N": 11, "O": 11, "P": 11, "Q": 11, "R": 11})
title(pp, "Pipeline Build & AI Top-Line Attribution",
      "Risk-adjusted, net of cannibalisation. Peak sales / PoS / timing are analyst estimates. Zoetis discloses only '>12 "
      "potential blockbusters' (>= $100M) in CKD, oncology, cardiology, anxiety, obesity (8-K, Q1/Q2'26) - no per-asset data.")
put(pp, "A4", "Ramp curve (% of peak by year since launch)", font=F_BOLD)
RAMP = [0.2, 0.45, 0.7, 0.9, 1.0, 1.0]
for i, v in enumerate(RAMP):
    put(pp, f"{get_column_letter(3+i)}4", v, PCT, fill=FILL_INPUT)
    put(pp, f"{get_column_letter(3+i)}5", i + 1, "0")
put(pp, "A5", "Year since launch", font=F_NOTE)
RAMP_RNG = "$C$4:$H$4"

PROD = [
    ("Dermatology lifecycle/defence (not disclosed - est.)", 2027, 450, .90, .45, .65),
    ("Lenivia - US only (approved EU/CA/GB/CH; US 2027 per Q3'26 call)", 2027, 210, .85, .35, 1.0),
    ("Portela - US only (approved EU/CA/GB/CH; US timing n.d.)", 2028, 90, .80, .30, 1.0),
    ("Parasiticide lifecycle (not disclosed - est.)", 2027, 250, .90, .40, .40),
    ("Convenia RTU for Dogs (FDA Oct-26, avail. Q1'27)", 2027, 150, .80, .30, .50),
    ("Next-gen JAK / Apoquel lifecycle", 2028, 200, .70, .50, .60),
    ("Feline chronic kidney disease", 2029, 700, .45, 0, .65),
    ("Oncology mAb #1", 2029, 300, .40, 0, .60),
    ("Canine chronic kidney disease", 2030, 500, .40, 0, .65),
    ("Cardiology", 2030, 250, .40, 0, .60),
    ("Canine obesity / metabolic", 2031, 300, .30, 0, .60),
    ("Other lifecycle (vaccines, paras)", 2028, 150, .80, .30, .50),
]
hdr = ["Program", "Launch", "Peak $M", "PoS", "Cannib.", "US %"]
r0 = 7
for i, h in enumerate(hdr):
    c = pp.cell(row=r0, column=1 + i, value=h)
    c.font = F_HDR
    c.fill = FILL_HDR
for j, y in enumerate([E26] + PROJ):
    c = pp.cell(row=r0, column=8 + j, value=f"{y}E")
    c.font = F_HDR
    c.fill = FILL_HDR
pp.cell(row=r0 - 1, column=8, value="Risk-adjusted net revenue, live scenario ($M)").font = F_BOLD
PCOLS = {y: get_column_letter(8 + j) for j, y in enumerate([E26] + PROJ)}  # H..M
NOAI_OFF = len(PROD) + 4
for i, (nm, ly, peak, pos, cann, us) in enumerate(PROD):
    rr = r0 + 1 + i
    pp.cell(row=rr, column=1, value=nm).font = F_BASE
    put(pp, f"B{rr}", ly, "0", fill=FILL_INPUT)
    put(pp, f"C{rr}", peak, NUM, fill=FILL_INPUT)
    put(pp, f"D{rr}", pos, PCT, fill=FILL_INPUT)
    put(pp, f"E{rr}", cann, PCT, fill=FILL_INPUT)
    put(pp, f"F{rr}", us, PCT, fill=FILL_INPUT)
    for y in [E26] + PROJ:
        dy = max(y, 2027)
        eff = f"($B{rr}-IF($B{rr}>=2029,{D('ai_shift', dy)},0))"
        idx = f"({y}-{eff}+1)"
        ramp = f"IF({idx}<1,0,IF({idx}>6,1,INDEX({RAMP_RNG},1,{idx})))"
        posx = f"MAX(0,MIN(1,$D{rr}+{D('pos_adj', dy)}+{D('ai_pos', dy)}))"
        put(pp, f"{PCOLS[y]}{rr}", f"=$C{rr}*{ramp}*{posx}*(1-$E{rr})", NUM)
        # counterfactual without AI (same execution PoS adj, no shift, no AI PoS)
        rr2 = rr + NOAI_OFF
        idx2 = f"({y}-$B{rr}+1)"
        ramp2 = f"IF({idx2}<1,0,IF({idx2}>6,1,INDEX({RAMP_RNG},1,{idx2})))"
        pos2 = f"MAX(0,MIN(1,$D{rr}+{D('pos_adj', dy)}))"
        put(pp, f"{PCOLS[y]}{rr2}", f"=$C{rr}*{ramp2}*{pos2}*(1-$E{rr})", NUM)
    pp.cell(row=rr + NOAI_OFF, column=1, value=nm).font = F_BASE
last = r0 + len(PROD)
PIPE_TOT = last + 1
PIPE_US = last + 2
PIPE_INTL = last + 3
label(pp, PIPE_TOT, "Total pipeline revenue (live)", bold=True)
label(pp, PIPE_US, "   o/w US companion animal")
label(pp, PIPE_INTL, "   o/w International companion animal")
for y in [E26] + PROJ:
    c = PCOLS[y]
    put(pp, f"{c}{PIPE_TOT}", f"=SUM({c}{r0+1}:{c}{last})", NUM, bold=True, fill=FILL_KEY)
    put(pp, f"{c}{PIPE_US}", f"=SUMPRODUCT({c}{r0+1}:{c}{last},$F${r0+1}:$F${last})", NUM)
    put(pp, f"{c}{PIPE_INTL}", f"={c}{PIPE_TOT}-{c}{PIPE_US}", NUM)
na_hdr = r0 + NOAI_OFF
pp.cell(row=na_hdr, column=1, value="Counterfactual: same pipeline with NO AI benefit ($M)").font = F_BOLD
for c in range(1, 14):
    pp.cell(row=na_hdr, column=c).fill = FILL_SEC
NA_TOT = na_hdr + len(PROD) + 1
label(pp, NA_TOT, "Total pipeline revenue (no AI)", bold=True)
AI_DELTA = NA_TOT + 2
AI_PCT = NA_TOT + 3
AI_EBIT = NA_TOT + 4
AI_COST = NA_TOT + 5
label(pp, AI_DELTA, "AI top-line contribution ($M) = live - no-AI", bold=True)
label(pp, AI_PCT, "   as % of total revenue")
label(pp, AI_EBIT, "AI-attributable incremental gross profit at 72% ($M)")
label(pp, AI_COST, "AI cost savings: R&D/G&A efficiency ($M)")
for y in [E26] + PROJ:
    c = PCOLS[y]
    put(pp, f"{c}{NA_TOT}", f"=SUM({c}{na_hdr+1}:{c}{na_hdr+len(PROD)})", NUM, bold=True)
    put(pp, f"{c}{AI_DELTA}", f"={c}{PIPE_TOT}-{c}{NA_TOT}", NUM, bold=True, fill=FILL_KEY)
    put(pp, f"{c}{AI_PCT}", f"={c}{AI_DELTA}/'Revenue Model'!{COL[y]}{{TOTREV}}", PCT)
    put(pp, f"{c}{AI_EBIT}", f"={c}{AI_DELTA}*0.72", NUM)
    if y == E26:
        put(pp, f"{c}{AI_COST}", 0, NUM)
    else:
        put(pp, f"{c}{AI_COST}", f"={D('ai_rd_bps', y)}*'Revenue Model'!{COL[y]}{{TOTREV}}", NUM)
note_r = AI_COST + 2
for i, t in enumerate([
    "How to read this: AI only moves revenue inside a 3-year hold if it (a) pulls a launch forward or (b) raises PoS. "
    "Programs launching 2027-28 are already in registration - AI cannot accelerate them.",
    "So the AI top-line delta is ~zero through 2028 in every case and only material from 2029-30 (CKD, oncology). "
    "AI's 3-year value is cost (R&D/G&A bps) and the exit multiple, not revenue.",
]):
    pp.cell(row=note_r + i, column=1, value=t).font = F_NOTE

# ---------------------------------------------------------------- Revenue Model
rv = sheet("Revenue Model")
title(rv, "Revenue Model: segment driver tree, franchise and geography build",
      "History: US/Intl x species from Zoetis 10-K segment tables (FY21-25) and Q3'26 10-Q (9M'26). Franchise and "
      "geography splits below are analyst estimates - Zoetis does not disclose franchise revenue.")
year_header(rv, 4, "Segment build (driver tree)")
SEG_HIST = {  # US CA, US LS, Intl CA, Intl LS, Other
    2021: [2990, 1052, 1699, 1953, 82],    # 10-K FY22 segment table (FY21 col)
    2022: [3341, 972, 1862, 1819, 86],     # 10-K FY23
    2023: [3529, 1026, 2047, 1864, 78],    # 10-K FY24
    2024: [4054, 1020, 2224, 1878, 80],    # 10-K FY25
    2025: [4220, 877, 2367, 1887, 116],    # 10-K FY25 (as reported, pre Fiscal Year Alignment recast)
    2026: [3839, 953, 2463, 1905, 110],    # 9M'26 10-Q actual + Q4 so total = FY26 guide midpoint $9,270M
}
R = {}
row = 5
section(rv, row, "US Companion Animal")
row += 1
R["us_core"] = row; label(rv, row, "US CA - base business", indent=1); row += 1
R["us_g"] = row; label(rv, row, "Base growth = (1+visits)(1+price)-1 + comp + channel", "%", indent=2); row += 1
R["us_pipe"] = row; label(rv, row, "US CA - new launches (Pipeline tab)", indent=1); row += 1
R["us_ca"] = row; label(rv, row, "US Companion Animal", bold=True); row += 2
section(rv, row, "International Companion Animal"); row += 1
R["in_core"] = row; label(rv, row, "Intl CA - base business", indent=1); row += 1
R["in_g"] = row; label(rv, row, "Base growth = market + competitive drag", "%", indent=2); row += 1
R["in_pipe"] = row; label(rv, row, "Intl CA - new launches", indent=1); row += 1
R["in_ca"] = row; label(rv, row, "International Companion Animal", bold=True); row += 2
section(rv, row, "Livestock & Other"); row += 1
R["us_ls"] = row; label(rv, row, "US Livestock", indent=1); row += 1
R["in_ls"] = row; label(rv, row, "International Livestock", indent=1); row += 1
R["oth"] = row; label(rv, row, "Contract mfg / Human health / Other", indent=1); row += 2
R["tot"] = row; label(rv, row, "TOTAL REVENUE", bold=True); row += 1
R["tot_g"] = row; label(rv, row, "growth", "%", indent=1); row += 1
R["ca"] = row; label(rv, row, "Companion animal total", indent=1); row += 1
R["ls"] = row; label(rv, row, "Livestock total", indent=1); row += 1
R["ca_mix"] = row; label(rv, row, "Companion animal % of revenue", "%", indent=1); row += 1
R["us"] = row; label(rv, row, "United States total", indent=1); row += 1
R["intl"] = row; label(rv, row, "International total", indent=1); row += 1
R["us_mix"] = row; label(rv, row, "US % of revenue", "%", indent=1); row += 1
R["pipe_pct"] = row; label(rv, row, "New launches % of revenue", "%", indent=1); row += 1
R["us_ca_g"] = row; label(rv, row, "US CA reported growth", "%", indent=1); row += 1
R["in_ca_g"] = row; label(rv, row, "Intl CA reported growth", "%", indent=1); row += 1
R["ls_g"] = row; label(rv, row, "Livestock growth", "%", indent=1); row += 1
TOTREV = R["tot"]

for y in YEARS:
    c = COL[y]
    p = COL.get(y - 1)
    if y <= 2026:
        v = SEG_HIST[y]
        put(rv, f"{c}{R['us_core']}", v[0], NUM)
        put(rv, f"{c}{R['in_core']}", v[2], NUM)
        put(rv, f"{c}{R['us_pipe']}", 0, NUM)
        put(rv, f"{c}{R['in_pipe']}", 0, NUM)
        put(rv, f"{c}{R['us_ls']}", v[1], NUM)
        put(rv, f"{c}{R['in_ls']}", v[3], NUM)
        put(rv, f"{c}{R['oth']}", v[4], NUM)
        if p:
            put(rv, f"{c}{R['us_g']}", f"={c}{R['us_core']}/{p}{R['us_core']}-1", PCT)
            put(rv, f"{c}{R['in_g']}", f"={c}{R['in_core']}/{p}{R['in_core']}-1", PCT)
    else:
        put(rv, f"{c}{R['us_g']}",
            f"=(1+{D('us_visits', y)})*(1+{D('us_price', y)})-1+{D('us_comp', y)}+{D('us_channel', y)}", PCT)
        put(rv, f"{c}{R['us_core']}", f"={p}{R['us_core']}*(1+{c}{R['us_g']})", NUM)
        put(rv, f"{c}{R['us_pipe']}", f"='Pipeline & AI'!{PCOLS[y]}{PIPE_US}", NUM)
        put(rv, f"{c}{R['in_g']}", f"={D('intl_mkt', y)}+{D('intl_comp', y)}", PCT)
        put(rv, f"{c}{R['in_core']}", f"={p}{R['in_core']}*(1+{c}{R['in_g']})", NUM)
        put(rv, f"{c}{R['in_pipe']}", f"='Pipeline & AI'!{PCOLS[y]}{PIPE_INTL}", NUM)
        put(rv, f"{c}{R['us_ls']}", f"={p}{R['us_ls']}*(1+{D('us_ls', y)})", NUM)
        put(rv, f"{c}{R['in_ls']}", f"={p}{R['in_ls']}*(1+{D('intl_ls', y)})", NUM)
        put(rv, f"{c}{R['oth']}", f"={p}{R['oth']}*(1+{D('other_g', y)})", NUM)
    put(rv, f"{c}{R['us_ca']}", f"={c}{R['us_core']}+{c}{R['us_pipe']}", NUM, bold=True)
    put(rv, f"{c}{R['in_ca']}", f"={c}{R['in_core']}+{c}{R['in_pipe']}", NUM, bold=True)
    put(rv, f"{c}{R['tot']}", f"={c}{R['us_ca']}+{c}{R['in_ca']}+{c}{R['us_ls']}+{c}{R['in_ls']}+{c}{R['oth']}",
        NUM, bold=True, fill=FILL_KEY)
    put(rv, f"{c}{R['ca']}", f"={c}{R['us_ca']}+{c}{R['in_ca']}", NUM)
    put(rv, f"{c}{R['ls']}", f"={c}{R['us_ls']}+{c}{R['in_ls']}", NUM)
    put(rv, f"{c}{R['ca_mix']}", f"={c}{R['ca']}/{c}{R['tot']}", PCT)
    put(rv, f"{c}{R['us']}", f"={c}{R['us_ca']}+{c}{R['us_ls']}", NUM)
    put(rv, f"{c}{R['intl']}", f"={c}{R['in_ca']}+{c}{R['in_ls']}", NUM)
    put(rv, f"{c}{R['us_mix']}", f"={c}{R['us']}/{c}{R['tot']}", PCT)
    put(rv, f"{c}{R['pipe_pct']}", f"=({c}{R['us_pipe']}+{c}{R['in_pipe']})/{c}{R['tot']}", PCT)
    if p:
        put(rv, f"{c}{R['tot_g']}", f"={c}{R['tot']}/{p}{R['tot']}-1", PCT)
        put(rv, f"{c}{R['us_ca_g']}", f"={c}{R['us_ca']}/{p}{R['us_ca']}-1", PCT)
        put(rv, f"{c}{R['in_ca_g']}", f"={c}{R['in_ca']}/{p}{R['in_ca']}-1", PCT)
        put(rv, f"{c}{R['ls_g']}", f"={c}{R['ls']}/{p}{R['ls']}-1", PCT)

# fix forward refs in Pipeline tab
for rr in (AI_PCT, AI_COST):
    for y in [E26] + PROJ:
        cell = pp[f"{PCOLS[y]}{rr}"]
        if isinstance(cell.value, str):
            cell.value = cell.value.replace("{TOTREV}", str(TOTREV))

# Franchise build (share of CA base business) -------------------------------
row += 1
year_header(rv, row, "Legacy top-down franchise split (cross-check only; superseded by Drug Build tab)", "% / $M")
row += 1
FR = [  # name, shares 2025..2031
    ("Simparica franchise (Simparica, Simparica Trio)", [.231, .245, .25, .253, .255, .255, .255]),
    ("Revolution / Revolution Plus / ProHeart / other paras", [.05, .048, .046, .045, .044, .043, .042]),
    ("Apoquel (incl. chewable)", [.175, .155, .14, .133, .128, .125, .123]),
    ("Cytopoint", [.083, .075, .065, .058, .054, .052, .05]),
    ("Librela", [.068, .062, .06, .06, .06, .06, .06]),
    ("Solensia", [.029, .03, .03, .03, .03, .03, .03]),
    ("Companion animal vaccines", [.114, .118, .12, .122, .123, .124, .125]),
    ("Companion animal anti-infectives (Convenia, Clavamox)", [.068, .069, .07, .07, .07, .07, .07]),
    ("Diagnostics & devices (Vetscan, Abaxis)", [.064, .07, .074, .078, .081, .084, .086]),
]
FY = [2025, 2026] + PROJ
fr_rows = []
for nm, shares in FR:
    label(rv, row, nm + " - share", "%", indent=1)
    for y, s in zip(FY, shares):
        put(rv, f"{COL[y]}{row}", s, PCT, fill=FILL_INPUT)
    label(rv, row + 1, nm, "$M", indent=2)
    for y in FY:
        c = COL[y]
        put(rv, f"{c}{row+1}", f"={c}{row}*({c}{R['us_core']}+{c}{R['in_core']})", NUM)
    fr_rows.append(row + 1)
    row += 2
label(rv, row, "Other companion animal pharma (residual)", "$M", indent=2)
for y in FY:
    c = COL[y]
    put(rv, f"{c}{row}", f"=({c}{R['us_core']}+{c}{R['in_core']})-SUM({','.join(f'{c}{x}' for x in fr_rows)})", NUM)
fr_rows.append(row); row += 1
label(rv, row, "New launches (Pipeline tab)", "$M", indent=2)
for y in FY:
    c = COL[y]
    put(rv, f"{c}{row}", f"={c}{R['us_pipe']}+{c}{R['in_pipe']}", NUM)
fr_rows.append(row); row += 1
label(rv, row, "Companion animal total (check = segment build)", "$M", bold=True)
CHK1 = row
for y in FY:
    c = COL[y]
    put(rv, f"{c}{row}", f"=SUM({','.join(f'{c}{x}' for x in fr_rows)})", NUM, bold=True)
row += 1
label(rv, row, "   check vs segment build (should be 0)", "$M")
for y in FY:
    c = COL[y]
    put(rv, f"{c}{row}", f"=ROUND({c}{CHK1}-{c}{R['ca']},3)", NUM)
row += 1
label(rv, row, "Key dermatology (Apoquel + Cytopoint)", "$M", bold=True)
for y in FY:
    c = COL[y]
    put(rv, f"{c}{row}", f"={c}{fr_rows[2]}+{c}{fr_rows[3]}", NUM, bold=True)
KEYDERM = row
row += 1
label(rv, row, "   key derm growth", "%")
for y in FY[1:]:
    c, p = COL[y], COL[y - 1]
    put(rv, f"{c}{row}", f"={c}{KEYDERM}/{p}{KEYDERM}-1", PCT)
row += 2
LS_SP = [("Cattle", .540), ("Swine", .169), ("Poultry", .156), ("Fish", .103), ("Sheep & other", .032)]
section(rv, row, "Livestock by species (FY25 actual mix [Z] held constant; history in Drug Build)")
row += 1
for nm, s in LS_SP:
    label(rv, row, nm, "$M", indent=1)
    put(rv, f"B{row}", s, PCT, fill=FILL_INPUT)
    for y in YEARS:
        c = COL[y]
        put(rv, f"{c}{row}", f"=$B{row}*{c}{R['ls']}", NUM)
    row += 1
row += 1
# Geography ------------------------------------------------------------------
year_header(rv, row, "Geography build", "$M")
row += 1
GEO = [("Europe, Africa & Middle East", .46), ("Latin America (Brazil, Mexico)", .21), ("Canada", .07),
       ("China", .06), ("Japan", .05), ("Australia", .07), ("Other Asia-Pacific", .08)]
label(rv, row, "United States", "$M", bold=True)
for y in YEARS:
    put(rv, f"{COL[y]}{row}", f"={COL[y]}{R['us']}", NUM, bold=True)
row += 1
label(rv, row, "   US growth", "%")
for y in YEARS[1:]:
    put(rv, f"{COL[y]}{row}", f"={COL[y]}{row-1}/{COL[y-1]}{row-1}-1", PCT)
row += 1
label(rv, row, "International", "$M", bold=True)
INTL_ROW = row
for y in YEARS:
    put(rv, f"{COL[y]}{row}", f"={COL[y]}{R['intl']}", NUM, bold=True)
row += 1
label(rv, row, "   International growth", "%")
for y in YEARS[1:]:
    put(rv, f"{COL[y]}{row}", f"={COL[y]}{row-1}/{COL[y-1]}{row-1}-1", PCT)
row += 1
for nm, s in GEO:
    label(rv, row, nm, "$M", indent=1)
    put(rv, f"B{row}", s, PCT, fill=FILL_INPUT)
    for y in YEARS:
        put(rv, f"{COL[y]}{row}", f"=$B{row}*{COL[y]}{INTL_ROW}", NUM)
    row += 1
label(rv, row, "Contract mfg / other (unallocated)", "$M", indent=1)
for y in YEARS:
    put(rv, f"{COL[y]}{row}", f"={COL[y]}{R['oth']}", NUM)
row += 1
label(rv, row, "Total (check)", "$M", bold=True)
for y in YEARS:
    c = COL[y]
    put(rv, f"{c}{row}", f"={c}{R['us']}+{c}{INTL_ROW}+{c}{R['oth']}", NUM, bold=True)
row += 1
label(rv, row, "Emerging markets % revenue (LatAm + China + other APAC), est.", "%", indent=1)
for y in YEARS:
    c = COL[y]
    put(rv, f"{c}{row}", f"=({c}{row-8}+{c}{row-6}+{c}{row-3})/{c}{R['tot']}", PCT)
# note: rows row-7 (LatAm), row-5 (China), row-2 (Other APAC)

# ---------------------------------------------------------------- Income Statement
is_ = sheet("Income Statement")
title(is_, "Income Statement (adjusted basis with GAAP bridge)",
      "History approximated to reported adj. EPS ($4.65 / $5.10 / $5.61 / $6.02 / ~$6.29) - verify line items vs 10-K. "
      "2026E anchored to FY26 guide (rev $9.22-9.32B, adj. EPS $6.25-6.35).")
year_header(is_, 4, "Income statement")
I = {}
lines = [
    ("rev", "Revenue", True), ("rev_g", "  growth", False), ("cogs", "Cost of sales (adj.)", False),
    ("gp", "Gross profit", True), ("gm", "  gross margin", False), ("sga", "SG&A", False),
    ("sga_p", "  % revenue", False), ("rd", "R&D (pre AI savings)", False), ("rd_p", "  % revenue", False),
    ("ai", "AI efficiency savings (R&D/G&A)", False), ("ebit", "Adj. EBIT", True), ("ebit_m", "  margin", False),
    ("da", "Depreciation & non-acquired amortisation", False), ("ebitda", "Adj. EBITDA", True),
    ("ebitda_m", "  margin", False), ("ebitda_g", "  growth", False), ("aur_ebitda", "  memo: (unused)", False),
    ("amort", "Amortisation of acquired intangibles", False), ("oneoff", "Restructuring, impairments & other", False),
    ("gebit", "GAAP operating income", True), ("intexp", "Interest expense", False), ("intinc", "Interest income", False),
    ("netint", "Net interest expense", False), ("pbt", "GAAP pre-tax income", True), ("tax_r", "  tax rate", False),
    ("tax", "Income tax", False), ("ni", "GAAP net income", True), ("addback", "After-tax adjustments", False),
    ("adjni", "Adjusted net income", True), ("adjni_g", "  growth", False), ("sh", "Diluted shares (avg, M)", False),
    ("sh_g", "  change", False), ("geps", "GAAP diluted EPS", False), ("eps", "Adjusted diluted EPS", True),
    ("eps_g", "  growth", False), ("dps", "Dividend per share", False), ("payout", "  payout ratio", False),
    ("sbc", "Stock-based comp (in opex)", False), ("ebitda_ps", "EBITDA per share", False),
    ("incr", "Incremental EBITDA margin", False), ("ca_mix", "Memo: companion animal mix", False),
]
row = 5
for k, lab, b in lines:
    I[k] = row
    label(is_, row, lab, bold=b)
    row += 1
# Source: Zoetis 10-K FY21-FY25 (adj. EPS, adj. net income reconciliation, depreciation/amortisation, interest,
# R&D, ETR, diluted shares, dividends paid per share via XBRL); FY25 adj. cost lines from Q4'25 release (8-K 12-Feb-26).
# 2026E: FY26 guidance (8-K 5-Nov-26): adj. COGS ~29%, adj. R&D $705-715M, adj. interest & other ~$215M, ETR ~20%.
HIST_PL = {  # gm (adj), rd (adj), da (ex-PPA), amort (PPA), oneoff (sig. items pre-tax), int exp, int inc, tax, sh, adj eps, dps
    2021: dict(gm=.705, rd=508, da=273, amort=175, oneoff=30, ie=224, ii=6, t=.182, sh=476.7, eps=4.70, dps=1.075),
    2022: dict(gm=.697, rd=539, da=306, amort=160, oneoff=30, ie=221, ii=50, t=.205, sh=470.4, eps=4.88, dps=1.35),
    2023: dict(gm=.702, rd=614, da=338, amort=153, oneoff=-24, ie=239, ii=103, t=.203, sh=462.3, eps=5.32, dps=1.557),
    2024: dict(gm=.707, rd=684, da=357, amort=140, oneoff=97, ie=225, ii=106, t=.203, sh=454.8, eps=5.92, dps=1.796),
    2025: dict(gm=.719, rd=696, da=359, amort=128, oneoff=84, ie=222, ii=93, t=.204, sh=443.8, eps=6.41, dps=2.03),
    2026: dict(gm=.709, rd=710, da=360, amort=118, oneoff=265, ie=None, ii=None, t=.20, sh=415.0, eps=None, dps=2.12),
}
for y in YEARS:
    c = COL[y]
    p = COL.get(y - 1)
    put(is_, f"{c}{I['rev']}", f"='Revenue Model'!{c}{TOTREV}", NUM, bold=True)
    if p:
        put(is_, f"{c}{I['rev_g']}", f"={c}{I['rev']}/{p}{I['rev']}-1", PCT)
    put(is_, f"{c}{I['gp']}", f"={c}{I['rev']}*{c}{I['gm']}", NUM, bold=True)
    put(is_, f"{c}{I['cogs']}", f"={c}{I['gp']}-{c}{I['rev']}", NUM)
    put(is_, f"{c}{I['sga_p']}", f"={c}{I['sga']}/{c}{I['rev']}", PCT)
    put(is_, f"{c}{I['rd_p']}", f"={c}{I['rd']}/{c}{I['rev']}", PCT)
    put(is_, f"{c}{I['ebit']}", f"={c}{I['gp']}-{c}{I['sga']}-{c}{I['rd']}+{c}{I['ai']}", NUM, bold=True)
    put(is_, f"{c}{I['ebit_m']}", f"={c}{I['ebit']}/{c}{I['rev']}", PCT)
    put(is_, f"{c}{I['ebitda']}", f"={c}{I['ebit']}+{c}{I['da']}", NUM, bold=True, fill=FILL_KEY)
    put(is_, f"{c}{I['ebitda_m']}", f"={c}{I['ebitda']}/{c}{I['rev']}", PCT)
    if p:
        put(is_, f"{c}{I['ebitda_g']}", f"={c}{I['ebitda']}/{p}{I['ebitda']}-1", PCT)
        put(is_, f"{c}{I['adjni_g']}", f"={c}{I['adjni']}/{p}{I['adjni']}-1", PCT)
        put(is_, f"{c}{I['sh_g']}", f"={c}{I['sh']}/{p}{I['sh']}-1", PCT)
        put(is_, f"{c}{I['eps_g']}", f"={c}{I['eps']}/{p}{I['eps']}-1", PCT)
        put(is_, f"{c}{I['incr']}", f"=({c}{I['ebitda']}-{p}{I['ebitda']})/({c}{I['rev']}-{p}{I['rev']})", PCT)
    put(is_, f"{c}{I['gebit']}", f"={c}{I['ebit']}-{c}{I['amort']}-{c}{I['oneoff']}", NUM, bold=True)
    put(is_, f"{c}{I['netint']}", f"={c}{I['intexp']}-{c}{I['intinc']}", NUM)
    put(is_, f"{c}{I['pbt']}", f"={c}{I['gebit']}-{c}{I['netint']}", NUM, bold=True)
    put(is_, f"{c}{I['tax']}", f"={c}{I['pbt']}*{c}{I['tax_r']}", NUM)
    put(is_, f"{c}{I['ni']}", f"={c}{I['pbt']}-{c}{I['tax']}", NUM, bold=True)
    put(is_, f"{c}{I['addback']}", f"=({c}{I['amort']}+{c}{I['oneoff']})*(1-{c}{I['tax_r']})", NUM)
    put(is_, f"{c}{I['adjni']}", f"={c}{I['ni']}+{c}{I['addback']}", NUM, bold=True)
    put(is_, f"{c}{I['geps']}", f"={c}{I['ni']}/{c}{I['sh']}", EPS)
    put(is_, f"{c}{I['eps']}", f"={c}{I['adjni']}/{c}{I['sh']}", EPS, bold=True, fill=FILL_KEY)
    put(is_, f"{c}{I['payout']}", f"={c}{I['dps']}/{c}{I['eps']}", PCT)
    put(is_, f"{c}{I['sbc']}", f"={c}{I['rev']}*0.008", NUM)
    put(is_, f"{c}{I['ebitda_ps']}", f"={c}{I['ebitda']}/{c}{I['sh']}", EPS)
    put(is_, f"{c}{I['ca_mix']}", f"='Revenue Model'!{c}{R['ca_mix']}", PCT)
    if y in HIST_PL:
        h = HIST_PL[y]
        put(is_, f"{c}{I['gm']}", h["gm"], PCT, fill=FILL_INPUT)
        put(is_, f"{c}{I['rd']}", h["rd"], NUM, fill=FILL_INPUT)
        put(is_, f"{c}{I['ai']}", 0, NUM)
        put(is_, f"{c}{I['da']}", h["da"], NUM, fill=FILL_INPUT)
        put(is_, f"{c}{I['amort']}", h["amort"], NUM, fill=FILL_INPUT)
        put(is_, f"{c}{I['oneoff']}", h["oneoff"], NUM, fill=FILL_INPUT)
        put(is_, f"{c}{I['tax_r']}", h["t"], PCT, fill=FILL_INPUT)
        put(is_, f"{c}{I['sh']}", h["sh"], NUM1, fill=FILL_INPUT)
        put(is_, f"{c}{I['dps']}", h["dps"], EPS, fill=FILL_INPUT)
        if y in HIST:
            put(is_, f"{c}{I['intexp']}", h["ie"], NUM, fill=FILL_INPUT)
            put(is_, f"{c}{I['intinc']}", h["ii"], NUM, fill=FILL_INPUT)
            # SG&A plug so adj. EPS ties to reported
            target_adjni = h["eps"] * h["sh"]
            pbt_adj = target_adjni / (1 - h["t"])
            ebit = pbt_adj + h["ie"] - h["ii"]
            put(is_, f"{c}{I['sga']}",
                f"={c}{I['gp']}-{c}{I['rd']}-{round(ebit, 1)}", NUM)
        else:  # 2026E
            put(is_, f"{c}{I['sga']}", 2365, NUM, fill=FILL_INPUT)  # FY26 guide adj. SG&A $2,340-2,370M
            put(is_, f"{c}{I['intexp']}", 250, NUM, fill=FILL_INPUT)  # 9M'26 $185M run-rate
            put(is_, f"{c}{I['intinc']}", 35, NUM, fill=FILL_INPUT)   # so net = guide ~$215M
    else:
        put(is_, f"{c}{I['gm']}", f"={D('gm', y)}", PCT)
        put(is_, f"{c}{I['sga']}", f"={c}{I['rev']}*{D('sga', y)}", NUM)
        put(is_, f"{c}{I['rd']}", f"={c}{I['rev']}*{D('rd', y)}", NUM)
        put(is_, f"{c}{I['ai']}", f"={c}{I['rev']}*{D('ai_rd_bps', y)}", NUM)
        put(is_, f"{c}{I['da']}", f"={c}{I['rev']}*0.048", NUM)
        put(is_, f"{c}{I['amort']}", f"={p}{I['amort']}-5", NUM)
        put(is_, f"{c}{I['oneoff']}", 0, NUM)
        put(is_, f"{c}{I['tax_r']}", 0.20, PCT, fill=FILL_INPUT)
        # blended cost: 2.75% while the 0.25% convert is outstanding; 3.5% from 2029 (convert matures Jun-29,
        # 2027-28 maturities of $2.1B refinanced at ~5%). Cash yield 2.5%.
        put(is_, f"{c}{I['intexp']}", f"='Balance Sheet'!{p}{{DEBT}}*{0.0275 if y < 2029 else 0.035}", NUM)
        put(is_, f"{c}{I['intinc']}", f"='Balance Sheet'!{p}{{CASH}}*0.025", NUM)
        put(is_, f"{c}{I['sh']}", f"=('Balance Sheet'!{p}{{SHYE}}+'Balance Sheet'!{c}{{SHYE}})/2", NUM1)
        put(is_, f"{c}{I['dps']}", f"={p}{I['dps']}*(1+{D('dps_g', y)})", EPS)

# ---------------------------------------------------------------- Balance Sheet
bs = sheet("Balance Sheet")
title(bs, "Balance Sheet", "2023A-2025A from Zoetis 10-K (SEC XBRL); other current/non-current lines are residuals that tie to filed totals. Cash is the plug via the "
      "cash flow statement; balance check row must be zero.")
year_header(bs, 4, "Balance sheet")
B = {}
bl = [("cash", "Cash & equivalents", False), ("ar", "Accounts receivable", False), ("inv", "Inventories", False),
      ("oca", "Other current assets", False), ("tca", "Total current assets", True), ("ppe", "PP&E, net", False),
      ("gw", "Goodwill", False), ("intang", "Identifiable intangibles", False), ("olta", "Other non-current assets", False),
      ("ta", "TOTAL ASSETS", True), ("ap", "Accounts payable", False), ("accr", "Accrued & other current liabilities", False),
      ("debt", "Total debt (ST + LT, incl. converts)", False), ("oltl", "Other non-current liabilities", False),
      ("tl", "TOTAL LIABILITIES", True), ("eq", "Shareholders' equity", True), ("tle", "TOTAL LIABILITIES & EQUITY", True),
      ("chk", "Balance check (should be 0)", False), (None, "", False), ("dso", "DSO (days)", False),
      ("dio", "DIO (days, on COGS)", False), ("dpo", "DPO (days, on COGS)", False), ("accr_p", "Accrued % revenue", False),
      ("nwc", "Trade working capital", False), ("nwc_p", "  % revenue", False), ("nd", "Net debt", True),
      ("lev", "Net debt / EBITDA", False), ("shye", "Shares outstanding, year-end (M)", False),
      ("bvps", "Book value per share", False), ("roic", "ROIC (adj. EBIT after tax / (equity + net debt))", False)]
row = 5
for k, lab, b in bl:
    if k:
        B[k] = row
        label(bs, row, lab, bold=b)
    row += 1
BS_HIST = {  # Zoetis 10-K balance sheets via SEC XBRL; 'other' lines are derived residuals so totals tie to filed totals
    2023: dict(cash=2041, ar=1304, inv=2564, oca=434, ppe=3204, gw=2759, intang=1338, olta=642, ap=411, accr=1475,
               debt=6567, oltl=842, shye=458.4),
    2024: dict(cash=1987, ar=1316, inv=2306, oca=377, ppe=3391, gw=2724, intang=1127, olta=1009, ap=433, accr=1629,
               debt=6570, oltl=835, shye=448.5),
    2025: dict(cash=2312, ar=1590, inv=2430, oca=436, ppe=3681, gw=2767, intang=998, olta=1253, ap=487, accr=1748,
               debt=9042, oltl=859, shye=424.9),
}
BS_YEARS = [2023, 2024, 2025, 2026] + PROJ
for y in BS_YEARS:
    c = COL[y]
    p = COL.get(y - 1)
    if y in BS_HIST:
        h = BS_HIST[y]
        for k in ("cash", "ar", "inv", "oca", "ppe", "gw", "intang", "olta", "ap", "accr", "debt", "oltl", "shye"):
            put(bs, f"{c}{B[k]}", h[k], NUM1 if k == "shye" else NUM, fill=FILL_INPUT)
        put(bs, f"{c}{B['eq']}", f"={c}{B['ta']}-{c}{B['tl']}", NUM, bold=True)
    else:
        put(bs, f"{c}{B['cash']}", f"='Cash Flow'!{c}{{ENDCASH}}", NUM)
        put(bs, f"{c}{B['ar']}", f"='Income Statement'!{c}{I['rev']}*{c}{B['dso']}/365", NUM)
        put(bs, f"{c}{B['inv']}", f"=-'Income Statement'!{c}{I['cogs']}*{c}{B['dio']}/365", NUM)
        put(bs, f"{c}{B['oca']}", f"={p}{B['oca']}", NUM)
        put(bs, f"{c}{B['ppe']}", f"={p}{B['ppe']}+'Cash Flow'!{c}{{CAPEXPOS}}-'Income Statement'!{c}{I['da']}", NUM)
        put(bs, f"{c}{B['gw']}", f"={p}{B['gw']}", NUM)
        put(bs, f"{c}{B['intang']}", f"={p}{B['intang']}-'Income Statement'!{c}{I['amort']}", NUM)
        put(bs, f"{c}{B['olta']}", f"={p}{B['olta']}", NUM)
        put(bs, f"{c}{B['ap']}", f"=-'Income Statement'!{c}{I['cogs']}*{c}{B['dpo']}/365", NUM)
        put(bs, f"{c}{B['accr']}", f"='Income Statement'!{c}{I['rev']}*{c}{B['accr_p']}", NUM)
        put(bs, f"{c}{B['debt']}", f"={p}{B['debt']}+'Cash Flow'!{c}{{DEBTCHG}}", NUM)
        put(bs, f"{c}{B['oltl']}", f"={p}{B['oltl']}", NUM)
        put(bs, f"{c}{B['eq']}", f"={p}{B['eq']}+'Income Statement'!{c}{I['ni']}+'Income Statement'!{c}{I['sbc']}"
                                  f"-'Cash Flow'!{c}{{DIVPOS}}-'Cash Flow'!{c}{{BBPOS}}", NUM, bold=True)
        put(bs, f"{c}{B['dso']}", f"={p}{B['dso']}", "0")
        put(bs, f"{c}{B['dio']}", f"={p}{B['dio']}", "0")
        put(bs, f"{c}{B['dpo']}", f"={p}{B['dpo']}", "0")
        put(bs, f"{c}{B['accr_p']}", f"={p}{B['accr_p']}", PCT)
        put(bs, f"{c}{B['shye']}", f"={p}{B['shye']}-'Cash Flow'!{c}{{BBPOS}}/'Cash Flow'!{c}{{PX}}+{p}{B['shye']}*0.003",
            NUM1)
    put(bs, f"{c}{B['tca']}", f"=SUM({c}{B['cash']}:{c}{B['oca']})", NUM, bold=True)
    put(bs, f"{c}{B['ta']}", f"={c}{B['tca']}+SUM({c}{B['ppe']}:{c}{B['olta']})", NUM, bold=True)
    put(bs, f"{c}{B['tl']}", f"=SUM({c}{B['ap']}:{c}{B['oltl']})", NUM, bold=True)
    put(bs, f"{c}{B['tle']}", f"={c}{B['tl']}+{c}{B['eq']}", NUM, bold=True)
    put(bs, f"{c}{B['chk']}", f"=ROUND({c}{B['ta']}-{c}{B['tle']},2)", NUM)
    if y in BS_HIST:
        put(bs, f"{c}{B['dso']}", f"={c}{B['ar']}/'Income Statement'!{c}{I['rev']}*365", "0")
        put(bs, f"{c}{B['dio']}", f"={c}{B['inv']}/-'Income Statement'!{c}{I['cogs']}*365", "0")
        put(bs, f"{c}{B['dpo']}", f"={c}{B['ap']}/-'Income Statement'!{c}{I['cogs']}*365", "0")
        put(bs, f"{c}{B['accr_p']}", f"={c}{B['accr']}/'Income Statement'!{c}{I['rev']}", PCT)
    put(bs, f"{c}{B['nwc']}", f"={c}{B['ar']}+{c}{B['inv']}-{c}{B['ap']}", NUM)
    put(bs, f"{c}{B['nwc_p']}", f"={c}{B['nwc']}/'Income Statement'!{c}{I['rev']}", PCT)
    put(bs, f"{c}{B['nd']}", f"={c}{B['debt']}-{c}{B['cash']}", NUM, bold=True, fill=FILL_KEY)
    put(bs, f"{c}{B['lev']}", f"={c}{B['nd']}/'Income Statement'!{c}{I['ebitda']}", MULT)
    put(bs, f"{c}{B['bvps']}", f"={c}{B['eq']}/{c}{B['shye']}", EPS)
    put(bs, f"{c}{B['roic']}", f"='Income Statement'!{c}{I['ebit']}*(1-'Income Statement'!{c}{I['tax_r']})"
                               f"/({c}{B['eq']}+{c}{B['nd']})", PCT)

# ---------------------------------------------------------------- Cash Flow
cf = sheet("Cash Flow")
title(cf, "Cash Flow Statement & Capital Allocation",
      "Policy: dividends first; Buyback % of residual FCF per Drivers; remainder repays debt. 2026E buyback/debt are "
      "inputs (9M'26 10-Q actuals + Q4 estimate). Historic FCF = 10-K operating cash flow less capex.")
year_header(cf, 4, "Cash flow")
C = {}
cl = [("ni", "GAAP net income", False), ("da", "Depreciation & amortisation (incl. acquired)", False),
      ("sbc", "Stock-based compensation", False), ("d_ar", "(Increase) in receivables", False),
      ("d_inv", "(Increase) in inventories", False), ("d_oca", "(Increase) in other current assets", False),
      ("d_ap", "Increase in payables", False), ("d_accr", "Increase in accrued liabilities", False),
      ("cfo", "Cash from operations", True), ("capex", "Capital expenditure", False),
      ("capex_p", "  capex % revenue", False), ("fcf", "Free cash flow", True), ("fcf_conv", "  FCF / adj. net income", False),
      ("fcf_ebitda", "  FCF / EBITDA", False), ("fcfps", "  FCF per share", False), ("div", "Dividends paid", False),
      ("post", "FCF after dividends", True), ("bb", "Share repurchases", False), ("debtchg", "Net debt issuance / (repayment)", False),
      ("netchg", "Net change in cash", True), ("begcash", "Beginning cash", False), ("endcash", "Ending cash", True),
      (None, "", False), ("px", "Avg. repurchase price ($/sh)", False), ("bbsh", "Shares repurchased (M)", False),
      ("bb_y", "Buyback yield on avg mkt cap", False), ("hist_fcf", "Memo: historic FCF (10-K CFO - capex)", False),
      ("hist_capex", "Memo: historic capex", False)]
row = 5
for k, lab, b in cl:
    if k:
        C[k] = row
        label(cf, row, lab, bold=b)
    row += 1
HFCF = {2021: (1736, 477), 2022: (1326, 586), 2023: (1621, 732), 2024: (2298, 655), 2025: (2283, 621)}  # 10-K
for y, (f, cx) in HFCF.items():
    put(cf, f"{COL[y]}{C['hist_fcf']}", f, NUM)
    put(cf, f"{COL[y]}{C['hist_capex']}", cx, NUM)
    put(cf, f"{COL[y]}{C['fcf']}", f"={COL[y]}{C['hist_fcf']}", NUM, bold=True)
    put(cf, f"{COL[y]}{C['capex']}", f"=-{COL[y]}{C['hist_capex']}", NUM)
    put(cf, f"{COL[y]}{C['fcf_conv']}", f"={COL[y]}{C['fcf']}/'Income Statement'!{COL[y]}{I['adjni']}", PCT)
    put(cf, f"{COL[y]}{C['fcf_ebitda']}", f"={COL[y]}{C['fcf']}/'Income Statement'!{COL[y]}{I['ebitda']}", PCT)
ENTRY_PX = 80.15  # last trade 21-Dec-2026
for y in [2026] + PROJ:
    c, p = COL[y], COL[y - 1]
    put(cf, f"{c}{C['ni']}", f"='Income Statement'!{c}{I['ni']}", NUM)
    put(cf, f"{c}{C['da']}", f"='Income Statement'!{c}{I['da']}+'Income Statement'!{c}{I['amort']}", NUM)
    put(cf, f"{c}{C['sbc']}", f"='Income Statement'!{c}{I['sbc']}", NUM)
    for k, bk, sign in (("d_ar", "ar", -1), ("d_inv", "inv", -1), ("d_oca", "oca", -1), ("d_ap", "ap", 1),
                        ("d_accr", "accr", 1)):
        s = "-" if sign < 0 else ""
        put(cf, f"{c}{C[k]}", f"={s}('Balance Sheet'!{c}{B[bk]}-'Balance Sheet'!{p}{B[bk]})", NUM)
    put(cf, f"{c}{C['cfo']}", f"=SUM({c}{C['ni']}:{c}{C['d_accr']})", NUM, bold=True)
    if y == 2026:
        put(cf, f"{c}{C['capex']}", -500, NUM, fill=FILL_INPUT)  # 9M'26 $334M (10-Q)
    else:
        put(cf, f"{c}{C['capex']}", f"=-'Income Statement'!{c}{I['rev']}*{D('capex', y)}", NUM)
    put(cf, f"{c}{C['capex_p']}", f"=-{c}{C['capex']}/'Income Statement'!{c}{I['rev']}", PCT)
    put(cf, f"{c}{C['fcf']}", f"={c}{C['cfo']}+{c}{C['capex']}", NUM, bold=True, fill=FILL_KEY)
    put(cf, f"{c}{C['fcf_conv']}", f"={c}{C['fcf']}/'Income Statement'!{c}{I['adjni']}", PCT)
    put(cf, f"{c}{C['fcf_ebitda']}", f"={c}{C['fcf']}/'Income Statement'!{c}{I['ebitda']}", PCT)
    put(cf, f"{c}{C['fcfps']}", f"={c}{C['fcf']}/'Income Statement'!{c}{I['sh']}", EPS)
    put(cf, f"{c}{C['div']}", f"=-'Income Statement'!{c}{I['dps']}*'Balance Sheet'!{p}{{SHYE}}", NUM)
    put(cf, f"{c}{C['post']}", f"={c}{C['fcf']}+{c}{C['div']}", NUM, bold=True)
    if y == 2026:
        put(cf, f"{c}{C['bb']}", -2000, NUM, fill=FILL_INPUT)   # 9M'26 $1,690M incl. excise (10-Q) + Q4 est.
        put(cf, f"{c}{C['debtchg']}", 0, NUM, fill=FILL_INPUT)    # no issuance/maturity in 2026 (10-Q debt table)
        put(cf, f"{c}{C['px']}", 91, EPS, fill=FILL_INPUT)        # 9M avg ~$94 (17.7M sh / $1,659M); Q3 $74.77
    else:
        put(cf, f"{c}{C['bb']}", f"=-MAX(0,{c}{C['post']})*{D('bb_pct', y)}", NUM)
        put(cf, f"{c}{C['debtchg']}", f"=-MAX(0,{c}{C['post']})*(1-{D('bb_pct', y)})", NUM)
        put(cf, f"{c}{C['px']}", f"={p}{C['px'] if y > 2027 else C['px']}*(1+{D('px_g', y)})" if y > 2027
            else f"={ENTRY_PX}*(1+{D('px_g', y)}/2)", EPS)
    put(cf, f"{c}{C['netchg']}", f"={c}{C['post']}+{c}{C['bb']}+{c}{C['debtchg']}", NUM, bold=True)
    put(cf, f"{c}{C['begcash']}", f"='Balance Sheet'!{p}{B['cash']}", NUM)
    put(cf, f"{c}{C['endcash']}", f"={c}{C['begcash']}+{c}{C['netchg']}", NUM, bold=True)
    put(cf, f"{c}{C['bbsh']}", f"=-{c}{C['bb']}/{c}{C['px']}", NUM1)
    put(cf, f"{c}{C['bb_y']}", f"=-{c}{C['bb']}/({c}{C['px']}*'Income Statement'!{c}{I['sh']})", PCT)

# resolve forward placeholders
REPL = {"{DEBT}": str(B["debt"]), "{CASH}": str(B["cash"]), "{SHYE}": str(B["shye"]),
        "{ENDCASH}": str(C["endcash"]), "{CAPEXPOS}": str(C["capex"]), "{DEBTCHG}": str(C["debtchg"]),
        "{DIVPOS}": str(C["div"]), "{BBPOS}": str(C["bb"]), "{PX}": str(C["px"])}
for ws in (is_, bs, cf):
    for rw in ws.iter_rows():
        for cell in rw:
            if isinstance(cell.value, str) and "{" in cell.value:
                v = cell.value
                for a, b2 in REPL.items():
                    v = v.replace(a, b2)
                cell.value = v
# capex / div / bb are negative in CF; BS formulas need positive amounts
for y in [2026] + PROJ:
    c = COL[y]
    bs[f"{c}{B['ppe']}"].value = bs[f"{c}{B['ppe']}"].value.replace(f"+'Cash Flow'!{c}{C['capex']}",
                                                                      f"-'Cash Flow'!{c}{C['capex']}")
    bs[f"{c}{B['eq']}"].value = bs[f"{c}{B['eq']}"].value.replace(
        f"-'Cash Flow'!{c}{C['div']}-'Cash Flow'!{c}{C['bb']}", f"+'Cash Flow'!{c}{C['div']}+'Cash Flow'!{c}{C['bb']}")
    bs[f"{c}{B['shye']}"].value = bs[f"{c}{B['shye']}"].value.replace(
        f"-'Cash Flow'!{c}{C['bb']}/", f"+'Cash Flow'!{c}{C['bb']}/")
# 2026 shares: guide-implied average is an input; YE derived from buyback
is_[f"{COL[2026]}{I['sh']}"].value = 415.0  # 9M'26 avg 417.3M, Q3 411.6M (10-Q)

# ---------------------------------------------------------------- Returns
rt = sheet("Returns (3Y)", {"B": 14, "C": 13, "D": 13, "E": 13, "F": 13})
title(rt, "3-Year Holding Period Return - live scenario",
      "Entry Dec-2026, exit Dec-2029 on NTM (2030E) earnings. This is the number the position is sized on.")
put(rt, "A4", "Scenario", font=F_BOLD); put(rt, "C4", "=Drivers!D4", font=F_BOLD)
rows_rt = [
    ("Entry price ($, 21-Dec-2026)", ENTRY_PX, EPS),
    ("Diluted shares (YE26, M)", f"='Balance Sheet'!{COL[2026]}{B['shye']}", NUM1),
    ("Market cap ($M)", "=C5*C6", NUM),
    ("Net debt YE26 ($M)", f"='Balance Sheet'!{COL[2026]}{B['nd']}", NUM),
    ("Enterprise value ($M)", "=C7+C8", NUM),
    ("P/E 2026E", f"=C5/'Income Statement'!{COL[2026]}{I['eps']}", MULT),
    ("P/E 2027E (NTM)", f"=C5/'Income Statement'!{COL[2027]}{I['eps']}", MULT),
    ("EV/EBITDA 2027E (NTM)", f"=C9/'Income Statement'!{COL[2027]}{I['ebitda']}", MULT),
    ("FCF yield 2027E", f"='Cash Flow'!{COL[2027]}{C['fcf']}/C7", PCT),
    ("Dividend yield 2027E", f"='Income Statement'!{COL[2027]}{I['dps']}/C5", PCT),
    ("", None, None),
    ("Exit: NTM adj. EPS (2030E)", f"='Income Statement'!{COL[2030]}{I['eps']}", EPS),
    ("Exit P/E", f"={D('exit_pe', 2029)}", MULT),
    ("Exit price - P/E method", "=C16*C17", EPS),
    ("Exit: NTM EBITDA (2030E)", f"='Income Statement'!{COL[2030]}{I['ebitda']}", NUM),
    ("Exit EV/EBITDA", f"={D('exit_ev', 2029)}", MULT),
    ("Net debt YE29", f"='Balance Sheet'!{COL[2029]}{B['nd']}", NUM),
    ("Shares YE29 (M)", f"='Balance Sheet'!{COL[2029]}{B['shye']}", NUM1),
    ("Exit price - EV/EBITDA method", "=(C19*C20-C21)/C22", EPS),
    ("Exit price used (average of methods)", "=AVERAGE(C18,C23)", EPS),
    ("Dividends received 2027-29 ($/sh)", f"=SUM('Income Statement'!{COL[2027]}{I['dps']}:'Income Statement'!{COL[2029]}{I['dps']})", EPS),
    ("Total value at exit ($/sh)", "=C24+C25", EPS),
    ("Multiple of money", "=C26/C5", '0.00"x"'),
    ("3-year IRR", "=IRR(C33:F33)", PCT),
    ("EPS CAGR 2026-2030 (what you must underwrite)", f"=('Income Statement'!{COL[2030]}{I['eps']}/'Income Statement'!{COL[2026]}{I['eps']})^(1/4)-1", PCT),
    ("Return from multiple (exit P/E vs entry NTM P/E)", "=(C17/C11)^(1/3)-1", PCT),
]
r = 5
for lab, f, fmt in rows_rt:
    label(rt, r, lab, bold=lab in ("3-year IRR", "Exit price used (average of methods)"))
    if f is not None:
        put(rt, f"C{r}", f, fmt, fill=FILL_INPUT if isinstance(f, float) else (FILL_KEY if lab == "3-year IRR" else None))
    r += 1
put(rt, "A32", "Cash flows ($/sh)", font=F_BOLD)
for col, txt in zip("CDEF", ["Dec-26", "Dec-27", "Dec-28", "Dec-29"]):
    put(rt, f"{col}32", txt, font=F_BOLD)
put(rt, "C33", "=-C5", EPS)
put(rt, "D33", f"='Income Statement'!{COL[2027]}{I['dps']}", EPS)
put(rt, "E33", f"='Income Statement'!{COL[2028]}{I['dps']}", EPS)
put(rt, "F33", f"='Income Statement'!{COL[2029]}{I['dps']}+C24", EPS)
put(rt, "A35", "Sensitivity: 3Y IRR to exit P/E (rows) x 2030E EPS (cols), dividends included", font=F_BOLD)
eps_grid = [6.5, 7.0, 7.5, 8.0, 8.5, 9.0]
pe_grid = [11, 13, 15, 17, 19, 21]
for j, e in enumerate(eps_grid):
    put(rt, f"{get_column_letter(3+j)}36", e, EPS, fill=FILL_INPUT)
for i, pe in enumerate(pe_grid):
    put(rt, f"B{37+i}", pe, MULT, fill=FILL_INPUT)
    for j in range(len(eps_grid)):
        cl_ = get_column_letter(3 + j)
        put(rt, f"{cl_}{37+i}", f"=(($B{37+i}*{cl_}$36+$C$25)/$C$5)^(1/3)-1", PCT)
put(rt, "A44", "Approximation: (exit value + undiscounted dividends)/entry, annualised over 3 years.", font=F_NOTE)

# ---------------------------------------------------------------- DCF Inputs
dc = sheet("DCF Inputs")
title(dc, "DCF Inputs (live scenario) - prepared for valuation work",
      "Unlevered FCF on adjusted EBIT (pre acquired-intangible amortisation, which is non-cash and largely non-deductible).")
year_header(dc, 4, "Unlevered free cash flow")
DCR = {}
dl = ["Adj. EBIT", "Tax on EBIT", "NOPAT", "D&A (non-acquired)", "Capex", "Change in working capital", "Unlevered FCF",
      "Discount period (mid-year from Dec-26)", "Discount factor", "PV of UFCF"]
for i, l in enumerate(dl):
    DCR[l] = 5 + i
    label(dc, 5 + i, l, bold=l in ("Unlevered FCF", "PV of UFCF"))
for k, y in enumerate(PROJ):
    c = COL[y]
    put(dc, f"{c}5", f"='Income Statement'!{c}{I['ebit']}", NUM)
    put(dc, f"{c}6", f"=-{c}5*'Income Statement'!{c}{I['tax_r']}", NUM)
    put(dc, f"{c}7", f"={c}5+{c}6", NUM)
    put(dc, f"{c}8", f"='Income Statement'!{c}{I['da']}", NUM)
    put(dc, f"{c}9", f"='Cash Flow'!{c}{C['capex']}", NUM)
    put(dc, f"{c}10", f"=SUM('Cash Flow'!{c}{C['d_ar']}:'Cash Flow'!{c}{C['d_accr']})", NUM)
    put(dc, f"{c}11", f"=SUM({c}7:{c}10)", NUM, bold=True, fill=FILL_KEY)
    put(dc, f"{c}12", k + 0.5, "0.0")
    put(dc, f"{c}13", f"=1/(1+$C$24)^{c}12", "0.000")
    put(dc, f"{c}14", f"={c}11*{c}13", NUM)
wacc = [("Risk-free rate (10Y UST)", .045, PCT), ("Equity risk premium", .05, PCT), ("Beta (5Y, vs S&P)", 1.0, "0.00"),
        ("Cost of equity", "=C17+C18*C19", PCT), ("Pre-tax cost of debt", .045, PCT), ("After-tax cost of debt", "=C21*(1-0.2)", PCT),
        ("Equity weight (market)", f"='Returns (3Y)'!C7/('Returns (3Y)'!C7+'Balance Sheet'!{COL[2026]}{B['debt']})", PCT),
        ("WACC", "=C23*C20+(1-C23)*C22", PCT), ("Terminal growth", .03, PCT),
        ("Terminal value (Gordon, on 2031E UFCF)", f"={COL[2031]}11*(1+C25)/(C24-C25)", NUM),
        ("PV of terminal value", f"=C26*{COL[2031]}13", NUM), ("Sum of PV UFCF", f"=SUM({COL[2027]}14:{COL[2031]}14)", NUM),
        ("Enterprise value", "=C27+C28", NUM), ("Less net debt YE26", f"='Balance Sheet'!{COL[2026]}{B['nd']}", NUM),
        ("Equity value", "=C29-C30", NUM), ("Per share (YE26 shares)", f"=C31/'Balance Sheet'!{COL[2026]}{B['shye']}", EPS),
        ("Upside vs entry", f"=C32/'Returns (3Y)'!C5-1", PCT), ("Implied EV / 2027E EBITDA", f"=C29/'Income Statement'!{COL[2027]}{I['ebitda']}", MULT),
        ("TV as % of EV", "=C27/C29", PCT)]
put(dc, "A16", "WACC & terminal value", font=F_BOLD)
for i, (lab, v, fmt) in enumerate(wacc):
    label(dc, 17 + i, lab, bold=lab in ("WACC", "Per share (YE26 shares)"))
    put(dc, f"C{17+i}", v, fmt, fill=FILL_INPUT if isinstance(v, float) else None)
put(dc, "A37", "DCF sensitivity (per share): WACC (rows) x terminal growth (cols)", font=F_BOLD)
tg = [.025, .03, .035, .04, .045]
wg = [.07, .075, .08, .085, .09]
for j, g in enumerate(tg):
    put(dc, f"{get_column_letter(3+j)}38", g, PCT, fill=FILL_INPUT)
pv_terms = "+".join(f"{COL[y]}11/(1+$B{{r}})^{COL[y]}12" for y in PROJ)
for i, w in enumerate(wg):
    rr = 39 + i
    put(dc, f"B{rr}", w, PCT, fill=FILL_INPUT)
    for j in range(len(tg)):
        cl_ = get_column_letter(3 + j)
        f = (f"=(({pv_terms.format(r=rr)})+{COL[2031]}11*(1+{cl_}$38)/($B{rr}-{cl_}$38)/(1+$B{rr})^{COL[2031]}12"
             f"-$C$30)/'Balance Sheet'!{COL[2026]}{B['shye']}")
        put(dc, f"{cl_}{rr}", f, EPS)

# ---------------------------------------------------------------- Alt Data
ad = sheet("Alt Data", {"A": 14, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14, "J": 60})
title(ad, "Alternative Data - Carbon Arc (US card panel, constant-shopper cohort) & pet ownership",
      "Source: Carbon Arc, US credit card panel (9 providers), constant-shopper panel, data refreshed 17-Dec-2026. "
      "Panel units, not $ market size: use YoY only.")
hdrs = ["Quarter", "Vet spend ($)", "Vet txns", "Spend/txn ($)", "Spend YoY", "Txns YoY", "Ticket YoY",
        "Chewy spend ($)", "Chewy YoY", "Comment"]
for i, h in enumerate(hdrs):
    c = ad.cell(row=4, column=1 + i, value=h)
    c.font = F_HDR
    c.fill = FILL_HDR
VET_SP = [6.02297e6, 6.82569e6, 6.87229e6, 6.78596e6, 7.91462e6, 8.37414e6, 1.0299e7, 1.06517e7, 1.14775e7,
          1.26725e7, 1.19639e7, 1.17331e7, 1.13949e7, 1.1614e7, 1.21455e7, 1.24067e7, 1.24789e7, 1.42469e7,
          1.3481e7, 1.33182e7, 1.33526e7, 1.46557e7, 1.59986e7, 1.50336e7, 1.54336e7, 1.64264e7, 1.69103e7,
          1.62671e7, 1.57628e7, 1.62402e7, 1.56881e7]
VET_TX = [21659, 25042, 26699, 25564, 29261, 29790, 35844, 37029, 39290, 43526, 42409, 39202, 36220, 37320, 38360,
          38609, 38071, 42059, 41731, 40183, 40276, 42780, 55366, 56887, 55636, 57655, 58168, 55371, 54804, 55879,
          55071]
CHEWY = [1.61789e7, 1.79782e7, 1.98446e7, 2.29182e7, 2.82793e7, 3.19949e7, 3.20873e7, 3.67577e7, 3.88162e7,
         4.30493e7, 4.58371e7, 5.491e7, 4.85315e7, 5.02712e7, 5.2681e7, 5.57288e7, 5.56187e7, 5.77158e7, 5.69474e7,
         5.99535e7, 5.99735e7, 6.03923e7, 6.11129e7, 6.28891e7, 6.12816e7, 6.41084e7, 6.34955e7, 6.57084e7,
         6.4592e7, 6.54334e7, 6.52214e7]
qs = [f"{y}Q{q}" for y in range(2019, 2027) for q in range(1, 5)][:31]
for i, q in enumerate(qs):
    rr = 5 + i
    put(ad, f"A{rr}", q)
    put(ad, f"B{rr}", VET_SP[i], NUM)
    put(ad, f"C{rr}", VET_TX[i], NUM)
    put(ad, f"D{rr}", f"=B{rr}/C{rr}", "0.0")
    put(ad, f"H{rr}", CHEWY[i], NUM)
    if i >= 4:
        put(ad, f"E{rr}", f"=B{rr}/B{rr-4}-1", PCT)
        put(ad, f"F{rr}", f"=C{rr}/C{rr-4}-1", PCT)
        put(ad, f"G{rr}", f"=D{rr}/D{rr-4}-1", PCT)
        put(ad, f"I{rr}", f"=H{rr}/H{rr-4}-1", PCT)
    if q in ("2024Q3", "2024Q4", "2025Q1", "2025Q2"):
        put(ad, f"J{rr}", "Panel/merchant-mapping break in txn count (+29% QoQ step); txn & ticket YoY invalid "
                          "until 2025Q3", font=F_NOTE)
    if q == "2026Q3":
        put(ad, f"J{rr}", "Txns -5.3% matches ZTS-reported canine visits ~-5%; ticket now NEGATIVE -> price no "
                          "longer offsets volume", font=F_NOTE)
r = 5 + len(qs) + 1
put(ad, f"A{r}", "Read-across", font=F_BOLD)
notes = [
    "1) Vet spend went from +8% YoY (4Q25) to -7% (3Q26). The 'fewer visits but bigger tickets' offset has broken.",
    "2) Spend/visit was +11% (4Q25) -> +4% (1Q26) -> +2% (2Q26) -> -2% (3Q26): affordability wall, consistent with ZTS "
    "taking price DOWN 1% in 3Q26.",
    "3) Chewy card spend +2.7% YoY in 3Q26 vs +21% CAGR 2019-22: e-commerce is a share shift, not a market expander.",
    "4) Product-level receipt data (Apoquel, Simparica, NexGard) tested and rejected: <$2k/quarter in panel - too thin.",
]
for i, t in enumerate(notes):
    put(ad, f"A{r+1+i}", t, font=F_BASE)
r += 7
put(ad, f"A{r}", "US pet ownership (household penetration) - secondary survey data, NOT Carbon Arc", font=F_BOLD)
po_h = ["Year", "APPA: HH owning any pet", "AVMA: HH w/ dogs", "AVMA: HH w/ cats", "Source / confidence"]
for i, h in enumerate(po_h):
    c = ad.cell(row=r + 1, column=1 + i, value=h)
    c.font = F_HDR
    c.fill = FILL_HDR
PO = [(1988, .56, None, None, "APPA NPOS first survey [Likely]"),
      (2008, .62, None, None, "APPA [Likely]"),
      (2016, .68, .384, .254, "APPA 2017-18 / AVMA 2017-18 Sourcebook (2016 data) [Likely]"),
      (2020, .67, .454, .321, "APPA / AVMA 2022 Sourcebook (2020-21 data) [Likely]"),
      (2022, .70, None, None, "APPA 2021-22 (pandemic peak) [Likely]"),
      (2024, .66, None, None, "APPA after methodology change ~66% [Guessing - verify]")]
for i, (y, a, dg, ct, s) in enumerate(PO):
    rr = r + 2 + i
    put(ad, f"A{rr}", y, "0")
    put(ad, f"B{rr}", a, PCT)
    if dg:
        put(ad, f"C{rr}", dg, PCT)
        put(ad, f"D{rr}", ct, PCT)
    put(ad, f"E{rr}", s, font=F_NOTE)
put(ad, f"A{r+9}", "Takeaway: penetration is ~2/3 of households and has been range-bound since ~2016. Pet COUNT growth "
                   "from here ~ household formation (~1%/yr) with a mix shift to cats (lower vet intensity). Ownership "
                   "is not the lever - care intensity per pet and affordability are.", font=F_BASE)

# ---------------------------------------------------------------- Scenarios
sc = sheet("Scenarios", {"A": 40, "B": 12})
title(sc, "Scenario Comparison (Bear / Base / Bull)",
      "Values below are the model re-run with Drivers!C4 = 1, 2, 3 (LibreOffice recalc). Flip the selector to reproduce "
      "any column live.")
if SCEN_VALUES:
    hdr_r = 4
    cols = ["Metric", "Year", "Bear", "Base", "Bull", "Prob-wtd"]
    for i, h in enumerate(cols):
        c = sc.cell(row=hdr_r, column=1 + i, value=h)
        c.font = F_HDR
        c.fill = FILL_HDR
    rr = hdr_r + 1
    for m in SCEN_VALUES["rows"]:
        put(sc, f"A{rr}", m["name"])
        put(sc, f"B{rr}", m["year"])
        for j, v in enumerate(m["vals"]):
            put(sc, f"{'CDE'[j]}{rr}", v, m["fmt"], font=F_BASE)
        if m.get("wtd", True):
            put(sc, f"F{rr}", f"=SUMPRODUCT(C{rr}:E{rr},Drivers!$C$5:$E$5)", m["fmt"], bold=True)
        rr += 1
    rr += 1
    put(sc, f"A{rr}", "Key driver differences", font=F_BOLD)
    rr += 1
    for t in SCEN_VALUES["notes"]:
        put(sc, f"A{rr}", t, font=F_NOTE)
        rr += 1

# ---------------------------------------------------------------- Drug build, patents, pipeline register, competitors, KPI map
import drug_tabs  # noqa: E402
DT = drug_tabs.build(globals())

# ---------------------------------------------------------------- Summary (first tab)
sm = wb.create_sheet("Summary", 0)
sm.sheet_view.showGridLines = False
for k, w in {"A": 44, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14}.items():
    sm.column_dimensions[k].width = w
title(sm, "Zoetis Inc. (NYSE: ZTS) - L/S Model Summary",
      "Price $80.15 (21-Dec-2026). 3-year hold. Live scenario per Drivers!C4. All $M except per share.")
put(sm, "A4", "Live scenario", font=F_BOLD)
put(sm, "B4", "=Drivers!D4", font=F_BOLD, fill=FILL_KEY)
hdr = ["", "2025A", "2026E", "2027E", "2028E", "2029E", "2030E"]
for i, h in enumerate(hdr):
    c = sm.cell(row=6, column=1 + i, value=h)
    c.font = F_HDR
    c.fill = FILL_HDR
SUMROWS = [
    ("Revenue", "Income Statement", I["rev"], NUM), ("  growth", "Income Statement", I["rev_g"], PCT),
    ("US companion animal growth", "Revenue Model", R["us_ca_g"], PCT),
    ("New launches % revenue", "Revenue Model", R["pipe_pct"], PCT),
    ("Adj. EBITDA", "Income Statement", I["ebitda"], NUM), ("  margin", "Income Statement", I["ebitda_m"], PCT),
    ("Adj. EPS", "Income Statement", I["eps"], EPS), ("  growth", "Income Statement", I["eps_g"], PCT),
    ("Free cash flow", "Cash Flow", C["fcf"], NUM), ("Net debt / EBITDA", "Balance Sheet", B["lev"], MULT),
    ("Diluted shares (avg)", "Income Statement", I["sh"], NUM1),
    ("AI top-line contribution ($M)", "Pipeline & AI", AI_DELTA, NUM),
]
for i, (lab, shn, rw, fmt) in enumerate(SUMROWS):
    rr = 7 + i
    put(sm, f"A{rr}", lab, font=F_BASE)
    for j, y in enumerate([2025, 2026, 2027, 2028, 2029, 2030]):
        col = get_column_letter(2 + j)
        src_col = PCOLS.get(y) if shn == "Pipeline & AI" else COL[y]
        if shn == "Pipeline & AI" and y == 2025:
            continue
        put(sm, f"{col}{rr}", f"='{shn}'!{src_col}{rw}", fmt)
r = 7 + len(SUMROWS) + 1
put(sm, f"A{r}", "Valuation & 3-year return (live scenario)", font=F_BOLD)
for i, (lab, ref, fmt) in enumerate([
    ("P/E 2027E", "='Returns (3Y)'!C11", MULT), ("EV/EBITDA 2027E", "='Returns (3Y)'!C12", MULT),
    ("FCF yield 2027E", "='Returns (3Y)'!C13", PCT), ("Exit price Dec-29 (avg P/E & EV/EBITDA)", "='Returns (3Y)'!C24", EPS),
    ("3-year IRR (incl. dividends)", "='Returns (3Y)'!C28", PCT), ("DCF value per share", "='DCF Inputs'!C32", EPS),
]):
    put(sm, f"A{r+1+i}", lab, font=F_BASE)
    put(sm, f"B{r+1+i}", ref, fmt, fill=FILL_KEY if "IRR" in lab else None)
r += 8
put(sm, f"A{r}", "Model checks", font=F_BOLD)
put(sm, f"A{r+1}", "Balance sheet balances (sum of |check| 2026-31)")
put(sm, f"B{r+1}", f"=SUMPRODUCT(ABS('Balance Sheet'!{COL[2026]}{B['chk']}:{COL[2031]}{B['chk']}))", NUM)
put(sm, f"A{r+2}", "Franchise build ties to segment build")
put(sm, f"B{r+2}", f"=SUMPRODUCT(ABS('Revenue Model'!{COL[2025]}{CHK1+1}:{COL[2031]}{CHK1+1}))", NUM)
put(sm, f"A{r+3}", "Drug build ties to segment history 2026 + category table ties to reported revenue")
put(sm, f"B{r+3}", f"={DT['drug_chk']}+SUMPRODUCT(ABS('Drug Build'!C{DT['cat_chk']}:G{DT['cat_chk']}))+ABS('Drug Build'!O{DT['cat_chk']})+ABS('Drug Build'!P{DT['cat_chk']})", NUM)
put(sm, "D4", "Revenue method", font=F_BOLD)
put(sm, "E4", "=Drivers!D6", font=F_BOLD, fill=FILL_KEY)
r += 4
put(sm, f"A{r}", "Colour code: blue = input, black = formula, green = link to another tab, yellow fill = input cell, "
                 "green fill = key output.", font=F_NOTE)
put(sm, f"A{r+1}", "Data: Zoetis Q1-Q3'26 calls & FY26 guide (via Carbon Arc document archive); Elanco Q3'26 call; "
                   "Zoetis 10-K FY21-25, 10-Q Q3'26, 8-K earnings releases (SEC EDGAR); IDEXX/Elanco/Chewy filings; Carbon Arc US card panel; analyst estimates where flagged.",
    font=F_NOTE)

for ws in wb.worksheets:
    ws.freeze_panes = "C5" if ws.title not in ("Summary", "Alt Data", "Returns (3Y)", "Scenarios", "Pipeline & AI", "Patents & Exclusivity", "Pipeline Register", "Competitors & Share", "KPI & Driver Map") else None

wb.save(OUT)
print("saved", OUT, "TOTREV row", TOTREV)
