"""Build the Amrize (AMRZ) single-manager L/S financial model.

Usage: python3 build_model.py <scenario 1|2|3> <out.xlsx> [scenario_values.json]
All projections are live formulas driven by the Drivers tab (scenario selector Drivers!C4).
"""
import json
import os
import sys

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

SCEN = int(sys.argv[1]) if len(sys.argv) > 1 else 2
OUT = sys.argv[2] if len(sys.argv) > 2 else "AMRZ_model.xlsx"
SCEN_VALUES = json.load(open(sys.argv[3])) if len(sys.argv) > 3 else None

YEARS = list(range(2023, 2032))
COL = {y: L(3 + i) for i, y in enumerate(YEARS)}  # 2023->C ... 2031->K
HIST, E26, PROJ = [2023, 2024, 2025], 2026, [2027, 2028, 2029, 2030, 2031]
LASTC, NOTEC = 11, 13
ENTRY_PX, ENTRY_DATE = 45.87, "24-Dec-2026"

FONT = "Times New Roman"
F_BASE = Font(name=FONT, size=10)
F_BOLD = Font(name=FONT, size=10, bold=True)
F_HDR = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_TITLE = Font(name=FONT, size=14, bold=True, color="0B2545")
F_INPUT = Font(name=FONT, size=10, color="0000FF")
F_LINK = Font(name=FONT, size=10, color="008000")
F_NOTE = Font(name=FONT, size=9, italic=True, color="555555")
FILL_HDR = PatternFill("solid", fgColor="0B2545")
FILL_SEC = PatternFill("solid", fgColor="DCE6F1")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_KEY = PatternFill("solid", fgColor="E2EFDA")
NUM = '#,##0;(#,##0);"–"'
NUM1 = '#,##0.0;(#,##0.0);"–"'
PCT = '0.0%;(0.0%);"–"'
EPS = '$0.00;($0.00);"–"'
MULT = '0.0"x"'

wb = Workbook()
wb.remove(wb.active)


def sheet(name, widths=None, a=50, b=11):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = a
    ws.column_dimensions["B"].width = b
    for y in YEARS:
        ws.column_dimensions[COL[y]].width = 11
    for k, v in (widths or {}).items():
        ws.column_dimensions[k].width = v
    return ws


def title(ws, text, sub=None):
    ws["A1"], ws["A1"].font = text, F_TITLE
    ws["A1"].font = F_TITLE
    if sub:
        ws["A2"] = sub
        ws["A2"].font = F_NOTE


def put(ws, ref, value, fmt=None, font=None, fill=None, bold=False):
    c = ws[ref]
    c.value = value
    if font is not None:
        c.font = font
    elif isinstance(value, str) and value.startswith("="):
        c.font = F_LINK if "!" in value else F_BASE
    elif isinstance(value, (int, float)):
        c.font = F_INPUT
        fill = fill or FILL_INPUT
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
    ws.cell(row=row, column=1, value="   " * indent + text).font = F_BOLD if bold else F_BASE
    if unit:
        ws.cell(row=row, column=2, value=unit).font = F_NOTE


def note(ws, ref, text, wrap=False):
    ws[ref] = text
    ws[ref].font = F_NOTE
    if wrap:
        ws[ref].alignment = Alignment(wrap_text=True, vertical="top")


def section(ws, row, text, last=LASTC):
    ws.cell(row=row, column=1, value=text).font = F_BOLD
    for c in range(1, last + 1):
        ws.cell(row=row, column=c).fill = FILL_SEC


def header(ws, row, cols, start=1):
    for i, h in enumerate(cols):
        c = ws.cell(row=row, column=start + i, value=h)
        c.font, c.fill = F_HDR, FILL_HDR
        c.alignment = Alignment(horizontal="left" if i == 0 else "center", vertical="center", wrap_text=True)


def year_header(ws, row, first="", unit="$M"):
    header(ws, row, [first, unit] + [f"{y}{'A' if y in HIST else 'E'}" for y in YEARS])


def layout(ws, start, rows):
    """rows: (key, label, unit, bold) or None (blank) or str (section). Returns key->row."""
    m, r = {}, start
    for x in rows:
        if isinstance(x, str):
            section(ws, r, x)
        elif x is not None:
            k, lab, unit, b = x
            m[k] = r
            label(ws, r, lab, unit, b, 0 if b else 1)
        r += 1
    m["_end"] = r
    return m


# ================================================================= Drivers
dr = sheet("Drivers", {"L": 3, "M": 95})
title(dr, "Drivers & Scenario Control",
      "Blue on yellow = input. Change C4 (1=Bear, 2=Base, 3=Bull) and every tab recalculates. Live row = CHOOSE(selector).")
put(dr, "A4", "SCENARIO SELECTOR (1=Bear, 2=Base, 3=Bull)", font=F_BOLD)
put(dr, "C4", SCEN)
put(dr, "D4", '=CHOOSE(C4,"BEAR","BASE","BULL")', font=F_BOLD)
put(dr, "A5", "Probability weights (Bear / Base / Bull)")
for c, v in zip("CDE", [0.30, 0.50, 0.20]):
    put(dr, f"{c}5", v, PCT)
ACT = json.loads(os.environ.get("AMRZ_ACTIVIST", "{}"))  # used by run_scenarios.py: {"master": 0|1|2, "<input key>": value}
put(dr, "A6", "ACTIVIST PLAYBOOK (0=Off, 1=Operate & lever, 2=Also sell roofing)", font=F_BOLD)
put(dr, "C6", ACT.get("master", 0))
for _ref, _list in (("C6", '"0,1,2"'), ("C4", '"1,2,3"')):
    _dv = DataValidation(type="list", formula1=_list, allow_blank=False, showErrorMessage=True)
    dr.add_data_validation(_dv); _dv.add(_ref)
put(dr, "D6", '=CHOOSE(C6+1,"OFF","ON: operate & lever","ON: plus roofing sale")', font=F_BOLD)
note(dr, "M6", "Flows through the three statements to EPS, leverage and IRR. Lever switches and assumptions are on the Activist Case tab.")
year_header(dr, 7, "Driver", "unit")
dr.cell(row=7, column=NOTEC, value="Evidence / rationale").font = F_BOLD
DRIVERS = [  # key, label, unit, bear, base, bull (2027..2031), rationale
    ("cem_v", "Cement volume growth", "%", [-.03, -.02, 0, .005, .01], [0, .005, .015, .015, .015],
     [.01, .02, .02, .015, .015],
     "Filed: 2024 -7.4%, 2025 -0.9%, 9M'26 +3.6%, Q3'26 -4.2%. ACA spring-26 baseline: US -2.0% in 2027 (revised up in summer)"),
    ("cem_p", "Cement price growth", "%", [0, .005, .015, .02, .02], [.02, .025, .025, .025, .025],
     [.03, .035, .03, .03, .03],
     "Filed: 2024 +6.1%, 2025 -0.1%, 9M'26 +0.3%, Q3'26 +1.7%. EXP net cement price ~0% and CRH Americas -2% in Q3'26"),
    ("agg_v", "Aggregates volume growth", "%", [-.02, -.01, 0, .01, .01], [.01, .015, .02, .02, .02], [.02, .025, .02, .02, .02],
     "Filed: 2024 -7.1%, 2025 -0.8%, 9M'26 +4.9%, Q3'26 -0.2%"),
    ("agg_p", "Aggregates price growth", "%", [.03, .03, .035, .035, .035], [.05, .045, .045, .04, .04],
     [.06, .055, .05, .045, .045], "Filed: 2024 +9.8%, 2025 +5.3%, Q3'26 +6.6%. MLM guides 2027 mid-to-high single digit"),
    ("dn_p", "Downstream (RMX, asphalt, paving) price growth", "%", [.01, .015, .02, .02, .02],
     [.025, .025, .03, .03, .025], [.03, .03, .03, .03, .03],
     "My estimate. Volume assumed equal to aggregates volume. Pass-through business"),
    ("bm_c", "Building Materials unit cost inflation", "%", [.035, .028, .025, .022, .022], [.035, .03, .028, .028, .028],
     [.03, .028, .028, .028, .028],
     "Q3'26 group cost headwind $97M gross vs $78M price + $23M surcharge. Diesel, freight, power, wages"),
    ("be_v", "Building Envelope volume growth", "%", [-.04, 0, .01, .02, .02], [-.01, .02, .03, .03, .025],
     [.01, .04, .035, .03, .025],
     "Channel (Oct/Nov-26 distributor calls): destocking into Q4, Q3 down high single digit. OC roofing sales -16% in Q3'26"),
    ("be_p", "Building Envelope price growth", "%", [.005, .01, .015, .018, .018], [.03, .025, .02, .02, .02],
     [.04, .025, .02, .02, .02],
     "Single-ply +6.5% list (Apr+Jul-26) but distributors say Apr/Jun shingle increases largely unwound; mgmt: price-cost positive in 2027"),
    ("be_c", "Building Envelope unit cost inflation", "%", [.03, .02, .018, .018, .018], [.035, .022, .02, .02, .02],
     [.03, .02, .02, .02, .02], "Petroleum-derived inputs, polyiso +4-6% on MDI shortage, freight. CSL cites the same squeeze"),
    ("asp", "ASPIRE savings, incremental ($M, net)", "$M", [40, 30, 0, 0, 0], [70, 70, 0, 0, 0], [85, 85, 0, 0, 0],
     "Target $250M through 2028, $80M in 2026 ($73M YTD). Base credits $220M of $250M, Bull all of it. Activist cost work sits on the Activist Case tab"),
    ("be_start", "Indiana shingle plant start-up drag, incremental ($M)", "$M", [-20, -5, 5, 5, 5], [-10, 5, 5, 0, 0],
     [-5, 5, 0, 0, 0], "Malarkey plant (Franklin, IN) opens into a destocking shingle market. My estimate"),
    ("corp_g", "Unallocated corporate cost growth", "%", [.03] * 5, [.025] * 5, [0, 0, .02, .02, .02],
     "FY26 guide ~$200M vs $141M in FY24 pre-spin"),
    ("ma", "Bolt-on M&A spend ($M)", "$M", [150] * 5, [300] * 5, [300] * 5,
     "9M'26 $467M (PB Materials $425M). Mgmt says construction-materials bolt-ons continue"),
    ("ma_x", "Bolt-on EV/EBITDA paid", "x", [10] * 5, [9] * 5, [8.5] * 5, "My estimate"),
    ("capex", "Capex % revenue", "%", [.066, .062, .06, .06, .06], [.066, .061, .059, .058, .058],
     [.066, .06, .058, .057, .057], "Guide 2026 ~$900M (7.3%); FY23-25 5.4-6.7%. Growth projects roll off after 2027"),
    ("da", "D&A % revenue", "%", [.084, .084, .083, .082, .081], [.083, .081, .079, .077, .076],
     [.082, .079, .076, .074, .073], "FY23-25 7.3-7.7%; 9M'26 8.0%"),
    ("bb_pct", "Buyback % of cash after dividend, M&A and leases", "%", [.5] * 5, [.7] * 5, [1.0] * 5,
     "First $1.0B programme completed 28-Oct-26. No new authorisation disclosed as of 24-Dec-26"),
    ("lev_bb", "Debt-funded buyback outside the activist toggle, $M", "$M", [0] * 5, [0] * 5, [0] * 5,
     "Zero in every scenario: the activist buyback is on the Activist Case tab (it used to sit in Bull). The Tax Matters Agreement limits repurchases to an IRS safe harbour until 23-Jun-2027"),
    ("px_g", "Share price drift used to price buybacks", "%", [0] * 5, [.08] * 5, [.18] * 5, "Mechanical"),
    ("dps_g", "Ordinary DPS growth", "%", [0] * 5, [.05] * 5, [.08] * 5, "$0.11/quarter ordinary since 2026"),
    ("exit_ev", "Exit EV/EBITDA on NTM (Dec-29)", "x", [8.0] * 5, [9.5] * 5, [10.5] * 5,
     "Today: CRH 9.6x, EXP 9.4x, KNF 9.1x, OC 8.0x, AMRZ ~10x (Peers tab). Base assumes no re-rating"),
    ("exit_pe", "Exit P/E on NTM adj. EPS (Dec-29)", "x", [13] * 5, [16.5] * 5, [18] * 5, "My judgement"),
]
OVERRIDE = json.loads(os.environ.get("AMRZ_BASE_OVERRIDE", "{}"))  # used by run_scenarios.py for one-at-a-time stresses
DRIVERS = [(k, l, u, be, OVERRIDE.get(k, ba), bu, w) for k, l, u, be, ba, bu, w in DRIVERS]
FMT = {"%": PCT, "$M": NUM, "x": MULT}
LIVE, r = {}, 8
for key, lab, unit, bear, base, bull, why in DRIVERS:
    section(dr, r, lab)
    note(dr, f"M{r}", why)
    for i, (nm, vals) in enumerate([("Bear", bear), ("Base", base), ("Bull", bull)]):
        label(dr, r + 1 + i, nm, unit, indent=1)
        for y, v in zip(PROJ, vals):
            put(dr, f"{COL[y]}{r+1+i}", v, FMT[unit])
    label(dr, r + 4, "Live", unit, bold=True, indent=1)
    for y in PROJ:
        c = COL[y]
        put(dr, f"{c}{r+4}", f"=CHOOSE($C$4,{c}{r+1},{c}{r+2},{c}{r+3})", FMT[unit], bold=True, fill=FILL_KEY)
    LIVE[key] = r + 4
    r += 6


def D(k, y):
    return f"Drivers!{COL[y]}{LIVE[k]}"


# ================================================================= Activist Case: inputs and row map (formulas that read the statements are written later)
av = sheet("Activist Case", {"C": 13, "L": 3, "M": 95}, a=66, b=9)
AV = "'Activist Case'!"
AIN = [  # key, label, unit, value, rationale
    ("s1", "Switch: cost programme beyond ASPIRE", "1/0", 1, "Each switch only works when Drivers!C6 is 1 or 2"),
    ("s2", "Switch: roofing margin recovery", "1/0", 1, ""),
    ("s3", "Switch: pause growth capex", "1/0", 1, ""),
    ("s4", "Switch: levered buyback", "1/0", 1, ""),
    ("s5", "Switch: sell Building Envelope (needs Drivers!C6 = 2)", "1/0", 1, ""),
    ("run", "Cost programme, run-rate", "$M", 100, "As on Activist Playbook. Corporate cost ~$200M vs $141M in FY24. Booked in the corporate line for simplicity"),
    ("one", "Cost programme, one-off cash cost", "$M", 100, "Adjusting item: hits cash and GAAP EPS, not adj. EPS"),
    ("tgt", "Building Envelope target margin", "%", .22, "Roughly FY25's 22.2%"),
    ("cred", "Share of the margin gap credited to the activist", "%", .50, "My judgement. The rest of the gap is resin, freight and shingle pricing, which a board seat does not fix"),
    ("cap", "Cap on that credit, margin points", "%", .0125, "Stops the Bear case giving the activist the most credit just because resin and pricing are worst"),
    ("cut", "Growth capex paused", "$M", 150, "One year only. No growth penalty is modelled, which flatters it slightly"),
    ("lev", "Target net debt / 2027E EBITDA", "x", 2.25, "Sets the buyback size on the Activist Playbook tab (B13)"),
    ("prem", "Premium paid on activist buybacks", "%", .10, "Over the model's drifting share price. Ordinary buybacks pay no premium"),
    ("sx", "Roofing sale multiple, on next year's EBITDA", "x", 9.5, "Mid case on SOTP & Break-up. OC trades at 8.6x, CSL 14.4x"),
    ("basis", "Tax basis in Building Envelope (estimate, not disclosed)", "$M", 4500, "Biggest unknown in the sale. Each $1B less basis costs $240M"),
    ("tx", "Tax on gain", "%", .24, ""), ("fee", "Deal and separation cost", "%", .03, ""),
    ("str", "Stranded corporate cost after the sale", "$M", 50, "As on SOTP & Break-up"),
    ("bcx", "Building Envelope capex % of its revenue", "%", .03, "10-K segment note: $75M, $77M, $134M in FY23-25 (2.4%, 2.3%, 4.1%)"),
    ("bda", "Building Envelope D&A % of its revenue", "%", .065, "Estimate: segment D&A is not disclosed. Includes acquired-intangible amortisation"),
    ("gw", "Goodwill sold", "$M", 4046, "10-Q Q3'26 note 8, filed"),
    ("ish", "Share of intangibles sold", "%", .85, "Estimate"), ("ppe", "PP&E sold", "$M", 1000, "Estimate, backed out of $7,383M segment assets"),
    ("liab", "Warranty liabilities that go with it", "$M", 580, "$489M extended-warranty contracts + $91M accrual"),
    ("rev", "Re-rating of what is left: EV/EBITDA", "x", .5, "SOTP & Break-up uses 10.0x for the remainder vs 9.5x for the group. Set to 0 to remove"),
    ("rpe", "Re-rating of what is left: P/E", "x", .9, "Same proportion on a 16.5x P/E"),
]
A0 = 46  # first input row
AR = {k: A0 + i for i, (k, *_) in enumerate(AIN)}
section(av, A0 - 2, "C. Switches and assumptions", LASTC)
header(av, A0 - 1, ["Input", "unit", "Input", "In force"])
for k, lab, u, v, why in AIN:
    rr = AR[k]
    label(av, rr, lab, u, indent=1); put(av, f"C{rr}", ACT.get(k, v), {"$M": NUM, "%": PCT, "x": '0.00"x"', "1/0": "0"}[u]); note(av, f"M{rr}", why)
    if u == "1/0":
        put(av, f"D{rr}", f"=IF(Drivers!$C$6>={2 if k == 's5' else 1},C{rr},0)", "0", bold=True, fill=FILL_KEY)
AY = layout(av, A0 + len(AIN) + 2, ["D. What flows into the statements", ("ph1", "Cost programme phasing (cumulative)", "%", 0), ("oph", "One-off cost phasing", "%", 0), ("ph2", "Margin recovery phasing (cumulative)", "%", 0),
    ("ph3", "Capex pause phasing", "%", 0), ("ph4", "Levered buyback phasing", "%", 0), None,
    ("sav", "Cost savings in EBITDA (level)", "$M", 0), ("onec", "One-off cost", "$M", 0), ("beu", "Extra Building Envelope EBITDA (level)", "$M", 0), ("capx", "Capex saved", "$M", 0),
    ("lbb", "Levered buyback", "$M", 0), None,
    "Sale of Building Envelope, modelled as closing 31-Dec-2028", ("cl", "Closing year flag", "1/0", 0), ("sold", "Business gone flag", "1/0", 0), ("gross", "Gross price", "$M", 0), ("stax", "Tax on gain", "$M", 0),
    ("sfee", "Deal and separation cost", "$M", 0), ("snet", "Net proceeds", "$M", 1), ("sar", "Receivables sold", "$M", 0), ("sinv", "Inventories sold", "$M", 0), ("sap", "Payables sold", "$M", 0),
    ("sint", "Intangibles sold", "$M", 0), ("book", "Net book value sold", "$M", 0), ("gain", "Accounting gain / (loss) after tax", "$M", 0), ("pbb", "Buyback from proceeds, up to the leverage cap", "$M", 0)])


def AI(k):
    return f"{AV}$C${AR[k]}"


def AS(k):
    return f"{AV}$D${AR[k]}"


def AF(k, y):
    return f"{AV}{COL[y]}{AY[k]}"


# ================================================================= Quarterly
qt = sheet("Quarterly", {L(i): 11 for i in range(3, 17)}, a=46)
title(qt, "Quarterly build and the Q4'26 number that has to land",
      "Q1-Q3'25 are the REVISED figures (Aug-26 restatement of extended-warranty revenue). Q4'25 is as originally reported: "
      "no revised Q4 is disclosed, so FY25 here is a few $M different from the 10-K.")
QS = ["Q1'25", "Q2'25", "Q3'25", "Q4'25", "Q1'26", "Q2'26", "Q3'26", "Q4'26E", "9M'26", "FY26E", "TTM Sep-26"]
header(qt, 4, ["$M", ""] + QS)
QC = {q: L(3 + i) for i, q in enumerate(QS)}
QROWS = [("bm", "Building Materials revenue", [1341, 2259, 2793, 2161, 1503, 2445, 2842, 2215], 0),
         ("be", "Building Envelope revenue", [748, 959, 897, 678, 678, 1049, 929, 640], 0),
         ("rev", "Total revenue", None, 1),
         ("bme", "Building Materials adj. EBITDA", [132, 754, 913, 705, 167, 793, 938, 690], 0),
         ("bee", "Building Envelope adj. EBITDA", [123, 250, 213, 130, 81, 237, 182, 112], 0),
         ("corp", "Unallocated corporate", [-30, -72, -52, -56, -56, -44, -44, -55], 0),
         ("ebitda", "Adj. EBITDA", None, 1)]
Q = {k: 5 + i for i, (k, *_) in enumerate(QROWS)}
for k, lab, vals, b in QROWS:
    label(qt, Q[k], lab, "$M", bool(b))
    for i, q in enumerate(QS[:8]):
        c = QC[q]
        f = vals[i] if vals else (f"={c}{Q['bm']}+{c}{Q['be']}" if k == "rev" else
                                  f"=SUM({c}{Q['bme']}:{c}{Q['corp']})")
        put(qt, f"{c}{Q[k]}", f, NUM, bold=bool(b))
    a, b1, c1, d = (QC[x] for x in ("Q1'26", "Q2'26", "Q3'26", "Q4'26E"))
    put(qt, f"{QC[QS[8]]}{Q[k]}", f"=SUM({a}{Q[k]}:{c1}{Q[k]})", NUM, bold=bool(b))
    put(qt, f"{QC[QS[9]]}{Q[k]}", f"=SUM({a}{Q[k]}:{d}{Q[k]})", NUM, bold=True, fill=FILL_KEY)
    put(qt, f"{QC[QS[10]]}{Q[k]}", f"={QC[chr(81)+'4'+chr(39)+'25']}{Q[k]}+{QC[QS[8]]}{Q[k]}", NUM, bold=bool(b))
QM = [("bmm", "BM margin", "bme", "bm"), ("bem", "BE margin", "bee", "be"), ("m", "Group margin", "ebitda", "rev")]
for i, (k, lab, n_, d_) in enumerate(QM):
    Q[k] = 13 + i
    label(qt, 13 + i, lab, "%", indent=1)
    for q in QS:
        c = QC[q]
        put(qt, f"{c}{13+i}", f"={c}{Q[n_]}/{c}{Q[d_]}", PCT)
for i, (lab, k) in enumerate([("Revenue growth y/y", "rev"), ("BM EBITDA growth y/y", "bme"),
                              ("BE EBITDA growth y/y", "bee"), ("Adj. EBITDA growth y/y", "ebitda")]):
    label(qt, 16 + i, lab, "%", indent=1)
    for a, b in zip(QS[4:8], QS[:4]):
        put(qt, f"{QC[a]}{16+i}", f"={QC[a]}{Q[k]}/{QC[b]}{Q[k]}-1", PCT)
section(qt, 22, "Operating data (filed)", 13)
QO = [("Cement tons (M)", [None, 6.0, 7.1, 5.7, 4.1, 6.3, 6.8, 5.6], NUM1),
      ("Cement price ($/t)", [171.76, None, 170.02, 167.52, 168.83, None, 172.85, 170.40], EPS),
      ("Aggregates tons (M)", [15.6, 32.2, 40.2, 30.9, 17.8, 34.3, 40.1, 31.0], NUM1),
      ("Aggregates price ($/t)", [None, None, None, 13.79, None, None, 14.76, 14.65], EPS)]
for i, (lab, vals, f) in enumerate(QO):
    label(qt, 23 + i, lab)
    for q, v in zip(QS, vals):
        if v is not None:
            put(qt, f"{QC[q]}{23+i}", v, f)
note(qt, "A27", "Blank = not extracted, not zero. Q4'26E values are my estimates.")
section(qt, 29, "What Q4'26 has to be to hit October guidance (rev $12.2-12.4B, adj. EBITDA $2.95-3.05B)", 13)
for i, (lab, lo, hi, k) in enumerate([("Adj. EBITDA guide", 2950, 3050, "ebitda"), ("Revenue guide", 12200, 12400, "rev")]):
    rr = 31 + 2 * i
    header(qt, 30, ["", "", "Low", "Mid", "High", "Model"])
    label(qt, rr, lab)
    put(qt, f"C{rr}", lo, NUM); put(qt, f"D{rr}", f"=AVERAGE(C{rr},E{rr})", NUM); put(qt, f"E{rr}", hi, NUM)
    put(qt, f"F{rr}", f"={QC['FY26E']}{Q[k]}", NUM)
    label(qt, rr + 1, "implied Q4'26", indent=1)
    for c in "CDEF":
        put(qt, f"{c}{rr+1}", f"={c}{rr}-{QC[QS[8]]}{Q[k]}", NUM, bold=True)
label(qt, 36, "Q4'25 adj. EBITDA excluding $36M insurance recovery")
put(qt, "C36", f"={QC[chr(81)+'4'+chr(39)+'25']}{Q['ebitda']}-36", NUM)
label(qt, 37, "Implied Q4'26 growth at guide mid, underlying")
put(qt, "C37", "=D32/C36-1", PCT, bold=True)
note(qt, "A38", "The $36M sat in Q4'25 EBITDA. The headline y/y decline and the underlying change are different numbers; ask which one a seller is quoting.")
section(qt, 40, "Guidance trail, FY26 ($M)", 13)
header(qt, 41, ["Date", "", "Rev low", "Rev high", "EBITDA low", "EBITDA high", "EBITDA mid", "vs first"])
for i, (d_, *v) in enumerate([("17-Feb-26 (reaffirmed Apr)", 12290, 12520, 3250, 3340), ("6-Aug-26", 12500, 12700, 3100, 3200),
                             ("28-Oct-26", 12200, 12400, 2950, 3050)]):
    rr = 42 + i
    label(qt, rr, d_)
    for c, x in zip("CDEF", v):
        put(qt, f"{c}{rr}", x, NUM)
    put(qt, f"G{rr}", f"=AVERAGE(E{rr}:F{rr})", NUM)
    put(qt, f"H{rr}", f"=G{rr}/$G$42-1", PCT)
section(qt, 46, "Adj. EBITDA bridges as disclosed ($M)", 13)
header(qt, 47, ["", "", "Prior yr", "Volume", "Price", "Surcharge", "ASPIRE", "M&A/FX", "Costs", "Current", "Price+surch. less costs"])
for i, (lab, *v) in enumerate([("Q3'26", 1074, -38, 78, 23, 23, 14, -97), ("9M'26 (costs shown net of ASPIRE)", 2231, 128, 42, 37, 0, 31, -216)]):
    rr = 48 + i
    label(qt, rr, lab)
    for c, x in zip("CDEFGHI", v):
        put(qt, f"{c}{rr}", x, NUM)
    put(qt, f"J{rr}", f"=SUM(C{rr}:I{rr})", NUM, bold=True)
    put(qt, f"K{rr}", f"=E{rr}+F{rr}+I{rr}", NUM, bold=True)
note(qt, "A50", "Price-cost recovered from about -$137M over nine months to about +$4M in Q3 alone. That inflection is in Building Materials; Building Envelope is still negative.")
q26 = lambda k: f"=Quarterly!{QC['FY26E']}{Q[k]}"

# ================================================================= Revenue Model
rv = sheet("Revenue Model", {"L": 3, "M": 70})
title(rv, "Revenue build: price x volume by product line",
      "FY23-25 volumes, prices and product revenue from the 10-K. 2026E = 9M'26 filed + Q4'26E from the Quarterly tab.")
year_header(rv, 4, "Building Materials")
R = layout(rv, 5, [
    "Cement", ("ct", "Cement tons", "M t", 0), ("ctg", "growth", "%", 0), ("cp", "Cement price", "$/t", 0), ("cpg", "growth", "%", 0),
    ("cown", "Tons x price", "$M", 0), ("coth", "Other cement line revenue (trading, SCMs)", "$M", 0), ("cem", "Cement revenue", "$M", 1), None,
    "Aggregates & downstream", ("at", "Aggregates tons", "M t", 0), ("atg", "growth", "%", 0), ("ap", "Aggregates price (freight-adjusted)", "$/t", 0), ("apg", "growth", "%", 0),
    ("agg", "Aggregates tons x price", "$M", 0), ("dn", "Ready-mix, asphalt, paving & freight (residual)", "$M", 0), ("dng", "growth", "%", 0),
    ("ao", "Aggregates & other revenue", "$M", 1), None,
    ("ip", "Interproduct elimination", "$M", 0), ("ipp", "% of gross BM revenue", "%", 0), ("marev", "Cumulative bolt-on revenue", "$M", 0),
    ("bm", "Building Materials revenue", "$M", 1), ("bmg", "growth", "%", 0), None,
    "Building Envelope", ("be0", "Building Envelope, before any sale", "$M", 0), ("be", "Building Envelope revenue", "$M", 1), ("beg", "growth", "%", 0), None,
    ("tot", "TOTAL REVENUE", "$M", 1), ("totg", "growth", "%", 0), ("bmix", "Building Envelope % of revenue", "%", 0)])
H_REV = {"ct": [24.4, 22.6, 22.4, 22.9], "cp": [160.48, 170.21, 170.05, 171.13], "at": [128.9, 119.8, 118.9, 123.3],
         "ap": [12.16, 13.35, 14.06, 14.81], "cem": [4561, 4481, 4389, 4590], "ao": [4671, 4446, 4665, 4965]}
for y in YEARS:
    c, p, X = COL[y], COL.get(y - 1), R
    g = lambda k, n: put(rv, f"{c}{X[k]}", f"={c}{X[n]}/{p}{X[n]}-1", PCT)
    i = YEARS.index(y)
    if y <= E26:
        for k, f in (("ct", NUM1), ("cp", EPS), ("at", NUM1), ("ap", EPS), ("cem", NUM), ("ao", NUM)):
            put(rv, f"{c}{X[k]}", H_REV[k][i], f, bold=k in ("cem", "ao"))
        put(rv, f"{c}{X['coth']}", f"={c}{X['cem']}-{c}{X['cown']}", NUM)
        put(rv, f"{c}{X['dn']}", f"={c}{X['ao']}-{c}{X['agg']}", NUM)
        if y in HIST:
            put(rv, f"{c}{X['bm']}", [8564, 8329, 8514][i], NUM, bold=True)
            put(rv, f"{c}{X['be']}", [3113, 3375, 3301][i], NUM, bold=True)
        else:
            put(rv, f"{c}{X['bm']}", q26("bm"), NUM, bold=True)
            put(rv, f"{c}{X['be']}", q26("be"), NUM, bold=True)
        put(rv, f"{c}{X['ip']}", f"={c}{X['bm']}-{c}{X['cem']}-{c}{X['ao']}", NUM)
        put(rv, f"{c}{X['ipp']}", f"=-{c}{X['ip']}/({c}{X['cem']}+{c}{X['ao']})", PCT)
        put(rv, f"{c}{X['marev']}", 0, NUM)
        if p:
            for k, n in (("ctg", "ct"), ("cpg", "cp"), ("atg", "at"), ("apg", "ap"), ("dng", "dn")):
                g(k, n)
    else:
        for k, d in (("ctg", "cem_v"), ("cpg", "cem_p"), ("atg", "agg_v"), ("apg", "agg_p")):
            put(rv, f"{c}{X[k]}", "=" + D(d, y), PCT)
        put(rv, f"{c}{X['ct']}", f"={p}{X['ct']}*(1+{c}{X['ctg']})", NUM1)
        put(rv, f"{c}{X['cp']}", f"={p}{X['cp']}*(1+{c}{X['cpg']})", EPS)
        put(rv, f"{c}{X['at']}", f"={p}{X['at']}*(1+{c}{X['atg']})", NUM1)
        put(rv, f"{c}{X['ap']}", f"={p}{X['ap']}*(1+{c}{X['apg']})", EPS)
        put(rv, f"{c}{X['coth']}", f"={p}{X['coth']}*(1+{c}{X['ctg']})*(1+{c}{X['cpg']})", NUM)
        put(rv, f"{c}{X['cem']}", f"={c}{X['cown']}+{c}{X['coth']}", NUM, bold=True)
        put(rv, f"{c}{X['dng']}", f"=(1+{c}{X['atg']})*(1+{D('dn_p', y)})-1", PCT)
        put(rv, f"{c}{X['dn']}", f"={p}{X['dn']}*(1+{c}{X['dng']})", NUM)
        put(rv, f"{c}{X['ao']}", f"={c}{X['agg']}+{c}{X['dn']}", NUM, bold=True)
        put(rv, f"{c}{X['ipp']}", f"={p}{X['ipp']}", PCT)
        put(rv, f"{c}{X['ip']}", f"=-{c}{X['ipp']}*({c}{X['cem']}+{c}{X['ao']})", NUM)
        put(rv, f"{c}{X['marev']}", f"={p}{X['marev']}+{D('ma', y)}/{D('ma_x', y)}/0.25", NUM)
        put(rv, f"{c}{X['bm']}", f"={c}{X['cem']}+{c}{X['ao']}+{c}{X['ip']}+{c}{X['marev']}", NUM, bold=True)
        put(rv, f"{c}{X['be0']}", f"={p}{X['be0']}*(1+{D('be_v', y)})*(1+{D('be_p', y)})", NUM)
        put(rv, f"{c}{X['be']}", f"={c}{X['be0']}*(1-{AF('sold', y)})", NUM, bold=True)
    if y <= E26:
        put(rv, f"{c}{X['be0']}", f"={c}{X['be']}", NUM)
    put(rv, f"{c}{X['cown']}", f"={c}{X['ct']}*{c}{X['cp']}", NUM)
    put(rv, f"{c}{X['agg']}", f"={c}{X['at']}*{c}{X['ap']}", NUM)
    put(rv, f"{c}{X['tot']}", f"={c}{X['bm']}+{c}{X['be']}", NUM, bold=True, fill=FILL_KEY)
    put(rv, f"{c}{X['bmix']}", f"={c}{X['be']}/{c}{X['tot']}", PCT)
    if p:
        g("bmg", "bm"); g("totg", "tot")
        put(rv, f"{c}{X['beg']}", f"=IF({p}{X['be']}=0,0,{c}{X['be']}/{p}{X['be']}-1)", PCT)
note(rv, f"M{R['cpg']}", "The key fact: cement price growth went from +6.1% to about zero, and margin followed.")
note(rv, f"M{R['marev']}", "Bolt-ons enter at 25% EBITDA margin (my estimate), full-year contribution in the year of spend.")
note(rv, f"M{R['cem']}", "2026E product lines: 9M'26 filed (cement 3,530; aggregates & other 3,679) + Q4 estimate; elimination is the balancing item.")
r = R["_end"] + 1
section(rv, r, "End-market and geography exposure, FY25 (10-K)")
for i, (a, v) in enumerate([("Commercial", .51), ("Infrastructure", .28), ("Residential", .21), ("Memo: repair & refurbishment", .43),
                            ("Memo: Canada % of revenue", 2675 / 11815)]):
    label(rv, r + 1 + i, a, indent=1)
    put(rv, f"C{r+1+i}", round(v, 4), PCT)

# ================================================================= Segment EBITDA
sg = sheet("Segment EBITDA", {"L": 3, "M": 70})
title(sg, "Segment EBITDA: explicit price-cost bridge",
      "Every forecast year starts from last year's EBITDA and adds price, volume, cost inflation, savings and M&A. This is where the thesis is won or lost.")
year_header(sg, 4, "Building Materials")
S = layout(sg, 5, [
    ("b0", "Prior-year EBITDA", "$M", 0), ("bpx", "+ Price (cement, aggregates, downstream; net of interproduct)", "$M", 0),
    ("bvol", "+ Volume at drop-through", "$M", 0), ("bc", "- Cost inflation on prior-year cash cost base", "$M", 0),
    ("basp", "+ ASPIRE (70% share)", "$M", 0), ("bma", "+ Bolt-on M&A", "$M", 0), ("bm", "Building Materials adj. EBITDA", "$M", 1),
    ("bmm", "margin", "%", 0), ("bpc", "Price less cost inflation", "$M", 0), None,
    "Building Envelope", ("e0", "Prior-year EBITDA", "$M", 0), ("epx", "+ Price", "$M", 0), ("evol", "+ Volume at drop-through", "$M", 0),
    ("ec", "- Cost inflation on prior-year cash cost base", "$M", 0), ("easp", "+ ASPIRE (30% share)", "$M", 0),
    ("est", "+ Indiana start-up", "$M", 0), ("be0", "Before activist and any sale", "$M", 0), ("eact", "+ Activist margin recovery", "$M", 0), ("be", "Building Envelope adj. EBITDA", "$M", 1), ("bem", "margin", "%", 0),
    ("epc", "Price less cost inflation", "$M", 0), None,
    ("corp0", "Unallocated corporate, before activist", "$M", 0), ("csav", "+ Activist savings less stranded cost", "$M", 0), ("corp", "Unallocated corporate", "$M", 0), ("tot", "GROUP ADJ. EBITDA", "$M", 1), ("m", "margin", "%", 0), ("g", "growth", "%", 0),
    ("besh", "Building Envelope % of segment EBITDA", "%", 0), None,
    "Assumptions", ("dbm", "BM volume drop-through", "%", 0), ("dbe", "BE volume drop-through", "%", 0)])
put(sg, f"C{S['dbm']}", .40, PCT)
put(sg, f"C{S['dbe']}", .33, PCT)
note(sg, f"D{S['dbm']}", "My estimate. BM incremental 40% (high fixed-cost kilns), BE 33% (materials-heavy).")
SEG_H = {"bm": [2314, 2552, 2485], "be": [685, 770, 732], "corp": [-155, -141, -210]}
RV = "'Revenue Model'!"
for y in YEARS:
    c, p, i = COL[y], COL.get(y - 1), YEARS.index(y)
    if y in HIST:
        for k in SEG_H:
            put(sg, f"{c}{S[k]}", SEG_H[k][i], NUM, bold=k != "corp")
    elif y == E26:
        for k, q in (("bm", "bme"), ("be", "bee"), ("corp", "corp")):
            put(sg, f"{c}{S[k]}", q26(q), NUM, bold=k != "corp")
    else:
        pr = lambda k: f"{RV}{p}{R[k]}"
        put(sg, f"{c}{S['b0']}", f"={p}{S['bm']}", NUM)
        put(sg, f"{c}{S['bpx']}", f"=({pr('cem')}*{D('cem_p', y)}+{pr('agg')}*{D('agg_p', y)}+{pr('dn')}*{D('dn_p', y)})*(1-{pr('ipp')})", NUM)
        put(sg, f"{c}{S['bvol']}", f"=({pr('cem')}*{D('cem_v', y)}+{pr('ao')}*{D('agg_v', y)})*(1-{pr('ipp')})*$C${S['dbm']}", NUM)
        put(sg, f"{c}{S['bc']}", f"=-({pr('bm')}-{p}{S['bm']})*{D('bm_c', y)}", NUM)
        put(sg, f"{c}{S['basp']}", f"=0.7*{D('asp', y)}", NUM)
        put(sg, f"{c}{S['bma']}", f"={D('ma', y)}/{D('ma_x', y)}", NUM)
        put(sg, f"{c}{S['bm']}", f"=SUM({c}{S['b0']}:{c}{S['bma']})", NUM, bold=True)
        put(sg, f"{c}{S['bpc']}", f"={c}{S['bpx']}+{c}{S['bc']}", NUM)
        put(sg, f"{c}{S['e0']}", f"={p}{S['be0']}", NUM)
        put(sg, f"{c}{S['epx']}", f"={pr('be0')}*{D('be_p', y)}", NUM)
        put(sg, f"{c}{S['evol']}", f"={pr('be0')}*{D('be_v', y)}*$C${S['dbe']}", NUM)
        put(sg, f"{c}{S['ec']}", f"=-({pr('be0')}-{p}{S['be0']})*{D('be_c', y)}", NUM)
        put(sg, f"{c}{S['easp']}", f"=0.3*{D('asp', y)}", NUM)
        put(sg, f"{c}{S['est']}", f"={D('be_start', y)}", NUM)
        put(sg, f"{c}{S['be0']}", f"=SUM({c}{S['e0']}:{c}{S['est']})", NUM)
        put(sg, f"{c}{S['eact']}", "=" + AF("beu", y), NUM)
        put(sg, f"{c}{S['be']}", f"=({c}{S['be0']}+{c}{S['eact']})*(1-{AF('sold', y)})", NUM, bold=True)
        put(sg, f"{c}{S['epc']}", f"={c}{S['epx']}+{c}{S['ec']}", NUM)
        put(sg, f"{c}{S['corp0']}", f"={p}{S['corp0']}*(1+{D('corp_g', y)})", NUM)
        put(sg, f"{c}{S['csav']}", f"={AF('sav', y)}-{AF('sold', y)}*{AI('str')}", NUM)
        put(sg, f"{c}{S['corp']}", f"={c}{S['corp0']}+{c}{S['csav']}", NUM)
    if y <= E26:
        put(sg, f"{c}{S['be0']}", f"={c}{S['be']}", NUM); put(sg, f"{c}{S['corp0']}", f"={c}{S['corp']}", NUM)
    put(sg, f"{c}{S['tot']}", f"={c}{S['bm']}+{c}{S['be']}+{c}{S['corp']}", NUM, bold=True, fill=FILL_KEY)
    put(sg, f"{c}{S['bmm']}", f"={c}{S['bm']}/{RV}{c}{R['bm']}", PCT)
    put(sg, f"{c}{S['bem']}", f"=IF({RV}{c}{R['be']}=0,0,{c}{S['be']}/{RV}{c}{R['be']})" if y in PROJ else f"={c}{S['be']}/{RV}{c}{R['be']}", PCT)
    put(sg, f"{c}{S['m']}", f"={c}{S['tot']}/{RV}{c}{R['tot']}", PCT)
    put(sg, f"{c}{S['besh']}", f"={c}{S['be']}/({c}{S['bm']}+{c}{S['be']})", PCT)
    if p:
        put(sg, f"{c}{S['g']}", f"={c}{S['tot']}/{p}{S['tot']}-1", PCT)

# ================================================================= row maps for the three statements (no forward placeholders)
is_ = sheet("Income Statement", {"L": 3, "M": 70})
I = layout(is_, 5, [
    ("rev", "Revenue", "$M", 1), ("ebitda", "Adj. EBITDA", "$M", 1), ("ebitda_m", "margin", "%", 0), ("da", "D&A and accretion", "$M", 0),
    ("aebit", "Adj. EBIT", "$M", 1), ("aebit_m", "margin", "%", 0), ("adj", "Adjusting items (integration, litigation, spin, impairment)", "$M", 0),
    ("ebit", "Operating income (GAAP)", "$M", 1), ("ie", "Interest expense", "$M", 0), ("ii", "Interest income", "$M", 0),
    ("oth", "Other non-operating", "$M", 0), ("pbt", "Pre-tax income", "$M", 1), ("tr", "tax rate", "%", 0), ("tax", "Income tax", "$M", 0),
    ("eq", "Equity income + minority share of losses", "$M", 0), ("gain", "Gain / (loss) on roofing sale, after tax (activist toggle 2)", "$M", 0), ("ni", "Net income to Amrize", "$M", 1), ("sh", "Diluted shares (average)", "M", 0),
    ("geps", "Diluted EPS (GAAP)", "$", 0), ("ani", "Adjusted net income", "$M", 1), ("eps", "Adjusted diluted EPS", "$", 1), ("epsg", "growth", "%", 0),
    ("dps", "Dividends per share (cash paid)", "$", 0), None,
    "Memo: functional cost lines", ("cogs", "Cost of revenues", "$M", 0), ("sga", "SG&A", "$M", 0), ("sgap", "SG&A % revenue", "%", 0),
    ("gm", "Gross margin", "%", 0), None,
    "Tie-out to filed numbers", ("feb", "Filed operating income", "$M", 0), ("feps", "Filed diluted EPS", "$", 0), ("faeps", "Filed adj. diluted EPS", "$", 0),
    ("chk", "Difference (operating income, $M)", "$M", 0), ("chk2", "Difference (EPS, $)", "$", 0)])
bs = sheet("Balance Sheet", {"L": 3, "M": 70})
B = layout(bs, 5, [
    ("cash", "Cash", "$M", 0), ("ar", "Receivables (incl. related-party in 2024)", "$M", 0), ("inv", "Inventories", "$M", 0),
    ("oca", "Other current assets (incl. 2024 Holcim note)", "$M", 0), ("ppe", "PP&E, net", "$M", 0), ("gw", "Goodwill", "$M", 0),
    ("int", "Intangibles", "$M", 0), ("rou", "Operating lease ROU", "$M", 0), ("onca", "Other non-current", "$M", 0), ("ta", "TOTAL ASSETS", "$M", 1), None,
    ("ap", "Payables", "$M", 0), ("debt", "Total debt (incl. related-party in 2024)", "$M", 0), ("ol", "Operating lease liabilities", "$M", 0),
    ("ocl", "Other current liabilities", "$M", 0), ("dtl", "Deferred tax", "$M", 0), ("oncl", "Other non-current (warranty, pension, finance leases)", "$M", 0),
    ("tl", "TOTAL LIABILITIES", "$M", 1), ("eq", "Equity (incl. minorities)", "$M", 1), ("tle", "TOTAL LIABILITIES & EQUITY", "$M", 1),
    ("chk", "Balance check (must be 0)", "$M", 0), None,
    "Ratios", ("nd", "Net debt", "$M", 1), ("lev", "Net debt / adj. EBITDA", "x", 0), ("dso", "Receivable days", "days", 0),
    ("dio", "Inventory days (cost of revenues)", "days", 0), ("dpo", "Payable days (cost of revenues)", "days", 0),
    ("she", "Shares outstanding, year-end", "M", 0), ("roic", "ROIC: adj. EBIT after tax / (equity + net debt)", "%", 0),
    ("rotc", "Return on tangible capital (ex goodwill, intangibles)", "%", 0)])
cf = sheet("Cash Flow", {"L": 3, "M": 70})
C = layout(cf, 5, [
    ("ni", "Net income", "$M", 0), ("da", "D&A", "$M", 0), ("sbc", "Stock-based compensation", "$M", 0), ("ngain", "Less non-cash gain / (loss) on roofing sale", "$M", 0), ("dar", "Receivables", "$M", 0),
    ("dinv", "Inventories", "$M", 0), ("dap", "Payables", "$M", 0), ("ocf", "Other operating (taxes, pension, warranty, timing)", "$M", 0),
    ("cfo", "Cash from operations", "$M", 1), ("capex", "Capex, net of disposals", "$M", 0), ("fcf", "Free cash flow (company definition)", "$M", 1),
    ("fconv", "FCF / adj. net income", "%", 0), ("fps", "FCF per share", "$", 0), ("fl", "Finance lease principal", "$M", 0),
    ("fcfl", "FCF after finance leases", "$M", 1), ("ma", "Acquisitions", "$M", 0), ("div", "Dividends", "$M", 0),
    ("post", "Cash after dividends and M&A", "$M", 1), ("disp", "Net proceeds from roofing sale", "$M", 0), ("bb", "Share repurchases", "$M", 0), ("dd", "Net debt issuance / (repayment)", "$M", 0),
    ("oth", "Other / FX / pre-spin parent funding", "$M", 0), ("net", "Net change in cash", "$M", 1), ("end", "Ending cash", "$M", 1), None,
    "Buyback mechanics", ("px", "Average repurchase price", "$", 0), ("bsh", "Shares repurchased", "M", 0)])
IS, BS, CF = "'Income Statement'!", "'Balance Sheet'!", "'Cash Flow'!"

# ----------------------------------------------------------------- Income Statement
title(is_, "Income statement: adjusted EBITDA to GAAP EPS",
      "FY23-25 tie to the 10-K (checks at the bottom). 2026E: D&A, tax and interest set from 9M'26 actuals plus company guidance.")
year_header(is_, 4, "Income statement")
IH = dict(da=[851, 889, 914, 1020], adj=[105, 97, 187, 80], ie=[564, 547, 461, 355], ii=[15, 35, 48, 15], oth=[-36, -55, 4, 3],
          tax=[361, 368, 326], eq=[14, 14, 14, 12], sh=[553.1, 553.1, 553.6, 546.7], dps=[0, 0, 0, .77], cogs=[8908, 8634, 8781], sga=[898, 944, 1128],
          feb=[1888, 2195, 1906], feps=[1.73, 2.30, 2.14], faeps=[None, 2.44, 2.40])
for y in YEARS:
    c, p, i = COL[y], COL.get(y - 1), YEARS.index(y)
    P = lambda k, v, f=NUM, **kw: put(is_, f"{c}{I[k]}", v, f, **kw)
    P("rev", f"={RV}{c}{R['tot']}", bold=True)
    P("ebitda", f"='Segment EBITDA'!{c}{S['tot']}", bold=True, fill=FILL_KEY)
    P("ebitda_m", f"={c}{I['ebitda']}/{c}{I['rev']}", PCT)
    P("aebit", f"={c}{I['ebitda']}-{c}{I['da']}", bold=True)
    P("aebit_m", f"={c}{I['aebit']}/{c}{I['rev']}", PCT)
    P("ebit", f"={c}{I['aebit']}-{c}{I['adj']}", bold=True)
    P("pbt", f"={c}{I['ebit']}-{c}{I['ie']}+{c}{I['ii']}+{c}{I['oth']}", bold=True)
    P("ni", f"={c}{I['pbt']}-{c}{I['tax']}+{c}{I['eq']}+{c}{I['gain']}", bold=True)
    P("geps", f"={c}{I['ni']}/{c}{I['sh']}", EPS)
    P("ani", f"={c}{I['ni']}-{c}{I['gain']}+{c}{I['adj']}*(1-{c}{I['tr']})", bold=True)
    P("eps", f"={c}{I['ani']}/{c}{I['sh']}", EPS, bold=True, fill=FILL_KEY)
    if p:
        P("epsg", f"={c}{I['eps']}/{p}{I['eps']}-1", PCT)
    P("sgap", f"={c}{I['sga']}/{c}{I['rev']}", PCT)
    P("gm", f"=1-{c}{I['cogs']}/{c}{I['rev']}", PCT)
    if y <= E26:
        for k, f in (("da", NUM), ("adj", NUM), ("ie", NUM), ("ii", NUM), ("oth", NUM), ("eq", NUM), ("sh", NUM1), ("dps", EPS)):
            P(k, IH[k][i], f)
    if y in HIST:
        for k, f in (("tax", NUM), ("cogs", NUM), ("sga", NUM), ("feb", NUM), ("feps", EPS), ("faeps", EPS)):
            if IH[k][i] is not None:
                P(k, IH[k][i], f)
        P("tr", f"={c}{I['tax']}/{c}{I['pbt']}", PCT)
        P("chk", f"=ROUND({c}{I['ebit']}-{c}{I['feb']},1)", NUM1)
        P("chk2", f"=ROUND({c}{I['geps']}-{c}{I['feps']},2)", '0.00')
    else:
        P("tr", .23 if y == E26 else .24, PCT)
        P("tax", f"={c}{I['pbt']}*{c}{I['tr']}")
        P("sga", f"={c}{I['rev']}*{0.094 if y == E26 else 0.093}")
        P("cogs", f"={c}{I['rev']}-{c}{I['sga']}-{c}{I['ebit']}")
    if y in PROJ:
        P("da", f"={c}{I['rev']}*{D('da', y)}+{AF('sold', y)}*{RV}{c}{R['be0']}*({D('da', y)}-{AI('bda')})")
        P("gain", "=" + AF("gain", y))
        P("adj", f"={50 if y == 2027 else 30}+{AF('onec', y)}")
        P("ie", f"={BS}{p}{B['debt']}*0.062")
        P("ii", f"={BS}{p}{B['cash']}*0.025")
        P("oth", 0)
        P("eq", 12)
        P("sh", f"=AVERAGE({BS}{p}{B['she']},{BS}{c}{B['she']})", NUM1)
        P("dps", (f"=0.44*(1+{D('dps_g', y)})" if y == 2027 else f"={p}{I['dps']}*(1+{D('dps_g', y)})"), EPS)
note(is_, f"M{I['ie']}", "6.2% on opening debt is above the 5.1% coupon because it also carries seasonal commercial paper and lease interest (guide ~$340M net, 2026).")
note(is_, f"M{I['dps']}", "2026 cash paid = $0.44 special + three $0.11 quarterlies. 2027 onward grows from a $0.44 full-year ordinary.")
note(is_, f"M{I['sh']}", "9M'26 diluted average 551.2M filed; Q4 falls to ~533M after the buyback.")
note(is_, f"M{I['adj']}", "9M'26 $61M filed. Spin costs continue through FY27 per 10-Q.")
note(is_, f"M{I['tr']}", "FY26 guide 23-25%; 9M'26 actual 21.9%.")

# ----------------------------------------------------------------- Balance Sheet
title(bs, "Balance sheet", "FY24 and FY25 filed (FY25 as revised in Aug-26). 2024 is a carve-out: related-party debt $7.6B was replaced by public notes at the spin.")
year_header(bs, 4, "Balance sheet")
BH = {2024: dict(cash=1585, ar=1069, inv=1452, oca=675, ppe=7534, gw=8917, int=1832, rou=547, onca=194, ap=1374, debt=8632, ol=535, ocl=893,
                 dtl=936, oncl=1521, eq=9914, she=553.1),
      2025: dict(cash=1922, ar=1113, inv=1490, oca=88, ppe=7936, gw=9044, int=1728, rou=615, onca=273, ap=1530, debt=5269, ol=636, ocl=886,
                 dtl=1042, oncl=1725, eq=13121, she=553.1)}
for y in YEARS[1:]:
    c, p = COL[y], COL[y - 1]
    P = lambda k, v, f=NUM, **kw: put(bs, f"{c}{B[k]}", v, f, **kw)
    if y in BH:
        for k, v in BH[y].items():
            P(k, v, NUM1 if k == "she" else NUM, bold=k == "eq")
        P("dso", f"={c}{B['ar']}/{IS}{c}{I['rev']}*365", NUM1)
        P("dio", f"={c}{B['inv']}/{IS}{c}{I['cogs']}*365", NUM1)
        P("dpo", f"={c}{B['ap']}/{IS}{c}{I['cogs']}*365", NUM1)
    else:
        P("cash", f"={CF}{c}{C['end']}")
        for k in ("dso", "dio", "dpo"):
            P(k, f"={p}{B[k]}", NUM1)
        sl = lambda k: f"-{AF(k, y)}" if y in PROJ else ""
        am = f"95*(1-{AF('sold', y)}*{AI('ish')})" if y in PROJ else "95"
        P("ar", f"={IS}{c}{I['rev']}*{c}{B['dso']}/365" + sl("sar"))
        P("inv", f"={IS}{c}{I['cogs']}*{c}{B['dio']}/365" + sl("sinv"))
        P("ap", f"={IS}{c}{I['cogs']}*{c}{B['dpo']}/365" + sl("sap"))
        P("oca", f"={p}{B['oca']}")
        # finance-lease additions assumed equal to principal paid (asset grows, liability flat)
        P("ppe", f"={p}{B['ppe']}-{CF}{c}{C['capex']}-({CF}{c}{C['da']}-{am})-{CF}{c}{C['fl']}-0.4*{CF}{c}{C['ma']}" + (f"-{AF('cl', y)}*{AI('ppe')}" if y in PROJ else ""))
        P("gw", f"={p}{B['gw']}-0.6*{CF}{c}{C['ma']}" + (f"-{AF('cl', y)}*{AI('gw')}" if y in PROJ else ""))
        P("int", f"={p}{B['int']}-{am}" + sl("sint"))
        for k in ("rou", "onca", "ol", "ocl", "dtl"):
            P(k, f"={p}{B[k]}")
        P("oncl", f"={p}{B['oncl']}+{CF}{c}{C['ocf']}" + (f"-{AF('cl', y)}*{AI('liab')}" if y in PROJ else ""))
        P("debt", f"={p}{B['debt']}+{CF}{c}{C['dd']}")
        P("eq", f"={p}{B['eq']}+{IS}{c}{I['ni']}+{CF}{c}{C['sbc']}+{CF}{c}{C['div']}+{CF}{c}{C['bb']}+{CF}{c}{C['oth']}", bold=True)
        P("she", 531.0 if y == E26 else f"={p}{B['she']}*1.002-{CF}{c}{C['bsh']}", NUM1)
    P("ta", f"=SUM({c}{B['cash']}:{c}{B['onca']})", bold=True)
    P("tl", f"=SUM({c}{B['ap']}:{c}{B['oncl']})", bold=True)
    P("tle", f"={c}{B['tl']}+{c}{B['eq']}", bold=True)
    P("chk", f"=ROUND({c}{B['ta']}-{c}{B['tle']},2)")
    P("nd", f"={c}{B['debt']}-{c}{B['cash']}", bold=True, fill=FILL_KEY)
    P("lev", f"={c}{B['nd']}/{IS}{c}{I['ebitda']}", MULT)
    P("roic", f"={IS}{c}{I['aebit']}*(1-{IS}{c}{I['tr']})/({c}{B['eq']}+{c}{B['nd']})", PCT)
    P("rotc", f"={IS}{c}{I['aebit']}*(1-{IS}{c}{I['tr']})/({c}{B['eq']}+{c}{B['nd']}-{c}{B['gw']}-{c}{B['int']})", PCT)
note(bs, f"M{B['she']}", "YE26: 544.4M registered after the 17-Dec-26 cancellation less ~13.8M treasury = ~531M (derived from the 8-K and 10-Q).")
note(bs, f"M{B['roic']}", "The gap between ROIC and return on tangible capital is the ~$10.7B of goodwill and intangibles, much of it Building Envelope.")
note(bs, f"M{B['lev']}", "Year-end flatters: Sep-26 net debt was $5,549M (1.8x). Seasonal swing is >$1B.")

# ----------------------------------------------------------------- Cash Flow
title(cf, "Cash flow and capital allocation",
      "Policy: dividends, leases and bolt-ons first; Drivers set the buyback share of what is left; the rest repays debt.")
year_header(cf, 4, "Cash flow")
CH = {2023: dict(ni=955, da=851, sbc=5, cfo=2036, capex=-581, fl=-55, ma=-1607), 2024: dict(ni=1273, da=889, sbc=6, cfo=2282, capex=-549, fl=-82, ma=-249),
      2025: dict(ni=1182, da=914, sbc=14, cfo=2208, capex=-745, fl=-106, ma=-86)}
for y in YEARS:
    c, p = COL[y], COL.get(y - 1)
    P = lambda k, v, f=NUM, **kw: put(cf, f"{c}{C[k]}", v, f, **kw)
    if y in CH:
        for k, v in CH[y].items():
            P(k, v, bold=k == "cfo")
        P("ocf", f"={c}{C['cfo']}-SUM({c}{C['ni']}:{c}{C['dap']})")
    else:
        P("ni", f"={IS}{c}{I['ni']}"); P("da", f"={IS}{c}{I['da']}"); P("sbc", 30)
        act = y in PROJ
        P("dar", f"={BS}{p}{B['ar']}-{BS}{c}{B['ar']}" + (f"-{AF('sar', y)}" if act else "")); P("dinv", f"={BS}{p}{B['inv']}-{BS}{c}{B['inv']}" + (f"-{AF('sinv', y)}" if act else ""))
        P("dap", f"={BS}{c}{B['ap']}-{BS}{p}{B['ap']}" + (f"+{AF('sap', y)}" if act else ""))
        if act:
            P("ngain", f"=-{IS}{c}{I['gain']}"); P("disp", "=" + AF("snet", y))
        P("ocf", -250 if y == E26 else -50)
        P("cfo", f"=SUM({c}{C['ni']}:{c}{C['ocf']})", bold=True)
        P("capex", -900 if y == E26 else f"=-{IS}{c}{I['rev']}*{D('capex', y)}-{AF('sold', y)}*{RV}{c}{R['be0']}*({D('capex', y)}-{AI('bcx')})+{AF('capx', y)}")
        P("fl", -130 if y == E26 else f"={p}{C['fl']}*1.02")
        P("ma", -467 if y == E26 else f"=-{D('ma', y)}")
        P("div", f"=-{IS}{c}{I['dps']}*AVERAGE({BS}{p}{B['she']},{BS}{c}{B['she']})" if y == E26 else f"=-{IS}{c}{I['dps']}*{BS}{p}{B['she']}")
        P("post", f"={c}{C['fcfl']}+{c}{C['ma']}+{c}{C['div']}", bold=True)
        P("bb", -1000 if y == E26 else f"=-MAX(0,{c}{C['post']})*{D('bb_pct', y)}-{D('lev_bb', y)}-{AF('lbb', y)}-{AF('pbb', y)}")
        P("dd", -130 if y == E26 else f"=-({c}{C['post']}-MAX(0,{c}{C['post']})*{D('bb_pct', y)})+{D('lev_bb', y)}+{AF('lbb', y)}-{AF('sold', y)}*({AF('snet', y - 1) if y > 2027 else 0}-{AF('pbb', y)})")
        P("oth", 0)
        P("net", f"={c}{C['post']}+{c}{C['disp']}+{c}{C['bb']}+{c}{C['dd']}+{c}{C['oth']}", bold=True)
        P("end", f"={BS}{p}{B['cash']}+{c}{C['net']}", bold=True)
        P("px", 44.55 if y == E26 else (f"=Summary!$B$5*(1+{D('px_g', y)}/2)" if y == 2027 else f"={p}{C['px']}*(1+{D('px_g', y)})"), EPS)
        xb = f"({AF('lbb', y)}+{AF('pbb', y)})"
        P("bsh", f"=-{c}{C['bb']}/{c}{C['px']}" if y == E26 else f"=(-{c}{C['bb']}-{xb})/{c}{C['px']}+{xb}/({c}{C['px']}*(1+{AI('prem')}))", NUM1)
    P("fcf", f"={c}{C['cfo']}+{c}{C['capex']}", bold=True, fill=FILL_KEY)
    P("fcfl", f"={c}{C['fcf']}+{c}{C['fl']}", bold=True)
    P("fconv", f"={c}{C['fcf']}/{IS}{c}{I['ani']}", PCT)
    P("fps", f"={c}{C['fcf']}/{IS}{c}{I['sh']}", EPS)
note(cf, f"M{C['ocf']}", "2026E -$250M: 9M'26 FCF ran $365M behind 9M'25; I assume most does not come back in Q4. Weakest cash input in the model.")
note(cf, f"M{C['bb']}", "2026: $1.0B programme completed 28-Oct-26 (8-K).")
note(cf, f"M{C['dar']}", "FY23-25 working-capital split not shown (carve-out related-party flows); all sits in Other operating.")

# ================================================================= Peers
pe = sheet("Peers", {"B": 9, "M": 80}, a=26)
title(pe, "Peer multiples, 24-Dec-2026 prices",
      "Shares, net debt and EBITDA from each company's Q3'26 release or 10-Q. TTM and 2026E use company numbers; items marked * are my derivation.")
header(pe, 4, ["Company", "Ticker", "Price", "Shares (M)", "Mkt cap", "Net debt + NCI", "EV", "TTM EBITDA", "2026E EBITDA", "EV/TTM", "EV/26E", "", "Basis"])
PEERS = [
    ("Vulcan Materials", "VMC", 286.70, 129.5, 4533, 2326, 2400, "Aggregates. Guide ~$2.4B"),
    ("Martin Marietta (pro forma LNA)*", "MLM", 565.68, 71.1, 12685, 2910, 2910, "Aggregates + lime. Guide $2,475M + ~$435M to annualise LNA (from 41 days of LNA cash gross profit $77M, less Q4 already in guide). My derivation; as-reported would show 21x"),
    ("CRH (as reported)", "CRH", 89.10, 666.9, 16472, 7942, 7900, "Diversified. TTM = FY25 $7.7B (rounded in release) + 9M'26 - 9M'25. Net debt is before the $8.5B Arcosa close; adding it with ~$450M more EBITDA gives ~10x*"),
    ("Eagle Materials", "EXP", 171.00, 30.75, 1533, 719, 719, "US cement + wallboard. FY ends March; TTM used for both"),
    ("Knife River", "KNF", 53.02, 56.8, 1452, 499, 490, "Aggregates-led, Northwest/Central. Guide $475-505M"),
    ("Carlisle", "CSL", 399.68, 39.6, 2346, 1244, 1265, "Commercial roofing pure play. 26E = 9M + Q4 at HSD growth, flat margin (company outlook)*"),
    ("Owens Corning", "OC", 130.88, 78.7, 4712, 1880, 1749, "Shingles, insulation, doors. 26E = 9M + Q4 guide mid ($2.1B at 11%)*"),
]
for i, (n, t, px, sh, nd, ttm, e, b) in enumerate(PEERS):
    rr = 5 + i
    put(pe, f"A{rr}", n); put(pe, f"B{rr}", t)
    put(pe, f"C{rr}", px, EPS); put(pe, f"D{rr}", sh, NUM1); put(pe, f"E{rr}", f"=C{rr}*D{rr}", NUM)
    put(pe, f"F{rr}", nd, NUM); put(pe, f"G{rr}", f"=E{rr}+F{rr}", NUM); put(pe, f"H{rr}", ttm, NUM); put(pe, f"I{rr}", e, NUM)
    put(pe, f"J{rr}", f"=G{rr}/H{rr}", MULT); put(pe, f"K{rr}", f"=G{rr}/I{rr}", MULT, bold=True)
    note(pe, f"M{rr}", b)
rr = 13
put(pe, f"A{rr}", "Amrize (Sep-26 net debt + Oct buyback)", bold=True); put(pe, f"B{rr}", "AMRZ")
put(pe, f"C{rr}", "=Summary!B5", EPS); put(pe, f"D{rr}", f"={BS}{COL[E26]}{B['she']}", NUM1); put(pe, f"E{rr}", f"=C{rr}*D{rr}", NUM)
put(pe, f"F{rr}", 5799, NUM); put(pe, f"G{rr}", f"=E{rr}+F{rr}", NUM); put(pe, f"H{rr}", f"=Quarterly!{QC[QS[10]]}{Q['ebitda']}", NUM)
put(pe, f"I{rr}", f"={IS}{COL[E26]}{I['ebitda']}", NUM); put(pe, f"J{rr}", f"=G{rr}/H{rr}", MULT); put(pe, f"K{rr}", f"=G{rr}/I{rr}", MULT, bold=True, fill=FILL_KEY)
note(pe, f"M{rr}", "Like-for-like with peers (all on September balance sheets): $5,549M + $250M spent finishing the buyback in October")
put(pe, "A14", "Amrize (YE26E net debt)", bold=True); put(pe, "B14", "AMRZ")
put(pe, "C14", "=Summary!B5", EPS); put(pe, "D14", "=D13", NUM1); put(pe, "E14", "=C14*D14", NUM); put(pe, "F14", f"={BS}{COL[E26]}{B['nd']}", NUM)
put(pe, "G14", "=E14+F14", NUM); put(pe, "H14", "=H13", NUM); put(pe, "I14", "=I13", NUM); put(pe, "J14", "=G14/H14", MULT); put(pe, "K14", "=G14/I14", MULT, bold=True, fill=FILL_KEY)
label(pe, 16, "Aggregates pure plays (VMC, MLM) average"); put(pe, "K16", "=AVERAGE(K5:K6)", MULT, bold=True)
label(pe, 17, "Cement / integrated (CRH, EXP, KNF) average"); put(pe, "K17", "=AVERAGE(K7:K9)", MULT, bold=True)
label(pe, 18, "Roofing (CSL, OC) average"); put(pe, "K18", "=AVERAGE(K10:K11)", MULT, bold=True)
label(pe, 19, "Amrize premium / (discount) to cement-integrated"); put(pe, "K19", "=K13/K17-1", PCT, bold=True, fill=FILL_KEY)
section(pe, 21, "Precedent transactions (secondary sources; multiples derived)", 13)
header(pe, 22, ["Deal", "Year", "EV $M", "EBITDA $M", "EV/EBITDA"])
for i, (n, y, ev, e, b) in enumerate([
    ("Firestone BP / LafargeHolcim", 2021, 3400, 270, "This is Amrize's Elevate. Bought at the 2020 trough-rate, high-multiple moment"),
    ("Summit / Quikrete", 2025, 11500, 985, "Cement + aggregates, 2024E EBITDA mid of $970M-1.0B. The best comp for a whole-company takeout"),
    ("TopBuild / QXO", 2026, None, None, "14.9x 2025 adj. EBITDA as reported in press. Distribution/installation, not manufacturing"),
]):
    rr = 23 + i
    put(pe, f"A{rr}", n); put(pe, f"B{rr}", y, "0", font=F_BASE)
    if ev:
        put(pe, f"C{rr}", ev, NUM); put(pe, f"D{rr}", e, NUM); put(pe, f"E{rr}", f"=C{rr}/D{rr}", MULT)
    else:
        put(pe, f"E{rr}", 14.9, MULT)
    note(pe, f"G{rr}", b)

# ================================================================= SOTP & Break-up
so = sheet("SOTP & Break-up", {"C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 13, "M": 70}, a=58)
title(so, "Sum of the parts: is there a discount for Elliott to close?",
      "On live-scenario 2027E EBITDA. Amrize does not disclose aggregates or cement EBITDA; the split below is my estimate and the answer hinges on it.")
E27 = COL[2027]
section(so, 4, "A. Building Materials EBITDA split (estimate)", 9)
header(so, 5, ["", "", "FY25 basis", "2027E live"])
label(so, 6, "Aggregates cash EBITDA per ton ($)"); put(so, "C6", 5.50, EPS)
note(so, "E6", "VMC and MLM earn ~$10-11 cash gross profit/t on ~$22-23 pricing. AMRZ price is $14, so I use $5.50 after overhead.")
label(so, 7, "Aggregates EBITDA"); put(so, "C7", f"=C6*{RV}{COL[2025]}{R['at']}", NUM); put(so, "D7", f"=C7*{RV}{E27}{R['agg']}/{RV}{COL[2025]}{R['agg']}", NUM)
label(so, 8, "Downstream EBITDA margin"); put(so, "C8", .06, PCT); put(so, "D8", "=C8", PCT)
label(so, 9, "Downstream EBITDA"); put(so, "C9", f"=C8*{RV}{COL[2025]}{R['dn']}", NUM); put(so, "D9", f"=D8*{RV}{E27}{R['dn']}", NUM)
label(so, 10, "Cement EBITDA (residual)"); put(so, "C10", f"='Segment EBITDA'!{COL[2025]}{S['bm']}-C7-C9", NUM); put(so, "D10", f"='Segment EBITDA'!{E27}{S['bm']}-D7-D9", NUM)
label(so, 11, "implied cement EBITDA margin", indent=1); put(so, "C11", f"=C10/{RV}{COL[2025]}{R['cem']}", PCT); put(so, "D11", f"=D10/{RV}{E27}{R['cem']}", PCT)
section(so, 13, "B. SOTP value ($M), 2027E", 9)
header(so, 14, ["", "", "EBITDA", "Skeptic x", "Fair x", "Elliott x", "Skeptic EV", "Fair EV", "Elliott EV"])
for i, (lab, e, xs) in enumerate([("Aggregates", "=D7", (11, 13, 16)), ("Cement", "=D10", (8, 9.5, 10.5)), ("Downstream", "=D9", (6, 7, 8)),
                                  ("Building Envelope", f"='Segment EBITDA'!{E27}{S['be']}", (7.5, 9, 11.5)),
                                  ("Corporate costs", f"='Segment EBITDA'!{E27}{S['corp']}", (9, 9.5, 9.5))]):
    rr = 15 + i
    label(so, rr, lab, indent=1); put(so, f"C{rr}", e, NUM)
    for a, b, x in zip("DEF", "GHI", xs):
        put(so, f"{a}{rr}", x, MULT); put(so, f"{b}{rr}", f"=$C{rr}*{a}{rr}", NUM)
label(so, 20, "Enterprise value", bold=True); put(so, "C20", "=SUM(C15:C19)", NUM, bold=True)
label(so, 21, "implied group multiple", indent=1)
label(so, 22, "Less net debt YE26E"); label(so, 23, "Less finance leases, pension, environmental (after tax, est.)"); label(so, 24, "Equity value", bold=True)
label(so, 25, "Per share", bold=True); label(so, 26, "vs current price", indent=1)
for b in "GHI":
    put(so, f"{b}20", f"=SUM({b}15:{b}19)", NUM, bold=True); put(so, f"{b}21", f"={b}20/$C$20", MULT)
    put(so, f"{b}22", f"=-{BS}{COL[E26]}{B['nd']}", NUM); put(so, f"{b}23", -600, NUM)
    put(so, f"{b}24", f"=SUM({b}20,{b}22,{b}23)", NUM, bold=True)
    put(so, f"{b}25", f"={b}24/{BS}{COL[E26]}{B['she']}", EPS, bold=True, fill=FILL_KEY); put(so, f"{b}26", f"={b}25/Summary!$B$5-1", PCT, bold=True)
section(so, 28, "C. Reverse SOTP: what the price says Building Envelope is worth", 9)
label(so, 29, "EV at current price (YE26E net debt + other claims)"); put(so, "C29", f"=Summary!B5*{BS}{COL[E26]}{B['she']}-G22-G23", NUM)
label(so, 30, "Multiple applied to Building Materials less corporate"); 
for c, x in zip("CDEF", (8.5, 9.0, 9.5, 10.0)):
    put(so, f"{c}30", x, MULT)
label(so, 31, "Implied Building Envelope EV"); label(so, 32, "Implied Building Envelope EV/EBITDA", bold=True)
for c in "CDEF":
    put(so, f"{c}31", f"=$C$29-{c}30*($C$20-$C$18)", NUM); put(so, f"{c}32", f"={c}31/$C$18", MULT, bold=True, fill=FILL_KEY)
note(so, "G32", "At CRH/EXP multiples the market already pays a normal price for BE.")
section(so, 34, "D. Selling Building Envelope: what reaches shareholders (on 2028E EBITDA, the NTM number at a Mar-28 close)", 9)
header(so, 35, ["", "", "Low", "Mid", "High"])
E28 = COL[2028]
BE28, TOT28 = f"'Segment EBITDA'!{E28}{S['be']}", f"'Segment EBITDA'!{E28}{S['tot']}"
SL = [("Sale multiple", (8, 9.5, 11.5), MULT), ("Gross proceeds", "={c}36*" + BE28, NUM), ("Tax basis (est.; not disclosed)", (4500, 4500, 4500), NUM),
      ("Tax at 24% on gain", "=-MAX(0,{c}37-{c}38)*0.24", NUM), ("Deal costs, separation (3%)", "=-0.03*{c}37", NUM), ("Net proceeds", "={c}37+{c}39+{c}40", NUM),
      ("Stranded corporate cost ($M/yr)", (50, 50, 50), NUM), ("Multiple on what remains", (9.5, 10, 11), MULT),
      ("Value of remaining business", "={c}43*(" + f"{TOT28}-{BE28}" + "-{c}42)", NUM), ("Cash generated before close (1.25 yrs of 2027E FCF after leases)", f"=1.25*{CF}{E27}{C['fcfl']}", NUM),
      ("Equity value at close", "={c}44+{c}41+{c}45+$G$22+$G$23", NUM), ("Per share, at close", "={c}46/" + f"{BS}{COL[E26]}{B['she']}", EPS),
      ("Present value per share, 1.25 years at 12%", "={c}47/1.12^1.25", EPS), ("vs current price", "={c}48/Summary!$B$5-1", PCT)]
for i, (lab, v, f) in enumerate(SL):
    rr = 36 + i
    label(so, rr, lab, bold=lab.startswith("Present"))
    for j, c in enumerate("CDE"):
        put(so, f"{c}{rr}", v[j] if isinstance(v, tuple) else v.format(c=c), f, bold=lab.startswith("Present"), fill=FILL_KEY if lab.startswith("Present") else None)
label(so, 50, "Multiple the remaining business needs for you to break even today (mid sale)"); put(so, "D50", f"=(Summary!B5*1.12^1.25*{BS}{COL[E26]}{B['she']}-D41-D45-G22-G23)/({TOT28}-{BE28}-D42)", MULT, bold=True, fill=FILL_KEY)
label(so, 51, "Memo: capital put into Building Envelope 2021-23 (est.)"); put(so, "C51", 6040, NUM)
note(so, "D51", "Firestone $3.4B [press] + Malarkey ~$1.35B + Duro-Last ~$1.29B [press, checked 25-Dec-26]")
label(so, 52, "Memo: mid sale price / capital invested"); put(so, "C52", "=D37/C51", '0.00"x"')
label(so, 53, "Memo: BE segment assets Sep-26, and gap to mid proceeds"); put(so, "C53", 7383, NUM); put(so, "D53", "=C53-D37", NUM)
label(so, 54, "Memo: whole-company takeout at Summit's multiple, per share"); put(so, "C54", f"=(Peers!E24*$C$20+$G$22+$G$23)/{BS}{COL[E26]}{B['she']}", EPS); put(so, "D54", "=C54/Summary!B5-1", PCT)
section(so, 56, "E. Grid: SOTP per share, Building Envelope multiple (rows) x Building Materials multiple (cols; corporate at the same multiple)", 9)
for j, x in enumerate((8.5, 9.0, 9.5, 10.0, 10.5, 11.0)):
    put(so, f"{L(3+j)}57", x, MULT)
for i, x in enumerate((7, 8, 9, 10, 11, 12)):
    put(so, f"B{58+i}", x, MULT)
    for j in range(6):
        c = L(3 + j)
        put(so, f"{c}{58+i}", f"=($B{58+i}*$C$18+{c}$57*($C$20-$C$18)+$G$22+$G$23)/{BS}${COL[E26]}${B['she']}", EPS)

# ================================================================= Activist playbook
ac = sheet("Activist Playbook", {"B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 50}, a=52)
title(ac, "What Elliott can actually do, when, and what each lever is worth",
      "Stand-alone values. To see the playbook in returns, use Drivers!C6 and the Activist Case tab. Elliott disclosed 3.26% on 22-Dec-2026: 0.573% in shares and 2.687% through financial instruments (SIX notice via press). No explicit demands yet.")
section(ac, 4, "A. Value of each lever, per share (on 2027E, live scenario)", 8)
header(ac, 5, ["Lever", "Size $M", "Multiple", "One-off cost $M", "Value $M", "Per share", "% of price", "Comment"])
for i, (lab, sz, x, one, cm) in enumerate([
    ("Cost programme beyond ASPIRE", 100, 9.5, 100, "0.8% of revenue. Corporate cost already up from $141M (FY24) to ~$200M"),
    ("BE margin back to 22%", f"=0.22*{RV}{E27}{R['be']}-'Segment EBITDA'!{E27}{S['be']}", 9, 0, "The real prize, and it depends on resin, freight and shingle pricing more than on a board seat"),
    ("Pause growth capex (one year, $150M)", 150, 1, 0, "Cash only, no multiple"),
]):
    rr = 6 + i
    label(ac, rr, lab); put(ac, f"B{rr}", sz, NUM); put(ac, f"C{rr}", x, MULT); put(ac, f"D{rr}", one, NUM)
    put(ac, f"E{rr}", f"=B{rr}*C{rr}-D{rr}", NUM); put(ac, f"F{rr}", f"=E{rr}/{BS}{COL[E26]}{B['she']}", EPS, bold=True, fill=FILL_KEY)
    put(ac, f"G{rr}", f"=F{rr}/Summary!$B$5", PCT); note(ac, f"H{rr}", cm)
section(ac, 11, "B. Levered buyback: does it create value or just leverage?", 8)
for i, (lab, v, f) in enumerate([
    ("Target net debt / 2027E EBITDA", 2.25, '0.00"x"'), ("Buyback capacity from YE26E net debt ($M)", f"=B12*{IS}{E27}{I['ebitda']}-{BS}{COL[E26]}{B['nd']}", NUM),
    ("Repurchase price (10% premium)", "=Summary!B5*1.1", EPS), ("Shares retired (M)", "=B13/B14", NUM1), ("% of shares", f"=B15/{BS}{COL[E26]}{B['she']}", PCT),
    ("Cost of new debt", .055, PCT), ("2027E adj. net income", f"={IS}{E27}{I['ani']}", NUM), ("Pro forma net income", "=B18-B13*B17*(1-0.24)", NUM),
    ("Pro forma EPS (full-year effect)", f"=B19/({BS}{COL[E26]}{B['she']}-B15)", EPS), ("Base EPS on YE26 shares", f"=B18/{BS}{COL[E26]}{B['she']}", EPS),
    ("EPS accretion", "=B20/B21-1", PCT), ("Earnings yield at repurchase price", "=B21/B14", PCT), ("After-tax cost of debt", "=B17*(1-0.24)", PCT)]):
    label(ac, 12 + i, lab, bold=lab == "EPS accretion"); put(ac, f"B{12+i}", v, f, fill=FILL_KEY if lab == "EPS accretion" else None)
note(ac, "C22", "Accretion here is mostly the gap between earnings yield and after-tax debt cost. That is leverage, not improvement.")
section(ac, 27, "C. The clock", 8)
header(ac, 28, ["Event", "Date", "Why it matters"])
for i, (a, b, c_) in enumerate([
    ("Elliott disclosure", "22-Dec-26", "Position is mostly instruments: it can be unwound quietly. SIX disclosure rules show threshold crossings"),
    ("Agenda-item deadline", "20-Jan-27", "Registered holders of >=0.5% can table AGM items (2026 proxy). Elliott's 0.573% in shares just clears it; its derivatives do not count. Rival director nominees: 22-Feb-27"),
    ("Q4'26 results", "mid-Feb-27", "FY27 guide, Building Envelope price-cost, new buyback authorisation. First real test"),
    ("AGM", "~Apr-27 (est.)", "Whole board elected annually by majority: the vote is Elliott's leverage. 20% voting cap applies until the 2028 AGM"),
    ("Tax Matters Agreement window ends", "23-Jun-27", "Until then no sale (or agreement to sell) of >20% of gross assets, no acquisition of its stock, buybacks only inside an IRS safe harbour, unless Holcim accepts a ruling/opinion or consents at its sole discretion. Indemnity applies regardless (TMA s.4.2, 5.1)"),
    ("Realistic Building Envelope signing", "H2-27", "Close in 2028. My estimate"),
]):
    rr = 29 + i
    put(ac, f"A{rr}", a); put(ac, f"B{rr}", b); put(ac, f"C{rr}", c_)

# ================================================================= Returns
rt = sheet("Returns (3Y)", {"C": 13}, a=54)
title(rt, "Three-year holding period return, live scenario", "Entry Dec-2026, exit Dec-2029 on next-twelve-month (2030E) numbers. Position is sized on this tab.")
Y30, Y29 = COL[2030], COL[2029]
RT = [("Entry price", "=Summary!B5", EPS), ("Shares YE26 (M)", f"={BS}{COL[E26]}{B['she']}", NUM1), ("Market cap ($M)", "=C5*C6", NUM),
      ("Net debt YE26E ($M)", f"={BS}{COL[E26]}{B['nd']}", NUM), ("Enterprise value ($M)", "=C7+C8", NUM), ("P/E 2026E", f"=C5/{IS}{COL[E26]}{I['eps']}", MULT),
      ("P/E 2027E", f"=C5/{IS}{E27}{I['eps']}", MULT), ("EV/EBITDA 2026E", f"=C9/{IS}{COL[E26]}{I['ebitda']}", MULT), ("EV/EBITDA 2027E", f"=C9/{IS}{E27}{I['ebitda']}", MULT),
      ("FCF yield 2027E (after finance leases)", f"={CF}{E27}{C['fcfl']}/C7", PCT), ("Exit: 2030E adj. EBITDA", f"={IS}{Y30}{I['ebitda']}", NUM),
      ("Exit EV/EBITDA", f"={D('exit_ev', 2029)}+{AS('s5')}*{AI('rev')}", MULT), ("Net debt YE29", f"={BS}{Y29}{B['nd']}", NUM), ("Shares YE29 (M)", f"={BS}{Y29}{B['she']}", NUM1),
      ("Exit price, EV/EBITDA method", "=(C15*C16-C17)/C18", EPS), ("Exit: 2030E adj. EPS", f"={IS}{Y30}{I['eps']}", EPS), ("Exit P/E", f"={D('exit_pe', 2029)}+{AS('s5')}*{AI('rpe')}", MULT),
      ("Exit price, P/E method", "=C20*C21", EPS), ("Exit price used (average)", "=AVERAGE(C19,C22)", EPS),
      ("Dividends 2027-29 ($/sh)", f"=SUM({IS}{E27}{I['dps']}:{Y29}{I['dps']})", EPS), ("Multiple of money", "=(C23+C24)/C5", '0.00"x"'), ("3-year IRR", "=IRR(C43:F43)", PCT),
      ("Adj. EPS CAGR 2026-30E", f"=({IS}{Y30}{I['eps']}/{IS}{COL[E26]}{I['eps']})^(1/4)-1", PCT), ("Adj. EBITDA CAGR 2026-30E", f"=({IS}{Y30}{I['ebitda']}/{IS}{COL[E26]}{I['ebitda']})^(1/4)-1", PCT)]
for i, (lab, f, fm) in enumerate(RT):
    key = lab in ("3-year IRR", "Exit price used (average)")
    label(rt, 5 + i, lab, bold=key); put(rt, f"C{5+i}", f, fm, bold=key, fill=FILL_KEY if key else None)
section(rt, 34, "Maximum price to pay for a target IRR (same exit)", 9)
for i, t in enumerate((.12, .15, .20)):
    label(rt, 35 + i, "Entry price for IRR of", indent=1); put(rt, f"B{35+i}", t, PCT)
    put(rt, f"C{35+i}", f"=D43/(1+B{35+i})+E43/(1+B{35+i})^2+F43/(1+B{35+i})^3", EPS, bold=True, fill=FILL_KEY)
    put(rt, f"D{35+i}", f"=C{35+i}/$C$5-1", PCT)
note(rt, "E35", "Second column = distance from today's price")
label(rt, 41, "Cash flows per share", bold=True)
for c, t in zip("CDEF", ("Dec-26", "Dec-27", "Dec-28", "Dec-29")):
    put(rt, f"{c}42", t, font=F_BOLD)
put(rt, "C43", "=-C5", EPS); put(rt, "D43", f"={IS}{E27}{I['dps']}", EPS); put(rt, "E43", f"={IS}{COL[2028]}{I['dps']}", EPS); put(rt, "F43", f"={IS}{Y29}{I['dps']}+C23", EPS)
section(rt, 45, "Returns attribution (EV/EBITDA method, $ per YE26 share)", 9)
ATT = [("EBITDA growth", "=(C15-" + f"{IS}{E27}{I['ebitda']})*C13/C6", EPS), ("Multiple change", "=(C16-C13)*C15/C6", EPS), ("Net debt reduction / (increase)", "=(C8-C17)/C6", EPS),
       ("Share count reduction", "=C19-(C15*C16-C17)/C6", EPS), ("Dividends", "=C24", EPS), ("Total (check = exit EV price + dividends - entry)", "=SUM(C46:C50)", EPS), ("Difference", "=ROUND(C51-(C19+C24-C5),2)", EPS)]
for i, (a, f, fm) in enumerate(ATT):
    label(rt, 46 + i, a, bold=a.startswith("Total")); put(rt, f"C{46+i}", f, fm)
section(rt, 54, "Sensitivity: 3Y IRR (approx.), exit EV/EBITDA (rows) x 2030E EBITDA $M (cols), net debt and shares as live", 9)
for j, e in enumerate((2900, 3200, 3500, 3800, 4100, 4400)):
    put(rt, f"{L(3+j)}55", e, NUM)
for i, x in enumerate((8, 9, 9.5, 10, 11, 12)):
    put(rt, f"B{56+i}", x, MULT)
    for j in range(6):
        c = L(3 + j)
        put(rt, f"{c}{56+i}", f"=((($B{56+i}*{c}$55-$C$17)/$C$18+$C$24)/$C$5)^(1/3)-1", PCT)

# ================================================================= Activist Case: live formulas
title(av, "Activist Case: the playbook run through the three statements",
      "Turn it on at Drivers!C6. Section A follows the live settings; section B is a static record of every setting.")
for k, vals in (("ph1", [.25, .75, 1, 1, 1]), ("oph", [.6, .4, 0, 0, 0]), ("ph2", [0, .33, .67, 1, 1]), ("ph3", [1, 0, 0, 0, 0]), ("ph4", [.4, .6, 0, 0, 0])):
    for y, v in zip(PROJ, vals):
        put(av, f"{COL[y]}{AY[k]}", v, PCT)
year_header(av, AY["ph1"] - 1, "D. What flows into the statements", "")
SG = "'Segment EBITDA'!"
for y in PROJ:
    c = COL[y]
    n = COL.get(y + 1, c)
    W = lambda k, v, f=NUM, **kw: put(av, f"{c}{AY[k]}", v, f, **kw)
    i_ = lambda k: f"$C${AR[k]}"
    W("sav", f"=$D${AR['s1']}*{i_('run')}*{c}{AY['ph1']}"); W("onec", f"=$D${AR['s1']}*{i_('one')}*{c}{AY['oph']}")
    W("beu", f"=$D${AR['s2']}*{c}{AY['ph2']}*MAX(0,MIN({i_('cap')}*{RV}{c}{R['be0']},{i_('cred')}*({i_('tgt')}*{RV}{c}{R['be0']}-{SG}{c}{S['be0']})))")
    W("capx", f"=$D${AR['s3']}*{i_('cut')}*{c}{AY['ph3']}"); W("lbb", f"=$D${AR['s4']}*{c}{AY['ph4']}*MAX(0,'Activist Playbook'!$B$13)")
    W("cl", f"=$D${AR['s5']}*{int(y == 2028)}", "0"); W("sold", f"=$D${AR['s5']}*{int(y > 2028)}", "0")
    W("gross", f"={c}{AY['cl']}*{i_('sx')}*({SG}{n}{S['be0']}+{SG}{n}{S['eact']})"); W("stax", f"=-MAX(0,{c}{AY['gross']}-{i_('basis')})*{i_('tx')}"); W("sfee", f"=-{c}{AY['gross']}*{i_('fee')}")
    W("snet", f"=SUM({c}{AY['gross']}:{c}{AY['sfee']})", bold=True, fill=FILL_KEY)
    sh_ = f"{RV}{c}{R['be0']}/{RV}{c}{R['tot']}"
    W("sar", f"={c}{AY['cl']}*{RV}{c}{R['be0']}*{BS}{c}{B['dso']}/365"); W("sinv", f"={c}{AY['cl']}*{sh_}*{IS}{c}{I['cogs']}*{BS}{c}{B['dio']}/365")
    W("sap", f"={c}{AY['cl']}*{sh_}*{IS}{c}{I['cogs']}*{BS}{c}{B['dpo']}/365"); W("sint", f"={c}{AY['cl']}*{i_('ish')}*({BS}{COL[y-1]}{B['int']}-95)")
    W("book", f"={c}{AY['sar']}+{c}{AY['sinv']}-{c}{AY['sap']}+{c}{AY['sint']}+{c}{AY['cl']}*({i_('ppe')}+{i_('gw')}-{i_('liab')})"); W("gain", f"={c}{AY['snet']}-{c}{AY['book']}")
    W("pbb", 0 if y != 2029 else f"={c}{AY['sold']}*MAX(0,MIN({COL[2028]}{AY['snet']},IF($D${AR['s4']}=1,{i_('lev')},{BS}{COL[E26]}{B['lev']})*{SG}{c}{S['tot']}-{BS}{COL[2028]}{B['nd']}))", font=F_BASE, fill=PatternFill())
section(av, 4, "A. Live result at the current settings", LASTC)
put(av, "A5", '="Scenario: "&Drivers!D4&"   |   Activist playbook: "&Drivers!D6', font=F_BOLD)
for i, (lab, v, f) in enumerate([
    ("3-year IRR", "='Returns (3Y)'!C26", PCT), ("Exit price, Dec-29", "='Returns (3Y)'!C23", EPS), ("3-year IRR if only EV/EBITDA is used (ignores the P/E credit for debt)", "=IRR('Returns (3Y)'!C44:F44)", PCT),
    ("Peak year-end net debt / EBITDA, 2027-29", f"=MAX({BS}{COL[2027]}{B['lev']}:{COL[2029]}{B['lev']})", '0.0"x"'), ("Price that gives a 20% IRR", "='Returns (3Y)'!C37", EPS),
    ("Memo: whole company sold Dec-28 at Summit's multiple on 2029E EBITDA, price per share", f"=(Peers!E24*{SG}{COL[2029]}{S['tot']}-{BS}{COL[2028]}{B['nd']}-600)/{BS}{COL[2028]}{B['she']}", EPS),
    ("Memo: two-year IRR on that sale (needs a buyer with >$35B; not part of the toggle)", f"=((C11+{IS}{COL[2028]}{I['dps']}+{IS}{COL[2027]}{I['dps']})/Summary!B5)^(1/2)-1", PCT)]):
    label(av, 6 + i, lab, indent=1); put(av, f"C{6+i}", v, f, bold=i == 0, fill=FILL_KEY if i == 0 else None)
label(rt, 44, "   Same, EV/EBITDA exit only")
put(rt, "C44", "=C43", EPS); put(rt, "D44", "=D43", EPS); put(rt, "E44", "=E43", EPS); put(rt, "F44", "=F43-C23+C19", EPS)
if SCEN_VALUES and "activist" in SCEN_VALUES:
    section(av, 14, "B. Impact on returns (static; re-run with run_scenarios.py)", LASTC)
    header(av, 15, ["3-year IRR", "", "Bear", "Base", "Bull", "Prob-wtd", "", "Base exit price", "Base 2030E EPS", "Base peak lev."])
    for i, x in enumerate(SCEN_VALUES["activist"]["grid"]):
        put(av, f"A{16+i}", x[0])
        for c, v, f in zip("CDEHIJ", x[1:], (PCT, PCT, PCT, EPS, EPS, '0.0"x"')):
            put(av, f"{c}{16+i}", v, f, font=F_BASE, fill=PatternFill())
        put(av, f"F{16+i}", f"=SUMPRODUCT(C{16+i}:E{16+i},Drivers!$C$5:$E$5)", PCT, bold=True)
    header(av, 20, ["Levers added one after another", "", "Base IRR", "Added", "Exit price", "EV-only IRR", "", "Bear IRR", "Added"])
    for i, x in enumerate(SCEN_VALUES["activist"]["steps"]):
        put(av, f"A{21+i}", x[0])
        for c, v, f in zip("CEFH", x[1:], (PCT, EPS, PCT, PCT)):
            put(av, f"{c}{21+i}", v, f, font=F_BASE, fill=PatternFill())
        if i:
            put(av, f"D{21+i}", f"=C{21+i}-C{20+i}", '+0.0%;-0.0%;0.0%'); put(av, f"I{21+i}", f"=H{21+i}-H{20+i}", '+0.0%;-0.0%;0.0%')
    note(av, "A41", "Swiss law caps treasury stock at 10% of capital unless shareholders approve cancellation (10-K). The levered buyback is about that size and the sale buyback more, so both need shareholder votes.")
    header(av, 29, ["Tests on my activist assumptions, Base case", "", "IRR", "vs off"])
    for i, x in enumerate(SCEN_VALUES["activist"]["tests"]):
        put(av, f"A{30+i}", x[0]); put(av, f"C{30+i}", x[1], PCT, font=F_BASE, fill=PatternFill()); put(av, f"D{30+i}", f"=C{30+i}-$D$16", '+0.0%;-0.0%;0.0%')

# ================================================================= DCF
dc = sheet("DCF")
title(dc, "DCF cross-check, live scenario", "Unlevered FCF on adjusted EBIT, after finance-lease principal (a real cost of the quarry fleet). Adjusting items excluded.")
year_header(dc, 4, "Unlevered free cash flow")
for i, lab in enumerate(["Adj. EBIT", "Tax on EBIT", "D&A", "Capex", "Finance lease principal", "Working capital and other", "Unlevered FCF", "Discount period (mid-year)", "PV"]):
    label(dc, 5 + i, lab, bold=lab == "Unlevered FCF")
for k, y in enumerate(PROJ):
    c = COL[y]
    put(dc, f"{c}5", f"={IS}{c}{I['aebit']}", NUM); put(dc, f"{c}6", f"=-{c}5*{IS}{c}{I['tr']}", NUM); put(dc, f"{c}7", f"={IS}{c}{I['da']}", NUM)
    put(dc, f"{c}8", f"={CF}{c}{C['capex']}", NUM); put(dc, f"{c}9", f"={CF}{c}{C['fl']}", NUM); put(dc, f"{c}10", f"=SUM({CF}{c}{C['dar']}:{c}{C['ocf']})", NUM)
    put(dc, f"{c}11", f"=SUM({c}5:{c}10)", NUM, bold=True, fill=FILL_KEY); put(dc, f"{c}12", k + .5, "0.0", font=F_BASE); put(dc, f"{c}13", f"={c}11/(1+$C$22)^{c}12", NUM)
K = COL[2031]
DC = [("Risk-free (est.)", .043, PCT), ("Equity risk premium", .05, PCT), ("Beta (est.)", 1.1, "0.00"), ("Cost of equity", "=C15+C16*C17", PCT), ("After-tax cost of debt", "=0.055*(1-0.24)", PCT),
      ("Equity weight", f"='Returns (3Y)'!C7/('Returns (3Y)'!C7+{BS}{COL[E26]}{B['debt']})", PCT), ("(blank)", None, None), ("WACC", "=C20*C18+(1-C20)*C19", PCT), ("Terminal growth", .025, PCT),
      ("Terminal-year capex / D&A (normalised)", .92, PCT), ("Terminal UFCF", f"=({K}5*(1-{IS}{K}{I['tr']})+{K}7*(1-C24)+{K}9)*(1+C23)", NUM), ("Terminal value", "=C25/(C22-C23)", NUM), ("PV terminal value", f"=C26/(1+C22)^{K}12", NUM),
      ("PV of UFCF (excl. bolt-on M&A cost)", f"=SUM({E27}13:{K}13)", NUM), ("Less PV of bolt-on M&A, plus PV of any roofing sale proceeds", f"={AF('snet', 2028)}/(1+C22)^2-({'+'.join(f'{D(chr(109)+chr(97), y)}/(1+C22)^{COL[y]}12' for y in PROJ)})", NUM),
      ("Enterprise value", "=SUM(C27:C29)", NUM), ("Less net debt and other claims", f"=-{BS}{COL[E26]}{B['nd']}-600", NUM), ("Equity per share", f"=(C30+C31)/{BS}{COL[E26]}{B['she']}", EPS), ("vs price", "=C32/Summary!B5-1", PCT),
      ("Terminal value % of EV", "=C27/C30", PCT)]
for i, (lab, v, f) in enumerate(DC):
    if v is not None:
        label(dc, 15 + i, lab, bold=lab in ("WACC", "Equity per share")); put(dc, f"C{15+i}", v, f)
note(dc, "D24", "FY23-25 capex ran at 72-86% of D&A. I do not capitalise that forever: the terminal year sets capex to 92% of D&A.")
section(dc, 36, "Per share: WACC (rows) x terminal growth (cols)")
for j, g_ in enumerate((.015, .02, .025, .03, .035)):
    put(dc, f"{L(3+j)}37", g_, PCT)
for i, w in enumerate((.075, .08, .085, .09, .095)):
    rr = 38 + i
    put(dc, f"B{rr}", w, PCT)
    pv = "+".join(f"({COL[y]}$11-{D('ma', y)})/(1+$B{rr})^{COL[y]}$12" for y in PROJ)
    for j in range(5):
        c = L(3 + j)
        put(dc, f"{c}{rr}", f"=({pv}+{AV}${COL[2028]}${AY['snet']}/(1+$B{rr})^2+$C$25/(1+$C$23)*(1+{c}$37)/($B{rr}-{c}$37)/(1+$B{rr})^${K}$12+$C$31)/{BS}${COL[E26]}${B['she']}", EPS)

# ================================================================= Channel & cost evidence
ch = sheet("Channel Checks", {"B": 34, "C": 100}, a=14)
title(ch, "Channel checks on Building Envelope (expert-call transcripts via Carbon Arc, Oct-Nov 2026)",
      "Single respondents, not a survey. Use for direction and to frame questions, not as data points.")
header(ch, 4, ["Date", "Who", "What they said"])
for i, x in enumerate([
    ("9-Oct-26", "~$1B roofing distributor", "Elevate gaining commercial traction on TPO capacity. Shingles +4.5-5% and single-ply +6.5% list. Inventory went from 6 to 12 weeks and is still excessive"),
    ("9-Oct-26", "~$1B contractor co-op", "June shingle increase never reached the contractor. Malarkey's Indiana plant is one to follow"),
    ("7-Oct-26", "TX/FL contractor, $13M", "Malarkey probably losing share"),
    ("14-Oct-26", "$1.5B distributor", "April and June increases largely unwound; 4-6% discounts available; promotions to strengthen in Q4. Polyiso up 4-6% on MDI shortage"),
    ("16-Oct-26", "Southwest contractor, $8M", "Carlisle gaining; Elevate waning since the Firestone rebrand"),
    ("6-Nov-26", "Distributor", "Q3 down 9%, destocking continuing into Q4"),
    ("11-Nov-26", "Contractor co-op", "June increase never passed through, April degrading, revenue down 1-2% y/y"),
]):
    for c, v in zip("ABC", x):
        put(ch, f"{c}{5+i}", v)
put(ch, "A14", "Read-across", font=F_BOLD)
put(ch, "A15", "Shingle pricing is failing and channel inventory is high just as the Indiana plant opens. Commercial single-ply is better: the two calls on Elevate disagree.")
put(ch, "A16", "Carlisle's Q3'26 (CCM revenue +8%, margin -200bps to 28.2%) says commercial volume is fine and the squeeze is cost. OC's roofing sales (-16%, margin 29% vs 34%) say residential is the problem.")

# ================================================================= Governance & Forensics
gv = sheet("Governance & Forensics", {"B": 14, "C": 95, "D": 44}, a=34)
title(gv, "Governance and accounting flags", "All from SEC filings unless marked.")
header(gv, 4, ["Item", "Severity", "Fact", "What I would ask"])
for i, x in enumerate([
    ("Three CFOs in one year", "High", "Johnston, then Oran (1-Apr-26), then Poletti (24-Aug-26). Poletti ran M&A at Holcim when it bought the roofing businesses", "Why did Oran last under five months?"),
    ("Material weakness", "High", "Insufficient US GAAP personnel. Controls not effective at 31-Dec-25 and still not at 30-Sep-26", "Remediation date? Will FY26 carry an adverse ICFR opinion?"),
    ("Revision of prior periods", "Medium", "Aug-26: understated deferred revenue on roofing extended warranties (Duro-Last, Malarkey) $78M, inventory -$61M, equity -$133M, 9M'25 net income -$22M", "Is the warranty liability now fully reserved? It travels with any BE sale"),
    ("Finance and segment turnover", "Medium", "New CAO (1-Sep-26); Building Envelope president replaced (11-Sep-26); audit committee member Drew left 11-Feb-26", "Exit interview with Drew, if reachable"),
    ("Auditor change", "Low", "EY Switzerland to EY US, Feb-26, no disagreements reported", "-"),
    ("Combined Chairman and CEO", "Medium", "Jenisch holds both roles", "An easy governance ask for Elliott"),
    ("Pay metrics", "Low", "PSUs: 50% adj. EPS, 50% TSR vs S&P 500 Industrials. No ROIC metric", "Adj. EPS rewards buybacks and acquisitions"),
    ("Warranty exposure", "Medium", "Extended-warranty contract liabilities $489M and warranty accrual $91M", "Claims rate by vintage on Firestone-era single-ply"),
    ("Capital sequence", "Medium", "Net debt $3.3B to $5.5B in nine months while EBITDA guidance fell 9%. Q3 purchases of 13.1M shares averaged ~$45", "Would they do it again before Building Envelope turns?"),
]):
    for c, v in zip("ABCD", x):
        put(gv, f"{c}{5+i}", v)
        gv[f"{c}{5+i}"].alignment = Alignment(wrap_text=True, vertical="top")

# ================================================================= KPI map
kp = sheet("KPI & Driver Map", {"B": 20, "C": 20, "D": 34, "E": 34, "F": 26}, a=40)
title(kp, "What to watch, and what changes my mind")
header(kp, 4, ["KPI", "Latest", "Base needs (2027)", "Add if", "Cut if", "Where to find it"])
for i, x in enumerate([
    ("BE price less cost", "Negative (margin 19.6%, -410bps)", "Roughly flat to positive", "Two quarters of margin up y/y", "Q1'27 margin below 11.9% (Q1'26)", "10-Q segment table"),
    ("Cement price per ton", "$172.85, +1.7%", "+2%", "+3% or more by Q2'27", "Flat or negative", "10-Q operating data"),
    ("Cement volume", "-4.2% in Q3'26", "Flat", "+2%", "-3% or worse", "10-Q; ACA/USGS monthly"),
    ("Aggregates price per ton", "$14.76, +6.6%", "+5%", "+7%", "Below +3%", "10-Q; VMC/MLM/CRH prints"),
    ("Group EBITDA guide FY27", "Consensus ~$3.16B", "Mid-point at or above $3.1B", "$3.2B+", "Below $3.0B", "Q4'26 release, mid-Feb-27"),
    ("Year-end net debt", "$5.5B at Sep-26", "~$4.4B at Dec-26", "Below $4.2B", "Above $4.8B", "Q4'26 release"),
    ("ICFR", "Not effective", "Remediated by FY27", "Clean FY26 10-K", "New restatement", "10-K Item 9A"),
    ("Elliott's stake", "3.26%, 0.57% in shares", "n/a", "Converts instruments to shares, tables AGM items", "Falls below 3%", "SIX notices"),
]):
    for c, v in zip("ABCDEF", x):
        put(kp, f"{c}{5+i}", v)
        kp[f"{c}{5+i}"].alignment = Alignment(wrap_text=True, vertical="top")

# ================================================================= Scenarios
sc = sheet("Scenarios", {"B": 12, "C": 13, "D": 13, "E": 13, "F": 13}, a=62)
title(sc, "Scenario comparison (static)", "Model re-run with Drivers!C4 = 1, 2, 3 and pasted. Flip the selector to reproduce any column live.")
if SCEN_VALUES:
    header(sc, 4, ["Metric", "Year", "Bear", "Base", "Bull", "Prob-wtd"])
    rr = 5
    for m in SCEN_VALUES["rows"]:
        put(sc, f"A{rr}", m["name"]); put(sc, f"B{rr}", m["year"])
        for c, v in zip("CDE", m["vals"]):
            put(sc, f"{c}{rr}", v, m["fmt"], font=F_BASE, fill=PatternFill())
        put(sc, f"F{rr}", f"=SUMPRODUCT(C{rr}:E{rr},Drivers!$C$5:$E$5)", m["fmt"], bold=True)
        rr += 1
    put(sc, f"A{rr+1}", "What differs", font=F_BOLD)
    for i, t in enumerate(SCEN_VALUES["notes"]):
        put(sc, f"A{rr+2+i}", t)
    rr += 8
    section(sc, rr, "One-at-a-time stresses on the Base case (static)", 6)
    header(sc, rr + 1, ["Change to Base", "", "2030E EBITDA", "2030E EPS", "Exit price", "3Y IRR"])
    for i, x in enumerate(SCEN_VALUES["stress"]):
        put(sc, f"A{rr+2+i}", x[0])
        for c, v, f in zip("CDEF", x[1:], (NUM, EPS, EPS, PCT)):
            put(sc, f"{c}{rr+2+i}", v, f, font=F_BASE, fill=PatternFill())

# ================================================================= Summary
sm = wb.create_sheet("Summary", 0)
sm.sheet_view.showGridLines = False
sm.column_dimensions["A"].width = 50
for c in "BCDEFGHI":
    sm.column_dimensions[c].width = 12
title(sm, "Amrize Ltd (NYSE: AMRZ): model summary", f"Price as of {ENTRY_DATE}. $M except per share. Live scenario per Drivers!C4.")
put(sm, "A4", "Live scenario", font=F_BOLD); put(sm, "B4", "=Drivers!D4", bold=True, fill=FILL_KEY)
put(sm, "D4", "Activist playbook", font=F_BOLD); put(sm, "F4", "=Drivers!D6", bold=True, fill=FILL_KEY)
put(sm, "A5", "Share price", font=F_BOLD); put(sm, "B5", ENTRY_PX, EPS)
SY = [2024, 2025, 2026, 2027, 2028, 2029, 2030]
header(sm, 7, [""] + [f"{y}{'A' if y in HIST else 'E'}" for y in SY])
SR = [("Revenue", IS, I["rev"], NUM), ("Building Materials EBITDA", "'Segment EBITDA'!", S["bm"], NUM), ("BM margin", "'Segment EBITDA'!", S["bmm"], PCT),
      ("Building Envelope EBITDA", "'Segment EBITDA'!", S["be"], NUM), ("BE margin", "'Segment EBITDA'!", S["bem"], PCT), ("Adj. EBITDA", IS, I["ebitda"], NUM),
      ("Adj. EBITDA margin", IS, I["ebitda_m"], PCT), ("Adj. EPS", IS, I["eps"], EPS), ("Free cash flow", CF, C["fcf"], NUM), ("Net debt", BS, B["nd"], NUM),
      ("Net debt / EBITDA", BS, B["lev"], MULT), ("Shares, year-end (M)", BS, B["she"], NUM1), ("ROIC", BS, B["roic"], PCT)]
for i, (lab, sh, rw, f) in enumerate(SR):
    put(sm, f"A{8+i}", lab, font=F_BOLD if lab in ("Adj. EBITDA", "Adj. EPS") else F_BASE)
    for j, y in enumerate(SY):
        put(sm, f"{L(2+j)}{8+i}", f"={sh}{COL[y]}{rw}", f)
put(sm, "A22", "Valuation and return", font=F_BOLD)
for i, (lab, ref, f) in enumerate([
    ("EV/EBITDA 2026E, like-for-like with peers", "=Peers!K13", MULT), ("Cement/integrated peer average", "=Peers!K17", MULT), ("P/E 2027E", "='Returns (3Y)'!C11", MULT),
    ("FCF yield 2027E", "='Returns (3Y)'!C14", PCT), ("SOTP per share: skeptic", "='SOTP & Break-up'!G25", EPS), ("SOTP per share: fair", "='SOTP & Break-up'!H25", EPS),
    ("SOTP per share: Elliott", "='SOTP & Break-up'!I25", EPS), ("DCF per share", "=DCF!C32", EPS), ("Exit price Dec-29", "='Returns (3Y)'!C23", EPS),
    ("3-year IRR", "='Returns (3Y)'!C26", PCT), ("Price that gives a 15% IRR", "='Returns (3Y)'!C36", EPS), ("Price that gives a 20% IRR", "='Returns (3Y)'!C37", EPS)]):
    put(sm, f"A{23+i}", lab); put(sm, f"B{23+i}", ref, f, fill=FILL_KEY if "IRR" in lab else None)
put(sm, "A36", "Model checks (all must be 0)", font=F_BOLD)
CHK = [("Balance sheet balances, 2024-31", f"=SUMPRODUCT(ABS({BS}{COL[2024]}{B['chk']}:{COL[2031]}{B['chk']}))"),
       ("Operating income ties to 10-K, FY23-25", f"=SUMPRODUCT(ABS({IS}C{I['chk']}:E{I['chk']}))"),
       ("GAAP EPS ties to 10-K, FY23-25", f"=SUMPRODUCT(ABS({IS}C{I['chk2']}:E{I['chk2']}))"),
       ("9M'26 adj. EBITDA ties to 10-Q within $1M rounding ($2,253M)", f"=IF(ABS(Quarterly!{QC[QS[8]]}{Q['ebitda']}-2253)<=1,0,1)"),
       ("9M'26 revenue ties to 10-Q within $1M rounding ($9,445M)", f"=IF(ABS(Quarterly!{QC[QS[8]]}{Q['rev']}-9445)<=1,0,1)"),
       ("SOTP EBITDA ties to group 2027E", f"=ROUND('SOTP & Break-up'!C20-{IS}{E27}{I['ebitda']},1)"),
       ("Returns attribution ties", "='Returns (3Y)'!C52"),
       ("Toggle off means no activist cash flows", f"=IF(Drivers!C6=0,SUM({AV}{COL[2027]}{AY['sav']}:{COL[2031]}{AY['lbb']},{AV}{COL[2027]}{AY['cl']}:{COL[2031]}{AY['snet']},{AV}{COL[2027]}{AY['pbb']}:{COL[2031]}{AY['pbb']}),0)")]
for i, (lab, f) in enumerate(CHK):
    put(sm, f"A{37+i}", lab); put(sm, f"B{37+i}", f, '0.00')
note(sm, "A45", "Colours: blue on yellow = input, black = formula, green = link to another tab, green fill = key output.")
note(sm, "A46", "Sources: Amrize 10-K FY25, 10-Q Q1-Q3'26, 8-Ks; peer Q3'26 releases (SEC EDGAR); prices 24-Dec-2026; estimates are marked where they appear.")

order = ["Summary", "Scenarios", "Drivers", "Quarterly", "Revenue Model", "Segment EBITDA", "Income Statement", "Balance Sheet", "Cash Flow", "Returns (3Y)", "DCF",
         "SOTP & Break-up", "Activist Playbook", "Activist Case", "Peers", "Channel Checks", "Governance & Forensics", "KPI & Driver Map"]
wb._sheets = [wb[n] for n in order]
for ws in wb.worksheets:
    if ws.title in ("Drivers", "Revenue Model", "Segment EBITDA", "Income Statement", "Balance Sheet", "Cash Flow", "Quarterly"):
        ws.freeze_panes = "C8" if ws.title == "Drivers" else "C5"
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.save(OUT)
