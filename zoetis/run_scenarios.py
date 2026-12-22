"""Recalculate the model for Bear/Base/Bull with LibreOffice, then build the final workbook."""
import json
import os
import shutil
import subprocess
import sys

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
TMP = os.environ.get("SCRATCH", "/tmp/claude-0/s/251892764468/scratchpad")
FINAL = os.path.join(HERE, "Zoetis_Financial_Model_2026-12-21.xlsx")


def build_and_calc(scen, tag, values=None):
    raw = os.path.join(TMP, f"raw_{tag}.xlsx")
    args = [sys.executable, os.path.join(HERE, "build_model.py"), str(scen), raw]
    if values:
        vf = os.path.join(TMP, "scen_values.json")
        json.dump(values, open(vf, "w"))
        args.append(vf)
    subprocess.run(args, check=True)
    outdir = os.path.join(TMP, f"calc_{tag}")
    os.makedirs(outdir, exist_ok=True)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", outdir, raw],
                   check=True, capture_output=True)
    return os.path.join(outdir, f"raw_{tag}.xlsx")


def grab(path):
    wb = load_workbook(path, data_only=True)
    s = wb["Summary"]
    out = {}
    for r in range(7, 19):
        if s[f"A{r}"].value.strip() == "growth" and r > 8: continue
        out[s[f"A{r}"].value.strip()] = [s.cell(row=r, column=c).value for c in range(2, 8)]
    rt = wb["Returns (3Y)"]
    out["_ret"] = {rt[f"A{r}"].value: rt[f"C{r}"].value for r in range(5, 31) if rt[f"A{r}"].value}
    out["_dcf"] = wb["DCF Inputs"]["C32"].value
    out["_checks"] = (wb["Summary"]["B29"].value, wb["Summary"]["B30"].value, wb["Summary"]["B31"].value)
    errs = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith(("#", "Err:")):
                    errs.append(f"{ws.title}!{c.coordinate}={c.value}")
    out["_errs"] = errs[:20]
    return out


res = {}
for scen, tag in ((1, "bear"), (2, "base"), (3, "bull")):
    res[tag] = grab(build_and_calc(scen, tag))
    print(tag, "errors:", res[tag]["_errs"], "checks:", res[tag]["_checks"])

YRS = ["2025A", "2026E", "2027E", "2028E", "2029E", "2030E"]
rows = []
PCT, NUM, EPS, MULT = '0.0%', '#,##0', '$0.00', '0.0"x"'
for key, fmt, yrs in (("Revenue", NUM, [3, 5]), ("US companion animal growth", PCT, [2, 3]),
                      ("Adj. EBITDA", NUM, [3, 5]), ("margin", PCT, [3, 5]), ("Adj. EPS", EPS, [2, 3, 4, 5]),
                      ("Free cash flow", NUM, [2, 4]), ("Net debt / EBITDA", MULT, [4]),
                      ("AI top-line contribution ($M)", NUM, [4, 5])):
    for yi in yrs:
        vals = [res[t][key][yi] for t in ("bear", "base", "bull")]
        rows.append({"name": key if key != "margin" else "Adj. EBITDA margin", "year": YRS[yi], "vals": vals,
                     "fmt": fmt})
for key, fmt in (("Exit price used (average of methods)", EPS), ("Total value at exit ($/sh)", EPS),
                 ("Multiple of money", '0.00"x"'), ("3-year IRR", PCT),
                 ("EPS CAGR 2026-2030 (what you must underwrite)", PCT)):
    rows.append({"name": key, "year": "Dec-29", "vals": [res[t]["_ret"][key] for t in ("bear", "base", "bull")],
                 "fmt": fmt})
rows.append({"name": "DCF value per share", "year": "Dec-26", "vals": [res[t]["_dcf"] for t in ("bear", "base", "bull")],
             "fmt": EPS})
notes = [
    "Revenue method = by-drug bottom-up (Drivers!C6=2): companion-animal base built from Drug Build growth and US "
    "generic-erosion inputs; segment driver rows kept as a cross-check.",
    "Bear: US visits -3%/-2.5%/-1.5%, price/mix -1% to +1.5%, derm/paras share loss -5%/-3.5%/-2%, pipeline PoS -25pp, "
    "GM ~70.5%, SG&A 27% (promo war), exit 11x P/E / 8.5x EBITDA. By-drug: Apoquel -15%/-10%/-6% and US LOE 2029; Simparica -3%/-5% on generic fluralaner/afoxolaner pricing; Cytopoint -15% (Befrena).",
    "Base: visits -2%/-1%/-0.5%, price/mix 1% rising to 2.5%, share loss -3%/-2%/-1%, pipeline at our PoS, no AI revenue, "
    "20bps AI cost saves by 2031, exit 15x / 11x. By-drug: Apoquel -10%/-6%/-3%, US LOE 2031; Simparica flat 2027 then +1-3.5%; OA mAbs +2-5%; Dx +6-7%.",
    "Bull: visits -1%/0/+1%, price 2-3.5%, share loss fades in 2028, AI pulls 2029+ launches forward 1 yr and +5pp PoS, "
    "40bps cost saves, exit 19x / 14x.",
]
values = {"rows": rows, "notes": notes}
final_calc = build_and_calc(2, "final", values)
shutil.copy(final_calc, FINAL)
chk = grab(FINAL)
print("final errors:", chk["_errs"], "checks:", chk["_checks"])
json.dump({k: {kk: vv for kk, vv in v.items()} for k, v in res.items()},
          open(os.path.join(TMP, "results.json"), "w"), indent=1, default=str)
for t in ("bear", "base", "bull"):
    print("\n==", t)
    for k, v in res[t].items():
        if not k.startswith("_"):
            print(f"{k:34s}", [round(x, 3) if isinstance(x, float) else x for x in v])
    for k, v in res[t]["_ret"].items():
        print(f"   {k:50s} {round(v,3) if isinstance(v,(int,float)) else v}")
    print("   DCF", res[t]["_dcf"])
