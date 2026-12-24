"""Recalculate Bear/Base/Bull with LibreOffice, then write the final workbook with a static Scenarios tab.

Usage: python3 run_scenarios.py   (scratch folder: $SCRATCH or a temporary directory)
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
TMP = os.environ.get("SCRATCH") or tempfile.mkdtemp()
FINAL = os.path.join(HERE, "Amrize_Financial_Model_2026-12-24.xlsx")


def calc(scen, tag, values=None, override=None):
    raw = os.path.join(TMP, f"raw_{tag}.xlsx")
    args = [sys.executable, os.path.join(HERE, "build_model.py"), str(scen), raw]
    if values:
        vf = os.path.join(TMP, "scen_values.json")
        json.dump(values, open(vf, "w"))
        args.append(vf)
    subprocess.run(args, check=True, env={**os.environ, "AMRZ_BASE_OVERRIDE": json.dumps(override or {})})
    out = os.path.join(TMP, f"calc_{tag}")
    os.makedirs(out, exist_ok=True)
    subprocess.run(["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", out, raw], check=True, capture_output=True)
    return os.path.join(out, f"raw_{tag}.xlsx")


def grab(path):
    wb = load_workbook(path, data_only=True)
    s = wb["Summary"]
    d = {s[f"A{r}"].value: [s.cell(row=r, column=c).value for c in range(2, 9)] for r in range(8, 21)}
    d["_val"] = {s[f"A{r}"].value: s[f"B{r}"].value for r in range(23, 35)}
    d["_chk"] = {s[f"A{r}"].value: s[f"B{r}"].value for r in range(37, 44)}
    rt = wb["Returns (3Y)"]
    d["_ret"] = {str(rt[f"A{r}"].value).strip(): rt[f"C{r}"].value for r in list(range(5, 29)) + list(range(46, 53))}
    d["_err"] = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wb for row in ws.iter_rows() for c in row
                 if isinstance(c.value, str) and c.value.startswith(("#", "Err:"))]
    return d


res = {t: grab(calc(i, t)) for i, t in ((1, "bear"), (2, "base"), (3, "bull"))}
YRS = ["2024A", "2025A", "2026E", "2027E", "2028E", "2029E", "2030E"]
PCT, NUM, EPS, MULT = "0.0%", "#,##0", "$0.00", '0.0"x"'
rows = []
for k, f, ys in (("Revenue", NUM, (3, 6)), ("Building Materials EBITDA", NUM, (3, 6)), ("Building Envelope EBITDA", NUM, (3, 6)), ("BE margin", PCT, (3, 6)),
                 ("Adj. EBITDA", NUM, (3, 6)), ("Adj. EBITDA margin", PCT, (6,)), ("Adj. EPS", EPS, (3, 4, 6)), ("Free cash flow", NUM, (3, 5)),
                 ("Net debt / EBITDA", MULT, (5,)), ("Shares, year-end (M)", NUM, (5,))):
    for y in ys:
        rows.append(dict(name=k, year=YRS[y], fmt=f, vals=[res[t][k][y] for t in ("bear", "base", "bull")]))
for k, f in (("SOTP per share: fair", EPS), ("DCF per share", EPS), ("Price that gives a 15% IRR", EPS), ("Price that gives a 20% IRR", EPS)):
    rows.append(dict(name=k, year="Dec-26", fmt=f, vals=[res[t]["_val"][k] for t in ("bear", "base", "bull")]))
for k, f in (("Exit price used (average)", EPS), ("Multiple of money", '0.00"x"'), ("3-year IRR", PCT), ("Adj. EPS CAGR 2026-30E", PCT)):
    rows.append(dict(name=k, year="Dec-29", fmt=f, vals=[res[t]["_ret"][k] for t in ("bear", "base", "bull")]))
notes = ["Bear: cement volume -3%/-2%/0%, cement price 0-2%, roofing price increases fail, costs +3.5%, under half of ASPIRE, exit 8.0x EBITDA / 13x P/E.",
         "Base: flat cement volume then +1.5%, cement price +2-2.5%, aggregates +4-5%, BE margin rebuilds slowly, $220M of $250M ASPIRE, exit 9.5x / 16.5x.",
         "Bull: volume and price recover together, full ASPIRE plus $80M activist cost work, $2.5B debt-funded buyback, exit 10.5x / 18x.",
         "No scenario includes a Building Envelope sale. That is valued separately on the SOTP & Break-up tab."]
STRESS = [("Base", {}),
          ("Cement price flat every year (as in 2025-26)", {"cem_p": [0] * 5}),
          ("Aggregates price +3% a year", {"agg_p": [.03] * 5}),
          ("Building Envelope price = 0 in 2027, then as Base", {"be_p": [0, .025, .02, .02, .02]}),
          ("Costs +1pt a year in both segments", {"bm_c": [.045, .04, .038, .038, .038], "be_c": [.045, .032, .03, .03, .03]}),
          ("Exit at 8.5x / 14.5x", {"exit_ev": [8.5] * 5, "exit_pe": [14.5] * 5}),
          ("No further ASPIRE savings", {"asp": [0] * 5}),
          ("No buybacks (all cash to debt)", {"bb_pct": [0] * 5})]
stress = []
for i, (nm, ov) in enumerate(STRESS):
    d = grab(calc(2, f"s{i}", override=ov))
    assert not d["_err"] and not any(d["_chk"].values()), (nm, d["_err"], d["_chk"])
    stress.append([nm, d["Adj. EBITDA"][6], d["Adj. EPS"][6], d["_ret"]["Exit price used (average)"], d["_ret"]["3-year IRR"]])
    print(stress[-1])
shutil.copy(calc(2, "final", dict(rows=rows, notes=notes, stress=stress)), FINAL)
res["final"] = grab(FINAL)
json.dump(res, open(os.path.join(TMP, "results.json"), "w"), indent=1, default=str)
rnd = lambda x: round(x, 3) if isinstance(x, float) else x
for t, d in res.items():
    print(f"\n== {t}  errors={d['_err'][:8]}  checks={[rnd(v) for v in d['_chk'].values()]}")
    if t != "final":
        for k, v in d.items():
            if not k.startswith("_"):
                print(f"{k:30s}", [rnd(x) for x in v])
        for k, v in {**d["_val"], **d["_ret"]}.items():
            print(f"   {k:48s}", rnd(v))
