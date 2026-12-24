"""Recalculate Bear/Base/Bull in parallel with LibreOffice, then build the final workbook with a Scenarios snapshot."""
import json
import os
import shutil
import subprocess
import sys
import tempfile
from concurrent.futures import ThreadPoolExecutor

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
TMP = os.environ.get("SCRATCH") or tempfile.mkdtemp()
FINAL = os.path.join(HERE, "Amrize_Financial_Model_2026-12-24.xlsx")


def build(scen, tag, values=None):
    raw, out = os.path.join(TMP, f"raw_{tag}.xlsx"), os.path.join(TMP, f"calc_{tag}")
    args = [sys.executable, os.path.join(HERE, "build_model.py"), str(scen), raw]
    if values:
        vf = os.path.join(TMP, "scen_values.json")
        json.dump(values, open(vf, "w"))
        args.append(vf)
    subprocess.run(args, check=True)
    os.makedirs(out, exist_ok=True)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{TMP}/lo_{tag}", "--headless", "--calc", "--convert-to", "xlsx",
                    "--outdir", out, raw], check=True, capture_output=True)
    return grab(os.path.join(out, f"raw_{tag}.xlsx"))


def grab(path):
    wb = load_workbook(path, data_only=True)
    s = wb["Summary"]
    o = {"path": path, "sum": {s[f"A{r}"].value: [s.cell(row=r, column=c).value for c in range(2, 10)] for r in range(5, 18)}}
    o["val"] = {s[f"A{r}"].value: s[f"B{r}"].value for r in range(21, 30)}
    o["chk"] = [s[f"B{r}"].value for r in range(33, 39)] + [s["C38"].value]
    rt = wb["Returns (3Y)"]
    o["ret"] = {rt[f"A{r}"].value: rt[f"C{r}"].value for r in range(5, 35) if rt[f"A{r}"].value}
    o["errs"] = [f"{ws.title}!{c.coordinate}={c.value}" for ws in wb for row in ws.iter_rows() for c in row
                 if isinstance(c.value, str) and c.value.startswith(("#", "Err:"))]
    return o


if __name__ == "__main__":
    tags = ("bear", "base", "bull")
    with ThreadPoolExecutor(3) as ex:
        res = dict(zip(tags, ex.map(lambda a: build(*a), ((1, "bear"), (2, "base"), (3, "bull")))))
    ys = [f"{y}{'A' if y < 2026 else 'E'}" for y in range(2024, 2032)]
    P, N, E, M = '0.0%', '#,##0', '$0.00', '0.0"x"'
    rows = []
    for k, f, idx in (("Revenue", N, (3, 6)), ("Building Envelope margin", P, (2, 3, 6)), ("Adj. EBITDA", N, (2, 3, 4, 5, 6)), ("margin", P, (3, 6)),
                      ("Adj. EPS", E, (2, 3, 4, 5, 6)), ("Free cash flow after leases", N, (2, 3, 5)), ("Net debt / EBITDA", M, (2, 5)), ("ROIC, all capital", P, (3, 6))):
        for i in idx:
            rows.append({"name": "Adj. EBITDA margin" if k == "margin" else k, "year": ys[i], "vals": [res[t]["sum"][k][i] for t in tags], "fmt": f})
    for k, f in (("Exit price used (average of methods)", E), ("Total value at exit ($/sh)", E), ("Multiple of money", '0.00"x"'), ("3-year IRR", P),
                 ("Adj. EBITDA CAGR 2026-30", P), ("EPS CAGR 2026-2030 (what you must underwrite)", P)):
        rows.append({"name": k, "year": "Dec-29", "vals": [res[t]["ret"][k] for t in tags], "fmt": f})
    for k in ("DCF value per share ($)", "SOTP per share, gross ($)", "Value created by a BE sale itself ($/sh)"):
        rows.append({"name": k, "year": "Dec-26", "vals": [res[t]["val"][k] for t in tags], "fmt": E})
    notes = ["Bear: cement price flat in 2027, BE cost inflation outruns price for two years, only 30% of ASPIRE kept, exit 7.5x EBITDA / 13x P/E.",
             "Base: BE margin recovers to ~21% by 2030 (22.8% in 2024), cement price lags inflation, 60% of ASPIRE kept, exit 9.25x / 16x.",
             "Bull: pricing holds, BE margin passes its 2024 level, 90% of ASPIRE kept, larger buyback, exit 10.5x / 18x. No breakup in any scenario.",
             "Prob-weighted column averages outcomes; the weighted IRR is an average of IRRs, not the IRR of the average outcome."]
    fin = build(2, "final", {"rows": rows, "notes": notes})
    shutil.copy(fin["path"], FINAL)
    json.dump(res, open(os.path.join(TMP, "results.json"), "w"), indent=1, default=str)
    for t, r in list(res.items()) + [("final", fin)]:
        print("\n==", t, "| errors:", r["errs"][:8], "| checks:", r["chk"])
        if t == "final":
            continue
        for d in ("sum", "val", "ret"):
            for k, v in r[d].items():
                fm = lambda x: round(x, 3) if isinstance(x, float) else x
                print(f"  {k[:52]:52s}", [fm(x) for x in v] if isinstance(v, list) else fm(v))
