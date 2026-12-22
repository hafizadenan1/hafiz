"""By-drug build, patent/exclusivity map, pipeline register, competitor share and KPI/driver map tabs.

Called from build_model.py with build(globals()) after the Revenue Model and Pipeline tabs exist and before the
Summary tab is created. Returns the row numbers other tabs need.

Source tags used in cells/notes:
  [Z]    Zoetis 10-K FY21-FY25, 10-Q Q3'26, 8-K earnings releases (SEC EDGAR)
  [T]    Zoetis earnings-call transcripts (FY24, FY25, Q3'26) via Carbon Arc document archive
  [FDA]  FDA CVM Green Book Section 3 (patents) and Section 4 (exclusivity), downloaded 22-Dec-2026
  [MRK]  Merck 10-K FY21-FY25 / 10-Q Q3'26 (Animal Health segment); [ELAN] Elanco 10-K / 8-K; [IDXX] IDEXX 10-K
  [D]    derived arithmetically from a disclosed figure (e.g. % of revenue x revenue, or disclosed growth rate)
  [A]    analyst estimate - not disclosed anywhere
"""
from openpyxl.utils import get_column_letter


def build(g):
    wb, sheet, title, year_header, section, put, label = (g[k] for k in (
        "wb", "sheet", "title", "year_header", "section", "put", "label"))
    COL, YEARS, PROJ, D = g["COL"], g["YEARS"], g["PROJ"], g["D"]
    NUM, PCT, MULT = g["NUM"], g["PCT"], g["MULT"]
    F_NOTE, F_BOLD, F_HDR, F_BASE = g["F_NOTE"], g["F_BOLD"], g["F_HDR"], g["F_BASE"]
    FILL_HDR, FILL_INPUT, FILL_KEY, FILL_SEC = g["FILL_HDR"], g["FILL_INPUT"], g["FILL_KEY"], g["FILL_SEC"]
    rv, R, pp, PCOLS, PROD, r0, dr = g["rv"], g["R"], g["pp"], g["PCOLS"], g["PROD"], g["r0"], g["dr"]
    out = {}

    def hdr_row(ws, row, cells):
        for i, h in enumerate(cells):
            c = ws.cell(row=row, column=1 + i, value=h)
            c.font = F_HDR
            c.fill = FILL_HDR

    def note(ws, row, text, col=1):
        ws.cell(row=row, column=col, value=text).font = F_NOTE

    # ------------------------------------------------------------ method switch on Drivers
    put(dr, "A6", "REVENUE METHOD (1=segment top-down, 2=by-drug bottom-up)", font=F_BOLD)
    put(dr, "C6", 2, fill=FILL_INPUT)
    put(dr, "D6", '=CHOOSE(C6,"SEGMENT","BY-DRUG")', font=F_BOLD)
    dr.cell(row=6, column=14, value="Method 2 drives companion-animal base revenue from the Drug Build tab; "
            "method 1 uses the segment driver rows below. Drug Build shows both side by side.").font = F_NOTE

    # ============================================================ DRUG BUILD
    db = sheet("Drug Build", {"N": 70, "O": 10, "P": 10})
    title(db, "Drug Build: reported categories, disclosed product data, and by-drug companion-animal model",
          "Every hard-coded number carries a source tag in column N: [Z] filings, [T] call transcript, [D] derived "
          "from a disclosed figure, [A] analyst estimate. Zoetis does NOT report revenue by drug in its filings.")
    row = 4
    year_header(db, row, "1. Revenue by product category - total company [Z]")
    for col, h in (("O", "9M'25"), ("P", "9M'26")):
        db[f"{col}{row}"] = h
        db[f"{col}{row}"].font = F_HDR
        db[f"{col}{row}"].fill = FILL_HDR
    row += 1
    CATS = [  # 2021..2025, 9M'25, 9M'26
        ("Parasiticides", [1635, 1860, 1947, 2153, 2341, 1793, 1860], "10-K FY21-25; 10-Q Q3'26"),
        ("Vaccines", [1673, 1718, 1771, 1827, 1959, 1461, 1580], ""),
        ("Dermatology", [1180, 1329, 1427, 1655, 1754, 1324, 1145], "9M'26 -13.5%: Apoquel share loss to Zenrelia [Z][T]"),
        ("Anti-infectives", [1215, 1081, 1057, 1100, 1036, 747, 767], ""),
        ("Pain and sedation", [None, 420, 602, 851, 840, 630, 620], "Split out from 'Other pharma' from FY24 10-K (2022 restated)"),
        ("Other pharmaceuticals", [966, 623, 678, 658, 697, 511, 496], "2021 includes pain & sedation (not split)"),
        ("Animal health diagnostics", [374, 353, 376, 386, 434, 326, 368], ""),
        ("Medicated feed additives", [420, 360, 354, 293, 27, 0, 0], "Divested 31-Oct-2024 -> explains most of 2025 US livestock decline [Z]"),
        ("Other non-pharmaceuticals", [231, 250, 254, 253, 263, 213, 204], ""),
        ("Contract mfg & human health", [82, 86, 78, 80, 116, 89, 81], ""),
    ]
    cat_first = row
    hist_cols = [COL[y] for y in range(2021, 2026)] + ["O", "P"]
    for nm, vals, src in CATS:
        label(db, row, nm, indent=1)
        for c, v in zip(hist_cols, vals):
            if v is not None:
                put(db, f"{c}{row}", v, NUM)
        db.cell(row=row, column=14, value=f"[Z] {src}".strip()).font = F_NOTE
        row += 1
    cat_last = row - 1
    label(db, row, "Total revenue (sum of categories)", bold=True)
    for c in hist_cols:
        put(db, f"{c}{row}", f"=SUM({c}{cat_first}:{c}{cat_last})", NUM, bold=True)
    tot_cat = row
    row += 1
    label(db, row, "check vs reported total (should be 0)", indent=1)
    for c, v in zip(hist_cols, [7776, 8080, 8544, 9256, 9467, 7094, 7121]):
        put(db, f"{c}{row}", f"={c}{tot_cat}-{v}", NUM)
    out["cat_chk"] = row
    row += 2

    year_header(db, row, "2. Revenue by species [Z]")
    for col, h in (("O", "9M'25"), ("P", "9M'26")):
        db[f"{col}{row}"] = h
        db[f"{col}{row}"].font = F_HDR
        db[f"{col}{row}"].fill = FILL_HDR
    row += 1
    SPECIES = [
        ("Dogs and cats", [4426, 4939, 5291, 5993, 6283, 4777, 4569]),
        ("Horses", [263, 264, 285, 285, 304, 204, 223]),
        ("Cattle", [1557, 1440, 1503, 1531, 1492, 1079, 1221]),
        ("Swine", [659, 565, 543, 516, 466, 339, 360]),
        ("Poultry", [507, 476, 524, 527, 432, 316, 341]),
        ("Fish", [187, 212, 220, 242, 286, 216, 247]),
        ("Sheep and other", [95, 98, 100, 82, 88, 74, 79]),
    ]
    sp_first = row
    for nm, vals in SPECIES:
        label(db, row, nm, indent=1)
        for c, v in zip(hist_cols, vals):
            put(db, f"{c}{row}", v, NUM)
        row += 1
    label(db, row, "Dogs & cats growth (reported)", "%", indent=1)
    for i, c in enumerate(hist_cols[1:5], start=1):
        put(db, f"{c}{row}", f"={c}{sp_first}/{hist_cols[i-1]}{sp_first}-1", PCT)
    put(db, f"P{row}", f"=P{sp_first}/O{sp_first}-1", PCT)
    db.cell(row=row, column=14, value="[Z] 9M'26 dogs & cats -4% reported / -6% organic: the core franchise is shrinking").font = F_NOTE
    row += 2

    year_header(db, row, "3. Disclosed product-level data points", "src")
    row += 1
    EVID = [  # label, {year: value}, tag, fmt
        ("Simparica franchise % of total revenue", {2021: .10, 2022: .12, 2023: .13, 2024: .15, 2025: .16}, "[Z] 10-K 'top products' disclosure", PCT),
        ("Apoquel % of total revenue", {2021: .10, 2022: .10, 2023: .10, 2024: .11, 2025: .12}, "[Z] 10-K", PCT),
        ("Top-5 products % of total revenue", {2021: .33, 2022: .37, 2023: .37, 2024: .41, 2025: .42}, "[Z] 10-K; top-10 = 57% in FY25", PCT),
        ("Largest customer (US distributor) % of revenue", {2023: .15, 2024: .14, 2025: .16}, "[Z] 10-K Note 4", PCT),
        ("Simparica franchise $M (call)", {2024: 1400, 2025: 1500}, "[T] +28% op. FY24, +12% FY25; Q3'26 $358M +1%", NUM),
        ("Key dermatology (Apoquel+Cytopoint) $M (call)", {2024: 1640, 2025: 1700}, "[T] +17% FY24, +6% FY25; Q3'26 $396M -16%", NUM),
        ("OA pain mAbs (Librela+Solensia) $M (call)", {2024: 581, 2025: 568}, "[T] +80% FY24, -3% FY25; Q3'26 $137M +2%", NUM),
        ("  Librela US $M (call)", {2024: 201, 2025: 169}, "[T]", NUM),
        ("  Solensia US $M (call)", {2024: 70}, "[T]", NUM),
        ("Price contribution to op. growth", {2021: .01, 2022: .03, 2023: .05, 2024: .06, 2025: .04}, "[Z] MD&A; Q3'26 price -1%", PCT),
        ("New-product volume contribution", {2021: .05, 2022: .04, 2023: .02, 2024: .03}, "[Z] MD&A; FY25 not cited", PCT),
    ]
    for lab, vals, tag, fmt in EVID:
        label(db, row, lab, indent=1)
        for y, v in vals.items():
            put(db, f"{COL[y]}{row}", v, fmt)
        db.cell(row=row, column=14, value=tag).font = F_NOTE
        row += 1
    row += 1

    # ------------------------------------------------------------ 4. drug drivers
    section(db, row, "4. By-drug drivers (live scenario via Drivers!C4). Growth = underlying volume + net price, "
                     "BEFORE US generic erosion, which is applied separately from the LOE year.")
    row += 1
    label(db, row, "US generic erosion curve: cumulative % of US sales lost, yrs since LOE 1..5 [A]")
    EROS = [.20, .40, .50, .55, .60]
    for i, v in enumerate(EROS):
        put(db, f"{get_column_letter(3+i)}{row}", v, PCT, fill=FILL_INPUT)
    db.cell(row=row, column=14, value="[A] Guess. Animal-health generics erode slower than human (vet-dispensed, "
            "brand loyalty, few ANADA filers) - no clean public precedent dataset.").font = F_NOTE
    ERO_RNG = f"$C${row}:$G${row}"
    row += 2
    hdr_row(db, row, ["Drug / franchise", "US % (2026)", "LOE Bear", "LOE Base", "LOE Bull", "LOE live",
                      "2026E $M", "", "", "", "", "", "", "LOE / basis"])
    row += 1
    DRUGS = [
        # key, name, hist 2021..2026E, src, US%, LOE b/b/b, LOE basis, growth bear/base/bull (2027..31)
        ("simp", "Simparica franchise (Simparica, Simparica Trio)", [778, 970, 1111, 1400, 1515, 1530],
         "2021-23,25: [D] 10-K % x revenue; 2024: [T]; 2026E: [A] Q3'26 run-rate (+1%)", .72,
         (2032, 2033, 2034),
         "[FDA] sarolaner patents to Mar-2032 / Aug-2033; Trio formulation to Feb-2041. "
         "Class risk: fluralaner (Bravecto) US core patent Jun-2027, afoxolaner (NexGard) Dec-26/Jan-28 -> generic "
         "isoxazolines pressure price from 2027-28 (in growth rows, not LOE)",
         [-.03, -.05, -.02, 0, .01], [0, .01, .03, .035, .035], [.03, .04, .05, .05, .04]),
        ("apoq", "Apoquel (tablet + chewable)", [778, 808, 854, 1018, 1136, 975],
         "2021-25: [D] 10-K % x revenue; 2026E: [A] key derm -14% (9M'26 derm category -13.5%)", .66,
         (2029, 2031, 2034),
         "[FDA] oclacitinib earliest patent expired Jun-2019, NCE exclusivity May-2018; remaining listed patents "
         "Apr-2030 / Jun-2031 / Jul-2033 (chewable to 2041). Base: generic tablets from 2031",
         [-.15, -.10, -.06, -.04, -.03], [-.10, -.06, -.03, -.02, -.01], [-.05, -.02, 0, .01, .01]),
        ("cyto", "Cytopoint (lokivetmab, IL-31 mAb)", [378, 494, 548, 622, 564, 487],
         "[D] key derm (call / category) less Apoquel; 2021-22 key derm = 98% of category [A]; 2026E [A]", .68,
         (2099, 2099, 2099),
         "USDA-licensed biologic: not in FDA Green Book, no US biosimilar pathway at USDA CVB. Threat is "
         "competition: Elanco Befrena (IL-31 mAb) full launch Q1'27 [ELAN]",
         [-.15, -.10, -.05, -.02, 0], [-.08, -.04, -.01, .01, .02], [-.03, 0, .02, .03, .03]),
        ("oa", "OA pain mAbs (Librela + Solensia, incl. Intl Lenivia/Portela)", [30, 120, 323, 581, 568, 575],
         "2023-25: [T]/[D]; 2021-22: [A] (EU launch 2021, US 2022-23); 2026E [A] Q3'26 +2%", .37,
         (2099, 2099, 2099),
         "[FDA] Solensia patent May-2032; Librela: no patents listed. Biologics - LOE not modelled in window. "
         "Librela US -16% FY25 on safety-label noise [T]",
         [-.05, -.03, 0, .01, .02], [.02, .04, .05, .05, .04], [.06, .07, .07, .06, .05]),
        ("dx", "Diagnostics (Vetscan, VPG labs)", [374, 353, 376, 386, 434, 490],
         "[Z] category; 2026E [D] FY25 x 9M'26/9M'25 (+13%, incl. VPG acquisition)", .55,
         (2099, 2099, 2099), "Instruments + consumables; no patent cliff. Share vs IDEXX in Competitors tab",
         [.04] * 5, [.07, .07, .06, .06, .06], [.09, .09, .08, .08, .07]),
        ("oth", "Other companion animal (vaccines, anti-infectives, Revolution Plus, ProHeart, Cerenia, Convenia, "
                "other derm, equine)", None,
         "Residual = segment CA (US+Intl) less drugs above [D]", None,
         (2099, 2099, 2099),
         "[FDA] Revolution Plus to Mar-32/Aug-33; Cerenia inj. Jan-2027; Convenia expired Oct-2023 (RTU to 2042); "
         "ProHeart expired. Mostly mature, off-patent",
         [-.02, 0, .01, .015, .02], [0, .015, .025, .03, .03], [.02, .03, .035, .035, .035]),
    ]
    tab_rows = {}
    for key, nm, hist, src, us, loe, basis, *_ in DRUGS:
        label(db, row, nm, indent=1)
        if us is not None:
            put(db, f"B{row}", us, PCT, fill=FILL_INPUT)
        for c, v in zip("CDE", loe):
            put(db, f"{c}{row}", v, "0", fill=FILL_INPUT)
        put(db, f"F{row}", f"=CHOOSE(Drivers!$C$4,C{row},D{row},E{row})", "0", bold=True, fill=FILL_KEY)
        db.cell(row=row, column=14, value=basis).font = F_NOTE
        tab_rows[key] = row
        row += 1
    note(db, row, "LOE 2099 = no loss of exclusivity inside the model horizon. LOE year = first full year of generic "
                  "sales. Green Book lists patents but not which claim covers the molecule - confirm with patent counsel.")
    row += 2

    year_header(db, row, "Underlying growth by drug (pre-erosion)", "%")
    row += 1
    grow_live = {}
    for key, nm, hist, src, us, loe, basis, bear, base, bull in DRUGS:
        section(db, row, nm[:60])
        for i, (sn, vals) in enumerate((("Bear", bear), ("Base", base), ("Bull", bull))):
            rr = row + 1 + i
            label(db, rr, sn, "%", indent=1)
            for y, v in zip(PROJ, vals):
                put(db, f"{COL[y]}{rr}", v, PCT, fill=FILL_INPUT)
        rr = row + 4
        label(db, rr, "Live", "%", bold=True, indent=1)
        for y in PROJ:
            c = COL[y]
            put(db, f"{c}{rr}", f"=CHOOSE(Drivers!$C$4,{c}{row+1},{c}{row+2},{c}{row+3})", PCT, bold=True,
                fill=FILL_KEY)
        grow_live[key] = rr
        row += 6

    # ------------------------------------------------------------ 5. drug P&L build
    year_header(db, row, "5. By-drug revenue build - companion animal base business ($M)")
    row += 1
    ca_seg = {y: f"('Revenue Model'!{COL[y]}{R['us_core']}+'Revenue Model'!{COL[y]}{R['in_core']})" for y in YEARS}
    us_seg26 = f"'Revenue Model'!{COL[2026]}{R['us_core']}"
    drow = {}
    for key, nm, hist, src, us, loe, *_ in DRUGS:
        section(db, row, nm[:70])
        db.cell(row=row, column=14, value=src).font = F_NOTE
        rt, rg, ru, ri, re = row + 1, row + 2, row + 3, row + 4, row + 5
        label(db, rt, "Revenue", "$M", bold=True, indent=1)
        label(db, rg, "growth", "%", indent=2)
        label(db, ru, "US", "$M", indent=2)
        label(db, ri, "International", "$M", indent=2)
        label(db, re, "US cumulative generic erosion", "%", indent=2)
        drow[key] = dict(t=rt, g=rg, u=ru, i=ri, e=re)
        row += 7
    # fill after rows exist (Other CA references the others)
    named = [k for k in drow if k != "oth"]
    tab_us = {k: f"$B${tab_rows[k]}" for k in named}
    for key, nm, hist, src, us, loe, *_ in DRUGS:
        d = drow[key]
        for y in YEARS:
            c, p = COL[y], COL.get(y - 1)
            if y <= 2026:
                if key == "oth":
                    put(db, f"{c}{d['t']}", f"={ca_seg[y]}-" + "-".join(f"{c}{drow[k]['t']}" for k in named), NUM, bold=True)
                else:
                    put(db, f"{c}{d['t']}", hist[y - 2021], NUM, bold=True)
                if y == 2026:
                    if key == "oth":
                        put(db, f"{c}{d['u']}", f"={us_seg26}-" + "-".join(f"{c}{drow[k]['u']}" for k in named), NUM)
                    else:
                        put(db, f"{c}{d['u']}", f"={c}{d['t']}*{tab_us[key]}", NUM)
                    put(db, f"{c}{d['i']}", f"={c}{d['t']}-{c}{d['u']}", NUM)
                    put(db, f"{c}{d['e']}", 0, PCT, font=F_BASE)
            else:
                loe_ref = f"$F${tab_rows[key]}"
                put(db, f"{c}{d['e']}", f"=IF({y}<{loe_ref},0,INDEX({ERO_RNG},1,MIN(5,{y}-{loe_ref}+1)))", PCT)
                gl = f"{COL[y]}{grow_live[key]}"
                put(db, f"{c}{d['u']}", f"={p}{d['u']}*(1+{gl})*(1-{c}{d['e']})/(1-{p}{d['e']})", NUM)
                put(db, f"{c}{d['i']}", f"={p}{d['i']}*(1+{gl})", NUM)
                put(db, f"{c}{d['t']}", f"={c}{d['u']}+{c}{d['i']}", NUM, bold=True)
            if p:
                put(db, f"{c}{d['g']}", f"=IF({p}{d['t']}=0,0,{c}{d['t']}/{p}{d['t']}-1)", PCT)
    # totals
    section(db, row, "Totals and reconciliation")
    row += 1
    T = {}
    for k, lab in (("tot", "By-drug CA base revenue (bottom-up)"), ("us", "   o/w US companion animal base"),
                   ("in", "   o/w International companion animal base"), ("g", "   growth"),
                   ("td", "Segment top-down CA base (Revenue Model driver rows)"),
                   ("td_us", "   o/w US (top-down)"), ("td_in", "   o/w Intl (top-down)"),
                   ("var", "Bottom-up less top-down ($M)"), ("var_p", "   as % of top-down"),
                   ("chk26", "2026 tie-out to segment history (should be 0)")):
        label(db, row, lab, bold=k in ("tot", "td", "var"))
        T[k] = row
        row += 1
    for y in YEARS:
        c, p = COL[y], COL.get(y - 1)
        put(db, f"{c}{T['tot']}", "=" + "+".join(f"{c}{drow[k]['t']}" for k in drow), NUM, bold=True, fill=FILL_KEY)
        if y >= 2026:
            put(db, f"{c}{T['us']}", "=" + "+".join(f"{c}{drow[k]['u']}" for k in drow), NUM)
            put(db, f"{c}{T['in']}", "=" + "+".join(f"{c}{drow[k]['i']}" for k in drow), NUM)
        if p:
            put(db, f"{c}{T['g']}", f"={c}{T['tot']}/{p}{T['tot']}-1", PCT)
        if y <= 2026:
            put(db, f"{c}{T['td_us']}", f"='Revenue Model'!{c}{R['us_core']}", NUM)
            put(db, f"{c}{T['td_in']}", f"='Revenue Model'!{c}{R['in_core']}", NUM)
        else:
            put(db, f"{c}{T['td_us']}", f"={p}{T['td_us']}*(1+'Revenue Model'!{c}{R['us_g']})", NUM)
            put(db, f"{c}{T['td_in']}", f"={p}{T['td_in']}*(1+'Revenue Model'!{c}{R['in_g']})", NUM)
        put(db, f"{c}{T['td']}", f"={c}{T['td_us']}+{c}{T['td_in']}", NUM, bold=True)
        put(db, f"{c}{T['var']}", f"={c}{T['tot']}-{c}{T['td']}", NUM, bold=True)
        put(db, f"{c}{T['var_p']}", f"={c}{T['var']}/{c}{T['td']}", PCT)
    put(db, f"{COL[2026]}{T['chk26']}", f"=ROUND(ABS({COL[2026]}{T['tot']}-{ca_seg[2026]})+ABS({COL[2026]}{T['us']}-{us_seg26}),3)", NUM)
    out["drug_chk"] = f"'Drug Build'!{COL[2026]}{T['chk26']}"
    row += 1
    section(db, row, "Mix and concentration")
    row += 1
    MIX = {}
    for k, lab in (("simp", "Simparica % of total company revenue"), ("apoq", "Apoquel % of total company revenue"),
                   ("derm", "Key derm (Apoquel+Cytopoint) % of total revenue"),
                   ("loe_rev", "Revenue under US generic erosion ($M lost vs no-LOE)")):
        label(db, row, lab)
        MIX[k] = row
        row += 1
    for y in YEARS:
        c = COL[y]
        tr = f"'Revenue Model'!{c}{R['tot']}"
        put(db, f"{c}{MIX['simp']}", f"={c}{drow['simp']['t']}/{tr}", PCT)
        put(db, f"{c}{MIX['apoq']}", f"={c}{drow['apoq']['t']}/{tr}", PCT)
        put(db, f"{c}{MIX['derm']}", f"=({c}{drow['apoq']['t']}+{c}{drow['cyto']['t']})/{tr}", PCT)
        if y >= 2027:
            put(db, f"{c}{MIX['loe_rev']}", "=" + "+".join(
                f"{c}{drow[k]['u']}/(1-{c}{drow[k]['e']})*{c}{drow[k]['e']}" for k in drow), NUM)
    out["T"] = T
    out["drow"] = drow
    row += 1
    for t in [
        "Read-across: the by-drug method makes you underwrite each franchise separately. The two that decide the "
        "3-year IRR are Simparica (class generics from 2027-28 compress price even while sarolaner is protected) and "
        "Apoquel (already losing share to Zenrelia; generic tablets from the 2030-31 patents).",
        "Pipeline launches (Pipeline & AI tab) are added on top in the Revenue Model. Lenivia/Portela pipeline rows "
        "are US-only because their international sales are already inside the OA mAb line above.",
    ]:
        note(db, row, t)
        row += 1

    # rewire Revenue Model projections to the method switch
    for y in PROJ:
        c, p = COL[y], COL[y - 1]
        rv[f"{c}{R['us_core']}"].value = (f"=IF(Drivers!$C$6=2,'Drug Build'!{c}{T['us']},"
                                          f"{p}{R['us_core']}*(1+{c}{R['us_g']}))")
        rv[f"{c}{R['in_core']}"].value = (f"=IF(Drivers!$C$6=2,'Drug Build'!{c}{T['in']},"
                                          f"{p}{R['in_core']}*(1+{c}{R['in_g']}))")

    # ============================================================ PATENTS & EXCLUSIVITY
    pt = wb.create_sheet("Patents & Exclusivity")
    pt.sheet_view.showGridLines = False
    for k, w in {"A": 11, "B": 30, "C": 20, "D": 10, "E": 13, "F": 13, "G": 13, "H": 12, "I": 13, "J": 12,
                 "K": 11, "L": 80}.items():
        pt.column_dimensions[k].width = w
    title(pt, "US patent & exclusivity map - Zoetis and key competitors",
          "Source: FDA CVM Green Book Section 3 (patents) and Section 4 (exclusivity), Excel export downloaded "
          "22-Dec-2026 from animaldrugsatfda.fda.gov [FDA]; Merck 10-K patent table [MRK]. Biologics licensed by "
          "USDA (e.g. Cytopoint) are not in the Green Book.")
    hdr_row(pt, 4, ["Owner", "Product", "Molecule", "NADA", "Earliest live patent", "Latest patent",
                    "Exclusivity ends", "Yrs left @ Dec-29 exit (earliest)", "Model LOE (live)", "2025 rev $M",
                    "Class", "Read-across"])
    PAT = [
        ("ZTS", "Apoquel tablets", "oclacitinib", "141-345", "2030-04-09", "2033-07-18", "2018-05-14", "apoq",
         "JAK", "First listed patent expired Jun-2019 and NCE exclusivity May-2018: a generic can file now; the "
         "2030-33 patents are the wall. Bear assumes design-around by 2029"),
        ("ZTS", "Apoquel chewable", "oclacitinib", "141-555", "2030-04-09", "2041-09-29", None, None, "JAK",
         "Chewable formulation patent to 2041: lifecycle switch (now ~half of Apoquel volume [T]) can keep part of "
         "the franchise branded after tablet generics"),
        ("ZTS", "Simparica", "sarolaner", "141-452", "2032-03-08", "2033-08-28", "2027-11-22", "simp", "Isoxazoline", ""),
        ("ZTS", "Simparica Trio", "sarolaner+moxidectin+pyrantel", "141-521", "2032-03-08", "2041-02-22",
         "2028-04-08", None, "Isoxazoline", "Protected 2+ years beyond the exit; the risk is class price, not LOE"),
        ("ZTS", "Revolution Plus", "selamectin+sarolaner", "141-502", "2032-03-08", "2033-08-28", "2027-11-13", None,
         "Isoxazoline", ""),
        ("ZTS", "Solensia", "frunevetmab", "141-546", "2032-05-08", "2032-05-08", None, None, "mAb (FDA)", ""),
        ("ZTS", "Librela", "bedinvetmab", "n/a", None, None, None, None, "mAb (FDA)",
         "No patents listed in Green Book; biologic - no generic pathway in practice"),
        ("ZTS", "Cytopoint", "lokivetmab", "USDA", None, None, None, "cyto", "mAb (USDA)",
         "USDA-licensed; no biosimilar pathway. Threat = Elanco Befrena (IL-31) from Q1'27"),
        ("ZTS", "Cerenia injectable", "maropitant", "141-263", "2027-01-17", "2027-01-17", None, None, "NK-1",
         "Last patent expires Jan-2027 -> generic risk inside the hold (10-K flags 2025-28)"),
        ("ZTS", "Convenia RTU for Dogs", "cefovecin", "141-612", "2042-05-19", "2042-05-19", "2029-10-20", None,
         "Anti-infective", "Original Convenia patents expired Oct-2023; RTU is the lifecycle defence"),
        ("ZTS", "Draxxin / Excede", "tulathromycin / ceftiofur", "141-244", None, "2024-07-15", None, None,
         "Livestock AI", "Expired - generic erosion already in livestock base"),
        ("MRK", "Bravecto chew", "fluralaner", "141-426", "2027-06-28", "2035-02-05", "2026-01-12", None,
         "Isoxazoline", "Merck 10-K: US compound patent 2027, EU/Japan 2029 [MRK]. Generic fluralaner from H2'27 "
         "-> price umbrella over Simparica erodes"),
        ("MRK", "Bravecto Quantum (12-mo inj.)", "fluralaner", "141-599", "2027-06-28", "2040-01-30", "2029-03-16",
         None, "Isoxazoline", "Merck's lifecycle answer: annual injectable, approved Jul-2025"),
        ("BI", "NexGard", "afoxolaner", "141-406", "2026-12-28", "2033-01-31", "2029-03-16", None, "Isoxazoline",
         "Earliest patents expire Dec-2026, next Jan/Jun-2028: generic afoxolaner possible from 2027-28"),
        ("BI", "NexGard Plus", "afoxolaner+moxidectin+pyrantel", "141-554", "2026-12-28", "2033-01-31",
         "2029-01-20", None, "Isoxazoline", "Direct Simparica Trio competitor"),
        ("ELAN", "Credelio", "lotilaner", "141-494", "2030-01-17", "2041-07-22", "2028-10-24", None, "Isoxazoline", ""),
        ("ELAN", "Credelio Quattro", "lotilaner+moxidectin+praziquantel+pyrantel", "141-581", "2030-01-17",
         "2042-05-04", "2028-10-20", None, "Isoxazoline", "+9pt US share YoY Q3'26 [ELAN]"),
        ("ELAN", "Zenrelia", "ilunocitinib", "141-585", "2040-04-22", "2040-04-22", "2029-09-19", None, "JAK",
         "Protected to 2040 while Apoquel's wall is 2030-33: the structural derm problem"),
        ("ELAN", "Galliprant", "grapiprant", "141-455", "2029-07-10", "2035-03-05", "2021-03-20", None, "NSAID-alt", ""),
    ]
    rr = 5
    from datetime import date
    for own, prod, mol, nada, early, late, excl, dk, cls, read in PAT:
        vals = [own, prod, mol, nada]
        for i, v in enumerate(vals):
            put(pt, f"{'ABCD'[i]}{rr}", v, font=F_BASE)
        for col, v in (("E", early), ("F", late), ("G", excl)):
            if v:
                yy, mm, dd = map(int, v.split("-"))
                put(pt, f"{col}{rr}", date(yy, mm, dd), "mmm-yyyy", font=F_BASE)
            else:
                put(pt, f"{col}{rr}", "none listed", font=F_NOTE)
        if early:
            put(pt, f"H{rr}", f"=ROUND((E{rr}-DATE(2029,12,31))/365.25,1)", "0.0")
        if dk:
            put(pt, f"I{rr}", f"='Drug Build'!F{tab_rows[dk]}", "0")
            put(pt, f"J{rr}", f"='Drug Build'!{COL[2025]}{drow[dk]['t']}", NUM)
        put(pt, f"K{rr}", cls, font=F_BASE)
        put(pt, f"L{rr}", read, font=F_NOTE)
        rr += 1
    rr += 1
    for t in [
        "So what: inside the isoxazoline class Zoetis has the LATEST US protection (sarolaner 2032-33) while "
        "fluralaner (2027) and afoxolaner (2026-28) go first. Good for share, bad for price: generic "
        "fluralaner/afoxolaner reset the class price umbrella during the hold.",
        "In dermatology the position is reversed: Apoquel's remaining wall is 2030-33 while Zenrelia is protected to "
        "2040. Cytopoint has no patent cliff but faces a direct IL-31 competitor (Befrena) from Q1'27.",
        "Caveats [Certain]: the Green Book lists patents but not which claim covers the molecule; patent term "
        "extensions and litigation can move dates; ex-US protection differs. Ask counsel for a freedom-to-operate "
        "read on the oclacitinib 2030-31 patents (salt/polymorph vs method-of-use).",
    ]:
        note(pt, rr, t)
        rr += 1

    # ============================================================ PIPELINE REGISTER
    pr = wb.create_sheet("Pipeline Register")
    pr.sheet_view.showGridLines = False
    for k, w in {"A": 50, "B": 9, "C": 10, "D": 8, "E": 8, "F": 12, "G": 12, "H": 26, "I": 14, "J": 80}.items():
        pr.column_dimensions[k].width = w
    title(pr, "Pipeline register - status, timing and risk-adjusted value (links to Pipeline & AI inputs)",
          "Launch / peak / PoS / US% are inputs on the Pipeline & AI tab (single source of truth). Zoetis discloses "
          "only approvals and ~'>12 potential blockbusters' by therapeutic area - no per-asset peak sales.")
    hdr_row(pr, 4, ["Program", "Launch", "Peak $M", "PoS", "US %", "2030E risk-adj $M", "2031E risk-adj $M",
                    "Regulatory status", "Disclosure", "Evidence / source"])
    STATUS = [
        ("not disclosed", "[A]", "Defensive spend implied by key derm -16% Q3'26 [T]; no asset named"),
        ("EU/CA/GB/CH approved; US 2027", "[T]/[Z]", "Q3'26 call: Lenivia US approval expected 2027; Intl sales already in OA mAb base"),
        ("EU/CA/GB/CH approved; US n.d.", "[Z]", "Feline long-acting OA mAb; US timing not addressed on Q3'26 call [T]"),
        ("not disclosed", "[A]", "Placeholder for isoxazoline lifecycle vs generic class"),
        ("FDA approved Oct-2026", "[FDA]", "Green Book: NADA 141-612, exclusivity to Oct-2029, patent to May-2042"),
        ("not disclosed", "[A]", "Next-gen JAK / Apoquel lifecycle - hypothetical"),
        ("therapeutic area named only", "[Z] 8-K", "CKD named among >12 potential blockbusters; stage not disclosed"),
        ("therapeutic area named only", "[Z] 8-K", "Oncology named; no asset/stage disclosed"),
        ("therapeutic area named only", "[Z] 8-K", "CKD (canine) - stage not disclosed"),
        ("therapeutic area named only", "[Z] 8-K", "Cardiology named; stage not disclosed"),
        ("therapeutic area named only", "[Z] 8-K", "Obesity named; stage not disclosed"),
        ("not disclosed", "[A]", "Vaccines / parasiticide line extensions"),
    ]
    rr = 5
    for i, (nm, *_rest) in enumerate(PROD):
        src_row = r0 + 1 + i
        put(pr, f"A{rr}", f"='Pipeline & AI'!A{src_row}", font=F_BASE)
        for col, scol, fmt in (("B", "B", "0"), ("C", "C", NUM), ("D", "D", PCT), ("E", "F", PCT)):
            put(pr, f"{col}{rr}", f"='Pipeline & AI'!{scol}{src_row}", fmt)
        put(pr, f"F{rr}", f"='Pipeline & AI'!{PCOLS[2030]}{src_row}", NUM)
        put(pr, f"G{rr}", f"='Pipeline & AI'!{PCOLS[2031]}{src_row}", NUM)
        st, disc, ev = STATUS[i] if i < len(STATUS) else ("", "", "")
        put(pr, f"H{rr}", st, font=F_BASE)
        put(pr, f"I{rr}", disc, font=F_BASE)
        put(pr, f"J{rr}", ev, font=F_NOTE)
        rr += 1
    put(pr, f"A{rr}", "Total risk-adjusted pipeline", font=F_BOLD)
    put(pr, f"F{rr}", f"=SUM(F5:F{rr-1})", NUM, bold=True, fill=FILL_KEY)
    put(pr, f"G{rr}", f"=SUM(G5:G{rr-1})", NUM, bold=True, fill=FILL_KEY)
    rr += 1
    put(pr, f"A{rr}", "   o/w programs with an actual regulatory approval or filing date")
    put(pr, f"F{rr}", f"=SUMPRODUCT((LEFT(H5:H{rr-2},3)<>\"not\")*(LEFT(H5:H{rr-2},3)<>\"the\")*F5:F{rr-2})", NUM)
    rr += 1
    put(pr, f"A{rr}", "   share of 2030E pipeline revenue that rests on undisclosed / area-only programs")
    put(pr, f"F{rr}", f"=1-F{rr-1}/F{rr-2}", PCT, bold=True)
    rr += 2
    note(pr, rr, "Test: anything in rows marked [A] or 'area named only' is your number, not the company's. If the IC "
                 "asks 'which asset is that?', you need an answer or a lower PoS.")

    # ============================================================ COMPETITORS & SHARE
    cp = wb.create_sheet("Competitors & Share")
    cp.sheet_view.showGridLines = False
    cp.column_dimensions["A"].width = 52
    for k in "BCDEFGHI":
        cp.column_dimensions[k].width = 11
    cp.column_dimensions["J"].width = 70
    title(cp, "Competitor revenue and share of the listed peer pool",
          "Peer pool = Zoetis + Merck Animal Health + Elanco (all SEC filers). Boehringer Ingelheim (NexGard, #2 "
          "globally) is not an SEC filer, so these are shares of the LISTED pool, not of the market.")
    CY = ["2021", "2022", "2023", "2024", "2025", "9M'25", "9M'26"]
    hdr_row(cp, 4, ["$M"] + CY + ["", "Source"])
    rr = 5
    CROWS = {}

    def crow(key, lab, vals, src, fmt=NUM, bold=False):
        nonlocal rr
        put(cp, f"A{rr}", lab, font=F_BOLD if bold else F_BASE)
        for i, v in enumerate(vals):
            if v is None:
                continue
            put(cp, f"{get_column_letter(2+i)}{rr}", v, fmt, bold=bold)
        put(cp, f"J{rr}", src, font=F_NOTE)
        CROWS[key] = rr
        rr += 1

    def share_row(lab, num, dens, cols=range(7)):
        nonlocal rr
        put(cp, f"A{rr}", lab, font=F_BASE)
        for i in cols:
            c = get_column_letter(2 + i)
            put(cp, f"{c}{rr}", f"=IF(COUNT({','.join(f'{c}{CROWS[d]}' for d in dens)})<{len(dens)},\"\","
                                f"{c}{CROWS[num]}/({'+'.join(f'{c}{CROWS[d]}' for d in dens)}))", PCT)
        rr += 1

    section(cp, rr, "Companion animal")
    rr += 1
    crow("z_ca", "Zoetis companion animal", [4689, 5203, 5576, 6278, 6587, 4981, 4792], "[Z] 10-K / 10-Q")
    crow("m_ca", "Merck Animal Health - companion animal", [2273, 2250, 2288, 2415, 2458, None, 2089],
         "[MRK] 10-K / 10-Q Q3'26")
    crow("e_ca", "Elanco Pet Health", [2351, 2138, 2104, 2143, 2300, 1818, 2036],
         "[ELAN] 10-K; 9M'25 [D] from 9M'26 +12%")
    share_row("Zoetis share of listed CA pool", "z_ca", ["z_ca", "m_ca", "e_ca"])
    share_row("Elanco share of listed CA pool", "e_ca", ["z_ca", "m_ca", "e_ca"])
    put(cp, f"A{rr}", "Growth: Zoetis CA / Merck CA / Elanco Pet (latest)", font=F_BASE)
    put(cp, f"H{rr}", f"=H{CROWS['z_ca']}/G{CROWS['z_ca']}-1", PCT)
    put(cp, f"J{rr}", "9M'26 YoY: ZTS CA -4%, ELAN Pet +12%. Share is moving, and in one direction", font=F_NOTE)
    rr += 2
    section(cp, rr, "Livestock")
    rr += 1
    crow("z_ls", "Zoetis livestock", [3005, 2791, 2890, 2898, 2764, 2024, 2248], "[Z] (2025 lower on MFA divestiture)")
    crow("m_ls", "Merck Animal Health - livestock", [3295, 3300, 3337, 3462, 3896, None, 3154], "[MRK]")
    crow("e_ls", "Elanco Farm Animal", [2332, 2219, 2231, 2250, 2362, None, 1906],
         "[ELAN]; 2023 [A] total less pet less ~$80M other")
    share_row("Zoetis share of listed livestock pool", "z_ls", ["z_ls", "m_ls", "e_ls"])
    rr += 1
    section(cp, rr, "Head-to-head franchises")
    rr += 1
    crow("simp", "Zoetis Simparica franchise", [778, 970, 1111, 1400, 1515, None, None], "Drug Build [D]/[T]")
    crow("brav", "Merck Bravecto family", [None, 1028, 1069, 1133, 1144, 926, 1000],
         "[MRK] 2023 = 19% of AH sales; 2024 +6%, 2025 +1%, 9M'26 $1.0B +8% (9M'25 [D]); 2022 [D] from +4%")
    share_row("Simparica / (Simparica + Bravecto)", "simp", ["simp", "brav"], cols=range(1, 5))
    put(cp, f"J{rr-1}", "NexGard (BI) and Credelio (ELAN) revenue not disclosed. Q3'26 US Simparica Trio in-clinic share "
                         "22.5% [T]", font=F_NOTE)
    crow("derm", "Zoetis key dermatology (Apoquel + Cytopoint)", [1156, 1302, 1402, 1640, 1700, None, None],
         "[T] FY24-25; earlier [D]/[A]. Zenrelia $ not disclosed; +7pt US JAK share YoY Q3'26 [ELAN]")
    crow("z_dx", "Zoetis diagnostics", [374, 353, 376, 386, 434, 326, 368], "[Z]")
    crow("i_dx", "IDEXX CAG recurring diagnostics", [2535, 2660, 2935, 3129, 3407, None, None], "[IDXX] 10-K")
    share_row("Zoetis Dx / (Zoetis + IDEXX recurring Dx)", "z_dx", ["z_dx", "i_dx"], cols=range(5))
    rr += 1
    section(cp, rr, "Total animal health")
    rr += 1
    crow("z_t", "Zoetis total revenue", [7776, 8080, 8544, 9256, 9467, 7094, 7121], "[Z]")
    crow("m_t", "Merck Animal Health total", [5568, 5550, 5625, 5877, 6354, None, 5243], "[MRK]")
    crow("e_t", "Elanco total", [4765, 4411, 4417, 4439, 4715, None, None], "[ELAN]")
    share_row("Zoetis share of listed pool (total)", "z_t", ["z_t", "m_t", "e_t"])
    rr += 1
    for t in [
        "How to read it: Zoetis is losing companion-animal share to Elanco in 2026 (CA -4% vs Pet Health +12% in 9M), "
        "concentrated in derm (Zenrelia) and parasiticides (Credelio Quattro). Simparica still out-grew Bravecto "
        "2022-25 - the isoxazoline fight is about price after 2027, not share today.",
    ]:
        note(cp, rr, t)
        rr += 1

    # ============================================================ KPI & DRIVER MAP
    km = wb.create_sheet("KPI & Driver Map")
    km.sheet_view.showGridLines = False
    for k, w in {"A": 46, "B": 10, "C": 10, "D": 10, "E": 10, "F": 10, "G": 10, "H": 10, "I": 10, "J": 70}.items():
        km.column_dimensions[k].width = w
    title(km, "KPI dashboard and driver map",
          "Part A: historical KPIs from filings. Part B: every driver, where it enters the model, its live value, "
          "the evidence, and the signal that would make you change it.")
    hdr_row(km, 4, ["Part A - KPI", "2021", "2022", "2023", "2024", "2025", "2026E", "", "", "Source / comment"])
    rr = 5
    KP = [
        ("Total revenue growth (reported)", [f"='Revenue Model'!{COL[y]}{R['tot_g']}" for y in range(2021, 2027)], PCT, "[Z] 2026E = guide midpoint"),
        ("Companion animal % of revenue", [f"='Revenue Model'!{COL[y]}{R['ca_mix']}" for y in range(2021, 2027)], PCT, "[Z]"),
        ("US % of revenue", [f"='Revenue Model'!{COL[y]}{R['us_mix']}" for y in range(2021, 2027)], PCT, "[Z]"),
        ("US CA growth", [f"='Revenue Model'!{COL[y]}{R['us_ca_g']}" for y in range(2021, 2027)], PCT, "[Z]"),
        ("Price contribution", [f"='Drug Build'!{COL[y]}{{price}}" for y in range(2021, 2026)], PCT, "[Z] MD&A; Q3'26 -1%"),
        ("Simparica % of revenue", [f"='Drug Build'!{COL[y]}{MIX['simp']}" for y in range(2021, 2027)], PCT, "[D]"),
        ("Key derm % of revenue", [f"='Drug Build'!{COL[y]}{MIX['derm']}" for y in range(2021, 2027)], PCT, "[D]"),
        ("Gross margin (adj.)", [f"='Income Statement'!{COL[y]}{g['I']['gm']}" for y in range(2021, 2027)], PCT, "[Z]"),
        ("R&D % revenue", [f"='Income Statement'!{COL[y]}{g['I']['rd_p']}" for y in range(2021, 2027)], PCT, "[Z]"),
        ("Adj. EPS", [f"='Income Statement'!{COL[y]}{g['I']['eps']}" for y in range(2021, 2027)], '$0.00', "[Z] 8-K non-GAAP reconciliations"),
        ("Free cash flow ($M)", [f"='Cash Flow'!{COL[y]}{g['C']['hist_fcf'] if y < 2026 else g['C']['fcf']}" for y in range(2021, 2027)], NUM, "[Z] CFO less capex"),
        ("Net debt / EBITDA", [f"='Balance Sheet'!{COL[y]}{g['B']['lev']}" for y in range(2023, 2027)], MULT, "[Z]"),
    ]
    out["kpi_rows"] = []
    for lab, refs, fmt, src in KP:
        put(km, f"A{rr}", lab, font=F_BASE)
        start = 2 if lab != "Net debt / EBITDA" else 4
        for i, ref in enumerate(refs):
            put(km, f"{get_column_letter(start+i)}{rr}", ref, fmt)
        put(km, f"J{rr}", src, font=F_NOTE)
        out["kpi_rows"].append(rr)
        rr += 1
    # price row reference: EVID 'Price contribution' row in Drug Build
    price_row = None
    for r_ in range(1, db.max_row + 1):
        if str(db.cell(row=r_, column=1).value).strip() == "Price contribution to op. growth":
            price_row = r_
    for row_cells in km.iter_rows(min_row=5, max_row=rr):
        for c in row_cells:
            if isinstance(c.value, str) and "{price}" in c.value:
                c.value = c.value.replace("{price}", str(price_row))
    rr += 1
    hdr_row(km, rr, ["Part B - Driver", "Live 27E", "Live 28E", "Live 29E", "", "", "", "", "", "Enters model at / evidence / what changes my mind"])
    rr += 1
    DMAP = [
        ("Simparica underlying growth", f"'Drug Build'!{{c}}{grow_live['simp']}",
         "Drug Build -> US/Intl CA base. Evidence: Q3'26 +1%, US -2% [T]. Kill signal: generic fluralaner launch "
         "pricing (watch Merck/BI commentary H2'27); US Trio share < 20%"),
        ("Apoquel underlying growth", f"'Drug Build'!{{c}}{grow_live['apoq']}",
         "Evidence: key derm -16% Q3'26, Zenrelia +7pt [T][ELAN]. Kill signal: Zenrelia boxed warning removed / "
         "label broadened; any ANADA filing for oclacitinib"),
        ("Apoquel US LOE year", f"'Drug Build'!$F${tab_rows['apoq']}",
         "Green Book patents Apr-30/Jun-31/Jul-33 [FDA]. Ask counsel what each covers"),
        ("Cytopoint underlying growth", f"'Drug Build'!{{c}}{grow_live['cyto']}",
         "Threat: Befrena full launch Q1'27 [ELAN]. Signal: Elanco's Q1'27 Befrena revenue"),
        ("OA mAb growth", f"'Drug Build'!{{c}}{grow_live['oa']}",
         "Librela US -16% FY25, Intl +13% Q3'26 [T]. Signal: Lenivia US approval (2027) and Librela label/AE news"),
        ("Diagnostics growth", f"'Drug Build'!{{c}}{grow_live['dx']}", "9M'26 +13% incl. VPG. vs IDEXX recurring +11%"),
        ("Other CA growth", f"'Drug Build'!{{c}}{grow_live['oth']}", "Vaccines / anti-infectives - tracks visits. IDEXX US visits -2% FY25"),
        ("US vet visits (segment method only)", f"Drivers!{{c}}{g['LIVE']['us_visits']}", "Used only if Drivers!C6=1"),
        ("US livestock growth", f"Drivers!{{c}}{g['LIVE']['us_ls']}", "Q3'26 US LS +11% 9M [Z]"),
        ("Intl livestock growth", f"Drivers!{{c}}{g['LIVE']['intl_ls']}", "9M'26 Intl LS +7% op. [Z]"),
        ("Gross margin", f"Drivers!{{c}}{g['LIVE']['gm']}", "FY26 guide ~71%; mix shift away from derm (high GM) is a headwind"),
        ("SG&A % revenue", f"Drivers!{{c}}{g['LIVE']['sga']}", "Promo spend to defend share"),
        ("Pipeline PoS adjustment", f"Drivers!{{c}}{g['LIVE']['pos_adj']}", "See Pipeline Register: most value is [A]"),
        ("Exit P/E", f"Drivers!{{c}}{g['LIVE']['exit_pe']}", "Analyst judgement - the single largest IRR lever"),
    ]
    for lab, ref, why in DMAP:
        put(km, f"A{rr}", lab, font=F_BASE)
        for i, y in enumerate((2027, 2028, 2029)):
            r_ = ref.replace("{c}", COL[y])
            fmt = "0" if "LOE" in lab else (MULT if "P/E" in lab else PCT)
            put(km, f"{get_column_letter(2+i)}{rr}", f"={r_}", fmt)
        put(km, f"J{rr}", why, font=F_NOTE)
        rr += 1
    out["km"] = km
    return out
