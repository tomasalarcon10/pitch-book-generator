"""Live-formula backing workbook for every pitch book.

excel/PitchBook_<ticker>.xlsx
- Summary        house upside (average of DCF base and comps), house value, rating rule, all as formulas
- Football field implied low / mid / high value for every method = base value x (1 + upside)
- Comps          peer multiples (inputs), included flag (0 < x < 100), peer median and premium as formulas
- DCF grid       base-case sensitivity converted to values by formula
excel/PitchBook_Database.xlsx: one row per company with the same Summary formulas.
Blue = inputs, black = formulas, yellow = key outputs.
"""
from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.formula import ArrayFormula

from deck import FACTS, MULT, base_value, slug

ROOT = Path(__file__).resolve().parents[1]
XL = ROOT / "excel"
A = "Arial"
F_IN, F_CALC = Font(name=A, color="0000FF", size=10), Font(name=A, color="000000", size=10)
F_B, F_T = Font(name=A, bold=True, size=10), Font(name=A, bold=True, size=14)
F_H, F_S = Font(name=A, bold=True, size=10, color="FFFFFF"), Font(name=A, italic=True, size=9, color="555555")
FILL_H, FILL_KEY = PatternFill("solid", fgColor="1E2761"), PatternFill("solid", fgColor="FFF2CC")
PCT, X1, N2 = "0.0%", '0.0"x"', "#,##0.00"


def put(ws, ref, v, font=F_IN, fmt=None, fill=None):
    c = ws[ref]
    c.value = v
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    return c


def header(ws, row, labels, widths=None):
    for j, h in enumerate(labels, 1):
        c = ws.cell(row, j, h)
        c.font, c.fill = F_H, FILL_H
        if widths:
            ws.column_dimensions[L(j)].width = widths[j - 1]


RATING = ('=IF(AND({u}>=0.15,OR({g}="",{g}<=0)),"Buy",IF(OR(AND({u}<=-0.15,{g}<>"",{g}>0),'
          'AND({u}<=-0.3,{g}="")),"Sell","Hold"))')


def summary(ws, f):
    base, unit, cur = base_value(f)
    h, r = f["house"], f["reverse_dcf"] or {}
    ws["A1"] = f"{f['name']} ({f['ticker']}): pitch book backing model"
    ws["A1"].font = F_T
    ws["A2"] = "Blue = inputs from the valuation projects; black = formulas; yellow = key outputs."
    ws["A2"].font = F_S
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 44, 18
    rows = [("Base value (" + cur + ", " + unit + ")", base, N2, F_IN),
            ("DCF base-case upside", h["dcf_upside"], PCT, F_IN),
            ("Comps upside (blend of methods)", h["comps_upside"], PCT, F_IN),
            ("Expectations gap (implied minus consensus growth)", r.get("gap"), PCT, F_IN),
            ("House upside", '=IF(COUNT(B5:B6)=0,"",AVERAGE(B5:B6))', PCT, F_CALC),
            ("House value", '=IF(B8="","",B4*(1+B8))', N2, F_CALC),
            ("House rating", RATING.format(u="B8", g="B7"), None, F_CALC)]
    cells = {}
    for i, (lab, v, fmt, font) in enumerate(rows, 4):
        ws.cell(i, 1, lab).font = F_B
        put(ws, f"B{i}", v, font, fmt, FILL_KEY if i >= 8 else None)
        cells[lab.split(" (")[0]] = f"Summary!B{i}"
    return cells


def football(ws, f):
    base, unit, cur = base_value(f)
    ws["A1"] = f"Football field ({cur}, {unit}); base value links to Summary!B4"
    ws["A1"].font = F_T
    header(ws, 3, ["Method", "Upside low", "Upside mid", "Upside high", "Value low", "Value mid", "Value high"],
           [36, 12, 12, 12, 14, 14, 14])
    out = {}
    for i, r in enumerate(f["ranges"], 4):
        ws.cell(i, 1, r["label"]).font = F_IN
        for j, k in enumerate(("low", "mid", "high")):
            put(ws, f"{L(2 + j)}{i}", r[k], F_IN, PCT)
            put(ws, f"{L(5 + j)}{i}", f"=Summary!$B$4*(1+{L(2 + j)}{i})", F_CALC, N2)
        out[r["key"]] = [f"'Football field'!{L(5 + j)}{i}" for j in range(3)]
    return out


def comps(ws, f):
    c = f["comps"]
    keys = list(c["stats"])
    ws["A1"] = f"Trading comparables: {f['peer_group']}"
    ws["A1"].font = F_T
    ws["A2"] = "A multiple counts when it is above 0x and below 100x (n/m otherwise), as in comparable-companies."
    ws["A2"].font = F_S
    header(ws, 4, ["Company"] + [MULT[k] for k in keys], [34] + [12] * len(keys))
    first = 5
    for i, p in enumerate(c["peers"], first):
        ws.cell(i, 1, p["name"]).font = F_IN
        for j, k in enumerate(keys, 2):
            put(ws, f"{L(j)}{i}", p.get(k), F_IN, X1)
    last = first + len(c["peers"]) - 1
    r_med, r_own, r_prem = last + 2, last + 3, last + 4
    ws.cell(r_med, 1, "Peer median (formula)").font = F_B
    ws.cell(r_own, 1, f"{f['name']}").font = F_B
    ws.cell(r_prem, 1, "Premium to peer median").font = F_B
    out = {}
    for j, k in enumerate(keys, 2):
        col = L(j)
        rng = f"{col}{first}:{col}{last}"
        put(ws, f"{col}{r_med}", ArrayFormula(f"{col}{r_med}",
                                              f'=IFERROR(MEDIAN(IF(({rng}>0)*({rng}<100)*ISNUMBER({rng}),{rng})),"")'),
            F_CALC, X1, FILL_KEY)
        put(ws, f"{col}{r_own}", c["stats"][k].get("own"), F_IN, X1)
        put(ws, f"{col}{r_prem}", f'=IF(OR({col}{r_med}="",{col}{r_own}=""),"",{col}{r_own}/{col}{r_med}-1)', F_CALC,
            PCT)
        out[k] = (f"Comps!{col}{r_med}", f"Comps!{col}{r_prem}")
    return out


def dcf(ws, f):
    d = f["dcf"]
    ws["A1"] = "DCF sensitivity: base-case upside (inputs, rows 5-11) converted to value (rows 15-21)"
    ws["A1"].font = F_T
    ws.cell(3, 1, "g \\ discount rate").font = F_B
    for j, x in enumerate(d["grid_rate_shifts"], 2):
        put(ws, f"{L(j)}3", d["rate"] + x, F_IN, PCT)
        put(ws, f"{L(j)}13", f"={L(j)}3", F_CALC, PCT)
    for i, g in enumerate(d["grid_g"]):
        put(ws, f"A{5 + i}", g, F_IN, PCT)
        put(ws, f"A{15 + i}", f"=A{5 + i}", F_CALC, PCT)
        for j, u in enumerate(d["grid"][i], 2):
            put(ws, f"{L(j)}{5 + i}", u, F_IN, PCT)
            put(ws, f"{L(j)}{15 + i}", f"=Summary!$B$4*(1+{L(j)}{5 + i})", F_CALC, N2)
    for j in range(1, 11):
        ws.column_dimensions[L(j)].width = 12
    return {"base_cell": "'DCF grid'!F18"}


def run():
    XL.mkdir(exist_ok=True)
    cells = {}
    for f in FACTS["companies"]:
        wb = Workbook()
        ws = wb.active
        ws.title = "Summary"
        cx = {"summary": summary(ws, f), "football": football(wb.create_sheet("Football field"), f),
              "comps": comps(wb.create_sheet("Comps"), f)}
        if f["dcf"]:
            cx["dcf"] = dcf(wb.create_sheet("DCF grid"), f)
        wb.save(XL / f"PitchBook_{slug(f['ticker'])}.xlsx")
        cells[f["ticker"]] = cx
    wb = Workbook()
    ws = wb.active
    ws.title = "Database"
    cols = ["Ticker", "Company", "Peer group", "Currency", "Base value", "Unit", "DCF upside", "Comps upside", "Gap",
            "House upside", "House value", "House rating", "Street rating", "Street upside"]
    header(ws, 1, cols, [12, 30, 34, 9, 14, 16, 11, 11, 10, 11, 14, 11, 12, 11])
    for i, f in enumerate(FACTS["companies"], 2):
        base, unit, cur = base_value(f)
        h, s = f["house"], f["street"] or {}
        vals = [f["ticker"], f["name"], f["peer_group"], cur, base, unit, h["dcf_upside"], h["comps_upside"],
                (f["reverse_dcf"] or {}).get("gap")]
        for j, v in enumerate(vals, 1):
            put(ws, f"{L(j)}{i}", v, F_IN, PCT if j in (7, 8, 9) else (N2 if j == 5 else None))
        put(ws, f"J{i}", f'=IF(COUNT(G{i}:H{i})=0,"",AVERAGE(G{i}:H{i}))', F_CALC, PCT, FILL_KEY)
        put(ws, f"K{i}", f'=IF(J{i}="","",E{i}*(1+J{i}))', F_CALC, N2, FILL_KEY)
        put(ws, f"L{i}", RATING.format(u=f"J{i}", g=f"I{i}"), F_CALC, None, FILL_KEY)
        put(ws, f"M{i}", s.get("rating"), F_IN)
        put(ws, f"N{i}", s.get("upside"), F_IN, PCT)
    ws.freeze_panes = "C2"
    wb.save(XL / "PitchBook_Database.xlsx")
    json.dump(cells, open(ROOT / "outputs" / "excel_cells.json", "w"), indent=1)
    print("workbooks", len(cells) + 1)


if __name__ == "__main__":
    run()
