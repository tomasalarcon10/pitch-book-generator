"""Excel vs Python: every formula output in the 86 recalculated workbooks against the fact sheet."""
import json
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
from deck import FACTS, base_value, implied, slug  # noqa: E402

cells = json.load(open(ROOT / "outputs/excel_cells.json"))
n = bad = 0
worst = 0.0


def chk(xl, py, what):
    global n, bad, worst
    n += 1
    if isinstance(py, str) or py is None:
        if (xl if xl not in ("",) else None) != py:
            bad += 1
            print("MISMATCH", what, xl, py)
        return
    if not isinstance(xl, (int, float)):
        bad += 1
        print("NONNUM", what, xl, py)
        return
    gap = abs(xl - py) / max(1.0, abs(py))
    worst = max(worst, gap)
    if gap > 1e-9:
        bad += 1
        print("MISMATCH", what, xl, py)


def val(wb, ref):
    sh, c = ref.split("!")
    return wb[sh.strip("'")][c].value


for f in FACTS["companies"]:
    t = f["ticker"]
    wb = load_workbook(ROOT / f"excel/PitchBook_{slug(t)}.xlsx", data_only=True)
    c = cells[t]
    h = f["house"]
    chk(val(wb, c["summary"]["House upside"]), h["upside"], f"{t} upside")
    chk(val(wb, c["summary"]["House value"]), implied(f, h["upside"]), f"{t} value")
    chk(val(wb, c["summary"]["House rating"]), h["rating"], f"{t} rating")
    for r in f["ranges"]:
        for k, ref in zip(("low", "mid", "high"), c["football"][r["key"]]):
            chk(val(wb, ref), implied(f, r[k]), f"{t} {r['key']} {k}")
    for k, (med, prem) in c["comps"].items():
        st = f["comps"]["stats"][k]
        chk(val(wb, med), st["median"], f"{t} {k} median")
        if st.get("own") and st.get("premium") is not None:
            chk(val(wb, prem), st["premium"], f"{t} {k} premium")
    if f["dcf"]:
        chk(val(wb, c["dcf"]["base_cell"]), implied(f, f["dcf"]["base"]), f"{t} dcf base")
db = load_workbook(ROOT / "excel/PitchBook_Database.xlsx", data_only=True)["Database"]
for i, f in enumerate(FACTS["companies"], 2):
    chk(db[f"J{i}"].value, f["house"]["upside"], f"db {f['ticker']} upside")
    chk(db[f"L{i}"].value, f["house"]["rating"], f"db {f['ticker']} rating")
print(f"checked {n} values, mismatches {bad}, worst gap {worst:.1e}")
sys.exit(1 if bad else 0)
