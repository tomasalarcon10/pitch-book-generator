"""Pitch book generator: one PowerPoint deck per company from data/facts.json and the narrative layer.

    python deck.py AAPL                 one deck (decks/AAPL_Pitch_Book.pptx)
    python deck.py                      all 85 decks
    python deck.py AAPL --llm api       live narrative from the Anthropic API
    python deck.py --llm template       no LLM at all

Slides: cover, executive summary, company overview, valuation summary (football field), DCF, trading comps,
precedent transactions, industry context, methodology and sources. Charts are native PowerPoint charts or shapes,
so every number stays editable.
"""
from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

import llm

ROOT = Path(__file__).resolve().parents[1]
DECKS = ROOT / "decks"
NAVY, INK, MUTED, GOLD = "1E2761", "1F2430", "5B6475", "C9A227"
ICE, LINE, WHITE, GREEN, RED = "E6ECF8", "D5DAE3", "FFFFFF", "1E7F5C", "B3412E"
HEAD, BODY = "Cambria", "Calibri"
W, H = 13.333, 7.5
MULT = {"ev_ebitda": "EV/EBITDA", "ev_sales": "EV/Sales", "pe": "P/E", "fwd_pe": "Fwd P/E", "pb": "P/B",
        "ev_revenue": "EV/Revenue"}
DATE = "November 2026"


def rgb(h):
    return RGBColor.from_string(h)


# ---------- formatting ----------
def pct(x, d=0, sign=True):
    if x is None:
        return "n/a"
    return f"{x * 100:+.{d}f}%" if sign else f"{x * 100:.{d}f}%"


def mult(x):
    return "n/m" if x is None or x <= 0 or x >= 100 else f"{x:.1f}x"


def money(v_m, cur):
    """Millions of local currency to a short label."""
    if v_m is None:
        return "n/a"
    v = v_m / 1e3
    if abs(v) >= 1e3:
        return f"{cur} {v / 1e3:,.2f}tn"
    if abs(v) >= 1:
        return f"{cur} {v:,.1f}bn"
    return f"{cur} {v_m:,.0f}m"


def usd_bn(v):
    if v is None:
        return "n/d"
    return f"${v / 1e3:.1f}tr" if v >= 1e3 else (f"${v:,.1f}bn" if v >= 1 else f"${v * 1e3:,.0f}m")


def px(v, cur):
    if v is None:
        return "n/a"
    return f"{cur} {v:,.0f}" if v >= 1000 else f"{cur} {v:,.2f}"


def slug(t):
    return re.sub(r"[^A-Za-z0-9]+", "_", t).strip("_")


# ---------- drawing helpers ----------
def text(slide, x, y, w, h, runs, size=14, color=INK, bold=False, font=BODY, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, name=None):
    """runs: a string, or a list of paragraphs; a paragraph is a string or a list of (text, {opts})."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, 0)
    paras = runs if isinstance(runs, list) else [runs]
    for i, p in enumerate(paras):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        para.alignment = align
        pieces = p if isinstance(p, list) else [(p, {})]
        for t, o in pieces:
            r = para.add_run()
            r.text = t
            f = r.font
            f.size = Pt(o.get("size", size))
            f.bold = o.get("bold", bold)
            f.italic = o.get("italic", False)
            f.name = o.get("font", font)
            f.color.rgb = rgb(o.get("color", color))
        if isinstance(p, list) and p and p[0][1].get("space"):
            para.space_after = Pt(p[0][1]["space"])
    return tb


def bullets(slide, x, y, w, h, items, size=14, color=INK, space=8):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, 0)
    from pptx.oxml.ns import qn
    for i, it in enumerate(items):
        para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        pPr = para._p.get_or_add_pPr()
        pPr.set("marL", str(int(Inches(0.22))))
        pPr.set("indent", str(-int(Inches(0.22))))
        bu = pPr.makeelement(qn("a:buChar"), {"char": "•"})
        pPr.append(bu)
        para.space_after = Pt(space)
        r = para.add_run()
        r.text = it
        r.font.size, r.font.name, r.font.color.rgb = Pt(size), BODY, rgb(color)
    return tb


def rect(slide, x, y, w, h, fill, line=None, shape=MSO_SHAPE.RECTANGLE, name=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = rgb(fill)
    if line:
        s.line.color.rgb = rgb(line)
        s.line.width = Pt(0.75)
    else:
        s.line.fill.background()
    s.shadow.inherit = False
    if name:
        s.name = name
    return s


def title(slide, t, sub=None):
    text(slide, 0.6, 0.42, 12.1, 0.7, t, size=30, bold=True, color=NAVY, font=HEAD, name="Title")
    if sub:
        text(slide, 0.6, 1.1, 12.1, 0.4, sub, size=15, color=MUTED, name="Subtitle")


def footer(slide, f, n, src):
    text(slide, 0.6, 7.0, 10.8, 0.3, f"Source: {src}", size=10, color=MUTED, name="Footer source")
    text(slide, 11.6, 7.0, 1.13, 0.3, f"{f['ticker']}  |  {n}", size=10, color=MUTED, align=PP_ALIGN.RIGHT,
         name="Footer page")


def table(slide, x, y, w, rows, widths, size=11, head_fill=NAVY, highlight=None, bold_rows=(), row_h=0.3,
          align_right_from=1, fills=None, name=None):
    nr, nc = len(rows), len(rows[0])
    gt = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(w), Inches(row_h * nr))
    if name:
        gt.name = name
    tb = gt.table
    tblPr = tb._tbl.tblPr
    for k in ("bandRow", "firstRow"):
        tblPr.set(k, "0")
    sid = tblPr.find("{http://schemas.openxmlformats.org/drawingml/2006/main}tableStyleId")
    if sid is not None:
        sid.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"  # "No Style, Table Grid"
    for j, wd in enumerate(widths):
        tb.columns[j].width = Inches(wd)
    for i in range(nr):
        tb.rows[i].height = Inches(row_h)
        for j in range(nc):
            cell = tb.cell(i, j)
            cell.margin_left = cell.margin_right = Inches(0.06)
            cell.margin_top = cell.margin_bottom = Inches(0.02)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if j >= align_right_from else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(rows[i][j])
            r.font.size, r.font.name = Pt(size), BODY
            head = i == 0
            r.font.bold = head or i in bold_rows or i == highlight
            r.font.color.rgb = rgb(WHITE if head else INK)
            cell.fill.solid()
            fill = head_fill if head else (ICE if i == highlight else WHITE)
            if fills and (i, j) in fills:
                fill = fills[(i, j)]
            cell.fill.fore_color.rgb = rgb(fill)
    return gt


def callout(slide, x, y, w, big, small, big_color=NAVY, name=None, size=30):
    rect(slide, x, y, w, 1.35, ICE, name=name)
    text(slide, x + 0.25, y + 0.18, w - 0.5, 0.6, big, size=size, bold=True, color=big_color, font=HEAD,
         anchor=MSO_ANCHOR.MIDDLE)
    text(slide, x + 0.25, y + 0.82, w - 0.5, 0.45, small, size=12, color=MUTED)


# ---------- valuation helpers ----------
def base_value(f):
    """Per-share price if we have one, otherwise market cap; the football field is drawn in this unit."""
    if f["price"]:
        return f["price"], "per share", f["price_currency"] or f["currency"]
    return f["market_cap"] / 1e3, "equity value, bn", f["currency"]


def implied(f, u):
    b, _, _ = base_value(f)
    return None if u is None else b * (1 + u)


def fmt_val(f, v):
    _, unit, cur = base_value(f)
    if v is None:
        return "n/a"
    return px(v, cur) if unit == "per share" else f"{cur} {v:,.0f}bn"


def house_range(f):
    """House value range: the DCF base and the comps mid (the two pillars of the equity-research rating)."""
    vals = [f["house"]["dcf_upside"], f["house"]["comps_upside"]]
    vals = [v for v in vals if v is not None]
    return (min(vals), max(vals)) if vals else (None, None)


def messages(f):
    """Data-driven key messages for the executive summary (all numbers from the fact sheet)."""
    h, s, c = f["house"], f["street"], f["comps"]
    lo, hi = house_range(f)
    out = []
    if lo is not None:
        rng = (f"House value {fmt_val(f, implied(f, lo))} ({pct(lo)} versus today)" if abs(hi - lo) < 1e-12 else
               f"House value range {fmt_val(f, implied(f, lo))} to {fmt_val(f, implied(f, hi))} "
               f"({pct(lo)} to {pct(hi)} versus today)")
        out.append(f"{rng}; blended upside {pct(h['upside'])}, rating {h['rating']} "
                   f"({h['confidence'].lower()} confidence).")
    pm = c["primary"][0]
    st = c["stats"].get(pm) or {}
    if st.get("own") is not None and st.get("median") is not None:
        out.append(f"Trades at {mult(st['own'])} {MULT[pm]} against a peer median of {mult(st['median'])} "
                   f"({len(c['peers'])} peers in {f['peer_group']}).")
    if s and s.get("upside") is not None:
        out.append(f"Street: {s['analysts']} analysts, consensus {s['rating']}, average target {pct(s['upside'])} "
                   f"versus the current price; our view is {h['variant'].lower()}.")
    r = f["reverse_dcf"]
    if r and r.get("implied_growth") is not None and r.get("consensus_growth") is not None:
        out.append(f"The price implies {pct(r['implied_growth'], 1, False)} a year of growth, against "
                   f"{pct(r['consensus_growth'], 1, False)} expected by analysts.")
    ind = f["industry"]
    if ind:
        out.append(f"Industry ({ind['industry']}, US-listed peers): {ind['verdict'].lower()}, score "
                   f"{ind['score']:.0f}/100.")
    return out


# ---------- slides ----------
def s_cover(prs, f):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    rect(s, 0, 0, W, H, NAVY, name="Background")
    text(s, 0.8, 1.2, 9, 0.4, "PITCH BOOK  |  DISCUSSION MATERIALS", size=14, bold=True, color=GOLD)
    text(s, 0.8, 2.0, 11.5, 1.3, f["name"], size=48, bold=True, color=WHITE, font=HEAD)
    text(s, 0.8, 3.35, 11.5, 0.5, f"{f['ticker']}  |  {f['country']}  |  {f['peer_group']}", size=18, color="CADCFC")
    text(s, 0.8, 4.4, 11.5, 0.9, [
        "Company overview, valuation summary, trading comparables and precedent transactions",
        f"Market data as of {fmt_date(ASOF['market'])}; consensus as of {fmt_date(ASOF['consensus'])}"],
        size=15, color="CADCFC")
    text(s, 0.8, 6.35, 11.5, 0.6, [f"Prepared by Tomás Alarcón  |  {DATE}",
                                   "Illustrative portfolio work built from public data. Not investment advice."],
         size=12, color="CADCFC")


def fmt_date(d):
    import datetime as dt
    return dt.date.fromisoformat(d).strftime("%d %B %Y").lstrip("0")


def s_summary(prs, f, n, nar):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    h = f["house"]
    title(s, "Executive summary", nar["business"])
    _, unit, cur = base_value(f)
    tgt = h["target"] if f["price"] else implied(f, h["upside"])
    col = GREEN if (h["upside"] or 0) > 0 else RED
    callout(s, 0.6, 1.95, 3.7, money(f["market_cap"], f["currency"]), "Market capitalisation", name="Stat market cap")
    callout(s, 0.6, 3.5, 3.7, fmt_val(f, tgt), f"House value ({unit}), {pct(h['upside'])} vs today", col,
            name="Stat house value")
    callout(s, 0.6, 5.05, 3.7, h["rating"], f"House rating, {h['confidence'].lower()} confidence  |  "
                                            f"Street: {(f['street'] or {}).get('rating') or 'no coverage'}", col,
            name="Stat rating")
    text(s, 4.9, 1.95, 7.8, 0.4, "Key messages", size=20, bold=True, color=NAVY, font=HEAD)
    bullets(s, 4.9, 2.5, 7.8, 4.3, messages(f), size=14, space=10)
    footer(s, f, n, "equity-research, dcf-valuation and comparable-companies projects; stockanalysis.com consensus")


def s_overview(prs, f, n, nar):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    title(s, "Company overview", f"{f['name']}  |  {f['country']}  |  {(f['industry'] or {}).get('industry', '')}")
    text(s, 0.6, 1.75, 5.9, 0.35, "Strengths", size=18, bold=True, color=NAVY, font=HEAD)
    bullets(s, 0.6, 2.2, 5.9, 1.8, nar["strengths"], size=14)
    text(s, 0.6, 3.95, 5.9, 0.35, "Risks", size=18, bold=True, color=NAVY, font=HEAD)
    bullets(s, 0.6, 4.4, 5.9, 1.2, nar["risks"], size=14)
    fin = f["financials"]
    rows = [["Key figures", ""],
            ["Enterprise value", money(f["ev"], f["currency"])],
            ["Revenue growth (latest)", pct(f["rev_growth"], 1)],
            ["Operating margin" if f["layout"] == "operating" else "Return on equity",
             pct(f["op_margin"] if f["layout"] == "operating" else f["roe"], 1, False)],
            ["ROIC" if f["layout"] == "operating" else "Price / book",
             pct(f["roic"], 1, False) if f["layout"] == "operating" else mult((f["comps"]["stats"].get("pb") or {}).get("own"))]]
    table(s, 0.6, 5.55, 5.9, rows, [3.6, 2.3], size=12, row_h=0.27, name="Key figures")
    if fin and fin["revenue"] and all(v is not None for v in fin["revenue"]):
        cd = CategoryChartData()
        cd.categories = [d[:4] for d in fin["fy"]]
        scale, lab = (1e3, "bn") if max(fin["revenue"]) >= 1e3 else (1, "m")
        cd.add_series(f"Revenue ({f['currency']} {lab})", [round(v / scale, 1) for v in fin["revenue"]])
        gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.9), Inches(1.75), Inches(5.8), Inches(4.9), cd)
        gf.name = "Revenue chart"
        ch = gf.chart
        style_chart(ch, f"Revenue by fiscal year ({f['currency']} {lab})")
        ch.value_axis.minimum_scale = 0
        pl = ch.plots[0]
        pl.gap_width = 60
        pl.series[0].format.fill.solid()
        pl.series[0].format.fill.fore_color.rgb = rgb(NAVY)
        pl.has_data_labels = True
        dl = pl.data_labels
        dl.number_format, dl.number_format_is_linked = "#,##0.0", False
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        dl.font.size, dl.font.name, dl.font.color.rgb = Pt(12), BODY, rgb(INK)
    else:
        rect(s, 6.9, 1.75, 5.8, 4.9, ICE)
        text(s, 7.2, 3.9, 5.2, 0.8, "Reported financial history is not in the source data for this company.",
             size=14, color=MUTED, align=PP_ALIGN.CENTER)
    footer(s, f, n, "company description written with Claude (Anthropic); financials from annual reports via "
                    "dcf-valuation; ratios from comparable-companies")


def style_chart(ch, t):
    ch.has_title = True
    ch.chart_title.text_frame.text = t
    p = ch.chart_title.text_frame.paragraphs[0]
    p.runs[0].font.size, p.runs[0].font.bold, p.runs[0].font.name = Pt(14), True, BODY
    p.runs[0].font.color.rgb = rgb(INK)
    ch.has_legend = False
    ch.font.size, ch.font.name = Pt(12), BODY
    ch.font.color.rgb = rgb(MUTED)
    va = ch.value_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb(LINE)
    va.format.line.fill.background()
    va.tick_labels.font.size = Pt(11)
    va.tick_labels.number_format, va.tick_labels.number_format_is_linked = "#,##0", False
    ca = ch.category_axis
    ca.format.line.color.rgb = rgb(LINE)
    ca.tick_labels.font.size = Pt(12)


def s_football(prs, f, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _, unit, cur = base_value(f)
    title(s, "Valuation summary", f"Implied value by method ({cur}, {unit}); vertical line = current market value")
    rs = f["ranges"]
    base, _, _ = base_value(f)
    vals = [implied(f, r[k]) for r in rs for k in ("low", "high")] + [base]
    lo_v, hi_v = min(vals), max(vals)
    pad = (hi_v - lo_v) * 0.06 or base * 0.1
    lo_v, hi_v = max(0.0, lo_v - pad), hi_v + pad
    x0, x1 = 4.4, 11.4
    top, step = 1.95, min(0.52, 3.95 / len(rs))
    bar_h = step * 0.55

    def X(v):
        return x0 + (v - lo_v) / (hi_v - lo_v) * (x1 - x0)
    for i, r in enumerate(rs):
        y = top + i * step
        a, b = implied(f, r["low"]), implied(f, r["high"])
        text(s, 0.6, y, 3.6, bar_h, r["label"], size=13, color=INK, anchor=MSO_ANCHOR.MIDDLE)
        fill = GOLD if r["key"] == "street" else (NAVY if r["key"] == "dcf" else "4A5A8C")
        rect(s, X(a), y, max(X(b) - X(a), 0.04), bar_h, fill, name=f"Bar {r['label']}")
        text(s, X(a) - 1.25, y, 1.18, bar_h, fmt_val(f, a), size=11, color=MUTED, align=PP_ALIGN.RIGHT,
             anchor=MSO_ANCHOR.MIDDLE)
        text(s, X(b) + 0.07, y, 1.3, bar_h, fmt_val(f, b), size=11, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
    yb = top + len(rs) * step
    ln = s.shapes.add_connector(1, Inches(X(base)), Inches(top - 0.15), Inches(X(base)), Inches(yb))
    ln.line.color.rgb, ln.line.width = rgb(RED), Pt(2)
    ln.name = "Current value line"
    text(s, X(base) - 1.5, yb + 0.05, 3.0, 0.3, f"Current: {fmt_val(f, base)}", size=12, bold=True, color=RED,
         align=PP_ALIGN.CENTER)
    h = f["house"]
    text(s, 0.6, 6.4, 12.1, 0.55,
         f"House view: {h['rating']} with {h['confidence'].lower()} confidence. The blended value "
         f"({fmt_val(f, implied(f, h['upside']))}, {pct(h['upside'])}) averages the DCF and the comps mid-point; "
         f"precedent deals and analyst targets are shown for reference.", size=13, color=INK)
    footer(s, f, n, "dcf-valuation (bear/base/bull), comparable-companies (peer quartiles), precedent-transactions "
                    "(deal quartiles), stockanalysis.com targets")


def s_dcf(prs, f, n):
    d = f["dcf"]
    s = prs.slides.add_slide(prs.slide_layouts[6])
    model = "free cash flow to the firm" if d["model"] == "fcff" else "equity (excess-return) model"
    title(s, "Discounted cash flow", f"Base case {fmt_val(f, implied(f, d['base']))} ({pct(d['base'])}); "
                                     f"{model}, fiscal year {d['fiscal_year'][:4]}")
    rows = [["Assumption", "Value"],
            ["Discount rate", pct(d["rate"], 1, False)],
            ["Growth, years 1-5", pct(d["g1"], 1, False)]]
    if d.get("margin") is not None:
        rows.append(["Operating margin", pct(d["margin"], 1, False)])
    if d.get("tv_share") is not None:
        rows.append(["Terminal value share of EV", pct(d["tv_share"], 0, False)])
    rows += [["Bear / base / bull", f"{pct(d['bear'])} / {pct(d['base'])} / {pct(d['bull'])}"]]
    if d.get("implied_growth") is not None:
        rows.append(["Growth implied by the price", pct(d["implied_growth"], 1, False)])
    table(s, 0.6, 1.95, 4.6, rows, [2.6, 2.0], size=12, row_h=0.36, name="DCF assumptions")
    text(s, 0.6, 1.95 + 0.36 * len(rows) + 0.25, 4.6, 1.6,
         "Bear and bull cases move growth, margin and the discount rate together. The grid on the right shows "
         "the base case value when only the discount rate and terminal growth change.", size=12, color=MUTED)
    g, rs = d["grid_g"], d["grid_rate_shifts"]
    hdr = ["g \\ rate"] + [pct(d["rate"] + x, 1, False) for x in rs]
    body, fills = [], {}
    for i, gg in enumerate(g):
        row = [pct(gg, 1, False)]
        for j, u in enumerate(d["grid"][i]):
            row.append(fmt_val(f, implied(f, u)).split(" ", 1)[-1])
            fills[(i + 1, j + 1)] = "DCEFE6" if u > 0 else ("F6E0DB" if u < -0.25 else WHITE)
            if abs(gg - 0.025) < 1e-9 and abs(rs[j]) < 1e-9:
                fills[(i + 1, j + 1)] = "F2E3A9"
        body.append(row)
    _, unit, cur = base_value(f)
    text(s, 5.6, 1.95, 7.1, 0.35, f"Sensitivity: value ({cur}, {unit}) by discount rate and terminal growth",
         size=14, bold=True, color=NAVY)
    table(s, 5.6, 2.4, 7.1, [hdr] + body, [0.8] + [0.7] * 9, size=10, row_h=0.36, fills=fills, align_right_from=1,
          name="DCF sensitivity")
    text(s, 5.6, 2.4 + 0.36 * 8 + 0.15, 7.1, 0.5,
         "Green: above today's price. Red: more than 25% below. Gold: base case.", size=11, color=MUTED)
    footer(s, f, n, "dcf-valuation project (Damodaran inputs, company filings)")


def s_comps(prs, f, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    c = f["comps"]
    keys = ["pe", "fwd_pe", "pb"] if f["layout"] == "financial" else ["ev_ebitda", "ev_sales", "pe", "fwd_pe"]
    title(s, "Trading comparables", f"{len(c['peers'])} peers in {f['peer_group']}; primary multiples: "
                                    + ", ".join(MULT[k] for k in c["primary"]))
    q = "ROE" if f["layout"] == "financial" else "Op. margin"
    hdr = ["Company", "Market cap"] + [MULT[k] for k in keys] + [q]
    own = {k: (c["stats"].get(k) or {}).get("own") for k in keys}
    rows = [hdr, [f["name"], money(f["market_cap"], f["currency"])] + [mult(own[k]) for k in keys]
            + [pct(f["roe"] if f["layout"] == "financial" else f["op_margin"], 1, False)]]
    peers = sorted(c["peers"], key=lambda p: -(p["market_cap"] or 0))
    for p in peers:
        rows.append([p["name"], money(p["market_cap"], p["currency"])] + [mult(p.get(k)) for k in keys]
                    + [pct(p.get("roe") if f["layout"] == "financial" else p.get("op_margin"), 1, False)])
    med = ["Peer median", ""] + [mult((c["stats"].get(k) or {}).get("median")) for k in keys] + [""]
    rows.append(med)
    rh = min(0.33, 4.0 / len(rows))
    widths = [3.4, 1.9] + [1.25] * len(keys) + [1.35]
    table(s, 0.6, 1.75, sum(widths), rows, widths, size=11, row_h=rh, highlight=1, bold_rows=(len(rows) - 1,),
          name="Comps table")
    text(s, 0.6, 1.75 + rh * len(rows) + 0.25, 12.1, 1.1, c["conclusion"], size=13, color=INK)
    footer(s, f, n, "comparable-companies project (stockanalysis.com statistics, 15 November 2026); "
                    "market caps in each company's reporting currency")


def s_precedents(prs, f, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    p = f["precedents"]
    fin = f["layout"] == "financial"
    keys = ["pb", "pe"] if fin else ["ev_ebitda", "ev_revenue"]
    title(s, "Precedent transactions", f"Benchmark: {p['sector']} deals from my 43-deal database (SEC filings)")
    hdr = ["Acquirer / target", "Announced", "Equity value"] + [MULT[k] for k in keys] + ["Premium"]
    rows = [hdr]
    for d in p["deals"]:
        rows.append([f"{d['acquirer']} / {d['target']}", d["announced"][:7], usd_bn(d["equity_value_m"] / 1e3) if d["equity_value_m"] else "n/a"]
                    + [mult(d.get(k)) for k in keys] + [pct(d["premium"], 0) if d["premium"] is not None else "n/a"])
    widths = [4.6, 1.3, 1.6, 1.3, 1.3, 1.2]
    table(s, 0.6, 1.75, sum(widths), rows, widths, size=11, row_h=0.36, name="Deals table")
    y = 1.75 + 0.36 * len(rows) + 0.35
    text(s, 0.6, y, 12.1, 0.35, "Implied value for " + f["name"], size=15, bold=True, color=NAVY)
    lines = []
    for k, v in p["methods"].items():
        lines.append(f"{MULT[k]}: deal quartiles {mult(v['q1'])} to {mult(v['q3'])} (median {mult(v['median'])}, "
                     f"{v['n']} deals) imply {fmt_val(f, implied(f, v['low']))} to {fmt_val(f, implied(f, v['high']))}")
    bullets(s, 0.6, y + 0.45, 12.1, 1.2, lines, size=13, space=6)
    footer(s, f, n, "precedent-transactions project (merger proxies and 8-K filings); control premiums vs. "
                    "unaffected price")


def s_industry(prs, f, n):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    ind = f["industry"]
    title(s, "Industry context", f"{ind['industry']}: {ind['firms']:.0f} US-listed firms (Damodaran, January 2026)")
    ms = ind["market_size"]
    msv = usd_bn(ms["value_usd_bn"]) if ms else "n/a"
    callout(s, 0.6, 1.95, 3.7, ind["verdict"], "Industry verdict (returns vs. price)", name="Stat verdict",
            size=20 if len(ind["verdict"]) > 14 else 30)
    callout(s, 4.8, 1.95, 3.7, f"{ind['score']:.0f}/100", f"Industry score, #{ind['score_rank']} of 94",
            name="Stat score")
    callout(s, 9.0, 1.95, 3.7, msv, (f"Global market ({ms['publisher']}, {ms['year']})" if ms
                                     else "Global market size not available"), name="Stat market")
    spread = "ROE minus cost of equity" if ind["financial"] else "ROIC minus cost of capital"
    m_lab = f"P/B {mult(ind['pb'])}" if ind["financial"] else f"EV/EBITDA {mult(ind['ev_ebitda'])}"
    text(s, 0.6, 3.6, 12.1, 0.6, f"Return spread ({spread}) {pct(ind['spread'], 1)}; aggregate {m_lab}; revenue "
                                f"growth {pct(ind['rev_cagr_5y'], 1, False)} a year over five years."
         + (f" Market size measures: {ms['segment']}." if ms else ""), size=13, color=INK)
    rows = [["Recent deals in the industry (2025-2026)", "Date", "Value"]]
    for d in ind["recent_deals"]:
        val = usd_bn(d["value_usd_bn"]) if d["value_usd_bn"] else (d.get("value_text") or "n/d")
        rows.append([f"{d['acquirer']} / {d['target']}", d["date"], val])
    table(s, 0.6, 4.45, 12.1, rows, [8.9, 1.5, 1.7], size=12, row_h=0.4, name="Industry deals")
    footer(s, f, n, "industry-tear-sheets project (Damodaran Online; IBISWorld, Gartner, SEMI; company releases "
                    "and press for deals)")


def s_method(prs, f, n, mode):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    title(s, "Methodology and sources")
    src = {"cache": "written with Claude (Anthropic) during development and checked by the number guard",
           "api": "generated live through the Anthropic API and checked by the number guard",
           "template": "rules-based template (no LLM)"}[mode]
    items = [
        "DCF: three-stage model (FCFF for operating companies, excess-return equity model for financials); bear, "
        "base and bull cases; discount rate from Damodaran inputs.",
        "Trading comps: peers from the same peer group, interquartile range of each multiple applied to the company.",
        "Precedent transactions: multiples and premiums from my database of 43 deals built from SEC merger proxies.",
        "House rating: Buy if blended upside is at least 15% and the price does not already embed more growth than "
        "analysts expect; Sell symmetric; otherwise Hold.",
        f"Narrative text (business description, strengths, risks): {src}. The LLM never writes numbers; every "
        "figure on these slides comes from the models.",
        "Generated by github.com/tomasalarcon10/pitch-book-generator. Illustrative, built from public data; "
        "not investment advice.",
    ]
    bullets(s, 0.6, 1.6, 12.1, 5.0, items, size=14, space=12)
    footer(s, f, n, "see README for every source and URL")


def build(f, mode="cache", cache=None, client=None, out_dir=DECKS):
    nar = llm.narrative(f, mode, cache, client)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    prs.core_properties.title = f"{f['name']} pitch book"
    prs.core_properties.author = "Tomás Alarcón"
    s_cover(prs, f)
    n = 2
    s_summary(prs, f, n, nar)
    n += 1
    s_overview(prs, f, n, nar)
    n += 1
    s_football(prs, f, n)
    n += 1
    if f["dcf"]:
        s_dcf(prs, f, n)
        n += 1
    s_comps(prs, f, n)
    n += 1
    if f["precedents"]["deals"]:
        s_precedents(prs, f, n)
        n += 1
    if f["industry"]:
        s_industry(prs, f, n)
        n += 1
    s_method(prs, f, n, mode)
    out_dir.mkdir(exist_ok=True)
    path = out_dir / f"{slug(f['ticker'])}_Pitch_Book.pptx"
    prs.save(path)
    return path, nar


FACTS = json.load(open(ROOT / "data" / "facts.json", encoding="utf-8"))
ASOF = FACTS["as_of"]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("tickers", nargs="*")
    ap.add_argument("--llm", default="cache", choices=["cache", "api", "template"])
    a = ap.parse_args()
    comp = {c["ticker"]: c for c in FACTS["companies"]}
    todo = a.tickers or list(comp)
    cache = llm.from_cache() if a.llm == "cache" else None
    for t in todo:
        p, _ = build(comp[t], a.llm, cache)
        print(p.name)


if __name__ == "__main__":
    main()
