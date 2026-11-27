"""Static charts (PNG + interactive HTML) and the dashboard app (dashboard.html)."""
from __future__ import annotations

import json
from pathlib import Path

import plotly.graph_objects as go

import llm
from deck import FACTS, base_value, house_range, implied, messages, slug

ROOT = Path(__file__).resolve().parents[1]
CH = ROOT / "outputs" / "charts"
NAVY, GOLD, INK, MUTED, GRID = "#1E2761", "#C9A227", "#1F2430", "#5B6475", "#E3E7EE"
RC = {"Buy": "#1E7F5C", "Hold": "#C98500", "Sell": "#B3412E"}
FEATURED = "AAPL"


def layout(fig, title, h=640, w=1100):
    fig.update_layout(title=dict(text=title, font=dict(size=19, color=INK), x=0.02), paper_bgcolor="white",
                      plot_bgcolor="white", font=dict(color=MUTED, family="Calibri, Arial", size=13), height=h,
                      width=w, margin=dict(l=90, r=40, t=90, b=60),
                      legend=dict(orientation="h", y=1.07, x=0.0, bgcolor="rgba(0,0,0,0)"))
    fig.update_xaxes(gridcolor=GRID, zerolinecolor="#9AA3B2")
    fig.update_yaxes(gridcolor=GRID, zerolinecolor="#9AA3B2")
    return fig


def save(fig, name):
    CH.mkdir(parents=True, exist_ok=True)
    fig.write_html(CH / f"{name}.html", include_plotlyjs="cdn")
    fig.write_image(CH / f"{name}.png", scale=2)


def clip(x, lo=-100, hi=200):
    return max(lo, min(hi, x))


def chart_football(f):
    base, unit, cur = base_value(f)
    rs = f["ranges"][::-1]
    fig = go.Figure()
    for r in rs:
        a, b = implied(f, r["low"]), implied(f, r["high"])
        col = GOLD if r["key"] == "street" else (NAVY if r["key"] == "dcf" else "#4A5A8C")
        fig.add_trace(go.Bar(y=[r["label"]], x=[b - a], base=[a], orientation="h", marker_color=col, showlegend=False,
                             hovertemplate=f"{r['label']}<br>{cur} {a:,.2f} to {b:,.2f}<extra></extra>",
                             text=[f"{a:,.0f} - {b:,.0f}"], textposition="outside"))
    fig.add_vline(x=base, line=dict(color="#B3412E", width=3), annotation_text=f"Current {cur} {base:,.2f}",
                  annotation_position="top")
    layout(fig, f"{f['name']}: football field ({cur}, {unit})", h=600)
    hi = max(implied(f, r["high"]) for r in rs)
    fig.update_xaxes(range=[0, max(hi, base) * 1.15])
    fig.update_layout(bargap=0.35)
    save(fig, "football_field_featured")


def chart_house_vs_street(F):
    cov = [f for f in F if f["street"] and f["street"].get("upside") is not None]
    fig = go.Figure()
    for rt, col in RC.items():
        sub = [f for f in cov if f["house"]["rating"] == rt]
        fig.add_trace(go.Scatter(x=[clip(f["street"]["upside"] * 100) for f in sub],
                                 y=[clip(f["house"]["upside"] * 100) for f in sub], mode="markers+text",
                                 name=f"House {rt} ({len(sub)})", text=[f["ticker"] for f in sub],
                                 textposition="top center", textfont=dict(size=9),
                                 marker=dict(size=10, color=col, line=dict(color="white", width=1))))
    fig.add_shape(type="line", x0=-60, y0=-60, x1=120, y1=120, line=dict(color=MUTED, dash="dot"))
    layout(fig, f"House upside vs. street upside, {len(cov)} covered companies (%, clipped at -100 / +200)", h=700)
    fig.update_xaxes(title="Street average target upside, %")
    fig.update_yaxes(title="House blended upside (DCF + comps), %")
    save(fig, "house_vs_street")


def chart_3d(F):
    pts = [f for f in F if f["dcf"] and f["street"] and f["street"].get("upside") is not None]
    fig = go.Figure()
    for rt, col in RC.items():
        sub = [f for f in pts if f["house"]["rating"] == rt]
        fig.add_trace(go.Scatter3d(x=[clip(f["house"]["dcf_upside"] * 100) for f in sub],
                                   y=[clip(f["house"]["comps_upside"] * 100) for f in sub],
                                   z=[clip(f["street"]["upside"] * 100) for f in sub], mode="markers",
                                   name=f"House {rt}", text=[f["name"] for f in sub],
                                   marker=dict(size=6, color=col, line=dict(color="white", width=0.5)),
                                   hovertemplate="%{text}<br>DCF %{x:.0f}% | comps %{y:.0f}% | street %{z:.0f}%"
                                                 "<extra></extra>"))
    layout(fig, f"Three views of value, {len(pts)} companies: DCF vs. comps vs. street (upside, %)", h=760)
    fig.update_layout(scene=dict(xaxis_title="DCF base upside %", yaxis_title="Comps upside %",
                                 zaxis_title="Street upside %", camera=dict(eye=dict(x=1.6, y=-1.6, z=0.9))))
    save(fig, "valuation_space_3d")


def chart_ratings(F):
    groups = sorted({f["peer_group"] for f in F})
    fig = go.Figure()
    for rt, col in RC.items():
        fig.add_trace(go.Bar(y=groups, x=[sum(f["peer_group"] == g and f["house"]["rating"] == rt for f in F)
                                          for g in groups], name=rt, orientation="h", marker_color=col))
    layout(fig, "House ratings in the 85 pitch books, by peer group", h=600)
    fig.update_layout(barmode="stack", margin=dict(l=300))
    save(fig, "ratings_by_group")


def dashboard(F):
    cache = llm.from_cache()
    rows = []
    for f in F:
        base, unit, cur = base_value(f)
        lo, hi = house_range(f)
        nar = llm.narrative(f, "cache", cache)
        keys = ["pe", "fwd_pe", "pb"] if f["layout"] == "financial" else ["ev_ebitda", "ev_sales", "pe", "fwd_pe"]
        rows.append({
            "t": f["ticker"], "n": f["name"], "c": f["country"], "g": f["peer_group"], "cur": cur, "unit": unit,
            "base": base, "gap": (f["reverse_dcf"] or {}).get("gap"), "slug": slug(f["ticker"]),
            "ind": (f["industry"] or {}).get("industry"),
            "r": [{k: x[k] for k in ("key", "label", "low", "mid", "high")} for x in f["ranges"]],
            "h": {k: f["house"][k] for k in ("rating", "confidence", "upside", "dcf_upside", "comps_upside", "variant")},
            "s": {k: (f["street"] or {}).get(k) for k in ("rating", "upside", "analysts")},
            "msg": messages(f), "biz": nar["business"], "str": nar["strengths"], "risk": nar["risks"],
            "keys": keys,
            "own": {k: (f["comps"]["stats"].get(k) or {}).get("own") for k in keys},
            "med": {k: (f["comps"]["stats"].get(k) or {}).get("median") for k in keys},
            "peers": [{"n": p["name"], **{k: p.get(k) for k in keys}} for p in f["comps"]["peers"]],
            "slides": 9 - (f["dcf"] is None) - (not f["precedents"]["deals"]) - (f["industry"] is None)})
    data = {"as_of": FACTS["as_of"], "featured": FEATURED, "rows": rows}
    html = (ROOT / "src" / "dashboard_template.html").read_text(encoding="utf-8")
    (ROOT / "dashboard.html").write_text(html.replace("__DATA__", json.dumps(data, default=float)), encoding="utf-8")


def metrics(F):
    from collections import Counter
    rows = []
    for f in F:
        base, unit, cur = base_value(f)
        lo, hi = house_range(f)
        rows.append({"ticker": f["ticker"], "name": f["name"], "peer_group": f["peer_group"], "currency": cur,
                     "unit": unit, "base_value": base, "house_rating": f["house"]["rating"],
                     "house_upside": f["house"]["upside"], "house_value": implied(f, f["house"]["upside"]),
                     "house_range": [implied(f, lo), implied(f, hi)],
                     "street_rating": (f["street"] or {}).get("rating"),
                     "street_upside": (f["street"] or {}).get("upside"), "methods": len(f["ranges"]),
                     "slides": 9 - (f["dcf"] is None) - (not f["precedents"]["deals"]) - (f["industry"] is None),
                     "key_messages": messages(f)})
    out = {"as_of": FACTS["as_of"], "featured": FEATURED,
           "summary": {"companies": len(rows), "decks": len(rows), "slides": sum(r["slides"] for r in rows),
                       "valuation_ranges": sum(r["methods"] for r in rows),
                       "house_ratings": dict(Counter(r["house_rating"] for r in rows)),
                       "no_dcf": [f["ticker"] for f in F if f["dcf"] is None],
                       "narrative_source": "cache (Claude, development session); modes: cache, api, template"},
           "companies": rows}
    json.dump(out, open(ROOT / "outputs" / "metrics.json", "w"), indent=1, default=float)


def run():
    F = FACTS["companies"]
    metrics(F)
    chart_football(next(f for f in F if f["ticker"] == FEATURED))
    chart_house_vs_street(F)
    chart_3d(F)
    chart_ratings(F)
    dashboard(F)
    print("charts + dashboard written")


if __name__ == "__main__":
    run()
