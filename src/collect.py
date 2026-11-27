"""Join the outputs of my valuation projects into one fact sheet per company (data/facts.json).

Reads the sibling repositories (cloned next to this one):
  dcf-valuation, comparable-companies, precedent-transactions, equity-research, industry-tear-sheets.
The joined file is committed, so the rest of the pipeline runs without them.
"""
from __future__ import annotations

import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SIB = ROOT.parent
DATA = ROOT / "data"
MULT_NAMES = {"ev_ebitda": "EV/EBITDA", "ev_sales": "EV/Sales", "ev_revenue": "EV/Revenue", "pe": "P/E",
              "fwd_pe": "Forward P/E", "pb": "P/B"}


def load(rel):
    return json.load(open(SIB / rel, encoding="utf-8"))


def m(x):
    return None if x is None else x / 1e6


def ranges(c):
    """Every valuation method as an upside range (low, mid, high) versus the current market value."""
    out = []
    d = c["dcf"]
    if d:
        lo, hi = min(d["bear"], d["base"], d["bull"]), max(d["bear"], d["base"], d["bull"])
        label = "DCF (FCFF)" if d["model"] == "fcff" else "DCF (equity / excess return)"
        out.append({"key": "dcf", "label": label, "low": lo, "mid": d["base"], "high": hi})
    for k, v in (c["comps"] or {}).get("methods", {}).items():
        out.append({"key": f"comps_{k}", "label": f"Trading comps, {MULT_NAMES[k]}", "low": v["low"], "mid": v["mid"],
                    "high": v["high"]})
    for k, v in (c["precedents"] or {}).items():
        out.append({"key": f"prec_{k}", "label": f"Precedent deals, {MULT_NAMES[k]}", "low": v["low"], "mid": v["mid"],
                    "high": v["high"]})
    s = c["street"]
    if s and s.get("upside") is not None:
        out.append({"key": "street", "label": f"Analyst targets ({s['analysts']})", "low": s["upside_low"],
                    "mid": s["upside"], "high": s["upside_high"]})
    return out


def run():
    er = load("equity-research/outputs/metrics.json")
    dcf = {r["ticker"]: r for r in load("dcf-valuation/outputs/metrics.json")["rows"]}
    dcf_m = load("dcf-valuation/outputs/metrics.json")
    fund = {}
    for line in open(SIB / "dcf-valuation/data/fundamentals.jsonl", encoding="utf-8"):
        if line.strip():
            f = json.loads(line)
            fund[f["t"]] = f
    cm = {c["ticker"]: c for c in load("comparable-companies/outputs/metrics.json")["companies"]}
    pt = load("precedent-transactions/outputs/metrics.json")
    its = load("industry-tear-sheets/outputs/metrics.json")
    ind_of = {u["ticker"]: u["industry"] for u in load("industry-tear-sheets/data/universe.json")}
    inds = {r["industry"]: r for r in its["industries"]}

    facts = []
    for c in er["companies"]:
        t = c["ticker"]
        cc = cm[t]
        con = c["consensus"] or {}
        f = fund.get(t)
        fin = None
        if f:
            fin = {"fy": f["fy"], "revenue": [m(x) for x in f["rev"]], "ebit": [m(x) for x in f.get("ebit") or []],
                   "net_income": [m(x) for x in f["ni"]], "equity": [m(x) for x in f["eq"]]}
        d = dcf.get(t)
        dcf_block = None
        if d:
            dcf_block = {"model": d["model"], "fiscal_year": d["fiscal_year"], "rate": c["dcf"]["rate"],
                         "g1": c["dcf"]["g1"], "margin": c["dcf"].get("margin"), "tv_share": c["dcf"].get("tv_share"),
                         "bear": c["dcf"]["bear"], "base": c["dcf"]["base"], "bull": c["dcf"]["bull"],
                         "implied_growth": d.get("implied_growth"), "grid": d["grid"],
                         "grid_rate_shifts": dcf_m["grid_rate_shifts"], "grid_g": dcf_m["grid_g"],
                         "revenue_proj": [m(x) for x in d["projection"].get("revenue", [])][:5] if d["model"] == "fcff" else None}
        peers = []
        for p in cc["peers"]:
            pc = cm[p]
            peers.append({"ticker": p, "name": pc["name"], "country": pc["country"],
                          "market_cap": m(pc["market_cap"]), "currency": pc["currency"],
                          **{k: (pc["stats"].get(k) or {}).get("own") for k in MULT_NAMES if k in pc["stats"]},
                          "op_margin": pc.get("op_margin"), "roe": pc.get("roe"), "rev_growth": pc.get("rev_growth")})
        bench = (c["precedents"] or {})
        sector = next(iter(bench.values()))["benchmark"] if bench else None
        deals = [x for x in pt["deals"] if sector and (x["sector"] == sector or (sector == "All non-financial"))]
        deals = sorted(deals, key=lambda x: x["announced"], reverse=True)[:6]
        deals = [{k: x[k] for k in ("acquirer", "target", "announced", "equity_value_m", "ev_m", "ev_revenue", "ev_ebitda",
                                     "pe", "pb", "premium", "source")} for x in deals]
        ind = inds.get(ind_of.get(t))
        ind_block = None
        if ind:
            ind_block = {"industry": ind["industry"], "verdict": ind["verdict"], "score": ind["score"],
                         "score_rank": ind["score_rank"], "spread": ind["spread"], "ev_ebitda": ind["ev_ebitda"],
                         "pb": ind["pb"], "rev_cagr_5y": ind["rev_cagr_5y"], "market_size": ind["market_size"],
                         "recent_deals": ind["recent_deals"][:3], "firms": ind["firms"], "financial": ind["financial"]}
        mcap = c["market_cap"]
        facts.append({
            "ticker": t, "name": c["name"], "country": c["country"], "region": c["region"],
            "peer_group": c["peer_group"], "layout": c["layout"], "currency": c["currency"],
            "price": con.get("price"), "price_currency": con.get("currency"), "market_cap": mcap,
            "ev": m(cc.get("ev")), "op_margin": cc.get("op_margin"), "roe": cc.get("roe"), "roic": cc.get("roic"),
            "rev_growth": cc.get("rev_growth"), "growth": cc.get("growth"),
            "financials": fin,
            "ranges": ranges(c),
            "house": {"rating": c["rating"], "confidence": c["confidence"], "upside": c["upside"],
                      "target": c["target"], "dcf_upside": c["dcf_upside"], "comps_upside": c["comps_upside"],
                      "variant": c["variant"]},
            "street": c["street"],
            "reverse_dcf": c["reverse_dcf"],
            "dcf": dcf_block,
            "comps": {"primary": cc["primary"], "verdict": cc["verdict"], "premium": cc["composite_premium"],
                      "conclusion": cc["conclusion"],
                      "stats": {k: v for k, v in cc["stats"].items() if k in MULT_NAMES}, "peers": peers},
            "precedents": {"sector": sector, "methods": bench, "deals": deals},
            "industry": ind_block,
        })
    out = {"as_of": {"market": er["snapshot_date"], "consensus": er["consensus_date"]},
           "sources": ["dcf-valuation", "comparable-companies", "precedent-transactions", "equity-research",
                       "industry-tear-sheets"],
           "companies": facts}
    json.dump(out, open(DATA / "facts.json", "w", encoding="utf-8"), indent=1, default=float)
    print("facts", len(facts))


if __name__ == "__main__":
    run()
