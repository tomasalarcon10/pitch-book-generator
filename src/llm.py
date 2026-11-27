"""Narrative layer: business description, strengths and risks for each pitch book.

Three modes, same output schema ({"business": str, "strengths": [3 str], "risks": [2 str]}):
  cache     data/narratives.jsonl (default; written with Claude during development, see README)
  api       live call to the Anthropic Messages API (needs ANTHROPIC_API_KEY; model from PITCHBOOK_MODEL)
  template  rules-based text from the fact sheet, no LLM

Every narrative, whatever its source, goes through guard(): it must follow the schema and length limits, and it may
not contain any number (product names such as "Microsoft 365" are listed in PROPER). The LLM writes words; every
number on the slides comes from the models. A looser rule ("numbers must appear somewhere in the fact sheet") was
tried first and rejected: with hundreds of figures per company almost any invented percentage matches one of them.
"""
from __future__ import annotations

import json
import os
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CACHE = ROOT / "data" / "narratives.jsonl"
DEFAULT_MODEL = "claude-sonnet-5-5"
LIMITS = {"business": 60, "strengths": 16, "risks": 16}  # words
PROPER = ["Vision 2030", "Formula 1", "Microsoft 365"]  # names that contain numbers
NUM = re.compile(r"(?<![A-Za-z0-9/\-])[-+]?\d[\d,]*(?:\.\d+)?(?![A-Za-z0-9/\-])")

SYSTEM = ("You write short, factual copy for an investment banking pitch book. Use plain English, no hype. "
          "Do not state any number, percentage, multiple or date: the figures on the slides come from the models. "
          "Describe what the company does and its competitive position. Answer with JSON only.")


def facts_for_prompt(f):
    return {"company": f["name"], "ticker": f["ticker"], "country": f["country"], "peer_group": f["peer_group"],
            "industry": (f["industry"] or {}).get("industry"), "house_rating": f["house"]["rating"],
            "street_rating": (f["street"] or {}).get("rating"), "comps_verdict": f["comps"]["verdict"]}


def prompt(f):
    return ("Company facts:\n" + json.dumps(facts_for_prompt(f), indent=1) + "\n\n"
            'Return {"business": "<what the company does, at most 45 words>", '
            '"strengths": ["<3 items, at most 14 words each>"], "risks": ["<2 items, at most 14 words each>"]}')


def guard(n, f):
    """Raise ValueError if the narrative breaks the schema or the length limits, or contains a number."""
    if not isinstance(n, dict) or set(n) < {"business", "strengths", "risks"}:
        raise ValueError("schema: need business, strengths, risks")
    if not isinstance(n["business"], str) or len(n["strengths"]) != 3 or len(n["risks"]) != 2:
        raise ValueError("schema: one business text, 3 strengths, 2 risks")
    pieces = [("business", n["business"])] + [("strengths", s) for s in n["strengths"]] + [("risks", r) for r in n["risks"]]
    for kind, text in pieces:
        if not isinstance(text, str) or not text.strip():
            raise ValueError(f"empty {kind}")
        if len(text.split()) > LIMITS[kind]:
            raise ValueError(f"{kind} too long: {text}")
        clean = text
        for p in PROPER:
            clean = clean.replace(p, "")
        found = NUM.findall(clean)
        if found:
            raise ValueError(f"number in LLM text: {found[0]!r} in {text!r}")
    return n


def from_cache():
    return {json.loads(line)["ticker"]: json.loads(line) for line in open(CACHE, encoding="utf-8") if line.strip()}


def from_api(f, client=None, model=None):
    """One call to the Anthropic Messages API; `client` can be injected for tests."""
    if client is None:
        import anthropic  # imported lazily so the other modes need no API package
        client = anthropic.Anthropic()
    msg = client.messages.create(model=model or os.environ.get("PITCHBOOK_MODEL", DEFAULT_MODEL), max_tokens=600,
                                 system=SYSTEM, messages=[{"role": "user", "content": prompt(f)}])
    text = "".join(getattr(b, "text", "") for b in msg.content).strip()
    text = text[text.find("{"): text.rfind("}") + 1]
    return json.loads(text)


def from_template(f):
    ind = (f["industry"] or {}).get("industry", f["peer_group"])
    verdict = {"premium": "trades at a premium to its peers", "discount": "trades at a discount to its peers"}.get(
        f["comps"]["verdict"], "trades in line with its peers")
    return {"business": f"{f['name']} is a {f['country']} company in {ind}, part of the {f['peer_group']} peer group.",
            "strengths": [f"Established position in {ind}", f"Listed in {f['country']} with liquid shares",
                          "Covered by the house valuation models"],
            "risks": [f"The stock {verdict}", "Model ranges depend on peer and deal selection"]}


def narrative(f, mode="cache", cache=None, client=None):
    if mode == "cache":
        n = (cache or from_cache()).get(f["ticker"])
        if n is None:
            raise KeyError(f"no cached narrative for {f['ticker']}")
    elif mode == "api":
        n = from_api(f, client=client)
    elif mode == "template":
        n = from_template(f)
    else:
        raise ValueError(mode)
    return guard({k: n[k] for k in ("business", "strengths", "risks")}, f)
