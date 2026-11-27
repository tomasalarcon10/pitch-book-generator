import json
import re
import sys
from pathlib import Path
from types import SimpleNamespace

import pytest
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
import deck  # noqa: E402
import llm  # noqa: E402

F = deck.FACTS["companies"]
BY = {f["ticker"]: f for f in F}
CACHE = llm.from_cache()


def test_universe():
    assert len(F) == 85 and len(BY) == 85
    assert set(CACHE) == set(BY)


@pytest.mark.parametrize("f", F, ids=lambda f: f["ticker"])
def test_ranges_are_ordered(f):
    assert len(f["ranges"]) >= 5
    for r in f["ranges"]:
        assert r["low"] <= r["mid"] + 1e-12 and r["mid"] <= r["high"] + 1e-12, r


@pytest.mark.parametrize("f", F, ids=lambda f: f["ticker"])
def test_house_view_reproduces(f):
    h = f["house"]
    v = [x for x in (h["dcf_upside"], h["comps_upside"]) if x is not None]
    assert abs(sum(v) / len(v) - h["upside"]) < 1e-12
    gap = (f["reverse_dcf"] or {}).get("gap")
    u = h["upside"]
    exp = ("Buy" if u >= 0.15 and (gap is None or gap <= 0) else
           "Sell" if (u <= -0.15 and gap is not None and gap > 0) or (u <= -0.30 and gap is None) else "Hold")
    assert exp == h["rating"]


@pytest.mark.parametrize("f", F, ids=lambda f: f["ticker"])
def test_every_narrative_passes_the_guard(f):
    for mode in ("cache", "template"):
        n = llm.narrative(f, mode, CACHE)
        assert len(n["strengths"]) == 3 and len(n["risks"]) == 2


def test_guard_rejects_invented_numbers():
    f = BY["AAPL"]
    bad = {"business": "Apple grew revenue 37% last year.", "strengths": ["a", "b", "c"], "risks": ["d", "e"]}
    with pytest.raises(ValueError, match="number in LLM text"):
        llm.guard(bad, f)


def test_guard_rejects_even_true_numbers_but_allows_product_names():
    f = BY["AAPL"]
    n = {"business": f"Apple has {f['street']['analysts']} analysts covering it.", "strengths": ["a", "b", "c"],
         "risks": ["d", "e"]}
    with pytest.raises(ValueError):
        llm.guard(n, f)
    ok = {"business": "Sells Microsoft 365, the A350 and GLP-1 drugs.", "strengths": ["a", "b", "c"], "risks": ["d", "e"]}
    assert llm.guard(ok, f)


def test_guard_rejects_bad_schema_and_length():
    f = BY["AAPL"]
    with pytest.raises(ValueError):
        llm.guard({"business": "x", "strengths": ["a"], "risks": ["b", "c"]}, f)
    with pytest.raises(ValueError, match="too long"):
        llm.guard({"business": "word " * 80, "strengths": ["a", "b", "c"], "risks": ["d", "e"]}, f)


class FakeClient:
    def __init__(self, payload):
        self.payload, self.calls = payload, []
        self.messages = self

    def create(self, **kw):
        self.calls.append(kw)
        return SimpleNamespace(content=[SimpleNamespace(text="Here you go:\n" + json.dumps(self.payload))])


def test_api_mode_with_fake_client():
    f = BY["NVDA"]
    good = {"business": "Designs accelerators.", "strengths": ["a", "b", "c"], "risks": ["d", "e"]}
    cl = FakeClient(good)
    assert llm.narrative(f, "api", client=cl) == good
    sent = cl.calls[0]
    assert sent["system"] == llm.SYSTEM and "NVIDIA" in sent["messages"][0]["content"]
    with pytest.raises(ValueError):
        llm.narrative(f, "api", client=FakeClient({**good, "business": "Revenue rose 61% to a record."}))


def test_prompt_contains_no_figures():
    # the prompt hands the LLM no numbers to copy, only categories
    p = llm.prompt(BY["AAPL"])
    assert not re.search(r"\d", json.dumps(llm.facts_for_prompt(BY["AAPL"])))
    assert "Return" in p


@pytest.mark.parametrize("f", F, ids=lambda f: f["ticker"])
def test_deck(f):
    path = ROOT / "decks" / f"{deck.slug(f['ticker'])}_Pitch_Book.pptx"
    prs = Presentation(path)
    n = 9 - (f["dcf"] is None) - (not f["precedents"]["deals"]) - (f["industry"] is None)
    assert len(prs.slides) == n
    alltext = []
    for i, s in enumerate(prs.slides):
        t = []
        for sh in s.shapes:
            if sh.has_text_frame:
                t.append(sh.text_frame.text)
            if sh.has_table:
                t += [c.text for r in sh.table.rows for c in r.cells]
        txt = " ".join(t)
        alltext.append(txt)
        assert "None" not in txt and "nan" not in txt.lower().split(), (i, txt[:200])
        if i:
            assert "Source:" in txt and f"{f['ticker']}  |  {i + 1}" in txt
    joined = " ".join(alltext)
    assert f["house"]["rating"] in alltext[1]
    assert CACHE[f["ticker"]]["business"] in alltext[1]
    assert deck.fmt_val(f, deck.implied(f, f["house"]["upside"])) in joined


def test_slide_shapes_fit_on_the_slide():
    for t in ("AAPL", "JPM", "IHC.AE", "005930.KS"):
        prs = Presentation(ROOT / "decks" / f"{deck.slug(t)}_Pitch_Book.pptx")
        for s in prs.slides:
            for sh in s.shapes:
                assert sh.left >= 0 and sh.top >= 0
                assert sh.left + sh.width <= prs.slide_width + 10 and sh.top + sh.height <= prs.slide_height + 10, (
                    t, sh.name)


def test_dashboard_has_every_company():
    html = (ROOT / "dashboard.html").read_text(encoding="utf-8")
    data = json.loads(html.split("const D=")[1].split(";const R=")[0])
    assert len(data["rows"]) == 85 and data["featured"] in BY
