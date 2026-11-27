# Pitch Book Generator

**Question:** can a banker-style pitch book be put together in minutes, with every number traceable to a model?

This app builds a PowerPoint pitch book for any of the 85 companies in my universe with one command. It reads the outputs of my earlier valuation projects (DCF, trading comps, precedent transactions, equity research, industry tear sheets) and uses an LLM only for the words: business description, strengths and risks. A guard rejects any LLM text that contains a number, so every figure on the slides comes from the models.

```bash
cd src
python deck.py AAPL                 # decks/AAPL_Pitch_Book.pptx
python deck.py                      # all 85 decks (about 11 seconds)
python deck.py AAPL --llm api       # live copy from the Anthropic API (needs ANTHROPIC_API_KEY)
python deck.py AAPL --llm template  # no LLM
```

All numbers come from `outputs/metrics.json`.

![Dashboard](outputs/dashboard_screenshot.png)

## What a pitch book contains

| Slide | Content | Source project |
|---|---|---|
| Cover | Company, ticker, peer group, data dates | |
| Executive summary | Market cap, house value, rating; five key messages built from the data; one-line business description | all |
| Company overview | Strengths and risks; revenue by fiscal year (native chart); EV, growth, margin or ROE, ROIC or P/B | dcf-valuation, comparable-companies |
| Valuation summary | Football field: DCF bear-base-bull, each trading multiple, each deal multiple and analyst targets, against today's price | all |
| Discounted cash flow | Assumptions and a 7 x 9 sensitivity grid (discount rate x terminal growth) | dcf-valuation |
| Trading comparables | Peer table with the primary multiples, peer median and the premium explained | comparable-companies |
| Precedent transactions | Benchmark deals with multiples and premiums; implied value range | precedent-transactions |
| Industry context | Industry verdict and score, global market size, recent 2025-2026 deals | industry-tear-sheets |
| Methodology and sources | How each number was made | |

## Key results

- **85 pitch books, 762 slides.** 82 decks have 9 slides; e&, International Holding Company and First Abu Dhabi Bank have 8, because my DCF project has no audited statements for them.
- **640 valuation ranges** feed the football fields (5 to 8 per company).
- **House ratings across the decks:** 40 Sell, 29 Hold, 16 Buy. They are the equity-research project's ratings; the generator recomputes them and every one matches.
- **Featured: Apple.** House value range USD 112.06 to USD 154.97 per share (-69% to -57% versus USD 356.27); blended upside -63%, rating Sell with high confidence. It trades at 29.9x EV/EBITDA against a peer median of 11.9x, and the price implies 28.1% a year of growth against 9.2% expected by analysts. The street (45 analysts) says Buy with an average target 3% below the price.
- **Demo video:** `outputs/demo.mp4` (54 seconds) shows the command, the nine Apple slides and the dashboard.

## How the LLM is used, and how it is kept honest

`src/llm.py` has three modes with one output schema (`business`, 3 `strengths`, 2 `risks`):

| Mode | What it does |
|---|---|
| `cache` (default) | Reads `data/narratives.jsonl`. These 85 narratives were written with Claude (Anthropic) during development. |
| `api` | Calls the Anthropic Messages API with a fixed system prompt. The prompt only passes categories (name, country, peer group, industry, ratings), never figures. Model from `PITCHBOOK_MODEL` (default `claude-sonnet-5-5`). |
| `template` | Rules-based text, no LLM. |

Every narrative, from any mode, goes through `guard()`: right schema, word limits (60 for the description, 16 per bullet) and **no numbers at all** (product names such as Microsoft 365 or Vision 2030 are listed as exceptions). I first tried a looser rule, "a number is allowed if it appears in the fact sheet". I dropped it because a fact sheet has hundreds of figures, so almost any invented percentage matched one of them, and a test showed an invented "37%" passing. The numbers on the slides are produced by `deck.py` from the fact sheet, never by the LLM.

The API mode is tested with a fake client: a valid answer passes, and an answer containing "61%" is rejected.

## Method

- `src/collect.py` joins the five sibling projects into `data/facts.json`, one fact sheet per company. Values are in millions of the reporting currency, and upsides are relative to the current market value.
- **Football field.** Each method's low / mid / high upside is converted to value per share, or to equity value for International Holding Company, which has no consensus share price. The house value is the average of the DCF base case and the comps block. The rating rule: Buy if upside is at least 15% and the price does not ask for more growth than consensus; Sell if upside is -15% or worse and it does; or -30% or worse when the expectations gap is unknown; otherwise Hold.
- **Slides.** They are written with python-pptx in a fixed 16:9 grid. Text and tables stay editable, and the revenue chart is a native PowerPoint chart. Every content slide carries its source line and page number. The PDFs come from LibreOffice.

## Files

| Path | Contents |
|---|---|
| `src/deck.py` | The generator (CLI) |
| `src/llm.py` | Narrative layer: cache, API and template modes, and the guard |
| `src/collect.py` | Builds `data/facts.json` from the sibling repositories |
| `decks/<ticker>_Pitch_Book.pptx` | 85 decks |
| `pdf/<ticker>_Pitch_Book.pdf` | The same decks as PDF |
| `excel/PitchBook_<ticker>.xlsx` | Backing model per company: house upside, value and rating; football-field values; peer medians (array formulas with the n/m rule) and premiums; DCF grid in values. Blue inputs, black formulas, yellow key outputs. |
| `excel/PitchBook_Database.xlsx` | All 85 companies, with the rating rule as a formula |
| `dashboard.html` | Pick a company and download its deck; tick methods to build your own blend and see its rating; peer table, messages and narrative |
| `outputs/charts/` | `football_field_featured`, `house_vs_street`, `valuation_space_3d`, `ratings_by_group` (PNG and interactive HTML) |
| `outputs/demo.mp4` | LinkedIn demo video (`src/demo_video.py`) |
| `tests/` | 348 pytest checks (`test_pitchbook.py`) and an Excel/Python parity script (`parity.py`) |

## Charts

![3D](outputs/charts/valuation_space_3d.png)
![House vs street](outputs/charts/house_vs_street.png)
![Football field](outputs/charts/football_field_featured.png)
![Ratings](outputs/charts/ratings_by_group.png)

## Reproduce

```bash
pip install -r requirements.txt
cd src
python collect.py      # needs the sibling repositories; data/facts.json is included
python deck.py         # 85 decks
python build_excel.py  # recalculate in Excel or LibreOffice
python charts.py       # charts, dashboard, outputs/metrics.json
cd .. && pytest -q tests && python tests/parity.py
```

## Verification

- **Excel vs Python.** `tests/parity.py` checks 3,163 values from the 86 recalculated workbooks against the Python fact sheets: house upside, value and rating, every football-field value, every peer median and premium, and the DCF base value. There are no mismatches; the largest gap is 8e-15.
- **Pytest (348 checks).**
  - Every range is ordered.
  - The house view and rating reproduce from their inputs.
  - Every narrative passes the guard.
  - The guard rejects invented numbers, bad schemas and long text.
  - The API path works with a fake client.
  - Every deck has the expected slides, a source line and page number on each content slide, no "None" or "nan", and the rating, description and house value from the data.
  - Shapes stay inside the slide.
- **Decks.** All 85 pass the Office XML validator. I checked the rendered slides visually for Apple, JPMorgan, International Holding Company, Samsung, SoftBank, Emaar and TCS.
- **Dashboard.** A headless-browser check loads every company, toggles methods and filters by peer group with no script errors.

## Limitations

- **The narratives are general.** They describe each business from public knowledge and are not a substitute for a company's filings. Check them before using a deck.
- **The decks inherit the models' limits.** The DCFs, peer sets and deal benchmarks come from my earlier projects. Some upsides are extreme, for example Emaar's DCF at +550%; the decks show them as they are instead of capping them.
- **Precedent deals are old for some sectors.** The 43-deal database runs from 2014 onwards. The industry slide adds recent 2025-2026 deals, but without multiples.
- **Currencies.** Each company is shown in its own reporting currency. Peer market caps keep each peer's currency.
- **Illustrative work from public data, not investment advice.**

## Development process and use of AI

I chose the slide structure a banker would expect, set the rule that the LLM writes words and never numbers, and decided which project feeds each slide. Claude (Anthropic) was used as a coding assistant: it wrote the collector, generator, Excel, chart, dashboard and video code under my instructions, wrote the 85 cached narratives, and ran the tests, parity check, validator and visual checks. I reviewed the decks and the wording before publishing.
