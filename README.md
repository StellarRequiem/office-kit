# office-kit

**Produce professional Excel + PowerPoint files programmatically — and verify them.**

Opinionated, thin helpers over [`openpyxl`](https://openpyxl.readthedocs.io) and
[`python-pptx`](https://python-pptx.readthedocs.io) so a polished, correctly-typed
workbook or a coherent themed deck is a few calls — not a hundred lines of styling
boilerplate. Every generator has a matching reader, so a file this produces is
something a third party can **re-open and re-check**, not just trust.

## Use it

```sh
pip install -e ".[dev]"
```

### Excel — a styled, typed, chartable workbook

```python
from office_kit.xlsx import Workbook, write_table, kpi_cards, bar_chart, fmt, read_table

wb = Workbook()
ws = wb.sheet("Summary")
kpi_cards(ws, [("Brier", 0.26, "lower is better"), ("Resolved", 22, "of 23")])
write_table(
    ws,
    headers=["Market", "Conviction", "Outcome"],
    rows=[["NYC temp > 60F", 0.63, 0], ["BTC > $80k", 0.35, 1]],
    number_formats={"Conviction": fmt.PERCENT2},
    total_row={"Market": "Total", "Outcome": "sum"},
    start_row=7,
)
wb.save("out/report.xlsx")

# independently re-check what was written
assert read_table("out/report.xlsx", "Summary", header_row=7)[0]["Market"] == "NYC temp > 60F"
```

Numbers are stored as real numbers/dates with display *number formats* — so the
file stays sortable, filterable, and chartable in Excel, not a screenshot of one.

### PowerPoint — a themed, coherent deck

```python
from office_kit.pptx_ import Deck, read_deck

deck = Deck(author="StellarRequiem", footer="Confidential")
deck.title_slide("Capability Brief", "Verifiable AI systems")
deck.section("The Standard")
deck.kpis("Standing", [("fsf proof", "5/5", "CI-green"), ("Tests", "5,326", "passing")])
deck.bullets("How it's proven", ["Tested — CI green", ("hash-chained audit", 1), "Honest gaps stated"])
deck.chart("Calibration", ["0-0.2", "0.2-0.4"], {"actual": [0.1, 0.3]}, kind="bar")
deck.save("out/brief.pptx")

titles = [s["title"] for s in read_deck("out/brief.pptx")]   # re-check slide order
```

## Why it's trustworthy

- **Typed, not stringified** — numbers/dates are real values with display formats.
- **Re-checkable** — `read_table` / `read_deck` pull the file back so a generated
  artifact can be independently verified (the discipline this ecosystem runs on).
- **Tested** — every helper has unit tests that generate a file and re-open it.
- **No template lock-in** — decks are drawn on blank layouts with one palette, so
  output is coherent without a bundled corporate template.

## License

Apache-2.0. Built by [@StellarRequiem](https://github.com/StellarRequiem).
