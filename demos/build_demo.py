"""Generate a metrics workbook + a capability deck from LIVE ecosystem data.

A working demonstration of office-kit on real inputs — and a verifiable "calling
card": every figure traces to a command anyone can re-run (`fsf proof`,
`calibration-log verify`). Writes to ``out/``. Sources that aren't reachable
degrade to a labeled ``n/a`` rather than a fabricated value (honest gaps).

    python demos/build_demo.py [--date YYYY-MM-DD]
"""
from __future__ import annotations

import argparse
import json
import subprocess
from pathlib import Path

from office_kit.pptx_ import Deck
from office_kit.xlsx import (Workbook, bar_chart, fmt, kpi_cards, title_block,
                             write_table)

HOME = Path.home()
OUT = Path(__file__).resolve().parent.parent / "out"


def _run_json(cmd: list[str], cwd: str | None = None) -> dict | None:
    """Run a command and parse its JSON stdout. Treats exit 0/1 as 'emitted'
    (proof/verify return 1 when below-standard but still print the scorecard)."""
    try:
        r = subprocess.run(cmd, cwd=cwd, capture_output=True, text=True, timeout=60)
        if r.returncode in (0, 1) and r.stdout.strip():
            return json.loads(r.stdout)
    except Exception:
        return None
    return None


def gather() -> dict:
    fsf = _run_json([str(HOME / "Forest-Soul-Forge/.venv/bin/fsf"), "proof", "--json"],
                    cwd=str(HOME / "Forest-Soul-Forge"))
    cal = _run_json(["python3", "-m", "calibration_log", "verify",
                     "--track", "yggdrasil", "--json"],
                    cwd=str(HOME / "calibration-log"))
    return {"fsf": fsf, "cal": cal}


# The six public capstones (StellarRequiem) — static facts, each its own repo.
CAPSTONES = [
    ("reality-anchor", "Trustworthy research agent"),
    ("calibration-log", "Public, scored prediction track record"),
    ("verity-core", "Canonical verify primitive + MCP gate"),
    ("cus-core", "Capability-under-supervision core"),
    ("Grounded", "Verified research / grounding checker"),
    ("Sentinel", "Ecosystem health guardian"),
]


def build_workbook(data: dict, stamp: str) -> Path:
    fsf, cal = data["fsf"], data["cal"]
    wb = Workbook()

    # --- Summary ---
    ws = wb.sheet("Summary")
    nxt = title_block(ws, "StellarRequiem — Standing", f"Generated {stamp} · every figure is re-runnable")
    proof = f"{fsf['score']}/{fsf['total']}" if fsf else "n/a"
    brier = cal["score"]["brier"] if cal and cal.get("score") else "n/a"
    resolved = cal["score"]["resolved"] if cal and cal.get("score") else "n/a"
    total = cal["score"]["total"] if cal and cal.get("score") else "n/a"
    nxt = kpi_cards(ws, [
        ("FSF proof", proof, "scored vs STANDARD.md"),
        ("Calibration Brier", brier, "0.25 = no skill"),
        ("Predictions", f"{resolved}/{total}", "resolved / total"),
        ("Public capstones", len(CAPSTONES), "independent repos"),
    ], row=nxt)
    if fsf:
        write_table(
            ws,
            headers=["Criterion", "Pass", "Measure", "Verify yourself"],
            rows=[[c["name"], "PASS" if c["pass"] else "FAIL", c["measure"], c["verify"]]
                  for c in fsf["criteria"]],
            col_widths={"Criterion": 20, "Pass": 8, "Measure": 46, "Verify yourself": 40},
            start_row=nxt,
        )

    # --- Calibration (the prediction record's calibration table + chart) ---
    wc = wb.sheet("Calibration")
    r = title_block(wc, "Calibration — predicted vs. actual", "Yggdrasil paper-trade track (honest-negative, Nevada-excluded)")
    buckets = (cal["score"]["buckets"] if cal and cal.get("score") else []) or []
    if buckets:
        last_row, _ = write_table(
            wc,
            headers=["Probability band", "Avg predicted", "Actual frequency", "N"],
            rows=[[b["range"], b["pred"], b["actual"], b["n"]] for b in buckets],
            number_formats={"Avg predicted": fmt.NUMBER2, "Actual frequency": fmt.NUMBER2,
                            "N": fmt.NUMBER},
            start_row=r,
        )
        # chart: predicted vs actual by band
        hdr = r
        bar_chart(
            wc, anchor=f"G{r}", title="Predicted vs actual",
            data_ref=f"B{hdr}:C{last_row}", cats_ref=f"A{hdr+1}:A{last_row}",
            width=18, height=9,
        )
    else:
        wc.cell(row=r, column=1, value="calibration source unavailable (n/a)")

    # --- Ecosystem ---
    we = wb.sheet("Ecosystem")
    r = title_block(we, "Public ecosystem", "Six capstones, one measurable Standard")
    write_table(
        we,
        headers=["Repository", "What it is", "Held to the Standard"],
        rows=[[name, desc, "yes — STANDARD.md"] for name, desc in CAPSTONES],
        col_widths={"Repository": 20, "What it is": 42, "Held to the Standard": 22},
        start_row=r,
    )
    OUT.mkdir(parents=True, exist_ok=True)
    return wb.save(OUT / "ecosystem_metrics.xlsx")


def build_deck(data: dict, stamp: str) -> Path:
    fsf, cal = data["fsf"], data["cal"]
    proof = f"{fsf['score']}/{fsf['total']}" if fsf else "n/a"
    brier = cal["score"]["brier"] if cal and cal.get("score") else "n/a"
    resolved = cal["score"]["resolved"] if cal and cal.get("score") else "n/a"
    total = cal["score"]["total"] if cal and cal.get("score") else "n/a"
    tested = next((c["measure"] for c in (fsf["criteria"] if fsf else []) if c["name"] == "Tested"), "tests passing")

    deck = Deck(author="StellarRequiem", footer=f"Generated {stamp} · figures are re-runnable")
    deck.title_slide("Verifiable AI systems", "A capability brief — trust you can re-check, not take on faith")
    deck.kpis("Standing", [
        ("FSF proof", proof, "vs STANDARD.md"),
        ("Calibration", str(brier), "Brier (0.25=no skill)"),
        ("Predictions", f"{resolved}/{total}", "resolved/total"),
        ("Capstones", str(len(CAPSTONES)), "public repos"),
    ], notes="Every number on this slide is produced by a command anyone can run; nothing is asserted on trust.")
    deck.section("The Standard")
    deck.bullets("Five measurable criteria — full marks ships", [
        "Tested — CI green",
        "Verified — a VERIFIED block with live proof",
        "Audited — append-only, hash-chained, tamper-evident",
        "Calibrated — claimed edges logged + scored vs base rate",
        "Honest gaps — stated, not hidden",
        ("Each resolves to re-runnable evidence: CI · git · fsf verify · the calibration-log", 1),
    ], notes="The bar is the same across every repo. An unverifiable claim does not count.")
    if fsf and fsf.get("criteria"):
        deck.table("Proof of standing (live)", ["Criterion", "Status", "Verify yourself"],
                   [[c["name"], "PASS" if c["pass"] else "FAIL", c["verify"]] for c in fsf["criteria"]],
                   col_widths=[2, 1, 3])
    buckets = (cal["score"]["buckets"] if cal and cal.get("score") else []) or []
    if buckets:
        deck.chart("Calibration — predicted vs actual",
                   [b["range"] for b in buckets],
                   {"avg predicted": [b["pred"] for b in buckets],
                    "actual frequency": [b["actual"] for b in buckets]},
                   kind="bar",
                   notes="Honest-negative by design: the record is published losses and all, Nevada-excluded.")
    deck.table("Public ecosystem", ["Repository", "What it is"],
               [[n, d] for n, d in CAPSTONES], col_widths=[1, 2])
    deck.bullets("Verify it yourself", [
        "fsf proof   — scores the repo 0–5 against the Standard",
        "fsf verify  — audit-chain + DB integrity, no daemon needed",
        "calibration-log verify --track yggdrasil — chain + auto-suspect + staleness",
        ("Don't trust it — re-run it.", 0),
    ], notes="The whole point: hand a skeptic the commands, not a slide.")
    OUT.mkdir(parents=True, exist_ok=True)
    return deck.save(OUT / "capability_brief.pptx")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--date", default="(live)", help="stamp to print on the artifacts")
    args = ap.parse_args(argv)
    data = gather()
    src = []
    src.append("fsf proof: " + ("live" if data["fsf"] else "n/a"))
    src.append("calibration: " + ("live" if data["cal"] else "n/a"))
    print("sources →", " · ".join(src))
    xlsx = build_workbook(data, args.date)
    pptx = build_deck(data, args.date)
    print(f"workbook → {xlsx}")
    print(f"deck     → {pptx}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
