# The Standard

This repository is held to the same measurable, independently-verifiable bar as the
rest of the work — the canonical Standard:
**[StellarRequiem/Forest-Soul-Forge/STANDARD.md](https://github.com/StellarRequiem/Forest-Soul-Forge/blob/main/STANDARD.md)**.

How office-kit meets it — each line checkable:

- **Tested** — every helper has a unit test that *generates a file and re-opens it*
  to confirm the content; CI runs the suite on 3.11–3.13. *Verify:
  `pip install -e ".[dev]" && pytest`.*
- **Verified** — every generator has a matching reader (`read_table`, `read_deck`),
  so a produced artifact is independently re-checkable, not trusted. The demo's
  figures each trace to a re-runnable command (`fsf proof`, `calibration-log verify`).
- **Audited** — N/A at the library layer (no persistent ledger of its own); the
  artifacts it produces carry their provenance in the data they cite.
- **Calibrated** — N/A (no predictive claim).
- **Honest gaps** — the demo labels an unreachable data source `n/a` rather than
  fabricating a value; stated, not hidden.

Maintained pseudonymously (**StellarRequiem**); real-world identity firewalled.
