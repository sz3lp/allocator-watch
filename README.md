# allocator-watch

Source-grounded quarterly manager monitoring and cross-system reconciliation for institutional investment offices.

Investment teams routinely move figures by hand across custodian spreadsheets, administrator statements, and quarterly GP PDF letters before Investment Committee (IC) reviews. `allocator-watch` automates ingestion, enforces deterministic numerical and policy checks with row/page provenance, and outputs an Excel reconciliation register alongside a 1-page IC watch brief.

## Sample Output
Committed sample outputs from the included `demo_data/` packet:
- **1-Page IC Brief:** [`out/IC_Watch_Brief.pdf`](out/IC_Watch_Brief.pdf)
- **Multi-Tab Excel Register:** [`out/Reconciliation_Register.xlsx`](out/Reconciliation_Register.xlsx) (`Summary`, `Exceptions_and_Checks`, `Position_Register`)

![IC Watch Brief Preview](out/ic_watch_brief_preview.png)

## What It Checks
- **Ending NAV, Net IRR & TVPI Reconciliation:** Cross-checks administrator/custodian schedules (`.xlsx`) against reported figures inside quarterly manager letters (`.pdf`) and flags variances outside configured tolerance.
- **IPS Concentration Limits:** Flags single-issuer exposures exceeding Investment Policy Statement caps.
- **Governance & Key-Person Signals:** Extracts key-person transitions, liquidity gates, side-pocket, and extension disclosures with exact PDF page/line citations.
- **Statement Freshness:** Flags stale administrator marks and missing current-quarter GP packages instead of silently carrying forward outdated figures.

## Quick Start

`demo_data/` is already included in this repo, so you can run the reconciliation immediately:

```bash
pip install -e .
allocator-watch run --input-dir demo_data --output-dir out --as-of 2026-09-30
pytest -v
```

To regenerate the synthetic sample inputs from scratch:

```bash
allocator-watch seed --input-dir demo_data
```

*Note: Included `demo_data/` files are synthetic sample records created to demonstrate multi-system variance detection and citation traceability.*
