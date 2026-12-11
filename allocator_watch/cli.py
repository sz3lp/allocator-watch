"""CLI entrypoint for seeding demo data and running cross-system portfolio reconciliation."""

from __future__ import annotations

import argparse
from pathlib import Path

from .demo_seed import create_sample_dataset
from .export import export_ic_brief_pdf, export_reconciliation_xlsx
from .ingest import load_admin_schedule, parse_manager_letter
from .reconcile import reconcile_portfolio


def run_pipeline(input_dir: Path, output_dir: Path, target_as_of: str = "2026-09-30") -> dict[str, int]:
    output_dir.mkdir(parents=True, exist_ok=True)
    xlsx_files = sorted(input_dir.glob("*.xlsx"))
    if not xlsx_files:
        raise FileNotFoundError(f"No .xlsx custodian schedule found in {input_dir}")

    admin_records = load_admin_schedule(xlsx_files[0])
    claims = [parse_manager_letter(pdf) for pdf in sorted(input_dir.glob("*.pdf"))]
    findings = reconcile_portfolio(admin_records, claims, target_as_of=target_as_of)

    export_reconciliation_xlsx(
        output_dir / "Reconciliation_Register.xlsx",
        admin_records,
        claims,
        findings,
        target_as_of=target_as_of,
    )
    export_ic_brief_pdf(
        output_dir / "IC_Watch_Brief.pdf",
        admin_records,
        findings,
        target_as_of=target_as_of,
    )

    return {
        "managers": len(admin_records),
        "letters": len(claims),
        "checks": len(findings),
        "exceptions": sum(1 for f in findings if f.severity != "PASS"),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="allocator-watch")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_seed = sub.add_parser("seed", help="Generate synthetic demo custodian schedule + GP PDFs")
    p_seed.add_argument("--input-dir", type=Path, default=Path("demo_data"))

    p_run = sub.add_parser("run", help="Reconcile custodian schedule against GP PDF letters")
    p_run.add_argument("--input-dir", type=Path, default=Path("demo_data"))
    p_run.add_argument("--output-dir", type=Path, default=Path("out"))
    p_run.add_argument("--as-of", default="2026-09-30")

    args = parser.parse_args(argv)
    if args.cmd == "seed":
        path = create_sample_dataset(args.input_dir)
        print(f"Seeded sample dataset in {path}")
        return 0

    summary = run_pipeline(args.input_dir, args.output_dir, target_as_of=args.as_of)
    print(
        f"Processed {summary['managers']} managers, {summary['letters']} letters -> "
        f"{summary['checks']} checks ({summary['exceptions']} exceptions)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
