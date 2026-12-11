"""End-to-end tests for ingestion provenance, reconciliation rules, and exports."""

from __future__ import annotations

from pathlib import Path

import openpyxl

from allocator_watch.cli import run_pipeline
from allocator_watch.demo_seed import create_sample_dataset
from allocator_watch.ingest import load_admin_schedule, parse_manager_letter
from allocator_watch.reconcile import reconcile_portfolio


def test_sample_pipeline_catches_all_institutional_exceptions(tmp_path: Path) -> None:
    input_dir = tmp_path / "inputs"
    output_dir = tmp_path / "outputs"
    create_sample_dataset(input_dir)

    summary = run_pipeline(input_dir, output_dir, target_as_of="2026-09-30")
    assert summary["managers"] == 4
    assert summary["letters"] == 3
    assert summary["exceptions"] == 5

    xlsx_out = output_dir / "Reconciliation_Register.xlsx"
    pdf_out = output_dir / "IC_Watch_Brief.pdf"
    assert xlsx_out.is_file()
    assert pdf_out.is_file() and pdf_out.stat().st_size > 1500

    wb = openpyxl.load_workbook(xlsx_out, data_only=True)
    assert set(wb.sheetnames) == {"Summary", "Exceptions_and_Checks", "Position_Register"}
    rows = list(wb["Exceptions_and_Checks"].iter_rows(values_only=True))
    statuses = {(r[0], r[2], r[3]) for r in rows[1:]}

    assert ("FUND-101", "Ending NAV", "VARIANCE") in statuses
    assert ("FUND-101", "Net IRR", "VARIANCE") in statuses
    assert ("FUND-102", "IPS Concentration Limit", "FLAG") in statuses
    assert ("FUND-103", "Governance / Key-Person", "FLAG") in statuses
    assert ("FUND-104", "Statement Freshness", "STALE") in statuses
    assert ("FUND-102", "Ending NAV", "PASS") in statuses


def test_source_citations_preserve_excel_row_and_pdf_line(tmp_path: Path) -> None:
    input_dir = tmp_path / "inputs"
    create_sample_dataset(input_dir)

    admin = load_admin_schedule(input_dir / "custodian_schedule_q3_2026.xlsx")
    claims = [parse_manager_letter(p) for p in sorted(input_dir.glob("*.pdf"))]
    findings = reconcile_portfolio(admin, claims, target_as_of="2026-09-30")

    nav_var = next(f for f in findings if f.fund_id == "FUND-101" and f.check_type == "Ending NAV")
    cites = [c.format() for c in nav_var.citations]
    assert any("Holdings!Row 2" in c for c in cites)
    assert any("Northwind_Credit_IV_Q3_2026_Letter.pdf (p.1," in c for c in cites)
