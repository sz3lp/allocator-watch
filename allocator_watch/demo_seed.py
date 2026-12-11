"""Generate synthetic sample institutional inputs (custodian XLSX + GP PDF letters)."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas


def _write_letter_pdf(path: Path, lines: list[str]) -> None:
    c = canvas.Canvas(str(path), pagesize=letter)
    width, height = letter
    y = height - 60
    for idx, line in enumerate(lines):
        if idx == 0:
            c.setFont("Helvetica-Bold", 13)
        else:
            c.setFont("Helvetica", 10)
        c.drawString(54, y, line)
        y -= 16 if line else 10
        if y < 60:
            c.showPage()
            y = height - 60
    c.save()


def create_sample_dataset(input_dir: Path) -> Path:
    """Create a realistic synthetic endowment portfolio packet with planted real-world edge cases."""
    input_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = input_dir / "custodian_schedule_q3_2026.xlsx"

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Holdings"
    ws.append(
        [
            "fund_id",
            "fund_name",
            "asset_class",
            "as_of_date",
            "nav_usd",
            "unfunded_usd",
            "net_irr_pct",
            "tvpi",
            "dpi",
            "top_holding_name",
            "top_holding_pct",
            "ips_single_issuer_limit_pct",
        ]
    )
    ws.append(["FUND-101", "Northwind Credit IV", "Private Credit", "2026-09-30", 23_900_000, 6_100_000, 13.20, 1.38, 0.42, "Cascade Logistics Senior Note", 7.4, 10.0])
    ws.append(["FUND-102", "Pacific Growth Partners V", "Growth Equity", "2026-09-30", 18_500_000, 3_500_000, 16.40, 1.62, 0.31, "Veridian Cloud Systems", 11.4, 10.0])
    ws.append(["FUND-103", "Rainier Direct Lending III", "Private Credit", "2026-09-30", 14_200_000, 2_000_000, 10.80, 1.24, 0.55, "Olympic Cold Storage Term Loan", 5.8, 10.0])
    ws.append(["FUND-104", "Soundview Buyout II", "Buyout", "2026-06-30", 11_750_000, 4_250_000, 14.10, 1.49, 0.61, "Harbor Precision Mfg", 6.2, 10.0])
    wb.save(xlsx_path)

    # Letter 1: Variance in Ending NAV ($24.6M vs Admin $23.9M) & Net IRR (14.80% vs Admin 13.20%)
    _write_letter_pdf(
        input_dir / "Northwind_Credit_IV_Q3_2026_Letter.pdf",
        [
            "Northwind Credit IV - Quarterly Partner Letter (SYNTHETIC DEMO)",
            "Fund ID: FUND-101",
            "Reporting Quarter: Q3 2026",
            "As of: 2026-09-30",
            "",
            "Dear Limited Partners,",
            "We are pleased to share our Q3 2026 performance update for Northwind Credit IV.",
            "Portfolio credit fundamentals remained steady across our 28 middle-market borrowers.",
            "Ending NAV: $24,600,000",
            "Net IRR: 14.80%",
            "Net TVPI: 1.41x",
            "Note: Figures above reflect GP preliminary gross-up prior to Q3 incentive fee accrual.",
        ],
    )

    # Letter 2: Clean numbers matching admin, but admin row breaches 10% IPS concentration limit (11.4%)
    _write_letter_pdf(
        input_dir / "Pacific_Growth_V_Q3_2026_Letter.pdf",
        [
            "Pacific Growth Partners V - Q3 2026 Investor Update (SYNTHETIC DEMO)",
            "Fund ID: FUND-102",
            "Reporting Quarter: Q3 2026",
            "As of: 2026-09-30",
            "",
            "Executive Summary:",
            "Revenue growth across core enterprise holdings accelerated during the third quarter.",
            "Ending NAV: $18,500,000",
            "Net IRR: 16.40%",
            "Net TVPI: 1.62x",
            "Top position Veridian Cloud Systems appreciated following Series D secondary pricing.",
        ],
    )

    # Letter 3: Clean numbers, but governance key-person note inside text
    _write_letter_pdf(
        input_dir / "Rainier_Direct_Lending_III_Q3_2026_Letter.pdf",
        [
            "Rainier Direct Lending III - Q3 2026 Partner Update (SYNTHETIC DEMO)",
            "Fund ID: FUND-103",
            "Reporting Quarter: Q3 2026",
            "As of: 2026-09-30",
            "",
            "Performance Overview:",
            "Floating-rate senior secured coupons supported consistent quarterly distributions.",
            "Ending NAV: $14,200,000",
            "Net IRR: 10.80%",
            "Net TVPI: 1.24x",
            "Team Update: Co-Head of Credit M. Vance transitioned to Senior Advisor in August; key-person notice distributed separately.",
        ],
    )

    # Intentionally omit Q3 letter for FUND-104 (Soundview Buyout II) so STALE / missing coverage fires.
    return input_dir
