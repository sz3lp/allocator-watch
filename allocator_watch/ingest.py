"""Deterministic ingestion for custodian Excel schedules and GP letter PDFs."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Iterable

import openpyxl
import pdfplumber

from .models import AdminPositionRecord, ManagerLetterClaim, SourceRef

_NAV_PATTERNS = [
    re.compile(r"(?:Ending\s+NAV|Net\s+Asset\s+Value|LP\s+Ending\s+Capital)[:\s]+\$([\d,]+(?:\.\d+)?)\s*(M|million)?", re.I),
]
_IRR_PATTERNS = [
    re.compile(r"(?:Net\s+IRR|Since[- ]Inception\s+Net\s+IRR)[:\s]+([-+]?\d+(?:\.\d+)?)\s*%", re.I),
]
_TVPI_PATTERNS = [
    re.compile(r"(?:Net\s+TVPI|TVPI)[:\s]+(\d+(?:\.\d+)?)\s*x", re.I),
]
_FUND_ID_RE = re.compile(r"(?:Fund\s*ID|Portfolio\s*ID)[:\s]+([A-Z0-9_-]+)", re.I)
_QUARTER_RE = re.compile(r"(Q[1-4]\s+20\d{2})", re.I)
_AS_OF_RE = re.compile(r"(?:As\s+of|Period\s+Ending)[:\s]+(\d{4}-\d{2}-\d{2})", re.I)

_GOVERNANCE_KEYWORDS = (
    "key person",
    "key-person",
    "transitioned",
    "senior advisor",
    "stepped down",
    "departure",
    "departed",
    "gate",
    "gated",
    "side pocket",
    "extension",
    "breach",
    "suspension",
)


def _parse_money(number_str: str, unit: str | None) -> float:
    value = float(number_str.replace(",", ""))
    if unit and unit.lower() in ("m", "million"):
        value *= 1_000_000.0
    return value


def load_admin_schedule(xlsx_path: Path, sheet_name: str = "Holdings") -> list[AdminPositionRecord]:
    """Read normalized administrator/custodian positions with exact Excel row provenance."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    headers = [str(h).strip() if h is not None else "" for h in rows[0]]
    col_idx = {name: i for i, name in enumerate(headers)}
    required = {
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
    }
    missing = required - set(col_idx)
    if missing:
        raise ValueError(f"Admin schedule missing required columns: {sorted(missing)}")

    records: list[AdminPositionRecord] = []
    for excel_row, row in enumerate(rows[1:], start=2):
        if row is None or all(cell is None for cell in row):
            continue
        fund_id = str(row[col_idx["fund_id"]]).strip()
        records.append(
            AdminPositionRecord(
                fund_id=fund_id,
                fund_name=str(row[col_idx["fund_name"]]).strip(),
                asset_class=str(row[col_idx["asset_class"]]).strip(),
                as_of_date=str(row[col_idx["as_of_date"]]).strip()[:10],
                nav_usd=float(row[col_idx["nav_usd"]]),
                unfunded_usd=float(row[col_idx["unfunded_usd"]]),
                net_irr_pct=float(row[col_idx["net_irr_pct"]]),
                tvpi=float(row[col_idx["tvpi"]]),
                dpi=float(row[col_idx["dpi"]]),
                top_holding_name=str(row[col_idx["top_holding_name"]]).strip(),
                top_holding_pct=float(row[col_idx["top_holding_pct"]]),
                ips_single_issuer_limit_pct=float(row[col_idx["ips_single_issuer_limit_pct"]]),
                source=SourceRef(
                    file=xlsx_path.name,
                    location=f"{ws.title}!Row {excel_row}",
                    excerpt=f"NAV=${float(row[col_idx['nav_usd']]):,.0f}, IRR={float(row[col_idx['net_irr_pct']]):.2f}%",
                ),
            )
        )
    return records


def _extract_first(
    patterns: Iterable[re.Pattern[str]],
    lines: list[tuple[int, int, str]],
    filename: str,
) -> tuple[re.Match[str] | None, SourceRef | None]:
    for page_num, line_num, text in lines:
        for pat in patterns:
            match = pat.search(text)
            if match:
                return match, SourceRef(
                    file=filename,
                    location=f"p.{page_num}, line {line_num}",
                    excerpt=text.strip(),
                )
    return None, None


def parse_manager_letter(pdf_path: Path) -> ManagerLetterClaim:
    """Extract key fund metrics and governance signals from a GP letter PDF with page/line citations."""
    lines: list[tuple[int, int, str]] = []
    with pdfplumber.open(pdf_path) as pdf:
        for page_idx, page in enumerate(pdf.pages, start=1):
            raw_text = page.extract_text() or ""
            for line_idx, line in enumerate(raw_text.splitlines(), start=1):
                cleaned = line.strip()
                if cleaned:
                    lines.append((page_idx, line_idx, cleaned))

    if not lines:
        raise ValueError(f"No extractable text found in {pdf_path}")

    full_text = "\n".join(text for _, _, text in lines)
    fund_id_m = _FUND_ID_RE.search(full_text)
    quarter_m = _QUARTER_RE.search(full_text)
    as_of_m = _AS_OF_RE.search(full_text)

    fund_id = fund_id_m.group(1).strip() if fund_id_m else pdf_path.stem
    quarter = quarter_m.group(1).strip() if quarter_m else "Unknown"
    as_of_date = as_of_m.group(1).strip() if as_of_m else ""
    fund_name = lines[0][2]

    nav_m, nav_src = _extract_first(_NAV_PATTERNS, lines, pdf_path.name)
    irr_m, irr_src = _extract_first(_IRR_PATTERNS, lines, pdf_path.name)
    tvpi_m, tvpi_src = _extract_first(_TVPI_PATTERNS, lines, pdf_path.name)

    governance_notes: list[tuple[str, SourceRef]] = []
    seen_excerpts: set[str] = set()
    for page_num, line_num, text in lines:
        lower = text.lower()
        if any(kw in lower for kw in _GOVERNANCE_KEYWORDS):
            if text not in seen_excerpts:
                seen_excerpts.add(text)
                governance_notes.append(
                    (
                        text,
                        SourceRef(
                            file=pdf_path.name,
                            location=f"p.{page_num}, line {line_num}",
                            excerpt=text,
                        ),
                    )
                )

    return ManagerLetterClaim(
        fund_id=fund_id,
        fund_name=fund_name,
        quarter=quarter,
        as_of_date=as_of_date,
        reported_nav_usd=_parse_money(nav_m.group(1), nav_m.group(2)) if nav_m else None,
        reported_net_irr_pct=float(irr_m.group(1)) if irr_m else None,
        reported_tvpi=float(tvpi_m.group(1)) if tvpi_m else None,
        governance_notes=governance_notes,
        nav_source=nav_src,
        irr_source=irr_src,
        tvpi_source=tvpi_src,
    )
