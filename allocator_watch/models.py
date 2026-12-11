"""Structured data models for holdings, manager updates, and reconciliation findings."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal

Severity = Literal["PASS", "VARIANCE", "FLAG", "STALE"]


@dataclass(frozen=True)
class SourceRef:
    """Exact origin of an extracted figure or clause for IC auditability."""

    file: str
    location: str
    excerpt: str = ""

    def format(self) -> str:
        return f"{self.file} ({self.location})"


@dataclass
class AdminPositionRecord:
    """Normalized record from the Fund Administrator / Custodian schedule."""

    fund_id: str
    fund_name: str
    asset_class: str
    as_of_date: str
    nav_usd: float
    unfunded_usd: float
    net_irr_pct: float
    tvpi: float
    dpi: float
    top_holding_name: str
    top_holding_pct: float
    ips_single_issuer_limit_pct: float
    source: SourceRef


@dataclass
class ManagerLetterClaim:
    """Extracted quantitative and governance signals from a GP quarterly PDF letter."""

    fund_id: str
    fund_name: str
    quarter: str
    as_of_date: str
    reported_nav_usd: float | None
    reported_net_irr_pct: float | None
    reported_tvpi: float | None
    governance_notes: list[tuple[str, SourceRef]] = field(default_factory=list)
    nav_source: SourceRef | None = None
    irr_source: SourceRef | None = None
    tvpi_source: SourceRef | None = None


@dataclass
class ReconciliationFinding:
    """Single deterministic check result linking administrator data and GP PDF claims."""

    fund_id: str
    fund_name: str
    check_type: str
    severity: Severity
    admin_value: str
    gp_value: str
    delta: str
    summary: str
    citations: list[SourceRef] = field(default_factory=list)
