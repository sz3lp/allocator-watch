"""Deterministic reconciliation checks across custodian data and manager PDFs."""

from __future__ import annotations

from datetime import date

from .models import AdminPositionRecord, ManagerLetterClaim, ReconciliationFinding


def _days_between(older_iso: str, target_iso: str) -> int:
    return (date.fromisoformat(target_iso) - date.fromisoformat(older_iso)).days


def reconcile_portfolio(
    admin_records: list[AdminPositionRecord],
    gp_claims: list[ManagerLetterClaim],
    target_as_of: str = "2026-09-30",
    stale_after_days: int = 45,
    nav_tolerance_pct: float = 0.005,
    nav_tolerance_min_usd: float = 50_000.0,
    irr_tolerance_bps: float = 0.25,
    tvpi_tolerance_x: float = 0.03,
) -> list[ReconciliationFinding]:
    """Compare normalized administrator schedules against GP letter claims."""
    claims_by_id = {c.fund_id: c for c in gp_claims}
    findings: list[ReconciliationFinding] = []

    for rec in admin_records:
        claim = claims_by_id.get(rec.fund_id)

        # 1. Statement freshness & coverage check
        lag_days = _days_between(rec.as_of_date, target_as_of)
        if lag_days > stale_after_days or claim is None:
            reason = (
                f"Admin position is {lag_days} days behind {target_as_of} target"
                if lag_days > stale_after_days
                else "No current-quarter GP letter matched"
            )
            if claim is None and lag_days > stale_after_days:
                reason = f"Admin mark dated {rec.as_of_date} ({lag_days}d lag) and current GP letter missing"
            findings.append(
                ReconciliationFinding(
                    fund_id=rec.fund_id,
                    fund_name=rec.fund_name,
                    check_type="Statement Freshness",
                    severity="STALE",
                    admin_value=rec.as_of_date,
                    gp_value=claim.as_of_date if claim else "Missing",
                    delta=f"{lag_days}d lag",
                    summary=reason,
                    citations=[rec.source] + ([claim.nav_source] if claim and claim.nav_source else []),
                )
            )
        else:
            # 2. Ending NAV cross-check
            if claim.reported_nav_usd is not None:
                diff_usd = claim.reported_nav_usd - rec.nav_usd
                tol = max(nav_tolerance_min_usd, rec.nav_usd * nav_tolerance_pct)
                severity = "VARIANCE" if abs(diff_usd) > tol else "PASS"
                pct_diff = (diff_usd / rec.nav_usd * 100.0) if rec.nav_usd else 0.0
                findings.append(
                    ReconciliationFinding(
                        fund_id=rec.fund_id,
                        fund_name=rec.fund_name,
                        check_type="Ending NAV",
                        severity=severity,
                        admin_value=f"${rec.nav_usd:,.0f}",
                        gp_value=f"${claim.reported_nav_usd:,.0f}",
                        delta=f"{diff_usd:+,.0f} ({pct_diff:+.2f}%)",
                        summary=(
                            f"GP letter NAV exceeds admin mark by ${diff_usd:,.0f}; verify pending valuation/fee lag"
                            if severity == "VARIANCE" and diff_usd > 0
                            else f"GP letter NAV trails admin mark by ${abs(diff_usd):,.0f}; verify timing"
                            if severity == "VARIANCE"
                            else "Custodian and GP ending NAV agree within tolerance"
                        ),
                        citations=[c for c in (rec.source, claim.nav_source) if c is not None],
                    )
                )

            # 3. Net IRR cross-check
            if claim.reported_net_irr_pct is not None:
                irr_diff = claim.reported_net_irr_pct - rec.net_irr_pct
                severity = "VARIANCE" if abs(irr_diff) > irr_tolerance_bps else "PASS"
                findings.append(
                    ReconciliationFinding(
                        fund_id=rec.fund_id,
                        fund_name=rec.fund_name,
                        check_type="Net IRR",
                        severity=severity,
                        admin_value=f"{rec.net_irr_pct:.2f}%",
                        gp_value=f"{claim.reported_net_irr_pct:.2f}%",
                        delta=f"{irr_diff:+.2f}%",
                        summary=(
                            f"Reported Net IRR differs by {irr_diff:+.2f} percentage points"
                            if severity == "VARIANCE"
                            else "Net IRR matches administrator calculation"
                        ),
                        citations=[c for c in (rec.source, claim.irr_source) if c is not None],
                    )
                )

            # 4. TVPI cross-check
            if claim.reported_tvpi is not None:
                tvpi_diff = round(claim.reported_tvpi - rec.tvpi, 4)
                severity = "VARIANCE" if abs(tvpi_diff) > tvpi_tolerance_x else "PASS"
                findings.append(
                    ReconciliationFinding(
                        fund_id=rec.fund_id,
                        fund_name=rec.fund_name,
                        check_type="TVPI Multiple",
                        severity=severity,
                        admin_value=f"{rec.tvpi:.2f}x",
                        gp_value=f"{claim.reported_tvpi:.2f}x",
                        delta=f"{tvpi_diff:+.2f}x",
                        summary=(
                            f"TVPI differs by {tvpi_diff:+.2f}x"
                            if severity == "VARIANCE"
                            else "TVPI matches administrator schedule"
                        ),
                        citations=[c for c in (rec.source, claim.tvpi_source) if c is not None],
                    )
                )

        # 5. Investment Policy Statement single-issuer concentration limit
        if rec.top_holding_pct > rec.ips_single_issuer_limit_pct:
            excess = rec.top_holding_pct - rec.ips_single_issuer_limit_pct
            findings.append(
                ReconciliationFinding(
                    fund_id=rec.fund_id,
                    fund_name=rec.fund_name,
                    check_type="IPS Concentration Limit",
                    severity="FLAG",
                    admin_value=f"{rec.top_holding_name}: {rec.top_holding_pct:.1f}%",
                    gp_value=f"Limit {rec.ips_single_issuer_limit_pct:.1f}%",
                    delta=f"+{excess:.1f}%",
                    summary=f"Single-issuer holding ({rec.top_holding_name}) exceeds IPS cap of {rec.ips_single_issuer_limit_pct:.1f}%",
                    citations=[rec.source],
                )
            )

        # 6. Governance / key-person clauses surfaced from GP PDF text
        if claim and claim.governance_notes:
            for note_text, src in claim.governance_notes:
                findings.append(
                    ReconciliationFinding(
                        fund_id=rec.fund_id,
                        fund_name=rec.fund_name,
                        check_type="Governance / Key-Person",
                        severity="FLAG",
                        admin_value="Review Required",
                        gp_value="Disclosed in PDF",
                        delta="Text Trigger",
                        summary=note_text,
                        citations=[src],
                    )
                )

    return findings
