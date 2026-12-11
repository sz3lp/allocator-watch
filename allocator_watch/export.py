"""Plain institutional Excel register and 1-page PDF IC brief generation."""

from __future__ import annotations

from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

from .models import AdminPositionRecord, ManagerLetterClaim, ReconciliationFinding

_THIN_BORDER = Border(
    left=Side(style="thin", color="D0D7DE"),
    right=Side(style="thin", color="D0D7DE"),
    top=Side(style="thin", color="D0D7DE"),
    bottom=Side(style="thin", color="D0D7DE"),
)
_HEADER_FILL = PatternFill("solid", fgColor="1E293B")
_ALERT_FILLS = {
    "VARIANCE": PatternFill("solid", fgColor="FEF3C7"),
    "FLAG": PatternFill("solid", fgColor="FEE2E2"),
    "STALE": PatternFill("solid", fgColor="E2E8F0"),
    "PASS": PatternFill("solid", fgColor="DCFCE7"),
}


def _autofit_columns(ws) -> None:
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val = str(cell.value or "")
            longest_line = max((len(line) for line in val.splitlines()), default=0)
            max_len = max(max_len, longest_line)
        ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 52)


def export_reconciliation_xlsx(
    out_path: Path,
    admin_records: list[AdminPositionRecord],
    claims: list[ManagerLetterClaim],
    findings: list[ReconciliationFinding],
    target_as_of: str,
) -> Path:
    """Write multi-tab institutional reconciliation workbook with exact citations."""
    wb = openpyxl.Workbook()

    # Tab 1: Executive Summary
    ws_sum = wb.active
    ws_sum.title = "Summary"
    ws_sum["A1"] = "Quarterly Manager Watch & Cross-System Reconciliation (SAMPLE DATA)"
    ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color="0F172A")
    ws_sum["A2"] = f"Target Period End: {target_as_of}  |  Generated deterministically from custodian schedule + GP PDFs"
    ws_sum["A2"].font = Font(name="Calibri", size=10, italic=True, color="475569")

    exceptions = [f for f in findings if f.severity != "PASS"]
    total_nav = sum(r.nav_usd for r in admin_records)
    total_unfunded = sum(r.unfunded_usd for r in admin_records)

    metrics = [
        ("Managers Screened", len(admin_records)),
        ("Total Custodian Ending NAV", total_nav),
        ("Total Unfunded Commitments", total_unfunded),
        ("Reconciliation Variances", sum(1 for f in findings if f.severity == "VARIANCE")),
        ("Governance / IPS Flags", sum(1 for f in findings if f.severity == "FLAG")),
        ("Stale / Missing Coverage", sum(1 for f in findings if f.severity == "STALE")),
        ("Checks Passing Within Tolerance", sum(1 for f in findings if f.severity == "PASS")),
    ]
    ws_sum["A4"] = "Metric"
    ws_sum["B4"] = "Value"
    for cell in (ws_sum["A4"], ws_sum["B4"]):
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = _HEADER_FILL
        cell.border = _THIN_BORDER

    for idx, (label, val) in enumerate(metrics, start=5):
        c1 = ws_sum.cell(row=idx, column=1, value=label)
        c2 = ws_sum.cell(row=idx, column=2, value=val)
        c1.font = Font(name="Calibri", size=10, bold=True)
        c2.font = Font(name="Calibri", size=10)
        if "NAV" in label or "Unfunded" in label:
            c2.number_format = "$#,##0"
        c1.border = _THIN_BORDER
        c2.border = _THIN_BORDER
    _autofit_columns(ws_sum)

    # Tab 2: Discrepancies & Audit Log
    ws_exc = wb.create_sheet("Exceptions_and_Checks")
    headers = [
        "Fund ID",
        "Manager / Fund",
        "Check",
        "Status",
        "Admin / Rule Value",
        "GP PDF Value",
        "Delta",
        "Finding Detail",
        "Exact Source Citations",
    ]
    for col_i, title in enumerate(headers, start=1):
        cell = ws_exc.cell(row=1, column=col_i, value=title)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = _HEADER_FILL
        cell.border = _THIN_BORDER
        cell.alignment = Alignment(horizontal="left", vertical="center")

    ordered = exceptions + [f for f in findings if f.severity == "PASS"]
    for row_i, f in enumerate(ordered, start=2):
        cite_str = "; ".join(c.format() for c in f.citations)
        row_vals = [
            f.fund_id,
            f.fund_name,
            f.check_type,
            f.severity,
            f.admin_value,
            f.gp_value,
            f.delta,
            f.summary,
            cite_str,
        ]
        for col_i, val in enumerate(row_vals, start=1):
            cell = ws_exc.cell(row=row_i, column=col_i, value=val)
            cell.font = Font(name="Calibri", size=10, bold=(col_i == 4))
            cell.border = _THIN_BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if col_i == 4:
                cell.fill = _ALERT_FILLS.get(f.severity, PatternFill())
    ws_exc.freeze_panes = "A2"
    _autofit_columns(ws_exc)

    # Tab 3: Position Register
    ws_reg = wb.create_sheet("Position_Register")
    claims_map = {c.fund_id: c for c in claims}
    reg_headers = [
        "Fund ID",
        "Manager / Fund",
        "Asset Class",
        "Admin As Of",
        "Admin NAV ($)",
        "Unfunded ($)",
        "Admin Net IRR (%)",
        "Admin TVPI",
        "GP Reported NAV ($)",
        "GP Net IRR (%)",
        "Top Holding",
        "Concentration (%)",
        "IPS Limit (%)",
        "Source Row",
    ]
    for col_i, title in enumerate(reg_headers, start=1):
        cell = ws_reg.cell(row=1, column=col_i, value=title)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = _HEADER_FILL
        cell.border = _THIN_BORDER

    for row_i, r in enumerate(admin_records, start=2):
        gp = claims_map.get(r.fund_id)
        vals = [
            r.fund_id,
            r.fund_name,
            r.asset_class,
            r.as_of_date,
            r.nav_usd,
            r.unfunded_usd,
            r.net_irr_pct / 100.0,
            r.tvpi,
            gp.reported_nav_usd if gp and gp.reported_nav_usd is not None else None,
            (gp.reported_net_irr_pct / 100.0) if gp and gp.reported_net_irr_pct is not None else None,
            r.top_holding_name,
            r.top_holding_pct / 100.0,
            r.ips_single_issuer_limit_pct / 100.0,
            r.source.format(),
        ]
        for col_i, val in enumerate(vals, start=1):
            cell = ws_reg.cell(row=row_i, column=col_i, value=val)
            cell.font = Font(name="Calibri", size=10)
            cell.border = _THIN_BORDER
            if col_i in (5, 6, 9) and val is not None:
                cell.number_format = "$#,##0"
            elif col_i in (7, 10, 12, 13) and val is not None:
                cell.number_format = "0.00%"
            elif col_i == 8 and val is not None:
                cell.number_format = '0.00"x"'
    ws_reg.freeze_panes = "A2"
    _autofit_columns(ws_reg)

    wb.save(out_path)
    return out_path


def export_ic_brief_pdf(
    out_path: Path,
    admin_records: list[AdminPositionRecord],
    findings: list[ReconciliationFinding],
    target_as_of: str,
) -> Path:
    """Render a plain 1-page Investment Committee Watch Brief PDF."""
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "BriefTitle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=13,
        leading=16,
        textColor=colors.HexColor("#0F172A"),
    )
    meta_style = ParagraphStyle(
        "BriefMeta",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8.5,
        leading=11,
        textColor=colors.HexColor("#475569"),
    )
    body_style = ParagraphStyle(
        "BriefBody",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=8.5,
        leading=11.5,
        textColor=colors.HexColor("#1E293B"),
    )
    cell_style = ParagraphStyle(
        "CellBody",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=7.8,
        leading=10,
        textColor=colors.HexColor("#1E293B"),
    )
    cell_bold = ParagraphStyle(
        "CellBold",
        parent=cell_style,
        fontName="Helvetica-Bold",
    )

    exceptions = [f for f in findings if f.severity != "PASS"]
    variances = sum(1 for f in exceptions if f.severity == "VARIANCE")
    flags = sum(1 for f in exceptions if f.severity == "FLAG")
    stale = sum(1 for f in exceptions if f.severity == "STALE")
    total_nav = sum(r.nav_usd for r in admin_records)

    doc = SimpleDocTemplate(
        str(out_path),
        pagesize=letter,
        leftMargin=0.55 * inch,
        rightMargin=0.55 * inch,
        topMargin=0.5 * inch,
        bottomMargin=0.45 * inch,
    )

    story = [
        Paragraph("Quarterly Manager Watch &amp; Reconciliation Brief (Sample Data)", title_style),
        Spacer(1, 3),
        Paragraph(
            f"Prepared by Luke Preble | Target Period End: {target_as_of} | Scope: Synthetic demo across {len(admin_records)} managers (${total_nav:,.0f} NAV)",
            meta_style,
        ),
        Spacer(1, 8),
        Paragraph(
            f"<b>Summary:</b> {len(exceptions)} items require review before Investment Committee circulation "
            f"({variances} numerical discrepancies across custodian and GP PDFs, {flags} IPS/governance triggers, "
            f"and {stale} stale reporting package). All figures below link directly to source rows and PDF pages.",
            body_style,
        ),
        Spacer(1, 10),
    ]

    table_data = [
        [
            Paragraph("<b>Fund</b>", cell_bold),
            Paragraph("<b>Check</b>", cell_bold),
            Paragraph("<b>Status</b>", cell_bold),
            Paragraph("<b>Finding &amp; Source Citations</b>", cell_bold),
        ]
    ]
    for f in exceptions:
        cites = "; ".join(c.format() for c in f.citations)
        detail = f"<b>{f.admin_value}</b> vs <b>{f.gp_value}</b> ({f.delta}) — {f.summary}<br/><font color='#475569'>Sources: {cites}</font>"
        table_data.append(
            [
                Paragraph(f"{f.fund_name}<br/><font color='#64748B'>{f.fund_id}</font>", cell_style),
                Paragraph(f.check_type, cell_style),
                Paragraph(f"<b>{f.severity}</b>", cell_style),
                Paragraph(detail, cell_style),
            ]
        )

    tbl = Table(table_data, colWidths=[1.45 * inch, 1.05 * inch, 0.72 * inch, 4.18 * inch], repeatRows=1)
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F1F5F9")),
                ("LINEABOVE", (0, 0), (-1, 0), 1, colors.HexColor("#0F172A")),
                ("LINEBELOW", (0, 0), (-1, 0), 1, colors.HexColor("#0F172A")),
                ("LINEBELOW", (0, 1), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("TOPPADDING", (0, 0), (-1, -1), 5),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
                ("LEFTPADDING", (0, 0), (-1, -1), 5),
                ("RIGHTPADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.append(tbl)
    story.append(Spacer(1, 10))
    story.append(
        Paragraph(
            "<b>Recommended Pre-IC Actions:</b> (1) Request bridge schedule from Northwind Credit IV explaining the +$700K NAV and +1.60% IRR delta vs. custodian statement; "
            "(2) Confirm key-person provision impact from Rainier Direct Lending III Senior Advisor transition and review IPS single-issuer exception with Pacific Growth Partners V; "
            "(3) Follow up with Soundview Buyout II for overdue Q3 2026 capital account statement.",
            body_style,
        )
    )

    doc.build(story)
    return out_path
