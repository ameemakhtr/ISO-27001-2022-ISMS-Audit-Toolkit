#!/usr/bin/env python3
"""Generate a sanitized ISO/IEC 27001:2022 ISMS Audit & Risk Register Excel template.

Creates an 8-sheet Excel workbook containing:
- Executive_Summary (live COUNTIF/COUNTIFS dashboard)
- Asset_Register (CIA triad scoring with fictional demo rows)
- Risk_Register (Clause 6.1.2/6.1.3 Likelihood x Impact & Treatment Plan)
- Statement_of_Applicability (all 93 Annex A controls)
- Four domain checklist sheets (A5_Organizational, A6_People, A7_Physical, A8_Technological)
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Dict, List, Tuple

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


REPO_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_CATALOG = REPO_ROOT / "data" / "annex_a_controls.json"
DEFAULT_OUTPUT = REPO_ROOT / "templates" / "ISO_27001_2022_Audit_Toolkit_Template.xlsx"

DOMAIN_SHEETS: List[Tuple[str, str, str]] = [
    ("org_controls", "A5_Organizational", "A.5 Organizational Controls (37)"),
    ("people_controls", "A6_People", "A.6 People Controls (8)"),
    ("physical_controls", "A7_Physical", "A.7 Physical Controls (14)"),
    ("tech_controls", "A8_Technological", "A.8 Technological Controls (34)"),
]

HEADER_FILL = PatternFill("solid", fgColor="142D5A")
SUBHEADER_FILL = PatternFill("solid", fgColor="E9EFF7")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=13, bold=True, color="142D5A")
BOLD_FONT = Font(name="Calibri", size=10, bold=True)
BODY_FONT = Font(name="Calibri", size=10)
THIN_BORDER = Border(
    left=Side(style="thin", color="D0D7DE"),
    right=Side(style="thin", color="D0D7DE"),
    top=Side(style="thin", color="D0D7DE"),
    bottom=Side(style="thin", color="D0D7DE"),
)


def _style_header_row(ws, row_idx: int, headers: List[str], widths: List[int]) -> None:
    for col_idx, (title, width) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=title)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = width
    ws.row_dimensions[row_idx].height = 26


def _apply_body_style(ws, start_row: int, end_row: int, col_count: int) -> None:
    for r in range(start_row, end_row + 1):
        for c in range(1, col_count + 1):
            cell = ws.cell(row=r, column=c)
            if not cell.font or cell.font == Font():
                cell.font = BODY_FONT
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            cell.border = THIN_BORDER


def build_domain_sheet(
    wb: Workbook, sheet_name: str, banner: str, controls: List[Dict[str, str]]
) -> int:
    """Create a domain audit checklist sheet and return the last data row."""
    ws = wb.create_sheet(title=sheet_name)
    ws.views.sheetView[0].showGridLines = True
    ws["A1"] = f"ISO/IEC 27001:2022 — {banner} [TEMPLATE]"
    ws["A1"].font = TITLE_FONT
    ws.row_dimensions[1].height = 24

    headers = [
        "Control #",
        "Control Title",
        "Audit Question",
        "Status",
        "Evidence Artifact",
        "Control Owner",
        "Auditor Remarks",
    ]
    widths = [12, 34, 58, 18, 28, 20, 34]
    _style_header_row(ws, 2, headers, widths)

    for idx, ctrl in enumerate(controls, start=3):
        ws.cell(row=idx, column=1, value=ctrl["id"]).font = BOLD_FONT
        ws.cell(row=idx, column=2, value=ctrl["title"]).font = BODY_FONT
        ws.cell(row=idx, column=3, value=ctrl["question"]).font = BODY_FONT
        ws.cell(row=idx, column=4, value="Not Assessed").font = BODY_FONT
        ws.cell(row=idx, column=5, value="").font = BODY_FONT
        ws.cell(row=idx, column=6, value="").font = BODY_FONT
        ws.cell(row=idx, column=7, value="").font = BODY_FONT

    last_row = 2 + len(controls)
    _apply_body_style(ws, 3, last_row, len(headers))
    ws.freeze_panes = "A3"

    dv = DataValidation(
        type="list",
        formula1='"Implemented,Partial,Non-Conformity,Not Applicable,Not Assessed"',
        allow_blank=True,
    )
    ws.add_data_validation(dv)
    dv.add(f"D3:D{last_row}")
    return last_row


def build_asset_register(wb: Workbook) -> None:
    """Build CIA triad Asset Register with fictional Sample Corp example rows."""
    ws = wb.create_sheet(title="Asset_Register")
    ws["A1"] = "ISO/IEC 27001:2022 — Information Asset Register [SAMPLE TEMPLATE]"
    ws["A1"].font = TITLE_FONT

    headers = [
        "Asset ID",
        "Asset Name",
        "Category",
        "Asset Owner",
        "Confidentiality (1-3)",
        "Integrity (1-3)",
        "Availability (1-3)",
        "CIA Score",
        "Criticality Tier",
    ]
    widths = [12, 32, 18, 22, 18, 15, 16, 13, 18]
    _style_header_row(ws, 2, headers, widths)

    sample_assets = [
        ("AS-01", "Sample Identity Provider (SSO)", "Identity", "IT Security Team", 3, 3, 3),
        ("AS-02", "Sample Customer Database", "Data Store", "Data Engineering", 3, 3, 2),
        ("AS-03", "Sample Perimeter Firewall", "Network", "Network Ops", 2, 3, 3),
        ("AS-04", "Sample Corporate Laptops", "Endpoint", "IT Operations", 2, 2, 2),
    ]
    for idx, (aid, name, cat, owner, c_val, i_val, a_val) in enumerate(sample_assets, start=3):
        ws.cell(row=idx, column=1, value=aid).font = BOLD_FONT
        ws.cell(row=idx, column=2, value=name).font = BODY_FONT
        ws.cell(row=idx, column=3, value=cat).font = BODY_FONT
        ws.cell(row=idx, column=4, value=owner).font = BODY_FONT
        ws.cell(row=idx, column=5, value=c_val).font = BODY_FONT
        ws.cell(row=idx, column=6, value=i_val).font = BODY_FONT
        ws.cell(row=idx, column=7, value=a_val).font = BODY_FONT
        ws.cell(row=idx, column=8, value=f"=SUM(E{idx}:G{idx})").font = BOLD_FONT
        ws.cell(
            row=idx,
            column=9,
            value=f'=IF(H{idx}>=8,"Critical",IF(H{idx}>=6,"High",IF(H{idx}>=4,"Medium","Low")))',
        ).font = BOLD_FONT

    _apply_body_style(ws, 3, 2 + len(sample_assets), len(headers))
    ws.freeze_panes = "A3"


def build_risk_register(wb: Workbook) -> int:
    """Build Clause 6.1.2/6.1.3 Risk Register with formulas and sample rows."""
    ws = wb.create_sheet(title="Risk_Register")
    ws["A1"] = "ISO/IEC 27001:2022 — Risk Assessment & Treatment Register [SAMPLE TEMPLATE]"
    ws["A1"].font = TITLE_FONT

    headers = [
        "Risk ID",
        "Related Asset",
        "Threat Scenario",
        "Vulnerability / Gap",
        "Mapped Annex A",
        "Likelihood (1-5)",
        "Impact (1-5)",
        "Inherent Score",
        "Inherent Level",
        "Treatment Option",
        "Mitigation Plan",
        "Owner",
        "Residual L",
        "Residual I",
        "Residual Score",
        "Status",
    ]
    widths = [10, 24, 28, 30, 15, 15, 12, 14, 15, 16, 34, 18, 12, 12, 14, 14]
    _style_header_row(ws, 2, headers, widths)

    sample_risks = [
        (
            "R-01",
            "AS-01 Sample Identity Provider",
            "Credential stuffing / ATO",
            "MFA not enforced on admin roles",
            "A.8.5, A.5.17",
            4,
            5,
            "Mitigate",
            "Enforce phishing-resistant MFA and lockout thresholds",
            "IAM Lead",
            1,
            5,
            "In Progress",
        ),
        (
            "R-02",
            "AS-02 Sample Customer Database",
            "Unpatched RCE exploitation",
            "Ad-hoc vulnerability scanning cadence",
            "A.8.8",
            3,
            5,
            "Mitigate",
            "Implement monthly authenticated scans and 14-day SLA",
            "SecOps Lead",
            1,
            4,
            "Planned",
        ),
        (
            "R-03",
            "AS-03 Sample Perimeter Firewall",
            "Lateral movement on flat LAN",
            "Missing VLAN segmentation across dev/prod",
            "A.8.22, A.8.31",
            3,
            4,
            "Mitigate",
            "Enforce VLAN segregation and explicit deny-by-default ACLs",
            "Network Lead",
            1,
            3,
            "Open",
        ),
        (
            "R-04",
            "AS-04 Sample Corporate Laptops",
            "Phishing social engineering",
            "No annual security awareness program",
            "A.6.3",
            4,
            3,
            "Mitigate",
            "Roll out mandatory quarterly security awareness training",
            "GRC / HR",
            2,
            3,
            "Planned",
        ),
    ]

    for idx, row in enumerate(sample_risks, start=3):
        rid, asset, threat, vuln, ctrl, lik, imp, treat, plan, owner, r_lik, r_imp, status = row
        ws.cell(row=idx, column=1, value=rid).font = BOLD_FONT
        ws.cell(row=idx, column=2, value=asset).font = BODY_FONT
        ws.cell(row=idx, column=3, value=threat).font = BODY_FONT
        ws.cell(row=idx, column=4, value=vuln).font = BODY_FONT
        ws.cell(row=idx, column=5, value=ctrl).font = BODY_FONT
        ws.cell(row=idx, column=6, value=lik).font = BODY_FONT
        ws.cell(row=idx, column=7, value=imp).font = BODY_FONT
        ws.cell(row=idx, column=8, value=f"=F{idx}*G{idx}").font = BOLD_FONT
        ws.cell(
            row=idx,
            column=9,
            value=f'=IF(H{idx}>=15,"Critical",IF(H{idx}>=10,"High",IF(H{idx}>=5,"Medium","Low")))',
        ).font = BOLD_FONT
        ws.cell(row=idx, column=10, value=treat).font = BODY_FONT
        ws.cell(row=idx, column=11, value=plan).font = BODY_FONT
        ws.cell(row=idx, column=12, value=owner).font = BODY_FONT
        ws.cell(row=idx, column=13, value=r_lik).font = BODY_FONT
        ws.cell(row=idx, column=14, value=r_imp).font = BODY_FONT
        ws.cell(row=idx, column=15, value=f"=M{idx}*N{idx}").font = BOLD_FONT
        ws.cell(row=idx, column=16, value=status).font = BODY_FONT

    last_row = 2 + len(sample_risks)
    _apply_body_style(ws, 3, last_row, len(headers))
    ws.freeze_panes = "A3"
    return last_row


def build_soa_sheet(wb: Workbook, catalog: Dict[str, List[Dict[str, str]]]) -> None:
    """Build Statement of Applicability linked to the four Annex A checklist sheets."""
    ws = wb.create_sheet(title="Statement_of_Applicability")
    ws["A1"] = "ISO/IEC 27001:2022 — Statement of Applicability (93 Controls) [TEMPLATE]"
    ws["A1"].font = TITLE_FONT

    headers = [
        "Control #",
        "Domain",
        "Control Title",
        "Applicable",
        "Justification / Scope Note",
        "Implementation Status",
    ]
    widths = [12, 22, 42, 14, 42, 22]
    _style_header_row(ws, 2, headers, widths)

    row_idx = 3
    for key, sheet_name, domain_label in DOMAIN_SHEETS:
        for ctrl_offset, ctrl in enumerate(catalog[key], start=3):
            ws.cell(row=row_idx, column=1, value=ctrl["id"]).font = BOLD_FONT
            ws.cell(row=row_idx, column=2, value=domain_label).font = BODY_FONT
            ws.cell(row=row_idx, column=3, value=ctrl["title"]).font = BODY_FONT
            ws.cell(row=row_idx, column=4, value="Yes").font = BODY_FONT
            ws.cell(row=row_idx, column=5, value="In ISMS scope — evaluate applicability").font = BODY_FONT
            ws.cell(row=row_idx, column=6, value=f"={sheet_name}!D{ctrl_offset}").font = BODY_FONT
            row_idx += 1

    _apply_body_style(ws, 3, row_idx - 1, len(headers))
    ws.freeze_panes = "A3"


def build_executive_summary(
    wb: Workbook, domain_bounds: Dict[str, int], risk_last_row: int
) -> None:
    """Build Executive_Summary first tab aggregating Annex A and Risk Register KPIs."""
    ws = wb.active
    ws.title = "Executive_Summary"
    ws["A1"] = "ISO/IEC 27001:2022 ISMS Audit & Risk Governance Dashboard [TEMPLATE]"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "All sample asset/risk rows are fictional demo placeholders. Populate domain tabs to compute readiness."
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="57606A")

    headers = [
        "Annex A Domain",
        "Total Controls",
        "Implemented",
        "Partial",
        "Non-Conformity",
        "Not Applicable",
        "Not Assessed",
        "Compliance %",
    ]
    widths = [32, 15, 14, 12, 16, 15, 14, 15]
    _style_header_row(ws, 4, headers, widths)

    for idx, (_, sheet_name, domain_label) in enumerate(DOMAIN_SHEETS, start=5):
        end_row = domain_bounds[sheet_name]
        rng = f"{sheet_name}!$D$3:$D${end_row}"
        ws.cell(row=idx, column=1, value=domain_label).font = BOLD_FONT
        ws.cell(row=idx, column=2, value=f"=COUNTA({sheet_name}!A3:A{end_row})").font = BODY_FONT
        ws.cell(row=idx, column=3, value=f'=COUNTIF({rng},"Implemented")').font = BODY_FONT
        ws.cell(row=idx, column=4, value=f'=COUNTIF({rng},"Partial")').font = BODY_FONT
        ws.cell(row=idx, column=5, value=f'=COUNTIF({rng},"Non-Conformity")').font = BODY_FONT
        ws.cell(row=idx, column=6, value=f'=COUNTIF({rng},"Not Applicable")').font = BODY_FONT
        ws.cell(row=idx, column=7, value=f'=COUNTIF({rng},"Not Assessed")').font = BODY_FONT
        ws.cell(
            row=idx,
            column=8,
            value=f'=IF((B{idx}-F{idx})>0, ROUND((C{idx}+0.5*D{idx})/(B{idx}-F{idx})*100, 1), 0)',
        ).font = BOLD_FONT

    total_row = 5 + len(DOMAIN_SHEETS)
    ws.cell(row=total_row, column=1, value="TOTAL ISMS READINESS").font = BOLD_FONT
    for col_idx in range(2, 8):
        col_let = get_column_letter(col_idx)
        ws.cell(
            row=total_row,
            column=col_idx,
            value=f"=SUM({col_let}5:{col_let}{total_row - 1})",
        ).font = BOLD_FONT
    ws.cell(
        row=total_row,
        column=8,
        value=f"=IF((B{total_row}-F{total_row})>0, ROUND((C{total_row}+0.5*D{total_row})/(B{total_row}-F{total_row})*100, 1), 0)",
    ).font = BOLD_FONT
    _apply_body_style(ws, 5, total_row, len(headers))

    # Risk Register Summary Table
    risk_hdr_row = total_row + 3
    ws.cell(row=risk_hdr_row - 1, column=1, value="Sample Risk Register Summary").font = TITLE_FONT
    _style_header_row(ws, risk_hdr_row, ["Inherent Risk Level", "Open / Tracked Count"], [32, 22])
    risk_rng = f"Risk_Register!$I$3:$I${risk_last_row}"
    for offset, level in enumerate(["Critical", "High", "Medium", "Low"], start=1):
        r = risk_hdr_row + offset
        ws.cell(row=r, column=1, value=level).font = BOLD_FONT
        ws.cell(row=r, column=2, value=f'=COUNTIF({risk_rng},"{level}")').font = BODY_FONT
    _apply_body_style(ws, risk_hdr_row + 1, risk_hdr_row + 4, 2)


def generate_workbook(catalog_path: Path, output_path: Path) -> Path:
    """Build and write the complete ISO/IEC 27001:2022 Excel template."""
    catalog = json.loads(catalog_path.read_text(encoding="utf-8"))
    wb = Workbook()

    domain_bounds: Dict[str, int] = {}
    for key, sheet_name, domain_label in DOMAIN_SHEETS:
        domain_bounds[sheet_name] = build_domain_sheet(wb, sheet_name, domain_label, catalog[key])

    build_soa_sheet(wb, catalog)
    build_asset_register(wb)
    risk_last_row = build_risk_register(wb)
    build_executive_summary(wb, domain_bounds, risk_last_row)

    # Order sheets logically: Executive_Summary -> Asset -> Risk -> SoA -> Annex A domains
    desired_order = [
        "Executive_Summary",
        "Asset_Register",
        "Risk_Register",
        "Statement_of_Applicability",
        "A5_Organizational",
        "A6_People",
        "A7_Physical",
        "A8_Technological",
    ]
    wb._sheets = [wb[name] for name in desired_order]  # noqa: SLF001

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    return output_path


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Build sanitized ISO/IEC 27001:2022 ISMS Audit & Risk Register Excel template."
    )
    parser.add_argument("--catalog", type=Path, default=DEFAULT_CATALOG)
    parser.add_argument("--out", type=Path, default=DEFAULT_OUTPUT)
    args = parser.parse_args()

    out = generate_workbook(args.catalog, args.out)
    print(f"[+] Generated ISO/IEC 27001:2022 workbook: {out}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
