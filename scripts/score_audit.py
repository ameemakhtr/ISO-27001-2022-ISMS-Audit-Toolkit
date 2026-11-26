#!/usr/bin/env python3
"""Validate and score an ISO/IEC 27001:2022 Audit & Risk Register Excel workbook."""

from __future__ import annotations

import argparse
import json
import sys
from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import load_workbook


REPO_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_WORKBOOK = REPO_ROOT / "templates" / "ISO_27001_2022_Audit_Toolkit_Template.xlsx"

EXPECTED_DOMAIN_COUNTS = {
    "A5_Organizational": 37,
    "A6_People": 8,
    "A7_Physical": 14,
    "A8_Technological": 34,
}
VALID_STATUSES = {
    "Implemented",
    "Partial",
    "Non-Conformity",
    "Not Applicable",
    "Not Assessed",
}


@dataclass
class DomainScore:
    sheet_name: str
    total_controls: int
    implemented: int
    partial: int
    non_conformity: int
    not_applicable: int
    not_assessed: int
    compliance_pct: float


@dataclass
class AuditScoreReport:
    workbook_name: str
    total_controls: int
    domains: List[DomainScore]
    overall_compliance_pct: float
    risk_counts: Dict[str, int]
    total_risks: int


def _classify_risk_score(score: int) -> str:
    if score >= 15:
        return "Critical"
    if score >= 10:
        return "High"
    if score >= 5:
        return "Medium"
    return "Low"


def score_workbook(workbook_path: Path) -> AuditScoreReport:
    """Validate structure and compute compliance & risk scores for a workbook."""
    wb = load_workbook(workbook_path, data_only=False)

    required_sheets = {
        "Executive_Summary",
        "Asset_Register",
        "Risk_Register",
        "Statement_of_Applicability",
        *EXPECTED_DOMAIN_COUNTS.keys(),
    }
    missing = sorted(required_sheets - set(wb.sheetnames))
    if missing:
        raise ValueError(f"Workbook missing required sheets: {missing}")

    seen_ids: set[str] = set()
    domain_scores: List[DomainScore] = []
    agg_impl = agg_part = agg_nc = agg_na = agg_total = 0

    for sheet_name, expected_count in EXPECTED_DOMAIN_COUNTS.items():
        ws = wb[sheet_name]
        counts = {status: 0 for status in VALID_STATUSES}
        ctrl_count = 0
        for row in ws.iter_rows(min_row=3, values_only=True):
            ctrl_id = row[0]
            if not ctrl_id:
                continue
            ctrl_id_str = str(ctrl_id).strip()
            if ctrl_id_str in seen_ids:
                raise ValueError(f"Duplicate control ID across workbook: {ctrl_id_str}")
            seen_ids.add(ctrl_id_str)

            status = str(row[3] or "Not Assessed").strip()
            if status not in VALID_STATUSES:
                raise ValueError(f"Invalid status '{status}' on {sheet_name} ({ctrl_id_str})")
            counts[status] += 1
            ctrl_count += 1

        if ctrl_count != expected_count:
            raise ValueError(
                f"{sheet_name}: expected {expected_count} controls, found {ctrl_count}"
            )

        applicable = ctrl_count - counts["Not Applicable"]
        pct = (
            round(((counts["Implemented"] + 0.5 * counts["Partial"]) / applicable) * 100, 1)
            if applicable > 0
            else 0.0
        )
        domain_scores.append(
            DomainScore(
                sheet_name=sheet_name,
                total_controls=ctrl_count,
                implemented=counts["Implemented"],
                partial=counts["Partial"],
                non_conformity=counts["Non-Conformity"],
                not_applicable=counts["Not Applicable"],
                not_assessed=counts["Not Assessed"],
                compliance_pct=pct,
            )
        )
        agg_total += ctrl_count
        agg_impl += counts["Implemented"]
        agg_part += counts["Partial"]
        agg_nc += counts["Non-Conformity"]
        agg_na += counts["Not Applicable"]

    total_applicable = agg_total - agg_na
    overall_pct = (
        round(((agg_impl + 0.5 * agg_part) / total_applicable) * 100, 1)
        if total_applicable > 0
        else 0.0
    )

    # Validate Risk_Register bounds & compute risk distribution
    risk_ws = wb["Risk_Register"]
    risk_counts = {"Critical": 0, "High": 0, "Medium": 0, "Low": 0}
    total_risks = 0
    for row in risk_ws.iter_rows(min_row=3, values_only=True):
        risk_id = row[0]
        if not risk_id:
            continue
        lik = int(row[5])
        imp = int(row[6])
        r_lik = int(row[12])
        r_imp = int(row[13])
        if not (1 <= lik <= 5 and 1 <= imp <= 5 and 1 <= r_lik <= 5 and 1 <= r_imp <= 5):
            raise ValueError(f"{risk_id}: likelihood and impact must be between 1 and 5")
        inherent_score = lik * imp
        residual_score = r_lik * r_imp
        if residual_score > inherent_score:
            raise ValueError(
                f"{risk_id}: residual score ({residual_score}) exceeds inherent ({inherent_score})"
            )
        risk_counts[_classify_risk_score(inherent_score)] += 1
        total_risks += 1

    return AuditScoreReport(
        workbook_name=workbook_path.name,
        total_controls=agg_total,
        domains=domain_scores,
        overall_compliance_pct=overall_pct,
        risk_counts=risk_counts,
        total_risks=total_risks,
    )


def main(argv: Optional[List[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Validate and score an ISO/IEC 27001:2022 audit workbook."
    )
    parser.add_argument("workbook", nargs="?", type=Path, default=DEFAULT_WORKBOOK)
    parser.add_argument("--json", action="store_true", help="Emit JSON output")
    args = parser.parse_args(argv)

    if not args.workbook.is_file():
        print(f"Error: file not found: {args.workbook}", file=sys.stderr)
        return 1

    try:
        report = score_workbook(args.workbook)
    except ValueError as exc:
        print(f"Validation failed: {exc}", file=sys.stderr)
        return 2

    if args.json:
        print(json.dumps(asdict(report), indent=2))
    else:
        print(f"Workbook: {report.workbook_name} ({report.total_controls} Annex A controls)")
        for dom in report.domains:
            print(
                f"  {dom.sheet_name:<20} Total={dom.total_controls:<3} "
                f"Impl={dom.implemented:<3} Partial={dom.partial:<3} "
                f"NC={dom.non_conformity:<3} Compliance={dom.compliance_pct}%"
            )
        print(f"Overall Readiness: {report.overall_compliance_pct}%")
        print(f"Sample Risks ({report.total_risks}): {report.risk_counts}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
