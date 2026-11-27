# ISO/IEC 27001:2022 ISMS Audit & Risk Register Toolkit

[![CI](https://github.com/ameemakhtr/ISO-27001-2022-ISMS-Audit-Toolkit/actions/workflows/ci.yml/badge.svg)](https://github.com/ameemakhtr/ISO-27001-2022-ISMS-Audit-Toolkit/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](./LICENSE)

A sanitized, reusable **Governance, Risk, and Compliance (GRC)** Excel template and supporting verification toolkit modeled on an academic **ISO/IEC 27001:2022** internal ISMS audit—implementing all **93 Annex A controls**, a **CIA Triad Asset Register**, a **Clause 6.1.2/6.1.3 Likelihood × Impact Risk Register**, and a **Statement of Applicability (SoA)**.

> **Author:** Ameem Akhtar  
> **Standards Covered:** ISO/IEC 27001:2022 (Annex A Controls `A.5`–`A.8`, Clause 6 Risk Assessment & Treatment)  
> **Confidentiality Notice:** Real institutional audit findings have been removed. This repository contains **only generic standard control templates and fictional demo examples (`Sample Corp`)**.

---

## Problem Statement & Purpose

Ad-hoc security audit spreadsheets frequently break cross-sheet formulas, miss Annex A controls, and allow inconsistent likelihood/impact or residual risk calculations—while institutional audit workbooks cannot be shared publicly due to sensitive findings. This repository preserves the reusable audit workbook structure ([`templates/ISO_27001_2022_Audit_Toolkit_Template.xlsx`](./templates/ISO_27001_2022_Audit_Toolkit_Template.xlsx)) alongside supporting scripts that regenerate and validate the template cleanly.

---

## Core Artifacts & Supporting Scripts

* **Ready-to-Use 8-Sheet Audit Workbook ([`templates/ISO_27001_2022_Audit_Toolkit_Template.xlsx`](./templates/ISO_27001_2022_Audit_Toolkit_Template.xlsx)):**
  1. `Executive_Summary` — Live `COUNTIF`/`COUNTA` readiness metrics & risk severity breakdown.
  2. `Asset_Register` — CIA triad (`1–3`) scoring and criticality classification (`Sample` placeholder rows).
  3. `Risk_Register` — Inherent vs. Residual Risk (`Likelihood × Impact`), risk level formulas, treatment options, and ownership (`Sample` placeholder rows).
  4. `Statement_of_Applicability` — All 93 controls dynamically linked to domain audit statuses.
  5. `A5_Organizational` (`37`), `A6_People` (`8`), `A7_Physical` (`14`), `A8_Technological` (`34`) — Pre-validated dropdown checklists (`Implemented`, `Partial`, `Non-Conformity`, `Not Applicable`, `Not Assessed`).
* **93-Control Catalog ([`data/annex_a_controls.json`](./data/annex_a_controls.json)):** Structured catalog covering all ISO/IEC 27001:2022 Annex A controls (`A.5`–`A.8`).
* **Supporting Verification & Builder Scripts ([`scripts/build_isms_workbook.py`](./scripts/build_isms_workbook.py), [`scripts/score_audit.py`](./scripts/score_audit.py)):** Offline helper scripts that regenerate the Excel workbook and verify control uniqueness (`93/93`), valid statuses, and numeric risk bounds (`1–5`, `Residual <= Inherent`) in CI.

---

## Quick Start

### 1. Install Dependency
```bash
pip install openpyxl
```

### 2. Generate the Clean Audit & Risk Register Workbook
```bash
python scripts/build_isms_workbook.py
```

### 3. Validate & Score a Workbook
```bash
python scripts/score_audit.py templates/ISO_27001_2022_Audit_Toolkit_Template.xlsx
python scripts/score_audit.py templates/ISO_27001_2022_Audit_Toolkit_Template.xlsx --json
```

### 4. Run Automated Tests
```bash
python -m unittest discover -s tests -v
```

---

## Outcomes & Conclusion

* **100% Standard Coverage:** Reproducibly generates an 8-sheet workbook covering all `93` Annex A controls (`A.5`–`A.8`), linked dynamically into `Statement_of_Applicability` and `Executive_Summary`.
* **Built-In Integrity Guardrails:** `score_audit.py` enforces unique control IDs (`93/93`), valid dropdown statuses, `1–5` risk scoring bounds, and `Residual <= Inherent` invariants—verified by automated unit tests and GitHub Actions CI.

---

## Disclaimer

All sample asset and risk entries inside the generated template are fictional placeholders created solely to demonstrate ISO/IEC 27001:2022 GRC workflows, Excel formulas, and validation checks.
