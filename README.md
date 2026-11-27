# ISO/IEC 27001:2022 ISMS Audit & Risk Register Toolkit

[![CI](https://github.com/ameemakhtr/ISO-27001-2022-ISMS-Audit-Toolkit/actions/workflows/ci.yml/badge.svg)](https://github.com/ameemakhtr/ISO-27001-2022-ISMS-Audit-Toolkit/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](./LICENSE)

A reusable, open-source **Governance, Risk, and Compliance (GRC)** toolkit implementing all **93 ISO/IEC 27001:2022 Annex A controls**, a **CIA Triad Asset Register**, a **Clause 6.1.2/6.1.3 Likelihood × Impact Risk Register**, a **Statement of Applicability (SoA)**, and an automated Python compliance validation & scoring CLI.

> **Author:** Ameem Akhtar  
> **Standards Covered:** ISO/IEC 27001:2022 (Annex A Controls `A.5`–`A.8`, Clause 6 Risk Assessment & Treatment)  
> **Confidentiality Notice:** This repository contains **only generic standard control templates and fictional demo examples (`Sample Corp`)**. Zero real institutional or client audit findings are included.

---

## Problem Statement & Purpose

Ad-hoc security audit spreadsheets frequently break cross-sheet formulas, miss Annex A controls, and allow inconsistent likelihood/impact or residual risk calculations—while institutional audit workbooks cannot be shared publicly due to sensitive findings. This toolkit replaces manual spreadsheet setup with a **reproducible, sanitized ISO/IEC 27001:2022 audit template generator** and an automated compliance/invariant checker.

---

## Key Features

* **Complete 93-Control Annex A Catalog ([`data/annex_a_controls.json`](./data/annex_a_controls.json)):**
  * `A.5` Organizational Controls (`37` controls)
  * `A.6` People Controls (`8` controls)
  * `A.7` Physical Controls (`14` controls)
  * `A.8` Technological Controls (`34` controls)
* **Formula-Driven Excel Workbook Generator ([`scripts/build_isms_workbook.py`](./scripts/build_isms_workbook.py)):**
  * Builds [`templates/ISO_27001_2022_Audit_Toolkit_Template.xlsx`](./templates/ISO_27001_2022_Audit_Toolkit_Template.xlsx) with 8 linked tabs:
    1. `Executive_Summary` — Live `COUNTIF`/`COUNTA` readiness metrics & risk severity breakdown.
    2. `Asset_Register` — CIA triad (`1–3`) scoring and criticality classification (`Sample` placeholder rows).
    3. `Risk_Register` — Inherent vs. Residual Risk (`Likelihood × Impact`), risk level formulas, treatment options, and ownership (`Sample` placeholder rows).
    4. `Statement_of_Applicability` — All 93 controls dynamically linked to domain audit statuses.
    5. `A5_Organizational`, `A6_People`, `A7_Physical`, `A8_Technological` — Pre-validated dropdown checklists (`Implemented`, `Partial`, `Non-Conformity`, `Not Applicable`, `Not Assessed`).
* **Compliance Validator & CLI Scorer ([`scripts/score_audit.py`](./scripts/score_audit.py)):**
  * Verifies control uniqueness (`93/93`), status validity, and Risk Register numeric invariants (`1–5` bounds, `Residual <= Inherent`), and outputs per-domain compliance percentages in text or `--json` format.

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
