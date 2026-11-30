[English](README.md) | [Español](README.es.md)

# Legacy Excel/VBA Client Matrix COM Automation (`excel-vba-matrix-automation`)

Programmatic Windows COM automation, auditing suite, and root-cause VBA/formula engineering for maintaining a **122-month, 20,000+ row** multi-workbook Excel business intelligence system (`Matriz Clientes.xlsm` + `Clientes.xlsm`).

---

## 1. Context & Problem
Service stations relied on a legacy pair of macro-enabled Excel workbooks tracking 122 months of fuel liters, gross sales, margins, and client credit aging across more than **20,000 customer rows**. Over time, undocumented edge cases broke monthly reporting:

- **Bottleneck:** Only the company owner knew how to manually patch or rebuild the workbooks when something broke—often taking **up to ~1 week** whenever their schedule allowed, blocking branch managers from getting updated customer credit/volume alerts.
- **Silent Data Corruption Bugs:**
  - Hardcoded VBA loop limits (`For row = 3 To 1000`) silently dropped **19,000+ rows**.
  - Excel 2013+ `NUMBERVALUE()` formulas triggered `#NAME?` errors on branch machines running **Excel 2010**.
  - `QueryTable.BackgroundQuery = True` caused VBA macros to copy empty ranges before async `.txt` imports finished on network shares.
  - PivotTable column shifts duplicated fuel-type liter totals.

---

## 2. Solution & Implementation
Engineered a reproducible Python + Windows COM (`pywin32`) automation and audit layer alongside hardened VBA rules:

- **Automated Monthly Update & Rebuild (`scripts/update_matrix_com.py`, `scripts/update_stock_matrix_com.py`):**
  - Connects to Excel via `win32com.client`, binds the ERP `sales_extended.txt` query connection, forces synchronous query refresh (`BackgroundQuery = False`), runs `CalculateFull()` + `CalculateUntilAsyncQueriesDone()`, and freezes closed months via native `xlPasteValues` (avoiding COM async zero-write bugs).
  - Replaces Excel-2013-only `NUMBERVALUE` calls with universal arithmetic coercion compatible from Excel 2003 through Microsoft 365.
  - Replaces hardcoded row caps with dynamic `End(xlUp)` bounds and locks PivotTable item ordering (`03-00001`..`03-00006`).
- **Comparative Snapshot Auditor (`scripts/audit_matrix_com.py`):**
  - Compares historical frozen columns against JSON baseline snapshots row-by-row to guarantee **0.00 invariance** across closed months while validating live month deltas and downstream `VLOOKUP` links.
- **Architectural & Operations Specs (`docs/`):**
  - Preserves business rules such as `LARGE(..., 2)` historical peak outlier filtering in `docs/ARCHITECTURE_DECISIONS.md` and COM PivotTable safety rules in `docs/EXCEL_COM_RULES.md`.

- **Stack:** Python 3.10+, `pywin32` (Windows Excel COM), Excel VBA, `openpyxl`.

---

## 3. Impact & Results
- **Time & Dependency Eliminated:** Turned an **ad-hoc ~1-week owner-only bottleneck** into a repeatable, scripted update and verification workflow that anyone on the operations team can run safely.
- **Data Integrity Restored:** Recovered **19,000+ customer rows** previously truncated by loop limits, fixed multi-million-liter historical anomalies across 122 months, and enforced automated pre/post snapshot audits.

---

## 4. How to Use

### Project Structure
```text
excel-vba-matrix-automation/
├── scripts/
│   ├── update_matrix_com.py        # COM automation for monthly TXT ingestion & formulas
│   ├── update_stock_matrix_com.py  # VBA module patching & multi-month historical rebuild
│   └── audit_matrix_com.py         # Snapshot invariance & downstream report auditor
├── docs/
│   ├── ARCHITECTURE_DECISIONS.md   # Root-cause postmortems & Excel 2010/VBA rules
│   └── EXCEL_COM_RULES.md          # PivotTable & COM async execution rules
├── sample_data/
│   └── sales_extended_sample.txt   # Synthetic 33-column tab-delimited ERP export
├── requirements.txt
└── .gitignore
```

### Requirements & Execution (Windows + Microsoft Excel)
```bash
pip install -r requirements.txt
```
> **Note:** The COM scripts (`win32com.client`) require Windows with Microsoft Excel installed and target `.xlsm` workbooks matching the documented schema in `docs/EXCEL_COM_RULES.md`. See `sample_data/sales_extended_sample.txt` for the expected 33-column ERP `.txt` input format.
