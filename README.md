[English](README.md) | [Español](README.es.md)

# Fiserv QR TXT-to-Excel Reconciliation Generator (`fiserv-qr-reconciler`)

Automated parser and workbook builder that converts raw **Fiserv QR** settlement `.txt` reports into formatted monthly Excel reconciliation workbooks with daily coupon blocks, live formulas, auxiliary tax/retention tables, and native Excel PivotTables.

---

## 1. Context & Problem
Fiserv QR monthly settlements are delivered as fixed-format plain-text reports mixing merchant headers, daily coupon lines, clearing adjustments, fee invoices, and IIBB tax withholdings. Manually copying and structuring these blocks into a standardized Excel reconciliation sheet took around **2 hours per month** of repetitive formatting and formula writing.

---

## 2. Solution & Implementation
Built `generar_excel_qr_fiserv.py` based on a documented layout specification (`docs/EXCEL_LAYOUT_SPEC.md`):

- **Regex & Fixed-Width Parsing:** Parses multi-file `.txt` inputs into typed dataclasses (`HeaderData`, `QrRow`, `AuxiliaryRow`), extracting QR transactions (`fecha`, `terminal`, `lote`, `cupon`, `ventas`, `arancel`, `id`, `billetera`) plus auxiliary `Cobranza Clearing`, `Factura`, and `Retención IIBB` records.
- **Multi-Block Excel Generation (`openpyxl`):**
  - Renders plain-text merchant/settlement headers (avoiding accidental `=` text-formula issues from legacy exports).
  - Groups coupons by day and builds repeating daily blocks with dynamic Excel `SUM` / net / VAT formulas and terminal exclusion filtering (`--exclude-terminal`).
  - Populates a normalized `Datos QR` sheet and optionally builds a native `Pivot Diaria` PivotTable via Windows Excel COM (`pywin32`, skipped gracefully on non-Windows platforms).

- **Stack:** Python 3.10+, `openpyxl`, `re`, `dataclasses`, `argparse`, optional `pywin32`.

---

## 3. Impact & Results
- **Time Saved:** Replaced **~2 hours/month** of manual TXT-to-Excel formatting and formula assembly with a single deterministic CLI command.
- **Accuracy:** Eliminates manual copy/paste formula errors across daily subtotals, tax withholdings, and multi-file monthly consolidations.

---

## 4. How to Use

### Project Structure
```text
fiserv-qr-reconciler/
├── generar_excel_qr_fiserv.py   # CLI parser & Excel workbook generator
├── docs/
│   └── EXCEL_LAYOUT_SPEC.md     # Full cell-by-cell workbook layout spec
├── sample_data/
│   └── sample_fiserv_qr.txt     # Anonymized synthetic Fiserv QR TXT report
├── requirements.txt
└── .gitignore
```

### Installation & Demo Run
```bash
pip install -r requirements.txt

python generar_excel_qr_fiserv.py sample_data/sample_fiserv_qr.txt -o output_sample.xlsx
```
Optional terminal filter:
```bash
python generar_excel_qr_fiserv.py sample_data/sample_fiserv_qr.txt -o output_sample.xlsx --exclude-terminal TERM_000001
```
