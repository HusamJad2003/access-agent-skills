---
name: access-data-import-export-and-cleaning
description: Import, clean, validate, and export data reliably between Access, Excel (.xlsx), CSV UTF-8, and ERP systems using staging tables, row-count guards, and Arabic normalization.
---

# access-data-import-export-and-cleaning

Import, clean, validate, and export data reliably between Access, Excel (.xlsx), CSV UTF-8, and ERP systems using staging tables, row-count guards, and Arabic normalization.

## Hard Engineering Guards
- **ALWAYS:** Import raw external files into a **temporary `stg_` staging table**, validate types/nulls/duplicates/row counts, and only then append into production tables inside a transaction!
- **ALWAYS:** Enforce **`UTF-8 (65001)`** on Arabic CSV import/export specs (`acTextTransfer` / `Saved Import Spec`).
- **NEVER:** Import legacy **`.xls`** (`65,536`-row silent truncation!) or overwrite live production tables directly from unvalidated spreadsheets.
- **Verify:** `LoadedRows == SourceRows`, leading zeros intact on IDs/phones/IBANs, zero orphaned error tables (`*_ImportErrors`).

## Full References
- [staging-specs-and-excel-io.md](./references/staging-specs-and-excel-io.md) — Staging Pipeline, TransferSpreadsheet & Saved Import Specs
- [csv-utf8-arabic-and-erp-export.md](./references/csv-utf8-arabic-and-erp-export.md) — UTF-8 Arabic CSV Export & Odoo/Zoho/ERP Bridge Specs
