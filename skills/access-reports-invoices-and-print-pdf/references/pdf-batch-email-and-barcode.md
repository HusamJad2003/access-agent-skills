# Batch PDF Generation, Printer Selection & Barcode Fonts

## Batch Per-Customer Statement PDF Loop
Loop `rs` over distinct `CustomerID` with open balance → `ExportStatementPdf(id)` → attach to **draft-first** Outlook COM email (never blind auto-send during onboarding!).
## Direct Thermal vs A4 Printer Assignment
Set `rpt.Printer = Application.Printers("POS_80mm")` inside `Open` event (or pre-assign `Specific Printer` in `Page Setup`), verifying the driver exists first so machines without thermal drivers fall back cleanly to PDF Preview.
