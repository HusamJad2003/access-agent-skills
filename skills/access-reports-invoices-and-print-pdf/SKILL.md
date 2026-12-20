---
name: access-reports-invoices-and-print-pdf
description: "Design pixel-sharp Access reports: grouped statements, Running Sum balances, invoices, 80mm thermal POS receipts, CanGrow/CanShrink rules, and silent PDF export."
---

# access-reports-invoices-and-print-pdf

Design pixel-sharp Access reports: grouped statements, Running Sum balances, invoices, 80mm thermal POS receipts, CanGrow/CanShrink rules, and silent PDF export.

## Hard Engineering Guards
- **ALWAYS:** Use **`Report` + `Subreport`** (`KeepTogether`, `Repeat Section` header on multi-page tables!) — NEVER print raw interactive Forms!
- **ALWAYS:** Filter reports via **`DoCmd.OpenReport rpt, acViewPreview, , "OrderID=" & id`** (or `TempVars`) instead of hardcoding global form refs where reusable.
- **NEVER:** Exceed printable width (`PaperWidth - LeftMargin - RightMargin`), or blank alternate pages appear silently!
- **Verify:** Zero truncated Arabic lines (`CanGrow = Yes`), clean Page `X of Y` footer, `>= 8 pt` effective font, thermal `80mm` tested with `~72mm` printable width.

## Full References
- [invoices-grouping-and-thermal-80mm.md](./references/invoices-grouping-and-thermal-80mm.md) — Invoices, Running Sums, Thermal 80mm & Multi-Page Rules
- [pdf-batch-email-and-barcode.md](./references/pdf-batch-email-and-barcode.md) — Batch PDF Generation, Printer Selection & Barcode Fonts
