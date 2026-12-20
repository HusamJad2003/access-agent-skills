# Invoices, Running Sums, Thermal 80mm & Multi-Page Rules

## Report Layout Golden Numbers
- **A4 Portrait (`210 × 297 mm`):** `L/R Margins = 10mm` → max detail width **`190mm`** (`~7.48 in`).
- **A4 Landscape (`297 × 210 mm`):** `L/R Margins = 10mm` → max detail width **`277mm`** (`~10.9 in`).
- **Thermal POS `80mm` Roll:** Set custom page width `72–76mm`, `L/R = 2mm`, `CanGrow = Yes` on itemized line descriptions, `Auto` paper height!
- **Running Balance (Account Statement):** Place a textbox with `ControlSource = [Debit]-[Credit]` and **`Running Sum = Over All`** (or `Over Group` per customer!).

## One-Click Invoice PDF Export (Timestamped!)
```vba
Public Function ExportOrderPdf(ByVal orderId As Long, ByVal outFolder As String) As String
    Dim pdfPath As String
    pdfPath = outFolder & "\INV_" & orderId & "_" & Format$(Now(), "yyyymmdd_hhnnss") & ".pdf"
    DoCmd.OpenReport "rptInvoice", acViewPreview, , "OrderID=" & orderId, acHidden
    DoCmd.OutputTo acOutputReport, "rptInvoice", acFormatPDF, pdfPath, False
    DoCmd.Close acReport, "rptInvoice", acSaveNo
    ExportOrderPdf = pdfPath
End Function
```

## Top Verified Video References
- [Access: Printing Reports](https://www.youtube.com/watch?v=g7cBKLDzIbY) — *LearnFree* (`166,998` views, `EN`, `0` ch)
- [Export PDF Sales Bills LIKE A PRO with Tally Prime!](https://www.youtube.com/watch?v=WnCly_kwAaI) — *Career Planet Computer Education* (`383,406` views, `EN`, `0` ch)
- [How To Create Report in Microsoft Access - Report in MS Access](https://www.youtube.com/watch?v=nd5zxJS4o8Q) — *StudySpan* (`168,931` views, `EN`, `0` ch)
- [Open a Report to Show a Specific Record in Microsoft Access. Display](https://www.youtube.com/watch?v=I3AQVZCEHmI) — *Computer Learning Zone* (`69,412` views, `EN`, `0` ch)
