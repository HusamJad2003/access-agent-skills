# Invoices, Running Sums, Thermal 80mm & Arabic RTL Report Fixes

## 1. Report Layout Golden Numbers (Exact `mm` & Twips!)
`1 mm = 56.6929 twips` · Always ensure **`Detail Width + Left Margin + Right Margin <= Paper Width`** — even `1 mm` overflow creates blank alternating pages!

| Preset | Paper (`mm`) | Margins (`L/R/T/B mm`) | Max Detail Width | Best Use |
| :--- | :--- | :--- | :--- | :--- |
| **A4 Portrait** | `210 × 297` | `10 / 10 / 12 / 12` | **`190 mm`** (`~7.48 in`) | Invoices, statements, HR slips |
| **A4 Landscape** | `297 × 210` | `10 / 10 / 10 / 10` | **`277 mm`** (`~10.9 in`) | Aging, ledger, monthly sales |
| **US Letter Portrait** | `215.9 × 279.4` | `12.7 / 12.7 / 12.7 / 12.7` | **`190.5 mm`** (`7.50 in`) | US/Canada clients |
| **Thermal POS `80mm`** | `72–76 × Auto` | `2 / 2 / 3 / 4` | **`68–72 mm`** | Retail/café receipts (`CanGrow = Yes`) |

## 2. Arabic RTL Report Margin, `CanGrow` & Overlap Fixes!
The #1 reason Arabic Access reports break on PDF export is **tight right margins + `CanGrow` textbox overlap**:
1. **Report `Orientation = Right-to-Left`**, **`TextAlign = Right`** on Arabic labels/descriptions, **`ReadingOrder = Right-to-Left`** (`2`).
2. **Right Margin Buffer (`>= 10 mm`–`12 mm`):** Arabic descenders & bold glyphs (`ج ح خ ع غ ي`) clip against `0–4 mm` margins in `acFormatPDF`! Keep **`2–3 mm` inner padding (`RightMargin = 0.08 cm`)** inside bordered boxes.
3. **Never Overlap Controls Vertically When `CanGrow = Yes`!** Even `1 twip` overlap disables growth and clips line 2 of wrapped Arabic descriptions! Use **`Arrange > Stacked`** or leave explicit `0.5 mm` vertical gap.
4. **Line-Height / Vertical Clipping Fix:** Set Detail textbox `Height >= 0.60 cm` for `10 pt` Arabic `Segoe UI`/`Tahoma` (`0.68 cm` for `11 pt`), and `TopPadding = 0.04 cm`, `BottomPadding = 0.05 cm`!
5. **Keep Table Borders Uniform Across Wrapped Rows:** Standard textbox borders stop short when a neighbor grows taller! Draw vertical row separators in **`Report_Page` / `Detail_Print`** using `Me.Line (x, 0)-(x, Me.Height)` or apply **Tabular Layout** (`Arrange > Tabular`)!
6. **Avoid `SpecialEffect` or Transparent PNG watermarks** behind Arabic text — Access PDF flattener rasterizes adjacent glyphs blurry!

## 3. Grouping, Sorting & Running Sum Statements
- **Group Header (`CustomerID`):** Set **`KeepTogether = Yes`**, **`RepeatSection = Yes`** (repeats table column headers cleanly at the top of pages 2, 3, 4!).
- **Account Statement Running Balance:** Put textbox `txtRunBal` in Detail section:
  - `ControlSource = [Debit]-[Credit]`
  - **`Running Sum = Over Group`** (resets per customer!) or **`Over All`** (continuous cashbook!).
  - **Grand Total in Footer:** Put `=Sum([Debit])`, `=Sum([Credit])`, `=Sum([Debit]-[Credit])` in `Group Footer` (never inside `Page Footer`, where `Sum()` returns `#Error`!).
- **New Invoice Per Page:** Set `Group Footer` **`ForceNewPage = After Section`**, reset page numbering inside `GroupHeader_Format` (`Me.Page = 1`) for multi-customer batch statements!

## 4. One-Click Invoice PDF Export (Timestamped + Sanitized!)
```vba
Public Function ExportOrderPdf(ByVal orderId As Long, ByVal outFolder As String) As String
    Const PROC_NAME As String = "ExportOrderPdf"
    Dim pdfPath As String
    On Error GoTo ErrHandler

    pdfPath = outFolder & "\INV_" & orderId & "_" & Format$(Now(), "yyyymmdd_hhnnss") & ".pdf"
    DoCmd.OpenReport "rptInvoice", acViewPreview, , "OrderID=" & orderId, acHidden
    DoCmd.OutputTo acOutputReport, "rptInvoice", acFormatPDF, pdfPath, False
    DoCmd.Close acReport, "rptInvoice", acSaveNo
    ExportOrderPdf = pdfPath
    Exit Function

ErrHandler:
    On Error Resume Next
    DoCmd.Close acReport, "rptInvoice", acSaveNo
    LogAccessError PROC_NAME, Err.Number, Err.Description
    ExportOrderPdf = ""
End Function
```
*(Notice **`acHidden` + close inside `ErrHandler`** — never strands an invisible preview window holding printer locks!)*

## 5. Top Verified Video References
- [Access: Printing Reports](https://www.youtube.com/watch?v=g7cBKLDzIbY) — *LearnFree* (`166,998` views, `EN`, `0` ch)
- [Export PDF Sales Bills LIKE A PRO with Tally Prime!](https://www.youtube.com/watch?v=WnCly_kwAaI) — *Career Planet Computer Education* (`383,406` views, `EN`, `0` ch)
- [How To Create Report in Microsoft Access - Report in MS Access](https://www.youtube.com/watch?v=nd5zxJS4o8Q) — *StudySpan* (`168,931` views, `EN`, `0` ch)
- [Open a Report to Show a Specific Record in Microsoft Access. Display](https://www.youtube.com/watch?v=I3AQVZCEHmI) — *Computer Learning Zone* (`69,412` views, `EN`, `0` ch)
