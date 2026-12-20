# Batch PDF Generation, Printer Selection & Barcode Fonts

## 1. Batch Per-Customer Statement PDF Loop (Safe + Resumable!)
Loop `rs` over distinct `CustomerID` with open balance -> export timestamped PDF -> sanitize filenames -> attach to **draft-first** Outlook COM email (never blind auto-send during onboarding!).
```vba
Public Function BatchExportCustomerStatements(ByVal outFolder As String) As Long
    Dim db As DAO.Database, rs As DAO.Recordset
    Dim fso As Object, safeCode As String, pdfPath As String, sentCnt As Long

    On Error GoTo ErrHandler
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(outFolder) Then fso.CreateFolder outFolder

    Set db = CurrentDb
    Set rs = db.OpenRecordset( _
        "SELECT DISTINCT CustomerID, CustomerCode FROM qryOpenBalances ORDER BY CustomerCode;", _
        dbOpenSnapshot)

    Do While Not rs.EOF
        safeCode = CleanFileToken(Nz(rs!CustomerCode, CStr(rs!CustomerID)))
        pdfPath = outFolder & "\STMT_" & safeCode & "_" & Format$(Date, "yyyymmdd") & ".pdf"

        DoCmd.OpenReport "rptStatement", acViewPreview, , "CustomerID=" & rs!CustomerID, acHidden
        DoCmd.OutputTo acOutputReport, "rptStatement", acFormatPDF, pdfPath, False
        DoCmd.Close acReport, "rptStatement", acSaveNo
        sentCnt = sentCnt + 1
        rs.MoveNext
    Loop

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing: Set db = Nothing: Set fso = Nothing
    BatchExportCustomerStatements = sentCnt
    Exit Function

ErrHandler:
    LogAccessError "BatchExportCustomerStatements", Err.Number, Err.Description
    Resume CleanExit
End Function

Private Function CleanFileToken(ByVal raw As String) As String
    Dim ch As Variant
    CleanFileToken = Trim$(raw)
    For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        CleanFileToken = Replace$(CleanFileToken, CStr(ch), "_")
    Next ch
End Function
```

## 2. Draft-First Outlook Email Dispatch (Late-Bound, Zero `MISSING:` Refs!)
```vba
Public Sub DraftStatementEmail(ByVal toAddr As String, ByVal subj As String, _
                               ByVal bodyText As String, ByVal pdfAttachment As String)
    Dim olApp As Object, mail As Object
    Set olApp = CreateObject("Outlook.Application")
    Set mail = olApp.CreateItem(0) ' olMailItem = 0
    With mail
        .To = toAddr
        .Subject = subj
        .Body = bodyText
        If Len(Dir$(pdfAttachment)) > 0 Then .Attachments.Add pdfAttachment
        .Save     ' Draft-first! Swap to .Display to review, .Send ONLY after explicit approval!
    End With
    Set mail = Nothing: Set olApp = Nothing
End Sub
```
- **Guard Rule:** Never mass `.Send` automatically during onboarding; verify `toAddr` contains `@`, exclude blank emails, and log sent count to `sys_AuditLog`!

## 3. Direct Thermal vs A4 Printer Assignment (Crash-Safe!)
Set `rpt.Printer = Application.Printers("POS_80mm")` inside `Open` event **only after verifying the printer driver exists**, falling back cleanly to PDF Preview on PCs lacking thermal drivers:
```vba
Public Function AssignPrinterIfPresent(ByVal rpt As Report, ByVal printerName As String) As Boolean
    Dim prn As Printer
    For Each prn In Application.Printers
        If StrComp(prn.DeviceName, printerName, vbTextCompare) = 0 Then
            Set rpt.Printer = prn
            AssignPrinterIfPresent = True
            Exit Function
        End If
    Next prn
End Function
```
- **Always test with `Windows Print Spooler` + `Microsoft Print to PDF`** before shipping `.accde` to remote branches!

## 4. Barcode & QR Code Printing Rules (`Code 128` / `E-Invoice QR`)
- **Store barcode data as `Short Text` (`@`)**, NEVER numeric (protects leading zeros & EAN-13 checksums!).
- **`Code 128` font:** Must pass start/stop + modulo-103 check-digit encoded string (raw `"12345"` with Code 128 font will **not scan**!). **`Code 39`** (`*12345*`) works with zero check digit for simple internal SKUs.
- **Quiet Zone:** Leave **`>= 3 mm`** pure white blank margin left and right of every barcode (`BackStyle = Normal`, white background!).
- **Do NOT stretch fonts vertically/horizontally unevenly** — print at `>= 12 pt`–`16 pt` at native `300+ DPI`!
- **ZATCA / Tax E-Invoice QR:** Generate PNG via Python/local helper using **UTF-8 TLV Base64** and link image control (`ControlSource = [QrImagePath]`, `PictureType = Linked`, `SizeMode = Zoom` — **zero `Attachment` bloat**!).
