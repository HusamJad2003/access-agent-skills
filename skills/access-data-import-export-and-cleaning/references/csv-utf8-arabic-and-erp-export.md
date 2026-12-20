# UTF-8 Arabic CSV Export & Odoo/Zoho/ERP Bridge Specs

## 1. Clean Arabic UTF-8 CSV Export (Zero Garbled `????`)
- Avoid default ANSI `DoCmd.TransferText` on Windows machines lacking Arabic/UTF-8 system locale — it silently replaces Arabic letters with **`????`**!
- Use **`ADODB.Stream`** (`Charset = "utf-8"`):
  - **With UTF-8 BOM (`EF BB BF`)** when CSV will be **double-clicked in Excel** (Windows Excel garbles BOM-less Arabic CSVs!).
  - **Without BOM (`strip 3 bytes`)** when importing into **Odoo, Zoho Books/Inventory, PostgreSQL, QuickBooks, or Python `pandas`**!
- Always **RFC-4180 quote** fields containing commas, quotes, CR, or LF, doubling embedded quotes (`"` -> `""`).

### Pure-ASCII `ADODB.Stream` UTF-8 CSV Exporter (BOM Optional!)
```vba
Public Function ExportQueryToUtf8Csv(ByVal queryName As String, _
                                     ByVal outPath As String, _
                                     Optional ByVal includeBom As Boolean = True, _
                                     Optional ByVal delimiter As String = ",") As Long
    Dim db As DAO.Database, rs As DAO.Recordset
    Dim stm As Object, bin As Object, f As DAO.Field
    Dim lineBuf As String, i As Long, rowCnt As Long

    Set db = CurrentDb
    Set rs = db.OpenRecordset(queryName, dbOpenSnapshot)
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2: stm.Charset = "utf-8": stm.LineSeparator = -1: stm.Open

    For i = 0 To rs.Fields.Count - 1
        If i > 0 Then lineBuf = lineBuf & delimiter
        lineBuf = lineBuf & QuoteCsv(rs.Fields(i).Name, delimiter)
    Next i
    stm.WriteText lineBuf, 1

    Do While Not rs.EOF
        lineBuf = ""
        For i = 0 To rs.Fields.Count - 1
            If i > 0 Then lineBuf = lineBuf & delimiter
            Set f = rs.Fields(i)
            lineBuf = lineBuf & QuoteCsv(Nz(f.Value, ""), delimiter)
        Next i
        stm.WriteText lineBuf, 1
        rowCnt = rowCnt + 1
        rs.MoveNext
    Loop

    If includeBom Then
        stm.SaveToFile outPath, 2
    Else
        stm.Position = 3 ' Skip 3-byte UTF-8 BOM (EF BB BF)
        Set bin = CreateObject("ADODB.Stream")
        bin.Type = 1: bin.Open
        stm.CopyTo bin
        bin.SaveToFile outPath, 2
        bin.Close: Set bin = Nothing
    End If

    stm.Close: rs.Close
    ExportQueryToUtf8Csv = rowCnt
End Function

Private Function QuoteCsv(ByVal s As String, ByVal d As String) As String
    If InStr(s, d) > 0 Or InStr(s, """") > 0 Or InStr(s, vbCr) > 0 Or InStr(s, vbLf) > 0 Then
        QuoteCsv = """" & Replace$(s, """", """""") & """"
    Else
        QuoteCsv = s
    End If
End Function
```

## 2. Pure-ASCII Arabic Normalization Helper (Search Keys ONLY!)
Store normalized text in a separate indexed `SearchName` column — **NEVER overwrite official legal Arabic invoices!**
```vba
Public Function NormalizeArabicSearchKey(ByVal rawText As String) As String
    Dim s As String
    s = Trim$(Replace$(rawText, ChrW$(160), " "))
    s = Replace$(s, ChrW$(&H623), ChrW$(&H627)) ' Alef Hamza Above -> Alef
    s = Replace$(s, ChrW$(&H625), ChrW$(&H627)) ' Alef Hamza Below -> Alef
    s = Replace$(s, ChrW$(&H622), ChrW$(&H627)) ' Alef Madda -> Alef
    s = Replace$(s, ChrW$(&H649), ChrW$(&H64A)) ' Alef Maksura -> Ya
    s = Replace$(s, ChrW$(&H629), ChrW$(&H647)) ' Ta Marbuta -> Ha
    s = Replace$(s, ChrW$(&H640), "")           ' Strip Tatweel
    NormalizeArabicSearchKey = LCase$(s)
End Function
```

## 3. ERP Import/Export Header Mapping Matrix (Access -> Odoo / Zoho / QuickBooks)
| Access Column | **Odoo** CSV (`No BOM`) | **Zoho Books/Inventory** CSV | **QuickBooks / Xero** |
| :--- | :--- | :--- | :--- |
| `CustomerCode` | `ref` / `id` (External ID) | `Customer Number` | `ContactName` / `AccountNumber` |
| `CustomerName` | `name` | `Display Name` | `DisplayName` |
| `SKU` | `default_code` | `SKU` | `ItemCode` |
| `Barcode` | `barcode` | `UPC` / `EAN` | `Barcode` |
| `UnitPrice` | `lst_price` | `Rate` | `SalesUnitPrice` |
| `UnitCost` | `standard_price` | `Purchase Rate` | `PurchaseUnitPrice` |
| `PostDate` | `invoice_date` (`YYYY-MM-DD`) | `Invoice Date` (`YYYY-MM-DD`) | `InvoiceDate` (`YYYY-MM-DD`) |

## 4. Pre-Export Control Total Checksum SQL (Mandatory!)
Always generate a companion 1-line reconciliation record alongside every ERP CSV batch:
```sql
SELECT COUNT(*) AS RowCount,
       ROUND(SUM(NZ(TotalAmount, 0)), 2) AS ControlTotal,
       MIN(OrderDate) AS MinDate,
       MAX(OrderDate) AS MaxDate
FROM qryExport_ERP_Invoices;
```
After importing into Odoo/Zoho/Excel, assert **`RowCount` and `ControlTotal` match `0.00` difference**!
