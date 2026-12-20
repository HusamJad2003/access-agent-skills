# DAO vs ADO, Transactions & Parameterized QueryDefs

## 1. `DAO` vs `ADO` Decision Rule
| Need | Engine | Why |
| :--- | :--- | :--- |
| Local / linked `.accdb` tables & saved queries | **`DAO`** (`CurrentDb`) | Fastest native ACE engine, `QueryDef.Parameters`, `RecordsAffected`, `BeginTrans` |
| Direct SQL Server / PostgreSQL stored procedures | **`ADO`** (`ADODB.Connection`) | Native `adCmdStoredProc`, output params, detached recordsets |
| UTF-8 CSV / text I/O (Arabic safe!) | **`ADODB.Stream`** | Zero Windows ANSI `?` mojibake (`Charset = "utf-8"`) |
| SharePoint OData REST calls | `MSXML2.ServerXMLHTTP.6.0` | Implemented in `modSharePointOData.bas`! |

- **ALWAYS disambiguate:** `Dim rs As DAO.Recordset` (never bare `Recordset`, which collides when both DAO & ADO references are checked!).
- **Avoid calling `CurrentDb` inside a loop:** Capture `Set db = CurrentDb` **once** before the loop (calling `CurrentDb` refreshes the object model each time!).

## 2. Atomic Multi-Table Posting Transaction (Order + Lines + StockMoves)
Never post financial/inventory headers and stock deductions without `BeginTrans / CommitTrans / Rollback` — a power loss or Error `3022` mid-way leaves half-posted ghost invoices!
```vba
Public Function PostInvoiceAtomic(ByVal orderId As Long) As Boolean
    Dim ws As DAO.Workspace, db As DAO.Database
    Dim rsLines As DAO.Recordset, qdfStock As DAO.QueryDef
    Dim inTrans As Boolean

    On Error GoTo ErrHandler
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb

    ws.BeginTrans
    inTrans = True

    ' 1) Mark invoice posted (guard double-post!)
    db.Execute "UPDATE tblOrders SET OrderStatus='POSTED', PostedAt=Now() " & _
               "WHERE OrderID=" & orderId & " AND OrderStatus='OPEN';", dbFailOnError
    If db.RecordsAffected <> 1 Then
        Err.Raise vbObjectError + 401, , "Order already posted or missing: " & orderId
    End If

    ' 2) Insert negative StockMoves via saved parameterized QueryDef
    Set rsLines = db.OpenRecordset( _
        "SELECT ProductID, Qty, UnitCostSnapshot FROM tblOrderLines WHERE OrderID=" & orderId, _
        dbOpenSnapshot)
    Set qdfStock = db.QueryDefs("qryApp_StockMoveFromOrder")

    Do While Not rsLines.EOF
        qdfStock.Parameters("pProdID").Value = rsLines!ProductID
        qdfStock.Parameters("pQtyDelta").Value = -Abs(CDbl(rsLines!Qty))
        qdfStock.Parameters("pUnitCost").Value = rsLines!UnitCostSnapshot
        qdfStock.Parameters("pRefDoc").Value = "INV-" & orderId
        qdfStock.Execute dbFailOnError
        rsLines.MoveNext
    Loop

    ws.CommitTrans
    inTrans = False
    PostInvoiceAtomic = True

CleanExit:
    On Error Resume Next
    If Not rsLines Is Nothing Then rsLines.Close
    Set rsLines = Nothing: Set qdfStock = Nothing: Set db = Nothing: Set ws = Nothing
    Exit Function

ErrHandler:
    If inTrans Then ws.Rollback
    LogAccessError "PostInvoiceAtomic:" & orderId, Err.Number, Err.Description
    PostInvoiceAtomic = False
    Resume CleanExit
End Function
```

## 3. `OpenRecordset` Flags & Preventing Error `3021` ("No Current Record")
- **Read-only loop:** `dbOpenSnapshot` (fastest; **note:** add `dbSeeChanges` whenever opening linked **SQL Server `IDENTITY`** tables or ACE throws Error `3622`!).
- **Single-row edit:** `dbOpenDynaset` + always guard **`If Not (rs.BOF And rs.EOF) Then`** before reading `rs!Field`!
- **Temp `Bookmark` sync:** Use `Set rsClone = rs.RecordsetClone` + `rsClone.FindFirst` + `Me.Bookmark = rsClone.Bookmark` to jump smoothly on a Form without resetting filter/sort!
- **Memory leak guard:** Always pair `rs.Close` + `Set rs = Nothing` inside `CleanExit:`.

## 4. Production Template Reference
Reuse [`templates/vba_modules/modAccessErrorAndSpeed.bas`](../../../templates/vba_modules/modAccessErrorAndSpeed.bas) — provides `LogAccessError`, `RunParamActionQuery` (transactional!), `BackupBackendSafe`, and `SqlTextSafe`.

## 5. Top Verified Video References
- [【2009年版】Access VBA DAOで2つのテーブルの差分（不一致）を抽出・削除・追加する方法](https://www.youtube.com/watch?v=DatUH2smAGk) — *ken3video* (`1,291` views, `EN`, `5` ch)
- [Microsoft Access Error 3021 No Current Record Causes and Fixes](https://www.youtube.com/watch?v=ftvdgYIqRrE) — *Computer Learning Zone* (`2,035` views, `EN`, `9` ch)
- [33. VBA - Frames and Arithmetic (Programming In Microsoft Access 201](https://www.youtube.com/watch?v=EiZJtMKeuzM) — *Programming Made EZ* (`65,667` views, `EN`, `0` ch)
- [How much do you know about CurrentDb?](https://www.youtube.com/watch?v=PRPWg1wIrkc) — *Alessandro Grimaldi* (`200` views, `EN`, `16` ch)
