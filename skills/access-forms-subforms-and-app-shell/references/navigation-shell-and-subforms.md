# App Shell Architecture, Subforms & Unbound SearchUX

## 4-Zone Access Desktop App Layout
1. **Top Brand Header (`#0F172A`):** App title, active user/role badge, live open-alert counter, Logout/Backup button.
2. **Side Navigation Rail (`#1E293B`):** Flat buttons switching subform `SourceObject` (mirrors **Right in Arabic RTL**, Left in LTR!).
3. **Active Workspace Subform (`#FFFFFF` on `#F8FAFC`):** Bound `frmOrders`, `frmInventory`, `frmShiftClose`, or `frmDashboard`.
4. **Compact Footer Bar:** Record count, DB version, BE connection status (`OK / OFFLINE`).

## Instant Unbound Live Search Pattern
Keep a search box (`txtSearch`) in the Form Header; in `txtSearch_Change` (or `AfterUpdate` for LAN speed!):
```vba
Private Sub btnSearch_Click()
    Dim s As String
    s = Replace$(Trim$(Nz(Me.txtSearch.Value, "")), "'", "''")
    If Len(s) = 0 Then
        Me.FilterOn = False
    Else
        Me.Filter = "CustomerName LIKE '*" & s & "*' OR OrderNo LIKE '*" & s & "*'"
        Me.FilterOn = True
    End If
End Sub
```

## Top Verified Video References
- [How to Create a Data Entry Form in Microsoft Power Apps - A Tutorial](https://www.youtube.com/watch?v=ain4-sHf82g) — *MyExcelOnline.com* (`290,978` views, `EN`, `9` ch)
- [How to Make a Microsoft Access Dashboard](https://www.youtube.com/watch?v=owdyinQgNgM) — *MyExcelOnline.com* (`51,559` views, `EN`, `11` ch)
- [How to Create MENU using NAVIGATION form in Microsoft Access - Edcel](https://www.youtube.com/watch?v=lLunMSjd9xM) — *Edcelle John Gulfan* (`120,871` views, `EN`, `4` ch)
- [Build a Microsoft Access App for tracking sales orders](https://www.youtube.com/watch?v=aV1XLxEcxaQ) — *Programming w/ Professor Sluiter* (`52,545` views, `EN`, `26` ch)
