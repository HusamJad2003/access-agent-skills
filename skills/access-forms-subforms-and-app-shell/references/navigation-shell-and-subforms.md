# App Shell Architecture, Subforms & Unbound Search UX

## 1. 4-Zone Access Desktop App Layout (Exact Twips / Metric Sizing)
`1 inch = 1,440 twips` · `1 cm = 567 twips` · Baseline target **`1280 × 720` (`~22.5 cm × 12.7 cm`)** for universal laptop fit!
1. **Top Brand Header (`#0F172A`, height `1.4 cm`):** App title, active user/role badge, live open-alert counter, Logout / Backup button.
2. **Side Navigation Rail (`#1E293B`, width `4.8 cm`):** Flat buttons switching subform `SourceObject` (mirrors **Right in Arabic RTL**, Left in LTR!).
3. **Active Workspace Subform (`#FFFFFF` on `#F8FAFC`):** Bound `sfrmOrders`, `sfrmInventory`, `sfrmShiftClose`, or `sfrmDashboard` — **lazy-loaded** only when clicked (keeps startup `< 0.5 s`!).
4. **Compact Footer Bar (`height 0.7 cm`):** Record count, FE/BE app version, live BE path status (`CONNECTED / OFFLINE`).

## 2. Subform `SourceObject` Swapper vs Built-In Navigation Control
- **Custom Sidebar + Single `subMain` Control (Recommended!):** Full control over flat-UI colors, RTL mirroring, dirty-save checks before leaving, and permission gating.
```vba
Public Sub OpenModule(ByVal formName As String)
    ' Protect unsaved edits in current subform BEFORE switching tabs!
    On Error GoTo ErrHandler
    If Me.subMain.SourceObject <> "" Then
        If Me.subMain.Form.Dirty Then
            If MsgBox("Save pending changes before switching?", vbYesNo + vbQuestion) = vbYes Then
                If Me.subMain.Form.Dirty Then DoCmd.RunCommand acCmdSaveRecord
            Else
                Me.subMain.Form.Undo
            End If
        End If
    End If
    Me.subMain.SourceObject = "Form." & formName
    HighlightActiveButton formName
    Exit Sub
ErrHandler:
    LogAccessError "frmShell.OpenModule:" & formName, Err.Number, Err.Description
End Sub
```
- **Avoid Built-In `Navigation Control` Trap:** Access resets unbound variables/filters every time users switch tabs and offers limited RTL visual styling.

## 3. Master / Detail Subform Rules (`frmOrders` + `sfrmOrderLines`)
- Set **`LinkMasterFields = OrderID`**, **`LinkChildFields = OrderID`** on the subform control.
- Always **save header (`OrderDate`, `CustomerID`) first** before allowing child line entry (`If Me.NewRecord And Me.Dirty Then Me.Dirty = False`).
- Display live line total inside the **Subform Footer** (`=Sum(Nz([Qty],0)*Nz([UnitPrice],0))`), then reference it safely from Header (`=Nz([sfrmOrderLines].[Form]![txtSubTotal],0)`).
- Lock `AllowDeletions = False` on financial subforms — use a Void icon button instead!

## 4. Instant Unbound Live Search Pattern (Wildcard-Safe!)
Keep an unbound search box (`txtSearch`) in the Form Header; sanitize `'`, `*`, `?`, `[` so user input never crashes `LIKE` or enables filter injection:
```vba
Private Sub btnSearch_Click()
    Dim s As String
    s = Trim$(Nz(Me.txtSearch.Value, ""))
    s = Replace$(s, "'", "''")
    s = Replace$(s, "[", "[[]")
    s = Replace$(s, "*", "[*]")
    s = Replace$(s, "?", "[?]")
    If Len(s) = 0 Then
        Me.FilterOn = False
    Else
        Me.Filter = "CustomerName LIKE '*" & s & "*' OR OrderNo LIKE '*" & s & "*'"
        Me.FilterOn = True
    End If
End Sub

Private Sub txtSearch_Change()
    ' Optional LAN-safe search-as-you-type: use Me.TimerInterval = 350 debounce
    ' instead of querying BE on every single keystroke!
    Me.TimerInterval = 350
End Sub

Private Sub Form_Timer()
    Me.TimerInterval = 0
    Me.txtSearch.SetFocus
    btnSearch_Click
    Me.txtSearch.SelStart = Len(Nz(Me.txtSearch.Text, ""))
End Sub
```

## 5. Dialog Popups (`acDialog`), `OpenArgs` & Tab Order
- Open picker/detail popups modally: `DoCmd.OpenForm "frmCustomerEdit", , , "CustomerID=" & idVal, , acDialog, "EDIT|ADMIN"`.
- In `Tab Order`, click **`Auto Order`** then verify flow (`Left->Right` in LTR, **`Right->Left` in Arabic RTL!**).
- Set **`KeyPreview = True`** on entry forms to wire `F2 = Search`, `Esc = Clear/Close`, `Ctrl+S = Save`.

## 6. Top Verified Video References
- [How to Create a Data Entry Form in Microsoft Power Apps - A Tutorial](https://www.youtube.com/watch?v=ain4-sHf82g) — *MyExcelOnline.com* (`290,978` views, `EN`, `9` ch)
- [How to Make a Microsoft Access Dashboard](https://www.youtube.com/watch?v=owdyinQgNgM) — *MyExcelOnline.com* (`51,559` views, `EN`, `11` ch)
- [How to Create MENU using NAVIGATION form in Microsoft Access - Edcel](https://www.youtube.com/watch?v=lLunMSjd9xM) — *Edcelle John Gulfan* (`120,000+` views, `EN`)
