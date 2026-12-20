# Form `BeforeUpdate` Validation, `Dirty`/`Undo`, Error UX & Cascading Combos

## 1. Mandatory Save Gate (`Form_BeforeUpdate` — Never Trust Button Clicks Alone!)
Users press `PageDown`, `Tab` past the last field, scroll the mouse wheel, or click the window `X`! Put **ALL mandatory validation inside `Form_BeforeUpdate(Cancel As Integer)`**:
```vba
Private Sub Form_BeforeUpdate(Cancel As Integer)
    If Len(Trim$(Nz(Me.CustomerID.Value, ""))) = 0 Then
        MsgBox "Select a customer before saving.", vbExclamation, "Validation"
        Me.CustomerID.SetFocus
        Cancel = True
        Exit Sub
    End If

    If Nz(Me.OrderDate.Value, 0) <= DateSerial(2020, 1, 1) Then
        MsgBox "Enter a valid order date.", vbExclamation, "Validation"
        Me.OrderDate.SetFocus
        Cancel = True
        Exit Sub
    End If

    ' Audit trail stamp on every save
    If Me.NewRecord Then
        Me.CreatedBy = Environ$("USERNAME")
        Me.CreatedAt = Now()
    End If
    Me.ModifiedBy = Environ$("USERNAME")
    Me.ModifiedAt = Now()
End Sub
```

## 2. `Me.Dirty`, `Me.Undo` & `OldValue` Field-Level Change Tracking
```vba
' Explicit Cancel / Revert button on Data Entry Form
Private Sub btnCancelEdit_Click()
    If Me.Dirty Then
        If MsgBox("Discard unsaved changes?", vbYesNo + vbQuestion, "Undo") = vbYes Then
            Me.Undo
        End If
    End If
End Sub

' Audit critical price/credit-limit changes in Form_BeforeUpdate (BEFORE commit!)
Private Sub LogCreditLimitDelta(ByVal custId As Long)
    If Not Me.NewRecord Then
        If Nz(Me.CreditLimit.OldValue, 0) <> Nz(Me.CreditLimit.Value, 0) Then
            WriteAuditLogEntry "tblCustomers", CStr(custId), "UPDATE", _
                               "CreditLimit", CStr(Nz(Me.CreditLimit.OldValue, 0)), _
                               CStr(Nz(Me.CreditLimit.Value, 0))
        End If
    End If
End Sub
```
- **Prevent Unintended Close With `Form_Unload`:** Warn if `Me.Dirty` or keep explicit **Save / Cancel** bar clearly visible (`#185C37` Save + `#64748B` Undo).
- **Disable Mouse Wheel Record Jump:** In Form Design set `AllowAdditions` intentionally and guide users via explicit `New` / `Save` / `Prev` / `Next` buttons so records aren't silently auto-saved!

## 3. Friendly `Form_Error` Messages (Kills Cryptic Jet/ACE Popups!)
```vba
Private Sub Form_Error(DataErr As Integer, Response As Integer)
    Select Case DataErr
        Case 3022 ' Duplicate unique index
            MsgBox "This Code/Barcode already exists. Enter a unique value.", vbExclamation
            Response = acDataErrContinue
        Case 3314 ' Required field missing
            MsgBox "A mandatory field is blank. Complete highlighted fields.", vbExclamation
            Response = acDataErrContinue
        Case 3201 ' Foreign key violation
            MsgBox "Related parent record not found.", vbExclamation
            Response = acDataErrContinue
        Case 7787 ' Multi-user write conflict
            MsgBox "Another user updated this record first. Re-open to refresh.", vbInformation
            Response = acDataErrContinue
        Case Else
            LogAccessError Me.Name & ".Form_Error", DataErr, AccessError(DataErr)
            Response = acDataErrDisplay
    End Select
End Sub
```

## 4. Cascading `ComboBox` & `NotInList` Quick-Add
- **Cascading Pattern (`Category -> Product`):** Set `cboProduct.RowSource = "SELECT ProductID, ProductName FROM tblProducts WHERE CategoryID = [Forms]![frmOrder]![cboCategory] ORDER BY ProductName;"`. Inside `cboCategory_AfterUpdate`:
```vba
Private Sub cboCategory_AfterUpdate()
    Me.cboProduct.Value = Null   ' CRITICAL: clear stale child selection!
    Me.cboProduct.Requery
End Sub
```
- **Continuous Form Gotcha:** Cascading combos in continuous rows blank out text on sibling rows! **Fix:** Stack a **bound read-only textbox** (`ProductName`) directly over the ComboBox dropdown arrow or include `LEFT JOIN tblProducts` in the continuous subform query.
- **`NotInList` Auto-Add (`LimitToList = Yes`):** Prompt user *"Add new City 'X'?"* -> `INSERT` safely -> return `Response = acDataErrAdded`.

## 5. Continuous Form Visual Polish
- Alternate row color `#F8FAFC`, `0` heavy gridline cages (`Horizontal` hairline `#E2E8F0` only!), `BorderStyle = Transparent` on locked display columns, **Conditional Formatting** for `OVERDUE`/`SHORTAGE` paired with clear text!
- Set **`RecordSelectors = No`**, **`NavigationButtons = No`** (use clean custom footer counters `Record 1 of 42` for app-like polish!).
