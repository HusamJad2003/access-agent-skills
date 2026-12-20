# Form BeforeUpdate Validation, Dirty Prompts & Modal Dialogs

## Mandatory Save Gate (`Form_BeforeUpdate`)
Never trust button-click validation alone (users press `PageDown`, close window, or hit `Tab` past the last field!). Put **all mandatory rules inside `Form_BeforeUpdate(Cancel As Integer)`**:
```vba
Private Sub Form_BeforeUpdate(Cancel As Integer)
    If Len(Trim$(Nz(Me.CustomerID, ""))) = 0 Then
        MsgBox "Select a customer before saving.", vbExclamation
        Me.CustomerID.SetFocus
        Cancel = True
    End If
End Sub
```
- **Cascading ComboBoxes:** Requery `cboProduct.Requery` inside `cboCategory_AfterUpdate`, and clear stale child value (`Me.cboProduct = Null`).
- **Continuous Form Polish:** Alternate row color `#F8FAFC`, `0` border cages, conditional formatting for `OVERDUE`/`SHORTAGE` paired with clear text!
