# Native Arabic RTL Mirroring, Font Metrics & BiDi Safety

## 1. Mirroring Checklist (LTR ↔ Arabic RTL)
1. **Form/Report Property `Orientation`:** Set **`Right-to-Left`** (`1`) — moves record navigation, vertical scrollbar, header anchor, and tab direction cleanly to the right!
2. **Coordinate Mirror Formula (`LTR` → `RTL`):**
   ```text
   x_rtl = containerWidth - x_ltr - controlWidth
   ```
   Apply consistently across headers, navigation rail (`#1E293B` moves to **Right edge**!), subform workspace, and buttons.
3. **Command Buttons & Labels:** Load single active display language from `tbl_i18n` (`Key | AR | EN | FR`) inside `Form_Load` / `Report_Open` — avoid cramming `"اسم العميل / Customer Name"` into tiny overlapping buttons!
4. **Separate Label & Blank/Date Controls:** Avoid `"التاريخ: ___/___/2026"` in 1 label — put Arabic label right (`RTL`) and date blank left (`LTR`, `2026 / ___ / ___`).
5. **Western Digits (`0–9`):** Standardize numeric ledgers, invoice numbers, barcodes & exports in Western `0–9` (`Numeral Shapes = National/System` check!) so OCR/POS/Excel/ERP imports never fail on Eastern Arabic-Indic digits (`٠١٢٣`).

## 2. Arabic RTL Report Margin & `CanGrow` Overlap Fixes
| Defect Observed in PDF | Root Cause | Exact Fix |
| :--- | :--- | :--- |
| Final Arabic letter (`ن` / `ي` / `ة`) cut off | Right margin `0–4 mm` | Set Report `Right Margin >= 10 mm` + textbox `RightMargin = 0.08 cm` |
| Wrapped line 2 clipped vertically | Fixed height `< 0.60 cm` or 1-twip control overlap | Set `CanGrow = Yes`, `Height >= 0.60 cm` (`10 pt`), **zero overlap**, `0.5 mm` gap |
| Parent line stops while sibling grows | Textbox borders draw independently | Switch to **Tabular Layout** OR draw vertical lines via `Me.Line (x,0)-(x,Me.Height)` |
| IBAN / Phone / Invoice code flips (`INV-2026-01` → `01-2026-INV`) | `ReadingOrder = RTL` on ASCII token | Set **`ReadingOrder = Left-to-Right`** (`1`) explicitly on ID/Code/Phone/IBAN/Email controls! |
| Blurry Arabic letters on print | Transparent PNG behind text or bitmap font | Remove background image / use vector **`Segoe UI`** or **`Tahoma`** |

## 3. Recommended Windows Font Pairings & Metrics
| Script | Primary Font | Fallback Font | Body Size | Min Control Height |
| :--- | :--- | :--- | :--- | :--- |
| **Arabic RTL / Bilingual** | **`Segoe UI`** | `Tahoma` | `10 pt` (`9.5 pt` dense) | **`0.60–0.65 cm`** |
| **English / French LTR** | **`Segoe UI`** | `Calibri` | `9.5–10 pt` | `0.52–0.58 cm` |
| **Thermal `80mm` POS** | `Tahoma` Bold / `Segoe UI` | `Arial` | `8.5–9 pt` | `0.48 cm` (`CanGrow=Yes`) |
| **Monospace Codes/SQL** | `Consolas` | `Courier New` | `9 pt` | `0.55 cm` |

*(Avoid bundling custom third-party Arabic fonts like `Cairo` unless installed on **every** client PC — Windows falls back inconsistently in Access PDF export!)*

## 4. Pure-ASCII `tbl_i18n` Loader & `ChrW$` Helper Table
Never type raw Arabic literals inside `.bas` modules (turns into `?????` on Windows-1252 PCs!). Store UI strings in UTF-16 table **`tbl_i18n`**, loaded cleanly on open:
```vba
Public Sub ApplyFormLanguage(ByVal frm As Form, ByVal langCode As String)
    Dim db As DAO.Database, rs As DAO.Recordset
    Dim ctrl As Control, keyName As String, colName As String
    On Error GoTo ErrHandler

    colName = IIf(UCase$(langCode) = "AR", "LabelAR", "LabelEN")
    frm.Orientation = IIf(UCase$(langCode) = "AR", 1, 0) ' 1=RightToLeft, 0=LeftToRight

    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT MsgKey, LabelAR, LabelEN FROM tbl_i18n;", dbOpenSnapshot)
    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1
    Do While Not rs.EOF
        dict(CStr(rs!MsgKey)) = Nz(rs.Fields(colName).Value, CStr(rs!MsgKey))
        rs.MoveNext
    Loop
    rs.Close

    For Each ctrl In frm.Controls
        keyName = Trim$(ctrl.Tag) ' Put MsgKey in Tag property!
        If Len(keyName) > 0 And dict.Exists(keyName) Then
            Select Case ctrl.ControlType
                Case acLabel, acCommandButton
                    ctrl.Caption = dict(keyName)
            End Select
        End If
    Next ctrl

CleanExit:
    Set rs = Nothing: Set db = Nothing: Set dict = Nothing
    Exit Sub
ErrHandler:
    LogAccessError "ApplyFormLanguage:" & frm.Name, Err.Number, Err.Description
    Resume CleanExit
End Sub
```

### Common Pure-ASCII `ChrW$` Sequences (For Fallback Alerts)
| Word | Meaning | Pure-ASCII VBA Expression |
| :--- | :--- | :--- |
| Save | حفظ | `ChrW$(&H62D) & ChrW$(&H641) & ChrW$(&H638)` |
| Error | خطأ | `ChrW$(&H62E) & ChrW$(&H637) & ChrW$(&H623)` |
| Alert | تنبيه | `ChrW$(&H62A) & ChrW$(&H646) & ChrW$(&H628) & ChrW$(&H64A) & ChrW$(&H647)` |
| Arabic `MsgBox` flag | Right-aligned RTL dialog | `vbMsgBoxRtlReading + vbMsgBoxRight` |
