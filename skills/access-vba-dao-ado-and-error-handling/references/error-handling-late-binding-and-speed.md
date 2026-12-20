# Error Logging, Late Binding (Excel/Outlook/PPT) & Performance

## 1. Canonical Error-Handling Skeleton (Every Public Sub/Function!)
```vba
Option Explicit

Public Function DoBusinessTask(ByVal recordId As Long) As Boolean
    Const PROC_NAME As String = "modOps.DoBusinessTask"
    On Error GoTo ErrHandler
    Application.Echo False
    DoCmd.Hourglass True

    ' --- business logic ---
    DoBusinessTask = True

CleanExit:
    On Error Resume Next
    DoCmd.Hourglass False
    Application.Echo True
    Exit Function

ErrHandler:
    LogAccessError PROC_NAME, Err.Number, Err.Description & " [ID=" & recordId & "]"
    MsgBox "Error " & Err.Number & ": " & Err.Description, vbExclamation, "System Alert"
    DoBusinessTask = False
    Resume CleanExit
End Function
```
- **Ban bare `On Error Resume Next`** over business logic — restrict it strictly to `1–3` cleanup/existence lines followed immediately by `On Error GoTo 0`!
- **`sys_ErrorLog` Schema:** `ErrorID AutoNumber PK | LoggedAt DateTime | ProcName Text(120) | ErrNumber Long | ErrDescription Text(255) | UserName Text(60)` (written via `LogAccessError` in `modAccessErrorAndSpeed.bas`!).

## 2. Late Binding Eliminates "MISSING: Reference" Crashes!
Replace Early Binding (`Dim xl As Excel.Application`) with **Late Binding** so your `.ACCDE` runs identically on Office 2016, 2019, 2021, and M365 across every employee PC (mixed 32/64-bit too!):

| Target Library | Late-Bound ProgID | Key Enum Constants to Declare Locally |
| :--- | :--- | :--- |
| **Excel** | `CreateObject("Excel.Application")` | `xlUp = -4162`, `xlToLeft = -4159`, `xlTypePDF = 0` |
| **Outlook** | `CreateObject("Outlook.Application")` | `olMailItem = 0` |
| **PowerPoint** | `CreateObject("PowerPoint.Application")` | `ppSaveAsPDF = 32`, `ppFixedFormatTypePDF = 2` |
| **FileSystemObject** | `CreateObject("Scripting.FileSystemObject")` | *(no numeric constants needed)* |
| **Dictionary** | `CreateObject("Scripting.Dictionary")` | `vbTextCompare = 1`, `vbBinaryCompare = 0` |
| **UTF-8 Stream** | `CreateObject("ADODB.Stream")` | `adTypeText = 2`, `adTypeBinary = 1`, `adSaveCreateOverWrite = 2` |
| **HTTP / OData** | `CreateObject("MSXML2.ServerXMLHTTP.6.0")` | `setTimeouts resolve, connect, send, receive` (ms) |

**Rule:** Never leak `EXCEL.EXE` or `POWERPNT.EXE`! Always close workbooks/presentations and call `.Quit` **inside `CleanExit:`**, checking `If Not xlApp Is Nothing Then`.

## 3. Top 5 VBA Speed Traps to Kill
1. **Avoid `DLookup`/`DSum` inside `For Each` / `Do While` loops** — preload ONE `SELECT ... GROUP BY` `DAO.Recordset` into a `Scripting.Dictionary` (`O(1)` lookup -> **50x–200x faster**!).
2. **Keep a persistent hidden dummy form** (`frmKeepOpen`, `Visible = False`) bound to 1 small BE table on multi-user LANs — holds `.laccdb` lock open so form opens drop from `1.8 s` to **`0.15 s`** (**3×–10× faster!**).
3. **Toggle `Application.Echo False` + `DoCmd.Hourglass True`** during batch redraws and **always** restore inside `CleanExit:`!
4. **Use `Form.Painting = False`** during heavy dynamic control styling loops, then `Me.Painting = True`.
5. **Run `Debug > Compile` + `Compact & Repair`** before generating `.ACCDE` (catches dead typos & shrinks bloated bytecode!).

## 4. 64-Bit Office `PtrSafe` API Guard
If declaring any Windows API (e.g., `Sleep`, `ShellExecute`), ALWAYS wrap for 32-bit + 64-bit Office compatibility:
```vba
#If VBA7 Then
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If
```
*(Without `PtrSafe`, compiling on 64-bit M365 fails immediately!)*
