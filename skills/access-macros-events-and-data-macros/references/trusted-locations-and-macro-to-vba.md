# Trusted Locations, Bypass Shift Key & Macro-to-VBA Migration

## 1. Trusted Deployment Checklist (Zero Security Prompts, Zero Recklessness!)
1. **Register ONLY the dedicated local FE folder** (e.g., `%LOCALAPPDATA%\CompanyApp\`) under **`File > Options > Trust Center > Trust Center Settings > Trusted Locations > Add new location...`**.
   - **NEVER** trust `C:\`, `Desktop\`, `Downloads\`, or `Temp\`!
   - For network UNC locations, check *Allow Trusted Locations on my network* **only if strictly controlled by IT AD/GPO** (still keep FE local!).
2. **Unblock Downloaded `.accdb`/`.accde` Safely (MotW):**
   ```powershell
   Unblock-File -Path "$env:LOCALAPPDATA\CompanyApp\Company_FE.accde"
   ```
   *(Never tell users to click "Enable all macros without notification" in Trust Center!)*
3. **Keep `Disable all macros with notification`** enabled as global baseline so unknown emailed files still warn users.

## 2. Managing `AllowBypassKey` (`Shift` Startup Bypass)
- **Master Dev `.accdb`:** Keep `AllowBypassKey = True` so admins can hold **`Shift`** during open to inspect tables/VBA safely!
- **Production `.accde` Copy:** Flip `AllowBypassKey = False` **only inside the compiled release copy**, keeping an emergency Admin unlock script stored safely offline:
```vba
Public Sub SetBypassKeyEnabled(ByVal dbPath As String, ByVal allowShift As Boolean)
    Dim db As DAO.Database
    Dim prop As DAO.Property
    Set db = DBEngine.Workspaces(0).OpenDatabase(dbPath)
    On Error Resume Next
    db.Properties("AllowBypassKey") = allowShift
    If Err.Number = 3270 Then ' Property not found yet -> create it
        Err.Clear
        Set prop = db.CreateProperty("AllowBypassKey", dbBoolean, allowShift)
        db.Properties.Append prop
    End If
    On Error GoTo 0
    db.Close
    Set prop = Nothing: Set db = Nothing
End Sub
```

## 3. When & How to Convert Macros to VBA
Convert whenever a macro exceeds **`~10` steps** or requires **`BeginTrans/Rollback`**, **`QueryDef.Parameters`**, **late-bound Excel/Outlook/PPT COM**, HTTP calls, or structured error logging!

### 6-Step Macro-to-VBA Cleanup Checklist
1. Open Macro in Design View -> **`Database Tools > Convert Macros to Visual Basic`**.
2. Check *Add error handling* & *Include macro comments*.
3. Add **`Option Explicit`** at line 1 of the generated module!
4. Replace every **`DoCmd.SetWarnings False / DoCmd.RunSQL`** pair with **`CurrentDb.Execute sql, dbFailOnError`** (or **`RunParamActionQuery`** inside `modAccessErrorAndSpeed.bas`!).
5. Wire the `Err:` block to **`LogAccessError`** (writing `sys_ErrorLog`!).
6. Run **`Debug > Compile`** -> verify `0` errors -> delete the retired Macro once button events point to VBA!

## 4. Quick Security Audit Before Distributing `.accde`
- Search all VBA modules for hardcoded passwords, `Shell`, `PowerShell`, `Kill`, `URLDownloadToFile`, or plaintext API tokens (use `Environ$()`!).
- Confirm `sys_ErrorLog` & `sys_AuditLog` exist and record user + timestamp.
- Confirm **`AutoExec`** verifies UNC BE connectivity cleanly before displaying the Login screen.
