# Error Logging, Late Binding (Excel/Outlook/PPT) & Performance

## Late Binding Eliminates "MISSING Reference" Crashes!
Replace Early Binding (`Dim xl As Excel.Application`) with Late Binding (`Dim xl As Object: Set xl = CreateObject("Excel.Application")`) so your `.ACCDE` runs identically on Office 2016, 2019, 2021, and M365 across every employee PC!
## Top 4 VBA Speed Traps to Kill
1. Avoid `DLookup`/`DSum` inside `For Each` loops (use one `SELECT ... GROUP BY` `DAO.Recordset` or `Scripting.Dictionary`!).
2. Keep a persistent hidden dummy form bound to `1` BE table on multi-user LANs (`LDB` lock stays open → `3×–10×` faster form opens!).
3. Toggle `Application.Echo False` during heavy redraws and restore in `CleanExit:`!
4. Remember **`Debug > Compile`** + `Compact & Repair` before building `.ACCDE`!
