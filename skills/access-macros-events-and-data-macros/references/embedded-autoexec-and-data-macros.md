# AutoExec, AutoKeys & Table Data Macros (Access Triggers)

## Essential Table Data Macros (Database-Level Integrity!)
- **`BeforeChange`:** Stamp `ModifiedAt = Now()`, enforce `UnitPrice >= 0`, reject closed-period dates via `RaiseError`!
- **`AfterInsert` / `AfterUpdate`:** Append immutable row into `sys_AuditLog` (works even without opening a Form — Access equivalent of SQL Server Triggers!).
- **Anti-Recursion Guard:** Check `If Updated("TotalAmount") Then` before modifying sibling fields inside `AfterUpdate`!

## Useful Macro Actions (`No-VBA`)
- `OpenForm` / `OpenReport` (`Where Condition`), `BrowseTo` (Navigation Control tab swap), `SetTempVar` (pass session user/role safely), `ExportWithFormatting` (PDF), `MessageBox`.

## Top Verified Video References
- [How to Create Cascading Combo Boxes in Microsoft Access - Step-by-St](https://www.youtube.com/watch?v=WFSvnT9LHn0) — *TecKnowledge LLC* (`111,071` views, `EN`, `11` ch)
- [How to Automatically Update Fields in Microsoft Access - Data Macros](https://www.youtube.com/watch?v=gtQUIpIKJZc) — *TecKnowledge LLC* (`9,836` views, `EN`, `19` ch)
- [How to Auto-Fill Fields in Microsoft Access Using Macros - SetValue ](https://www.youtube.com/watch?v=_RwN0vp4khE) — *TecKnowledge LLC* (`12,041` views, `EN`, `10` ch)
- [How to Create a Login Form in Access using VBA (Step by Step for Beg](https://www.youtube.com/watch?v=EHDlMUXgG6s) — *Programming For Everybody* (`196,003` views, `EN`, `0` ch)
