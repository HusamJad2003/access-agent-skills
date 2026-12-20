---
name: access-vba-dao-ado-and-error-handling
description: Write fast, bug-free Access VBA with Option Explicit, DAO vs ADO recordsets, transactions, QueryDef.Parameters, sys_ErrorLog, Late Binding, and zero SQL injection.
---

# access-vba-dao-ado-and-error-handling

Write fast, bug-free Access VBA with Option Explicit, DAO vs ADO recordsets, transactions, QueryDef.Parameters, sys_ErrorLog, Late Binding, and zero SQL injection.

## Hard Engineering Guards
- **ALWAYS:** `Option Explicit`, explicit **`DAO.Database` / `DAO.Recordset`**, `Set rs = Nothing` cleanup in `CleanExit:`, and **`dbFailOnError`** on every `.Execute` call!
- **ALWAYS:** Wrap multi-table financial postings (Invoice Header + Lines + Stock Move + GL Entry!) in **`ws.BeginTrans ... ws.CommitTrans`** with **`ws.Rollback`** on error!
- **NEVER:** Concatenate raw user textbox strings into SQL (`"... WHERE Name='" & Me.txt & "'"` → SQL injection + breaks on O'Brien!) — use **`QueryDef.Parameters`**!
- **Verify:** `Debug > Compile` succeeds with `0` errors before deploying `.ACCDE`; zero `On Error Resume Next` swallowing real failures.

## Full References
- [dao-transactions-and-querydefs.md](./references/dao-transactions-and-querydefs.md) — DAO vs ADO, Transactions & Parameterized QueryDefs
- [error-handling-late-binding-and-speed.md](./references/error-handling-late-binding-and-speed.md) — Error Logging, Late Binding (Excel/Outlook/PPT) & Performance
