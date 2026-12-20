# Fixing Non-Updatable Queries & Index-Seek Optimization

## 1. Why an Access Query Turns Read-Only ("RecordSet Is Not Updatable")
| # | Root Cause | Diagnostic Sign | Exact Fix |
| :-: | :--- | :--- | :--- |
| **1** | Contains **`GROUP BY`**, `DISTINCT`, `UNION`, or Crosstab (`TRANSFORM`) | Aggregates or dedup present | Move totals into a separate read-only subform or cached KPI query; bind entry form to base table! |
| **2** | Joined table lacks a **Primary Key / Unique Index** on join col | 1:N join cannot resolve unique row | Add PK or `UNIQUE` index on parent key column. |
| **3** | Uses **correlated subquery** in `SELECT` | `(SELECT SUM(...) ...)` column | Replace with Report `RunningSum`, `DSum` textbox on Form, or temp summary table. |
| **4** | Joins `>2` unrelated tables or mixes incompatible `LEFT`/`RIGHT` joins | Ambiguous outer path | Edit **only** `Order` + `OrderLines` via **Form + Subform** (`LinkMasterFields`/`LinkChildFields`)! |
| **5** | Linked **SQL Server View** missing unique index metadata | Read-only after ODBC link | Pick unique key column when linking, or run `CREATE UNIQUE INDEX ... ON dbo.vwX(ID)` in Access! |
| **6** | Missing **file write permission** or `.laccdb` lock folder issue | Everyone read-only | Grant `Modify` NTFS permission on BE folder (NOT `Read Only`!). |
| **7** | `Unique Values = Yes` (`SELECT DISTINCT`) set accidentally | Property sheet trap | Change `Unique Values` to `No` in Query Design Properties. |

## 2. Sargable Predicate Rewrite Table (`Index Seek` vs Full Table Scan!)
Wrapping an indexed column inside a function forces ACE to read **every single row** across the LAN!

| Slow Non-Sargable (`FULL SCAN`) | Fast Sargable (`INDEX SEEK`) |
| :--- | :--- |
| `WHERE Year(OrderDate) = 2026` | `WHERE OrderDate >= #2026-01-01# AND OrderDate < #2027-01-01#` |
| `WHERE Format(OrderDate,"yyyy-mm") = '2026-12'` | `WHERE OrderDate >= #2026-12-01# AND OrderDate < #2027-01-01#` |
| `WHERE Left(CustomerCode, 3) = 'VIP'` | `WHERE CustomerCode LIKE 'VIP*'` |
| `WHERE UCase(CustomerName) = 'AHMED'` | `WHERE CustomerName = 'Ahmed'` *(ACE default collation is case-insensitive!)* |
| `WHERE NZ(IsVoid, False) = False` | `WHERE IsVoid = False` *(with `Required = Yes`, `Default = No`!)* |
| `WHERE Qty * 10 > 50` | `WHERE Qty > 5` |

## 3. ACE `JET Showplan` Query Optimizer Diagnostics
Enable Microsoft's hidden execution-plan logger on a **dev PC only** (disable afterward so `showplan.out` doesn't grow forever!):
1. Registry key: `HKLM\SOFTWARE\Microsoft\Office\ClickToRun\REGISTRY\MACHINE\Software\Microsoft\Jet\4.0\Engines\Debug` (or `ACE\Engines\Debug`) -> DWORD/String `JETSHOWPLAN = "ON"`.
2. Run your query -> inspect `Documents\showplan.out`.
3. Look for **`using index 'IX_Orders_Date'`** (good!) vs **`table scan`** (add index or rewrite Sargable!).
4. Delete/set `JETSHOWPLAN = "OFF"` immediately after benchmarking.

## 4. Top 5 Performance Wins (LAN & Large `.accdb`!)
1. **Replace `DLookup`/`DSum` inside query columns** with **`LEFT JOIN`** lookup tables — `DLookup` inside a `10,000`-row query triggers **`10,000` separate queries**!
2. **Enable Subdatasheet Name = `[None]`** on all tables (`Table Design > Property Sheet > Subdatasheet Name`) — huge speed boost when opening split tables!
3. **Turn off `Track name AutoCorrect`** (`File > Options > Current Database > Name AutoCorrect Options`) in production (major source of slow opens & corruption!).
4. **Compact & Repair** BE monthly (offline!) to refresh table statistics so ACE picks fresh index plans.
5. **Move heavy multi-table joins into SQL Server Views + Pass-Through Queries** once migrated (`ReturnsRecords = True`, executes 100% on server CPU, sends only result rows across the wire!).
