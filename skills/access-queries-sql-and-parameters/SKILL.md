---
name: access-queries-sql-and-parameters
description: "Write fast, safe Access ACE/Jet SQL queries: parameterized queries, JOINs, GROUP BY, Crosstab TRANSFORM/PIVOT, Action queries, Pass-Through SQL, and updatability fixes."
---

# access-queries-sql-and-parameters

Write fast, safe Access ACE/Jet SQL queries: parameterized queries, JOINs, GROUP BY, Crosstab TRANSFORM/PIVOT, Action queries, Pass-Through SQL, and updatability fixes.

## Hard Engineering Guards
- **ALWAYS:** Use **`PARAMETERS [pStart] DateTime;`** / `QueryDef.Parameters` for filters & user inputs (prevents SQL injection and `#12/31/2026#` locale bugs!).
- **ALWAYS:** Qualify outer joins cleanly (`LEFT JOIN` with Access mandatory parentheses `(A INNER JOIN B ON ...) LEFT JOIN C ON ...`).
- **NEVER:** Wrap indexed filter columns inside functions (`WHERE Year(OrderDate)=2026` disables index seek — use `WHERE OrderDate >= #2026-01-01# AND OrderDate < #2027-01-01#`!).
- **Verify:** Zero parameter prompt typos, Action Queries wrapped in `BeginTrans/Rollback` (`dbFailOnError`), Crosstabs declare explicit `IN (...)` column headers for reports.

## Full References
- [ace-sql-dialect-and-parameters.md](./references/ace-sql-dialect-and-parameters.md) — Access ACE/Jet SQL Dialect, Parameterized Queries & Crosstabs
- [updatable-queries-and-performance.md](./references/updatable-queries-and-performance.md) — Fixing Non-Updatable Queries & Index-Seek Optimization
