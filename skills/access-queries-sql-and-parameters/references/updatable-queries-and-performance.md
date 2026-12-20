# Fixing Non-Updatable Queries & Index-Seek Optimization

## Why an Access Query Turns Read-Only ("RecordSet Is Not Updatable")
1. Contains **`GROUP BY`**, `DISTINCT`, `UNION`, or Crosstab (`TRANSFORM`).
2. Joins a table missing a **Primary Key / Unique Index** on the join column.
3. Joins `>2` unrelated tables or mixes incompatible outer joins.
4. **Fix:** Put totals/aggregates in a **separate read-only subform or `DSum` / cached KPI query**, keeping editable data-entry forms bound directly to `1` base table (or clean `1:1`/indexed `1:N` query)!

## Top 4 Performance Wins
- Use **Sargable date ranges** (`>= Start AND < EndNextDay`) instead of `Format(dt,"yyyy-mm")`.
- Move heavy multi-table joins into **SQL Server Views + Pass-Through Queries** once migrated.
- Replace slow `DLookup` loops inside queries with **`LEFT JOIN`** lookup tables!
