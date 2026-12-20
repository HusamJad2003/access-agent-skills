# Access ACE/Jet SQL Dialect, Parameterized Queries & Crosstabs

## 1. Key ACE SQL Differences vs SQL Server / PostgreSQL
| Feature | Microsoft Access (ACE SQL) | SQL Server / T-SQL |
| :--- | :--- | :--- |
| Wildcard (`LIKE`) | **`*`** and `?` (`ALIKE` uses `%` and `_`) | `%` and `_` |
| Date literals | **`#2026-12-20#`** (MUST be US `mm/dd/yyyy` or ISO `yyyy-mm-dd`!) | `'2026-12-20'` |
| String concat | **`&`** (null-safe vs `+`) | `CONCAT()` / `+` |
| Null replacement | `NZ(val, 0)` *(UI/DAO only! Fails in raw OleDb!)* / `IIf(IsNull(x),0,x)` | `ISNULL()` / `COALESCE()` |
| Top N rows | `SELECT TOP 10 ...` *(returns ties!)* | `TOP 10` / `OFFSET FETCH` |
| Conditional expression | `IIf(cond, a, b)` / `Switch(...)` *(no `CASE WHEN`!)* | `CASE WHEN ... THEN ... END` |
| Pivot matrix | **`TRANSFORM SUM(Amt) SELECT ... GROUP BY ... PIVOT Col IN ('Jan','Feb')`** | `PIVOT` / conditional `SUM` |
| Multi-JOIN rule | **Mandatory parentheses** around nested JOINs! | Flat JOIN chain allowed |
| Distinct count | No `COUNT(DISTINCT x)`! Use subquery: `SELECT COUNT(*) FROM (SELECT DISTINCT x ...)` | `COUNT(DISTINCT x)` |

## 2. Safe Parameterized Query Example (Zero SQL Injection!)
```sql
PARAMETERS [pFrom] DateTime, [pTo] DateTime, [pShiftID] Long;
SELECT o.OrderDate, c.CustomerName, SUM(l.Qty * l.UnitPrice) AS TotalSale
FROM (tblOrders AS o
  INNER JOIN tblCustomers AS c ON o.CustomerID = c.CustomerID)
  INNER JOIN tblOrderLines AS l ON o.OrderID = l.OrderID
WHERE o.OrderDate >= [pFrom] AND o.OrderDate < [pTo]
  AND o.ShiftID = [pShiftID]
  AND o.IsVoid = False
GROUP BY o.OrderDate, c.CustomerName
ORDER BY o.OrderDate DESC;
```

### Optional Filter Parameter Pattern (Report Search Screen!)
```sql
PARAMETERS [pCustomerID] Long, [pCity] Text (50), [pFrom] DateTime, [pTo] DateTime;
SELECT o.OrderID, o.OrderNo, o.OrderDate, c.CustomerName, c.City
FROM tblOrders AS o
INNER JOIN tblCustomers AS c ON o.CustomerID = c.CustomerID
WHERE ([pCustomerID] Is Null OR o.CustomerID = [pCustomerID])
  AND ([pCity] Is Null OR c.City = [pCity])
  AND o.OrderDate >= [pFrom] AND o.OrderDate < [pTo];
```

## 3. Running Sum SQL Patterns (Balances & Stock Ledger)
- **Method A (Correlated Subquery — works in queries & exports, read-only!):**
```sql
SELECT m.MoveID, m.MoveDate, m.ProductID, m.QtyDelta,
       (SELECT SUM(m2.QtyDelta)
        FROM tblStockMoves AS m2
        WHERE m2.ProductID = m.ProductID
          AND (m2.MoveDate < m.MoveDate
               OR (m2.MoveDate = m.MoveDate AND m2.MoveID <= m.MoveID))) AS RunningStock
FROM tblStockMoves AS m
ORDER BY m.ProductID, m.MoveDate, m.MoveID;
```
> **Tie-Breaker Rule:** Always include the unique PK (`MoveID <= m.MoveID`) when two rows share the same date — otherwise sums jump together!
- **Method B (Fastest on `>10K` rows!):** Use **Report `Running Sum = Over Group`** OR compute inside a single sequential `DAO.Recordset` pass writing into a temp report table.

## 4. Anti-Join Patterns (Find Orphans, Unsold Items & Missing Entries)
- **Pattern 1 (`LEFT JOIN ... WHERE rhs.PK IS NULL` — fastest in ACE!):**
```sql
-- Customers who have NEVER placed an order (or in a date range via subquery)
SELECT c.CustomerID, c.CustomerCode, c.CustomerName
FROM tblCustomers AS c
LEFT JOIN tblOrders AS o ON c.CustomerID = o.CustomerID
WHERE o.OrderID IS NULL AND c.IsActive = True;
```
- **Pattern 2 (`NOT EXISTS` — safe when NULLs exist on the right side!):**
```sql
-- Products with ZERO sales in Q4 2026
SELECT p.ProductID, p.SKU, p.ProductName
FROM tblProducts AS p
WHERE NOT EXISTS (
    SELECT 1
    FROM tblOrders AS o
    INNER JOIN tblOrderLines AS l ON o.OrderID = l.OrderID
    WHERE l.ProductID = p.ProductID
      AND o.OrderDate >= #2026-10-01# AND o.OrderDate < #2027-01-01#
      AND o.IsVoid = False
);
```
- **TRAP:** NEVER write `WHERE CustomerID NOT IN (SELECT CustomerID FROM tblOrders)` — if **even 1 row** in the subquery is `NULL`, Access returns **zero rows**!

## 5. Date-Gap & Missing Invoice Sequence Detectors
- **Missing Sales Days (requires preloaded `tblCalendar`):**
```sql
PARAMETERS [pStart] DateTime, [pEnd] DateTime;
SELECT cal.CalDate AS MissingBusinessDay
FROM tblCalendar AS cal
LEFT JOIN (
    SELECT DISTINCT DateValue(OrderDate) AS SaleDay
    FROM tblOrders
    WHERE OrderDate >= [pStart] AND OrderDate < [pEnd] AND IsVoid = False
) AS d ON cal.CalDate = d.SaleDay
WHERE cal.CalDate >= [pStart] AND cal.CalDate < [pEnd]
  AND cal.IsWeekend = False
  AND d.SaleDay IS NULL
ORDER BY cal.CalDate;
```
- **Missing Sequential Invoice Numbers (Fraud / Gap Audit!):**
```sql
-- Detects gaps inside numeric InvoiceSeq (e.g., 1001, 1002, 1004 -> flags 1002..1004!)
SELECT a.InvoiceSeq + 1 AS GapStart,
       (SELECT MIN(b.InvoiceSeq) - 1 FROM tblOrders AS b WHERE b.InvoiceSeq > a.InvoiceSeq) AS GapEnd
FROM tblOrders AS a
WHERE NOT EXISTS (SELECT 1 FROM tblOrders AS c WHERE c.InvoiceSeq = a.InvoiceSeq + 1)
  AND a.InvoiceSeq < (SELECT MAX(InvoiceSeq) FROM tblOrders)
ORDER BY a.InvoiceSeq;
```

## 6. Fixed-Column Crosstab (`TRANSFORM ... PIVOT ... IN (...)`)
Always specify **`IN (...)`** so months/regions with zero sales still render predictable columns (otherwise Reports & Excel links crash when `"Feb"` disappears!):
```sql
PARAMETERS [pYear] Long;
TRANSFORM NZ(SUM(l.Qty * l.UnitPrice), 0) AS SalesAmt
SELECT p.ProductName
FROM (tblOrders AS o
  INNER JOIN tblOrderLines AS l ON o.OrderID = l.OrderID)
  INNER JOIN tblProducts AS p ON l.ProductID = p.ProductID
WHERE Year(o.OrderDate) = [pYear] AND o.IsVoid = False
GROUP BY p.ProductName
PIVOT Format(o.OrderDate, "mmm") IN ("Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec");
```
*(In ACE SQL, **always declare `PARAMETERS` explicitly** on Crosstabs — omitting it causes Error 3070!)*

## 7. Top Verified Video References
- [Access Advanced Tutorial](https://www.youtube.com/watch?v=Oq6vMEzTzX4) — *Learn Skills Daily* (`308,314` views, `EN`, `33` ch)
- [Access Intermediate Tutorial](https://www.youtube.com/watch?v=6dizRi3KTE8) — *Learn Skills Daily* (`6,721` views, `EN`, `21` ch)
- [Microsoft Access How to Use the Append Query](https://www.youtube.com/watch?v=WeqDJYkDZms) — *jargonfreehelp* (`192,642` views, `EN`, `0` ch)
- [How to Create a Delete Query in Microsoft Access](https://www.youtube.com/watch?v=nC5UgB6XUBM) — *Excel, Word and PowerPoint Tutorials from Howtech* (`137,731` views, `EN`, `0` ch)
