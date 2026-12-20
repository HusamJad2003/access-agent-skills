# Access ACE/Jet SQL Dialect, Parameterized Queries & Crosstabs

## Key ACE SQL Differences vs SQL Server / PostgreSQL
| Feature | Microsoft Access (ACE SQL) | SQL Server / T-SQL |
| :--- | :--- | :--- |
| Wildcard (`LIKE`) | **`*`** and `?` (`ALIKE` uses `%`) | `%` and `_` |
| Date literals | **`#2026-12-20#`** (MUST be US `mm/dd/yyyy` or ISO `yyyy-mm-dd`!) | `'2026-12-20'` |
| String concat | **`&`** (null-safe vs `+`) | `CONCAT()` / `+` |
| Top N rows | `SELECT TOP 10 ...` *(returns ties!)* | `TOP 10` / `OFFSET FETCH` |
| Pivot matrix | **`TRANSFORM SUM(Amt) SELECT ... GROUP BY ... PIVOT Col IN ('Jan','Feb')`** | `PIVOT` / conditional `SUM` |
| Multi-JOIN rule | **Mandatory parentheses** around nested JOINs! | Flat JOIN chain allowed |

## Safe Parameterized Query Example
```sql
PARAMETERS [pFrom] DateTime, [pTo] DateTime, [pShiftID] Long;
SELECT o.OrderDate, c.CustomerName, SUM(l.Qty * l.UnitPrice) AS TotalSale
FROM (tblOrders AS o
  INNER JOIN tblCustomers AS c ON o.CustomerID = c.CustomerID)
  INNER JOIN tblOrderLines AS l ON o.OrderID = l.OrderID
WHERE o.OrderDate >= [pFrom] AND o.OrderDate < [pTo]
  AND o.ShiftID = [pShiftID]
GROUP BY o.OrderDate, c.CustomerName
ORDER BY o.OrderDate DESC;
```

## Top Verified Video References
- [Access Advanced Tutorial](https://www.youtube.com/watch?v=Oq6vMEzTzX4) — *Learn Skills Daily* (`308,314` views, `EN`, `33` ch)
- [Access Intermediate Tutorial](https://www.youtube.com/watch?v=6dizRi3KTE8) — *Learn Skills Daily* (`6,721` views, `EN`, `21` ch)
- [Microsoft Access How to Use the Append Query](https://www.youtube.com/watch?v=WeqDJYkDZms) — *jargonfreehelp* (`192,642` views, `EN`, `0` ch)
- [How to Create a Delete Query in Microsoft Access](https://www.youtube.com/watch?v=nC5UgB6XUBM) — *Excel, Word and PowerPoint Tutorials from Howtech* (`137,731` views, `EN`, `0` ch)
