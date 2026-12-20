# Upsizing Access BE to SQL Server Express / Azure SQL / Dataverse

## 1. When to Upsize (Concrete Triggers)
- File size crosses **`1.2 GB`** (`2 GB` hard cap approaching) OR **`> 15–20`** concurrent LAN writers OR **remote / Wi-Fi / mobile** branches needed OR **strict RBAC / SSO / Entra ID / SOC2** compliance.

## 2. `SSMA` Pre-Migration Audit SQL Queries (Run BEFORE Opening SSMA!)
Run these queries against the live `.accdb` BE copy to catch migration blockers early:
```sql
-- 1) Invalid pre-1753 dates (SQL Server DATETIME crashes! Use DATETIME2!)
SELECT OrderID, OrderDate
FROM tblOrders
WHERE OrderDate < #1900-01-01# OR OrderDate > #2100-12-31#;

-- 2) Orphaned Foreign Key rows (breaks FK constraints during SQL import!)
SELECT l.LineID, l.OrderID
FROM tblOrderLines AS l
LEFT JOIN tblOrders AS o ON l.OrderID = o.OrderID
WHERE o.OrderID IS NULL;

-- 3) Duplicate business keys / codes
SELECT CustomerCode, COUNT(*) AS DupCnt
FROM tblCustomers
GROUP BY CustomerCode
HAVING COUNT(*) > 1;

-- 4) Leading/trailing whitespace or zero-length strings in PK/Code columns
SELECT CustomerID, CustomerCode
FROM tblCustomers
WHERE CustomerCode <> Trim(CustomerCode) OR Len(Trim(NZ(CustomerCode, ""))) = 0;

-- 5) Detect invalid Attachment / Complex MVF / OLE columns via DAO TableDefs (VBA snippet)
' Loop tdf.Fields: flag fld.Type = dbAttachment (101), dbComplexLong..Text (102..109), dbOLEObject (11)
```

## 3. 5-Step Zero-Loss `SSMA for Access` Migration
1. **Pre-Flight Clean:** Remove table Lookup fields, MVFs, Attachment blobs, reserved column names (`Date`, `Order`, `Group`), and invalid dates (`SQL Server datetime2`!).
2. **Assess & Convert (`SSMA for Access`):** Migrate tables, PKs, FKs, indexes & **`rowversion` (`timestamp`)** — mandatory on EVERY editable SQL table so Access detects concurrent edits without **`#Deleted` / false write conflicts**!
3. **Verify Totals (`0.00` Diff Required!):**
   - Compare row counts: `SELECT 'tblOrders' AS T, COUNT(*) AS C FROM tblOrders` on Access vs SQL Server.
   - Compare financial sums: `SELECT ROUND(SUM(Qty * UnitPrice), 4) FROM tblOrderLines` (`0.0000` tolerance!).
4. **Relink FE via DSN-Less ODBC:** Keep existing Access Forms/Reports alive on day 1 while gaining server durability!
   ```text
   ODBC;DRIVER={ODBC Driver 18 for SQL Server};SERVER=tcp:sqlsrv.company.local,1433;DATABASE=CompanyDB;Encrypt=Yes;TrustServerCertificate=No;Authentication=ActiveDirectoryInteractive;
   ```
   *(Prefer **Entra ID / Windows Integrated Auth** over hardcoded SQL passwords!)*
5. **Optimize:** Turn heavy multi-table queries into **SQL Server Views** + **Access Pass-Through Queries** (`ReturnsRecords = True`), and always pass **`dbSeeChanges`** when opening `IDENTITY` tables via `DAO.OpenRecordset`!

## 4. Platform Choice: SQL Server Express vs Azure SQL vs Dataverse
| Target | Max DB / Cost | Best For |
| :--- | :--- | :--- |
| **SQL Server Express** | `10 GB` free (`1 GB` RAM/instance) | Local wired LAN (`15–50` users), zero cloud fee |
| **Azure SQL Database** | Scales `32 GB -> TB`, automated backups | Remote branches, Power BI DirectQuery, SLA `99.99%` |
| **Microsoft Dataverse** | Bundled w/ Power Apps licenses | Mobile-first Power Apps + Teams + Copilot apps |

## 5. Top Verified Migration Videos
- [How To Migrate Microsoft Access Tables To SQL Server Using SQL Serve](https://www.youtube.com/watch?v=YJeS7nr365M) — *Programming Made EZ* (`118,868` views, `EN`, `0` ch)
- [Migrating MS Access data to Dataverse and Power Apps](https://www.youtube.com/watch?v=3Yxoy9pd25I) — *Microsoft Power Platform* (`14,592` views, `EN`, `0` ch)
- [Bringing Microsoft Access into the Future: Introducing the Microsoft](https://www.youtube.com/watch?v=FJbIZDo6DZ4) — *Microsoft Events* (`12,282` views, `EN`, `0` ch)
