# Junction Tables, Soft Deletes & Immutable Ledger Design

## 1. Classic Business Schema Blueprint (Wholesale / Inventory / Accounting)
- `tblCustomers` (`CustomerID PK`, `CustomerCode UNIQUE`, `CustomerName`, `CustomerPhone Short Text(30)`, `CreditLimit Currency`, `IsActive Yes/No`)
- `tblProducts` (`ProductID PK`, `SKU UNIQUE`, `ProductName`, `CategoryID FK`, `Barcode Short Text(40) UNIQUE`, `ReorderLevel Double`, `CurrentListPrice Currency`, `IsActive Yes/No`)
- `tblOrders` (`OrderID PK`, `OrderNo UNIQUE`, `OrderDate Date/Time`, `CustomerID FK`, `ShiftID FK`, `PaymentMethod`, `OrderStatus`, `IsVoid Yes/No`, `VoidReason`, `CreatedBy`, `CreatedAt`)
- `tblOrderLines` (`LineID PK`, `OrderID FK`, `ProductID FK`, `Qty Double`, `UnitPrice Currency`, `UnitCostSnapshot Currency`, `VatRatePct Double`)
- `tblStockMoves` (`MoveID PK`, `MoveDate Date/Time`, `ProductID FK`, `WarehouseID FK`, `MoveType`, `QtyDelta Double`, `RefDoc`, `UnitCost Currency`) — **Stock-on-Hand = `SUM(QtyDelta)`** (never blindly overwrite a static `StockOnHand` column!).

## 2. Copy-Ready ACE SQL DDL (Create Core Tables + Constraints)
Run each `CREATE TABLE` individually via `CurrentDb.Execute sql, dbFailOnError` (ACE allows 1 statement per call):
```sql
CREATE TABLE tblCustomers (
    CustomerID COUNTER CONSTRAINT PK_tblCustomers PRIMARY KEY,
    CustomerCode TEXT(20) NOT NULL,
    CustomerName TEXT(120) NOT NULL,
    CustomerPhone TEXT(30),
    CreditLimit CURRENCY DEFAULT 0,
    IsActive YESNO DEFAULT Yes,
    CreatedAt DATETIME DEFAULT Now()
);
CREATE UNIQUE INDEX UX_CustomerCode ON tblCustomers (CustomerCode);

CREATE TABLE tblOrders (
    OrderID COUNTER CONSTRAINT PK_tblOrders PRIMARY KEY,
    OrderNo TEXT(25) NOT NULL,
    OrderDate DATETIME NOT NULL,
    CustomerID LONG NOT NULL,
    OrderStatus TEXT(20) DEFAULT 'OPEN',
    IsVoid YESNO DEFAULT No,
    VoidReason TEXT(150),
    CONSTRAINT FK_Orders_Customer FOREIGN KEY (CustomerID) REFERENCES tblCustomers (CustomerID)
);
CREATE UNIQUE INDEX UX_OrderNo ON tblOrders (OrderNo);
CREATE INDEX IX_Orders_Date ON tblOrders (OrderDate);

CREATE TABLE tblOrderLines (
    LineID COUNTER CONSTRAINT PK_tblOrderLines PRIMARY KEY,
    OrderID LONG NOT NULL,
    ProductID LONG NOT NULL,
    Qty DOUBLE NOT NULL,
    UnitPrice CURRENCY NOT NULL,
    UnitCostSnapshot CURRENCY NOT NULL,
    CONSTRAINT FK_Lines_Order FOREIGN KEY (OrderID) REFERENCES tblOrders (OrderID)
);
CREATE UNIQUE INDEX UX_Order_Product ON tblOrderLines (OrderID, ProductID);
```
> **Note:** In ACE SQL, `DEFAULT` clauses work reliably only when executed via **ADODB (`CurrentProject.Connection.Execute`)**, not legacy DAO `CurrentDb.Execute` (ANSI-92 mode)!

## 3. Immutable Double-Entry Accounting Ledger (`tblJournalHeader` + `tblJournalLines`)
- `tblAccounts` (`AccountID PK`, `AccountCode UNIQUE`, `AccountName`, `AccountType`: `ASSET/LIAB/EQUITY/REV/EXP`, `ParentAccountID FK` self-join!)
- `tblJournalHeader` (`JournalID PK`, `JournalNo UNIQUE`, `PostDate Date/Time`, `RefModule`, `RefDocNo`, `IsPosted Yes/No`, `PostedBy`, `PostedAt`)
- `tblJournalLines` (`JLineID PK`, `JournalID FK`, `AccountID FK`, `DebitAmt Currency`, `CreditAmt Currency`, `LineMemo TEXT(180)`)
- **Pre-Post Trial Balance Check SQL (must return `0` rows!):**
```sql
SELECT j.JournalID,
       SUM(NZ(l.DebitAmt, 0)) AS TotalDebit,
       SUM(NZ(l.CreditAmt, 0)) AS TotalCredit,
       ROUND(SUM(NZ(l.DebitAmt, 0)) - SUM(NZ(l.CreditAmt, 0)), 4) AS OutOfBalance
FROM tblJournalHeader AS j
INNER JOIN tblJournalLines AS l ON j.JournalID = l.JournalID
GROUP BY j.JournalID
HAVING ROUND(SUM(NZ(l.DebitAmt, 0)) - SUM(NZ(l.CreditAmt, 0)), 4) <> 0;
```

## 4. Many-to-Many Junction Table Pattern (Effective-Dated!)
Use a **composite unique index** to forbid duplicate active assignments, while keeping historical pricing/roles intact:
- `tblCustomerPriceGroups(CustomerID FK, PriceGroupID FK, ValidFrom Date/Time, ValidTo Date/Time)` -> `UNIQUE (CustomerID, PriceGroupID, ValidFrom)`.
- `tblUserRoles(UserID FK, RoleID FK, GrantedAt Date/Time, GrantedBy)` -> `UNIQUE (UserID, RoleID)`.

## 5. System Audit & Helper Tables
- `sys_ErrorLog` (`ErrorID PK`, `LoggedAt Date/Time`, `ProcName Text(120)`, `ErrNumber Long`, `ErrDescription Text(255)`, `UserName Text(60)`)
- `sys_AuditLog` (`AuditID PK`, `TableName Text(60)`, `RecordPK Text(40)`, `ActionType Text(12)`, `FieldName Text(60)`, `OldValue Text(255)`, `NewValue Text(255)`, `ChangedBy Text(60)`, `ChangedAt Date/Time`)
- `tblCalendar` (`CalDate PK Date/Time`, `CalYear Long`, `CalMonth Long`, `IsWeekend Yes/No`, `IsHoliday Yes/No`) — preload 10 years (`3,652` rows) for **date-gap checks & working-day math**!

## 6. Anti-Corruption Rules
- Enable **Cascade Update** rarely (`AutoNumber` never changes); **NEVER enable Cascade Delete** on financial/order tables — use `IsVoid` / `Status = 'VOID'` soft deletes with **reversing entries**!
- Snapshot `UnitCostSnapshot` and `UnitPrice` onto `tblOrderLines` at invoice time so future price changes never rewrite historical profit!
- Enforce **Referential Integrity** explicitly in the `Relationships` window on **every** FK in the **Back-End** `.accdb` (not just the FE — rules in FE are ignored!).
