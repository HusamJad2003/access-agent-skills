# 1NF–3NF Rules, Data Types & Microsoft Access Hard Limits

## 1. Official Microsoft Access `.accdb` Hard Limits
| Object / Metric | Hard Limit | Practical Engineering Ceiling |
| :--- | :--- | :--- |
| Database file size | **`2 GB`** (incl. system objects) | Split BE & archive/upsize at **`>= 1.2 GB`** |
| Tables + Queries combined objects | `32,768` | Keep clean, retire unused temp queries |
| Fields per table | **`255`** | Keep normalized (`<= 25–35` fields/table!) |
| Indexes per table | **`32`** | Index PKs, FKs, Date & Status search cols only |
| Record size (excl. Long Text/OLE) | `4,000` bytes (UTF-16 chars = `2` bytes!) | Avoid bloated wide tables |
| Concurrent connections | `255` | **`15–20`** active LAN writers max (**wired!**) |
| Text (`Short Text`) | `255` chars | Set realistic `FieldSize` (e.g., `50`, `120`) |
| `Long Text` (`Memo`) | `~1 GB` programmatically (`65,535` in UI) | Never index, `GROUP BY`, or `JOIN` `Long Text` |
| SQL statement length | `~64,000` chars | Use saved queries or SQL Views |
| Controls added over lifetime of Form/Report | `754` | Clone clean template if rebuilding heavily |
| Nested queries / subforms | `50` queries / `7` subforms | Keep `<= 3` nested layers for speed |

## 2. 1NF → 2NF → 3NF Normalization Walkthrough
- **Unnormalized Anti-Pattern:** `tblInvoices(InvID, Date, CustName, CustPhone, Item1, Qty1, Price1, Item2, Qty2, Price2)` → breaks reports, wastes columns, duplicates customer phones.
- **1NF (Atomic values, no repeating groups):** Move `Item1/Item2` into separate rows → still duplicates `Date`/`CustName` per line.
- **2NF (No partial dependency on composite PK):** Split header `tblOrders(OrderID PK, OrderDate, CustomerID)` from lines `tblOrderLines(LineID PK, OrderID FK, ProductID FK, Qty, UnitPrice)`.
- **3NF (No transitive non-key dependency):** Move `CustName`, `CustPhone`, `CustCity` out of `tblOrders` into `tblCustomers(CustomerID PK, ...)`. Move `ProductName`, `CategoryID` into `tblProducts`.
- **Intentional Denormalization (Allowed ONLY for Historical Truth):** Snapshot `UnitPrice`, `UnitCostSnapshot`, and `VatRatePct` onto `tblOrderLines` at invoice time so future price changes never rewrite past profit!

## 3. Data Type Selection Matrix (`ACE` / `SQL Server` Upsize-Safe!)
| Business Attribute | Access Data Type | Size / Precision | Upsize SQL Type | Never Use |
| :--- | :--- | :--- | :--- | :--- |
| Primary / Foreign Key | `AutoNumber (Long)` / `Number (Long)` | 4-byte integer | `INT IDENTITY` | `Random` AutoNumber (breaks sort), `Text` PK for joins |
| Money / Price / Balance | **`Currency`** | 8-byte fixed (`4` decimals) | `MONEY` / `DECIMAL(19,4)` | `Single`/`Double` (floating-point drift!) |
| Quantity / Exchange Rate | `Number (Decimal)` or `Double` | `18,4` / `18,6` | `DECIMAL(18,4)` | `Integer` (caps at `32,767`!) |
| Phone / IBAN / National ID / Barcode | **`Short Text`** (`@`) | `20`–`50` | `NVARCHAR(50)` | `Number` (strips leading zeros & adds `,`!) |
| Order Date / Timestamp | `Date/Time` | Whole day or full stamp | `DATETIME2(0)` | `Short Text` (`"12/05/26"` breaks sort!) |
| Active / Void Flag | `Yes/No` (`NOT NULL`) | Default `False` / `0` | `BIT NOT NULL DEFAULT 0` | Triple-state nullable `Yes/No` |
| Files / Scans / Photos | **`Short Text` UNC Path** | `255` | `NVARCHAR(400)` | **`Attachment` / `OLE Object`** (bloats to `2 GB` fast!) |
| Multi-select tags | **Junction Table (`M:N`)** | Standard FKs | Standard M:N table | **`Multi-Valued Field (MVF)`** (breaks `SSMA`!) |
| Table-level dropdowns | **Form `ComboBox` RowSource** | Clean FK integer | Clean FK integer | **Table Lookup Field** (hides real ID, breaks SQL!) |

## 4. Golden Naming Convention (`Leszynski / Reddick`)
- Tables: `tbl` (`tblSales`, `tblSaleLines`, `sys_AuditLog`, `stg_Import`) · Queries: `qry` (`qrySel_`, `qryApp_`, `qryUpd_`, `qryDel_`, `qryXtab_`) · Forms: `frm` / `sfrm` · Reports: `rpt` / `srpt` · Macros: `mcr` · Modules: `mod` / `cls`.
- **Forbidden Raw Column Names (SQL Reserved Words):** `Date`, `Name`, `Order`, `Group`, `Password`, `Value`, `Status`, `User`, `Level`, `Type`, `Year`, `Month`, `Day`, `Count`, `Key`, `Number`, `Desc`, `Percent`, `Currency`. Prefix cleanly: `OrderDate`, `CustomerName`, `OrderStatus`, `LineDesc`.
- **Zero spaces or punctuation** inside table/column names — store Arabic/human display labels in the **`Caption`** property (or `tbl_i18n` table for bilingual apps!).

## 5. Money & ID Field Rules
- **Money:** `Currency` (4 decimal places, exact arithmetic, no `0.1+0.2=0.30000000000000004`!).
- **National ID / IBAN / Phone / Barcode:** **`Short Text`** (`@`) — NEVER numeric (loses leading zeros!).
- **Zero-trust Constraints:** Set **`Required = Yes`**, **`AllowZeroLength = No`** on mandatory `Short Text` fields (prevents invisible `""` bypassing `IS NULL`!).

## 6. Top Verified Video References
- [(Part 3) Relational Databases (Microsoft Access) Cambridge IGCSE ICT](https://www.youtube.com/watch?v=GBoENg4oKr0) — *Nicos Paphitis* (`27,282` views, `EN`, `5` ch)
- [Database Design Tutorial](https://www.youtube.com/watch?v=I_rxqSJAj6U) — *GoSparker* (`976,999` views, `EN`, `0` ch)
- [Microsoft Access Relationships: Relating Multiple Tables, Relational](https://www.youtube.com/watch?v=W2nwCic9nbc) — *Computer Learning Zone* (`122,263` views, `EN`, `0` ch)
- [MS Access - Relationships Part 1: Relationships with tables](https://www.youtube.com/watch?v=4dppqfeic98) — *Mr Long Education - IT & CAT* (`55,709` views, `EN`, `0` ch)
