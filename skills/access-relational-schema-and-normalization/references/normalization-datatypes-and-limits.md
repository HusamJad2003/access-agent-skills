# 1NF–3NF Rules, Data Types & Microsoft Access Hard Limits

## Official Microsoft Access `.accdb` Hard Limits
| Object / Metric | Hard Limit | Practical Engineering Ceiling |
| :--- | :--- | :--- |
| Database file size | **`2 GB`** (incl. system objects) | Split BE & archive/upsize at **`>= 1.2 GB`** |
| Fields per table | **`255`** | Keep normalized (`<= 25–35` fields/table!) |
| Indexes per table | **`32`** | Index PKs, FKs, Date & Status search cols only |
| Concurrent connections | `255` | **`15–20`** active LAN writers max (wired!) |
| Text (`Short Text`) | `255` chars | Set realistic `FieldSize` (e.g., `50`, `120`) |
| `Long Text` (`Memo`) | `~1 GB` programmatically | Never index `Long Text` or group by it |

## Golden Naming Convention (`Leszynski / Reddick`)
- Tables: `tbl` (`tblSales`, `tblSaleLines`, `sys_AuditLog`) · Queries: `qry` · Forms: `frm` / `sfrm` · Reports: `rpt` / `srpt` · Macros: `mcr` · Modules: `mod` / `cls`.
- Never use SQL reserved words (`Date`, `Name`, `Order`, `Group`, `Password`, `Value`, `Status`) as raw column names — use `OrderDate`, `CustomerName`, `OrderStatus`!

## Money & ID Field Rules
- **Money:** `Currency` (4 decimal places, exact arithmetic, no `0.1+0.2=0.30000000000000004`!).
- **National ID / IBAN / Phone / Barcode:** **`Short Text`** (`@`) — NEVER numeric (loses leading zeros!).

## Top Verified Video References
- [(Part 3) Relational Databases (Microsoft Access) Cambridge IGCSE ICT](https://www.youtube.com/watch?v=GBoENg4oKr0) — *Nicos Paphitis* (`27,282` views, `EN`, `5` ch)
- [Database Design Tutorial](https://www.youtube.com/watch?v=I_rxqSJAj6U) — *GoSparker* (`976,999` views, `EN`, `0` ch)
- [Microsoft Access Relationships: Relating Multiple Tables, Relational](https://www.youtube.com/watch?v=W2nwCic9nbc) — *Computer Learning Zone* (`122,263` views, `EN`, `0` ch)
- [MS Access - Relationships Part 1: Relationships with tables](https://www.youtube.com/watch?v=4dppqfeic98) — *Mr Long Education - IT & CAT* (`55,709` views, `EN`, `0` ch)
