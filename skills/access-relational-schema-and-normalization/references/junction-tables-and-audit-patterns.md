# Junction Tables, Soft Deletes & Immutable Ledger Design

## Classic Business Schema Blueprint (Wholesale / Inventory / Accounting)
- `tblCustomers` (`CustomerID PK`, `CustomerCode UNIQUE`, `CustomerName`, `CreditLimit Currency`, `IsActive Yes/No`)
- `tblOrders` (`OrderID PK`, `OrderNo UNIQUE`, `OrderDate`, `CustomerID FK`, `ShiftID FK`, `PaymentMethod`, `OrderStatus`)
- `tblOrderLines` (`LineID PK`, `OrderID FK`, `ProductID FK`, `Qty`, `UnitPrice Currency`, `UnitCostSnapshot Currency`)
- `tblStockMoves` (`MoveID PK`, `MoveDate`, `ProductID FK`, `MoveType`, `QtyDelta`, `RefDoc`) — **Stock-on-Hand = `SUM(QtyDelta)`** (never blindly overwrite a static Stock column!).

## Anti-Corruption Rules
- Enable **Cascade Update** rarely (`AutoNumber` never changes); **NEVER enable Cascade Delete** on financial/order tables — use `IsDeleted` / `Status = 'VOID'` soft deletes!
- Snapshot `UnitCostSnapshot` and `UnitPrice` onto `tblOrderLines` at invoice time so future price changes never rewrite historical profit!
