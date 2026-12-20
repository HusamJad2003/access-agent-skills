# Staging Pipeline, TransferSpreadsheet & Saved Import Specs

## 1. Safe 4-Stage Import Pipeline (Zero Corruption!)
1. **Stage:** Clear staging table (`DELETE FROM stg_Orders;`) -> load raw Excel/CSV into an **all-text or loose-type staging table** (`DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel12Xml, "stg_Orders", path, True, "Sheet1!"`).
2. **Audit:** Reject batch if `DCount("*","stg_Orders") <> expectedRows`, check **`*_ImportErrors`** table count **`= 0`**, and validate duplicate keys + null mandatory fields!
3. **Clean & Normalize:** Trim spaces + NBSP (`Chr(160)`), strip hidden CR/LF (`Chr(13)`, `Chr(10)`), standardize Arabic search key (`أ/إ/آ→ا`, `ى→ي`, `ة→ه`, tatweel strip — search key ONLY, preserve display text!), validate numeric `Currency` & ISO dates (`YYYY-MM-DD`).
4. **Post (Idempotent Atomic Transaction):** Run parameterized `INSERT INTO tblOrders ... SELECT ... WHERE NOT EXISTS (...)` inside `BeginTrans / CommitTrans` (rollback on ANY error!).

### Stage-to-Production Upsert & Duplicate-Blocker SQL
```sql
-- 1) Flag duplicate OrderNo rows inside staging BEFORE posting
SELECT OrderNo, COUNT(*) AS DupCount
FROM stg_Orders
GROUP BY OrderNo
HAVING COUNT(*) > 1;

-- 2) Reject rows missing valid numeric Amount or ISO Date
SELECT RowID, OrderNo, RawDate, RawAmount
FROM stg_Orders
WHERE Not IsDate(RawDate) OR Not IsNumeric(RawAmount) OR Len(Trim(NZ(OrderNo, ""))) = 0;

-- 3) Append ONLY brand-new records (idempotent re-run!)
INSERT INTO tblOrders (OrderNo, OrderDate, CustomerID, TotalAmount)
SELECT Trim(s.OrderNo), CDate(s.RawDate), c.CustomerID, CCur(s.RawAmount)
FROM stg_Orders AS s
INNER JOIN tblCustomers AS c ON Trim(s.CustomerCode) = c.CustomerCode
WHERE NOT EXISTS (
    SELECT 1 FROM tblOrders AS o WHERE o.OrderNo = Trim(s.OrderNo)
);
```

## 2. Avoid Type-Guessing Corruption (`#Num!` / Dropped Alphanumeric IDs!)
Access & ACE guess column data types from the **first 8 rows** of Excel/CSV — if rows 1–8 are `"1001"` (digits) and row 9 is `"AB-12"`, row 9 silently turns into **`#Num!` / `Null`**!

### Fix A: Explicit `Schema.ini` (Place Beside the CSV File!)
```ini
[orders_utf8.csv]
ColNameHeader=True
Format=Delimited(,)
CharacterSet=65001
MaxScanRows=0
DateTimeFormat=yyyy-mm-dd
Col1=OrderNo Text Width 30
Col2=CustomerCode Text Width 25
Col3=OrderDate DateTime
Col4=Barcode Text Width 40
Col5=TotalAmount Currency
```
*(Notice **`CharacterSet=65001`** = UTF-8! Also **`MaxScanRows=0`** forces full scan instead of 8-row sampling, and `Text` locks leading zeros on IBAN/Phone/Barcode!)*

### Fix B: Excel `.xlsx` Staging Best Practices
- **BAN legacy `.xls` (`65,536` row cap)** — use `.xlsx` (`acSpreadsheetTypeExcel12Xml`).
- Specify an **exact range or sheet with `!`** (e.g., `"OrdersSheet!A1:F5000"` — omit headers/blank banners above Row 1!).
- In Excel, pre-format ID/Barcode/Phone columns as **Text (`@`)** and export **without merged cells, subtotals, or `###` formulas** (`Paste Values`).
- Always verify **`ImportExcelStagingWithCountCheck`** from `modExcelSharePointBridge.bas`!

## 3. Rescuing Dirty Text Dates, NBSP & Leading Zeros
```sql
-- Strip regular spaces + non-breaking spaces (Chr(160)) + tabs/newlines
UPDATE stg_Orders
SET CustomerName = Trim(Replace(Replace(Replace(CustomerName, Chr(160), " "), Chr(13), ""), Chr(10), ""));

-- Restore leading zeros on 10-digit National ID / Phone
UPDATE stg_Customers
SET Phone = Right("0000000000" & Trim(Phone), 10)
WHERE Len(Trim(Phone)) BETWEEN 7 AND 9;
```
- **Date Trap (`dd/mm` vs `mm/dd`):** Never pass ambiguous `"03/04/2026"` between Arabic/UK/US machines — always convert to **ISO-8601 `"2026-04-03"`** or Excel serial dates!
- **Always delete stale `*_ImportErrors` tables** after logging them, or inspect `Error`, `Field`, `Row` via query so operators fix exact source rows in Excel.
