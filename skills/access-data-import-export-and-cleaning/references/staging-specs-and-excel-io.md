# Staging Pipeline, TransferSpreadsheet & Saved Import Specs

## Safe 4-Stage Import Pipeline
1. **Stage:** `DELETE FROM stg_Orders;` → `DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel12Xml, "stg_Orders", path, True, "Sheet1!"`
2. **Audit:** Reject if `DCount("*","stg_Orders") <> expectedRows`, check `*_ImportErrors` table count `= 0`!
3. **Clean & Normalize:** Trim spaces + NBSP (`Chr(160)`), standardize Arabic (`أ/إ/آ→ا`, `ى→ي`, `ة→ه` in search key only!), validate numeric `Currency` & ISO dates.
4. **Post:** Run parameterized `INSERT INTO tblOrders ... SELECT ... WHERE NOT EXISTS (...)` inside `BeginTrans/CommitTrans`!

## Avoid Type-Guessing Corruption
Access guesses column types from the **first 8 rows** of Excel/CSV — if row 1–8 are numeric `"1001"` and row 9 is `"AB-12"`, row 9 becomes `#Num!`/null! **Fix:** Force header/text schema via **Import Specification (`Schema.ini`)** or explicit `Short Text` staging table.
