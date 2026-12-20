# Upsizing Access BE to SQL Server Express / Azure SQL / Dataverse

## When to Upsize (Concrete Triggers)
- File size crosses **`1.2 GB`** (`2 GB` hard cap approaching) OR **`> 15–20`** concurrent LAN writers OR **remote/Wi-Fi/mobile** branches needed OR **strict RBAC/SSO/SOC2** compliance.
## 5-Step Zero-Loss `SSMA` Migration
1. **Pre-Flight Clean:** Remove table Lookup fields, MVFs, Attachment blobs, reserved column names, and `0000-00-00` invalid dates (`SQL Server datetime2`!).
2. **Assess & Convert (`SSMA for Access`):** Migrate tables, PKs, FKs, indexes & rowversion (`timestamp` — mandatory so Access knows when rows changed without `#Deleted` / write conflicts!).
3. **Verify Totals:** Assert `COUNT(*)` and `SUM(MoneyCols)` match original `.accdb` **`0.00` diff**!
4. **Relink FE via ODBC (`DSN-less` connection string):** Keep existing Access Forms/Reports alive on day 1 while gaining server reliability!
5. **Optimize:** Turn heavy multi-table queries into **SQL Server Views** + **Access Pass-Through Queries**!

## Top Verified Migration Videos
- [How To Migrate Microsoft Access Tables To SQL Server Using SQL Serve](https://www.youtube.com/watch?v=YJeS7nr365M) — *Programming Made EZ* (`118,868` views, `EN`, `0` ch)
- [Migrating MS Access data to Dataverse and Power Apps](https://www.youtube.com/watch?v=3Yxoy9pd25I) — *Microsoft Power Platform* (`14,592` views, `EN`, `0` ch)
- [Bringing Microsoft Access into the Future: Introducing the Microsoft](https://www.youtube.com/watch?v=FJbIZDo6DZ4) — *Microsoft Events* (`12,282` views, `EN`, `0` ch)
