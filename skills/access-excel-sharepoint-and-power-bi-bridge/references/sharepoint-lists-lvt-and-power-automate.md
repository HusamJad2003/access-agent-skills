# SharePoint Lists `5,000` LVT, Indexing, OData & Power Automate

## 1. SharePoint Lists Scale Limits (Verified Official Specs)
| Limit | Official Value | Architectural Rule |
| :--- | :--- | :--- |
| Max list storage | **`30,000,000` items** | Storage limit ≠ query limit! |
| **List View Threshold (LVT)** | **`5,000` items** | **Index** every filtered/sorted column (`<= 20` indexes/list) |
| Lookup / Person / Managed Metadata cols per view | **`12` max** | Exceeding `12` throws LVT/query failure even on tiny lists! |
| Attachment max per item | `250 MB` | Store bulky docs in **Document Library**, link URL instead |
| Power Automate `Get items` default page | **`100` rows** | Enable **Pagination** (`Threshold <= 5,000–100,000`) + `Filter Query`! |
| Access linked SharePoint list | Slow past `5K` | Sync filtered/summary views; move heavy SQL to **Azure SQL / Dataverse** |

## 2. Concrete SharePoint OData `$filter` URL Recipes (Server-Side!)
Always filter **on indexed columns FIRST** so SharePoint executes fast index seeks and never returns HTTP `500` LVT errors!
- **Base REST endpoint:**
  ```text
  https://{tenant}.sharepoint.com/sites/{site}/_api/web/lists/getbytitle('{ListTitle}')/items
  ```
- **Recipe A — Open Invoices Since ISO Date (Projected Columns = Tiny Payload!):**
  ```text
  $select=Id,Title,OrderDate,TotalAmount,Status&$filter=Status eq 'OPEN' and OrderDate ge datetime'2026-10-01T00:00:00Z'&$orderby=OrderDate desc&$top=500
  ```
- **Recipe B — Safe Arabic Text Filter (MUST UTF-8 URL-Encode!):**
  Use `UrlEncodeUtf8()` from **`modSharePointOData.bas`** so Arabic values never break HTTP requests:
  ```text
  $select=Id,Title,City&$filter=City eq '%D8%A7%D9%84%D8%B1%D9%8A%D8%A7%D8%B6'&$top=200
  ```
- **Recipe C — Prefix Match (`startswith` — Delegable/Safe) vs `substringof` (Slow Past 5K!):**
  ```text
  $filter=startswith(CustomerCode,'CUST-2026')
  ```
- **Headers:** `Accept: application/json;odata=nometadata` (cuts JSON payload size by **`~40–60%`**!).
- **Follow `odata.nextLink`:** Whenever response exceeds `$top` / `5,000`, loop HTTP GET on `json["odata.nextLink"]` until absent!

## 3. Power Automate `Get items` Pagination & Throttling Rules
1. Open **`Get items`** -> **`... > Settings`**:
   - Toggle **`Pagination = ON`** -> set **`Threshold`** (e.g., `10000` for daily syncs, `50000` max planned — never blindly `100000` on busy lists!).
2. Always populate **`Filter Query`** (e.g., `Status ne 'CLOSED' and Modified ge '2026-12-01T00:00:00Z'`) AND **`Select Columns`** (reduces flow memory!).
3. Set **`Concurrency Control = 1`** inside `Apply to each` loops that update Excel/Access/SharePoint totals (prevents `409 Conflict` / write locks!).
4. Set **Retry Policy = `Exponential Interval`** (`Count: 4`, `Interval: PT10S`) to absorb HTTP **`429 Too Many Requests`** / **`503`** throttling gracefully!

## 4. Reusable Pure-ASCII VBA Module (`templates/vba_modules/modSharePointOData.bas`)
Provides ready-to-import, zero-secret helpers:
- **`RelinkSharePointListSafe`** — safely refreshes/relinks `WSS;` SharePoint tables and restores original connect string on error.
- **`AuditTableRowCount` / `AuditAllLinkedTables`** — warns automatically when any linked SharePoint list hits `>= 4,500` / `5,000` LVT!
- **`WriteAuditLogEntry`** — appends immutable row to `sys_AuditLog`.
- **`SharePointODataGet`** — late-bound `MSXML2.ServerXMLHTTP.6.0` GET reading bearer token **STRICTLY from `Environ$(tokenEnvVar)`** (default `SHAREPOINT_ACCESS_TOKEN`, **zero hardcoded secrets!**).
- **`BuildODataListUrl` + `UrlEncodeUtf8`** — safe Arabic/UTF-8 OData URL builder.

## 5. Top Verified Video References
- [Microsoft SharePoint Tutorial for Beginners (Step-by-Step Guide)](https://www.youtube.com/watch?v=Ue5jIxtuJNg) — *Kevin Stratvert* (`1,038,038` views, `EN`, `19` ch)
- [Microsoft Power Automate - Add data to Excel, get data from Excel, C](https://www.youtube.com/watch?v=kbYGFIo0WGc) — *Anders Jensen* (`679,353` views, `EN`, `10` ch)
- [Microsoft Entra ID Beginner's Tutorial (Azure Active Directory)](https://www.youtube.com/watch?v=0qZzcK1mHwA) — *Microsoft Mechanics* (`508,342` views, `EN`, `10` ch)
- [Connect Power BI to SharePoint List, SharePoint Folder, SharePoint E](https://www.youtube.com/watch?v=XuLnSYjmsJo) — *Avi Singh - PowerBIPro* (`444,568` views, `EN`, `4` ch)
