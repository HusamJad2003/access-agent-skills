# Access ↔ Excel ↔ Power BI Live Pipeline (Links to `excel-agent-skills`)

## 1. Three Clean Zero-Copy-Paste Integration Patterns
1. **Access → Excel Analytics (`Power Query` Pull):** In Excel, `Data > Get Data > From Database > From Microsoft Access Database` — **OR** push styled `.xlsx` via `ExportQueryToExcelPro` (`modExcelSharePointBridge.bas`, closes `EXCEL.EXE` cleanly!). Pair with **`excel-agent-skills`** (`power-query-etl-and-m-code`, `pivot-tables-data-model-and-dax`, `interactive-dashboards-and-micro-ux`).
2. **Access / SharePoint → Power BI Desktop:** Connect directly to **`.accdb`** (requires matching **`64-bit` Access Database Engine**!) or **SharePoint List 2.0 connector** (`Implementation="2.0"`, `ViewMode="Default"`).
3. **Excel ↔ SharePoint ↔ Power Automate:** Use **SharePoint List** as the multi-user web intake hub -> **Power Automate** stamps IDs, sends Teams/Outlook alerts (`excel-alerts-notifications-and-reminders`) -> **Excel** pulls filtered OData views for CFO close!

## 2. Copy-Ready Power Query M Code Snippets
- **Pull Clean Parameterized Table from Access `.accdb`:**
```powerquery
let
    Source = Access.Database(File.Contents("\\FILESRV\Data\Company_BE.accdb"), [CreateNavigationProperties=true]),
    Orders = Source{[Schema="", Item="tblOrders"]}[Data],
    KeepActive = Table.SelectRows(Orders, each ([IsVoid] = false) and ([OrderDate] >= #datetime(2026, 1, 1, 0, 0, 0))),
    KeepCols = Table.SelectColumns(KeepActive, {"OrderID","OrderNo","OrderDate","CustomerID","OrderStatus"})
in
    KeepCols
```
- **Pull Large SharePoint List Using v2.0 Connector (Default View = Fast!):**
```powerquery
let
    Source = SharePoint.Tables("https://contoso.sharepoint.com/sites/Ops", [Implementation="2.0", ViewMode="Default"]),
    ListData = Source{[Title="Orders"]}[Items]
in
    ListData
```

## 3. Troubleshooting `64-bit` Access Engine Bitness Errors
| Error | Root Cause | Exact Fix |
| :--- | :--- | :--- |
| `"The 'Microsoft.ACE.OLEDB.12.0' provider is not registered"` | `32-bit` Office/Access vs `64-bit` Power BI Desktop (or missing runtime) | Install matching **`Microsoft Access Database Engine 2016 Redistributable`** (`/quiet` only if side-by-side needed — best: align Office + PBI to `64-bit`!) |
| Power BI Service scheduled refresh fails on `.accdb` | Local/UNC file inaccessible from cloud | Install **On-Premises Data Gateway (Standard)** with UNC service account read rights — or migrate BE to **Azure SQL / SharePoint**! |
| SharePoint List returns only `5,000` / slows down | `ViewMode="All"` scanning unindexed columns | Index filter columns + use `ViewMode="Default"` pointing to a pre-filtered SharePoint View! |

## 4. Top Verified Cross-Tool Videos
- [Import Access Tables into Excel - Update Excel Spreadsheet from Acce](https://www.youtube.com/watch?v=pRZFo3mgM9c) — *Chester Tugwell* (`14,441` views, `EN`, `6` ch)
- [How to connect to an Excel or CSV File on SharePoint / OneDrive usin](https://www.youtube.com/watch?v=vPV67RLGoOg) — *Access Analytic Learn* (`181,000` views, `EN`, `0` ch)
- [Importing Data from Excel to Microsoft Access](https://www.youtube.com/watch?v=5BL4v6-D8Is) — *Simon Sez IT* (`176,096` views, `EN`, `0` ch)
- [How to Export Microsoft Access to Excel with VBA - TransferSpreadshe](https://www.youtube.com/watch?v=EgHhuka0Fgs) — *TecKnowledge LLC* (`2,877` views, `EN`, `12` ch)
