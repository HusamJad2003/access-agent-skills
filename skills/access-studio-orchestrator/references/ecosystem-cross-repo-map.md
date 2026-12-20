# Cross-Repo Office Integration Map (Access ↔ Excel ↔ SharePoint ↔ PowerPoint)

## 1. End-to-End Enterprise Data Flow
```text
[Forms / Barcode / POS / Mobile]
              |
              v  (Validate + Stage + Row-Count Check)
[Access BE .accdb  |  SharePoint Lists (<=5K LVT view)  |  SQL Server / Azure SQL]
              |                    (Single Source of Truth)
      +-------+-------------------------+--------------------------+
      |                                 |                          |
      v                                 v                          v
[Excel (Power Query / DAX)]   [Power BI / Looker Studio]   [Outlook / Teams Alerts]
  excel-agent-skills            powerbi-looker-agent-skills  outlook-gmail / teams-meet
      |
      v  (KPI Totals + Linked Charts)
[PowerPoint {{TOKEN}} Board Pack + PDF]  <-->  [Google Slides API / Apps Script]
  powerpoint-agent-skills
```

## 2. Connected Sibling Repo Pointers (12-Repo Ecosystem)
- **Access & SharePoint (this repo, `12` skills):** `https://github.com/HusamJad2003/access-agent-skills`
- **Excel & Google Sheets (`28` skills):** `https://github.com/HusamJad2003/excel-agent-skills` — KPI sheets, Power Query ETL, DAX, Accounting/GL, Alerts & `Code.gs`
- **PowerPoint & Google Slides (`27` skills):** `https://github.com/HusamJad2003/powerpoint-agent-skills` — Executive decks, Morph/3D, Excel-linked charts, `SlidesFromSheets.gs`
- **Word & Google Docs (`3` skills):** `https://github.com/HusamJad2003/word-docs-agent-skills` — Formal contracts, mail merge from Access queries
- **Outlook & Gmail (`3` skills):** `https://github.com/HusamJad2003/outlook-gmail-agent-skills` — Draft-first statement emails & reminders
- **Teams & Google Meet (`3` skills):** `https://github.com/HusamJad2003/teams-meet-chat-agent-skills` — Threshold/error webhooks & approvals
- **Power BI & Looker Studio (`3` skills):** `https://github.com/HusamJad2003/powerbi-looker-agent-skills` — Semantic models reading `.accdb` / SharePoint / SQL
- **Remaining 5 companion repos:** `onenote-keep`, `project-planner`, `visio-diagrams`, `publisher-design`, `megastat-stats` (full URLs in `docs/guides/OFFICE_ECOSYSTEM_INDEX.md`)

## 3. Contract Boundaries Between Tools (Single Source of Truth)
| Concern | Owner Tool | Never Duplicate Into |
| :--- | :--- | :--- |
| Transactional records (`Orders`, `StockMoves`, `Customers`) | **Access BE / SharePoint / SQL** | Multiple manually edited `.xlsx` sheets |
| Modeling, Forecasting, DCF, GL variance charts | **Excel (`excel-agent-skills`)** | Hardcoded VBA calculations inside PowerPoint |
| Multi-source executive dashboards & mobile view | **Power BI / Looker Studio** | Heavy `100K+`-row Access Form datasheets |
| Narrative board pack & PDF presentation | **PowerPoint / Google Slides** | Raw 80-row table dumps pasted onto slides |
| Audit trails, error logs, user permissions | **`sys_AuditLog` / `sys_ErrorLog` / SQL** | Unprotected Excel tab |

## 4. Hard Interoperability Rules (Anti-EuSpRIG)
- **NEVER** manually copy-paste between Access, Excel, and PowerPoint (*EuSpRIG London Whale lesson — silent truncation/formula breaks*).
- **ALWAYS** assert `LoadedRows == SourceRows` AND `SUM(MoneyCols) diff = 0.00` on every `TransferSpreadsheet` or CSV import (`modExcelSharePointBridge.bas` -> `ImportExcelStagingWithCountCheck`).
- **BAN `.xls` (`65,536` row cap)** — use `.xlsx`, `.csv` UTF-8, ODBC, or OData exclusively.
- **Keep reusable bridges pure ASCII (`non_ascii=0`)** inside `templates/vba_modules/`:
  - `modAccessErrorAndSpeed.bas` — `LogAccessError`, `RunParamActionQuery`, `BackupBackendSafe`
  - `modExcelSharePointBridge.bas` — `ExportQueryToExcelPro`, `RelinkBackendUNC`, `ImportExcelStagingWithCountCheck`
  - `modPowerPointExportBridge.bas` — `PushKpiToPowerPointTemplate`
  - `modSharePointOData.bas` — `RelinkSharePointListSafe`, `AuditTableRowCount`, `WriteAuditLogEntry`, `SharePointODataGet`

## 5. Google Workspace Parity Matrix (When Client Leaves M365)
| Microsoft Stack | Google Workspace Equivalent | Migration Gotcha |
| :--- | :--- | :--- |
| Access `.accdb` operational DB | **AppSheet + Google Sheets** or **Cloud SQL / PostgreSQL** | Sheets caps at `10M` cells & lacks multi-table FK transactions |
| SharePoint List (`5K LVT`) | **Google Sheets Table / AppSheet DB / Firestore** | Use Cloud SQL past `50K` transactional rows |
| Power Automate flow | **Google Apps Script** (`Code.gs`, triggers) or **n8n** | 6-min execution limit per Apps Script run |
| Excel -> PowerPoint COM | **Sheets -> Slides API (`SlidesFromSheets.gs`)** | No `Morph` transitions; verify RTL paragraph alignment |
