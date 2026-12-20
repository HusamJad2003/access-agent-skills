# Access & SharePoint Agent Skills (`v1.1.0`) — 12 Standalone AI Skills + Cross-Office Bridges

**A standalone, pure-English library of `12` Microsoft Access, SharePoint & Cross-Office Database Integration AI skills (`1` Orchestrator + `11` Specialists across 4 domains)** — distilled from **`601` verified YouTube videos (`459` EN / `142` AR · `228.2` hrs · `46,084,751` views · `1,659` chapters)**, official Microsoft Access (`2 GB / 255 fields / FE-BE split`) & SharePoint (`5,000 LVT / 30M items`) specifications, **`106.4 KB` of deep `references/*.md` engineering playbooks** (`3.58×` `v1.0.0` depth), **`4` pure-ASCII VBA `.bas` template modules (`25.1 KB`)**, and **live integration bridges to Excel, SharePoint OData & PowerPoint**.

[![12 Skills](https://img.shields.io/badge/Access%20Skills-12%20(1%20Hub%20%2B%2011)-A4373A?style=flat-square)](#12-skills-directory)
[![Version](https://img.shields.io/badge/Release-v1.1.0-0F766E?style=flat-square)](#reusable-vba-modules-templatesvba_modules)
[![Videos](https://img.shields.io/badge/Distilled%20From-601%20Videos%20(EN%2BAR)-2563EB?style=flat-square)](docs/research/access-sharepoint-youtube-analysis.md)
[![Startup Tokens](https://img.shields.io/badge/Startup-709%20tok%20%7C%20-Lean%3A%2061-16A34A?style=flat-square)](docs/guides/TOKEN_BUDGET_AND_BENCHMARKS.md)
[![MIT License](https://img.shields.io/badge/License-MIT-64748B?style=flat-square)](LICENSE)

---

## Connected Office Skills Ecosystem (12 Standalone Repos)

| # | Standalone Repo | Microsoft + Google Pair | Skills | Status | Role in Combined Stack |
| :-: | :--- | :--- | :-: | :--- | :--- |
| 1 | **[`excel-agent-skills`](https://github.com/HusamJad2003/excel-agent-skills)** | **Excel + Google Sheets (`Code.gs`)** | **`28`** | Verified (`v1.6.0`) | Analytics, Accounting/GL, Company UI, Dashboards, Power Query, DAX, Alerts & Google Sheets (`Code.gs`) |
| 2 | **[`powerpoint-agent-skills`](https://github.com/HusamJad2003/powerpoint-agent-skills)** | **PowerPoint + Google Slides** | **`27`** | Verified | Boardroom decks, Morph/3D, SCQA consulting, VBA micro-interactions & Excel-linked charts |
| 3 | **`access-agent-skills`** *(this repo)* | **Access + SharePoint** | **`12`** | Verified (`v1.1.0`) | Operational DB (`.accdb`/`.accde`, 3NF, ACE SQL, FE/BE split), SharePoint Lists (`5K LVT` + OData), SQL upsize & Excel/PPT bridges |
| 4 | **[`word-docs-agent-skills`](https://github.com/HusamJad2003/word-docs-agent-skills)** | **Word + Google Docs** | **`3`** | `v1.0.0` Experimental | Long-form documents, styles, mail merge, RTL reports & Google Docs workflows |
| 5 | **[`outlook-gmail-agent-skills`](https://github.com/HusamJad2003/outlook-gmail-agent-skills)** | **Outlook + Gmail / Calendar** | **`3`** | `v1.0.0` Experimental | Email triage, drafts, scheduling, calendar automation & dual-platform inbox workflows |
| 6 | **[`teams-meet-chat-agent-skills`](https://github.com/HusamJad2003/teams-meet-chat-agent-skills)** | **Teams + Google Meet / Chat** | **`3`** | `v1.0.0` Experimental | Channels, meetings, transcripts, chat bots & collaboration governance |
| 7 | **[`onenote-keep-agent-skills`](https://github.com/HusamJad2003/onenote-keep-agent-skills)** | **OneNote + Keep / NotebookLM** | **`3`** | `v1.0.0` Experimental | Knowledge bases, quick capture, meeting notes & NotebookLM synthesis |
| 8 | **[`powerbi-looker-agent-skills`](https://github.com/HusamJad2003/powerbi-looker-agent-skills)** | **Power BI + Looker Studio** | **`3`** | `v1.0.0` Experimental | Star schemas, DAX/Power Query BI dashboards & Looker Studio reporting |
| 9 | **[`project-planner-agent-skills`](https://github.com/HusamJad2003/project-planner-agent-skills)** | **MS Project / Planner + Sheets Gantt** | **`3`** | `v1.0.0` Experimental | Schedules, WBS, Planner boards, Project Online EOL migration & Sheets Gantt |
| 10 | **[`visio-diagrams-agent-skills`](https://github.com/HusamJad2003/visio-diagrams-agent-skills)** | **Visio + draw.io / Drawings / Mermaid** | **`3`** | `v1.0.0` Experimental | Flowcharts, BPMN, org/network diagrams & code-driven Mermaid/draw.io visuals |
| 11 | **[`publisher-design-agent-skills`](https://github.com/HusamJad2003/publisher-design-agent-skills)** | **Publisher EOL → Word/PPT + Slides/Canva** | **`3`** | `v1.0.0` Experimental | Print/layout migration off Publisher EOL into Word/PPT, Google Slides & Canva |
| 12 | **[`megastat-stats-agent-skills`](https://github.com/HusamJad2003/megastat-stats-agent-skills)** | **MegaStat + ToolPak + Sheets/Python Stats** | **`3`** | `v1.0.0` Experimental | Statistical testing, regression, ANOVA, ToolPak & Sheets/Python parity |

See [`docs/guides/OFFICE_ECOSYSTEM_INDEX.md`](docs/guides/OFFICE_ECOSYSTEM_INDEX.md) for the full 12-repo index and cross-app links.

---

## 12-Skills Directory

| # | Domain | Skill | Core Scope |
| :-: | :-: | :--- | :--- |
| 1 | `Hub` | [`access-studio-orchestrator`](skills/access-studio-orchestrator/SKILL.md) | Master Microsoft Access, SharePoint & Cross-Office Database orchestrator enforcing a 10-Dim Discovery Hard Gate, 11-skill routing, and /swarm 5-role execution linking Excel and PowerPoint. |
| 2 | `D1` | [`access-relational-schema-and-normalization`](skills/access-relational-schema-and-normalization/SKILL.md) | Design normalized 1NF-3NF Microsoft Access schemas: AutoNumber PK/FK, Referential Integrity, indexes, field types, naming prefixes, and 255-column/2 GB limit guards. |
| 3 | `D1` | [`access-queries-sql-and-parameters`](skills/access-queries-sql-and-parameters/SKILL.md) | Write fast, safe Access ACE/Jet SQL queries: parameterized queries, JOINs, GROUP BY, Crosstab TRANSFORM/PIVOT, Action queries, Pass-Through SQL, and updatability fixes. |
| 4 | `D1` | [`access-data-import-export-and-cleaning`](skills/access-data-import-export-and-cleaning/SKILL.md) | Import, clean, validate, and export data reliably between Access, Excel (.xlsx), CSV UTF-8, and ERP systems using staging tables, row-count guards, and Arabic normalization. |
| 5 | `D2` | [`access-forms-subforms-and-app-shell`](skills/access-forms-subforms-and-app-shell/SKILL.md) | Build desktop-class Microsoft Access app shells: Navigation Forms, Master/Detail Subforms, continuous datasheets, unbound live search, Tab Order, dialogs, and startup UX. |
| 6 | `D2` | [`access-reports-invoices-and-print-pdf`](skills/access-reports-invoices-and-print-pdf/SKILL.md) | Design pixel-sharp Access reports: grouped statements, Running Sum balances, invoices, 80mm thermal POS receipts, CanGrow/CanShrink rules, and silent PDF export. |
| 7 | `D2` | [`access-arabic-rtl-and-theme-design`](skills/access-arabic-rtl-and-theme-design/SKILL.md) | Engineer native Arabic RTL & bilingual Microsoft Access UIs: Form/Report Orientation, Segoe UI typography, 60-30-10 palettes, WCAG AA contrast, BiDi-safe IDs/dates, and ChrW$. |
| 8 | `D3` | [`access-macros-events-and-data-macros`](skills/access-macros-events-and-data-macros/SKILL.md) | Use Access Macros cleanly: embedded event macros, AutoExec startup, AutoKeys shortcuts, Table Data Macros (triggers), Trusted Locations, and Macro-to-VBA conversion. |
| 9 | `D3` | [`access-vba-dao-ado-and-error-handling`](skills/access-vba-dao-ado-and-error-handling/SKILL.md) | Write fast, bug-free Access VBA with Option Explicit, DAO vs ADO recordsets, transactions, QueryDef.Parameters, sys_ErrorLog, Late Binding, and zero SQL injection. |
| 10 | `D3` | [`access-split-fe-be-security-and-backup`](skills/access-split-fe-be-security-and-backup/SKILL.md) | Deploy multi-user Access safely: Split FE/BE over wired LAN UNC paths, local FE per user, .ACCDE compilation, auto-updater, offline CompactDatabase backups & RBAC. |
| 11 | `D4` | [`access-excel-sharepoint-and-power-bi-bridge`](skills/access-excel-sharepoint-and-power-bi-bridge/SKILL.md) | Bridge Microsoft Access, SharePoint Lists, Excel, Power Query, Power Automate, and Power BI cleanly — solving the 5,000-item LVT, OData filtering, pagination & sync caps. |
| 12 | `D4` | [`access-powerpoint-reporting-and-sql-migration`](skills/access-powerpoint-reporting-and-sql-migration/SKILL.md) | Automate Access-to-PowerPoint board decks ({{TOKEN}} replacement & linked Excel charts w/ powerpoint-agent-skills) and migrate/upsize Access BE to SQL Server, Azure SQL, or Dataverse. |

## Reusable VBA Modules (`templates/vba_modules/` — Pure ASCII, `non_ascii=0`)
- [`modAccessErrorAndSpeed.bas`](templates/vba_modules/modAccessErrorAndSpeed.bas) — `LogAccessError`, transactional `RunParamActionQuery`, offline `BackupBackendSafe` (`CompactDatabase`), `SqlTextSafe`.
- [`modExcelSharePointBridge.bas`](templates/vba_modules/modExcelSharePointBridge.bas) — `ExportQueryToExcelPro` (formatted `.xlsx`, zero orphan Excel), `RelinkBackendUNC`, anti-EuSpRIG `ImportExcelStagingWithCountCheck` (`.xls` banned!).
- [`modPowerPointExportBridge.bas`](templates/vba_modules/modPowerPointExportBridge.bas) — `PushKpiToPowerPointTemplate` (`{{TOKEN}}` slide updates + executive PDF export).
- [`modSharePointOData.bas`](templates/vba_modules/modSharePointOData.bas) — **NEW `v1.1.0`:** `RelinkSharePointListSafe` (rollback-safe `WSS;` relink), `AuditTableRowCount` / `AuditAllLinkedTables` (`5,000` LVT check), `WriteAuditLogEntry` (`sys_AuditLog`), `BuildODataListUrl`, `UrlEncodeUtf8` (Arabic filter safe), and `SharePointODataGet` (reads bearer token strictly from `Environ$()`!).

## Mandatory English & Arabic RTL Guide PDFs (`v1.1.0`)
- **[`docs/Access_Agent_Skills_Complete_Guide_EN.pdf`](docs/Access_Agent_Skills_Complete_Guide_EN.pdf)** — Illustrated `6`-page English manual (copied automatically by `scripts/install-skills.ps1`).
- **[`docs/Access_Skills_Guide_AR.pdf`](docs/Access_Skills_Guide_AR.pdf)** — Native Arabic RTL `4`-page companion manual.

## One-Command Install (`-Lean` Recommended)
```powershell
git clone https://github.com/HusamJad2003/access-agent-skills.git
cd access-agent-skills
.\scripts\install-skills.ps1 -Lean -Force
```

## Research Catalogs (`data/research_catalogs/`)
- [`access_sharepoint_youtube_master_catalog.csv`](data/research_catalogs/access_sharepoint_youtube_master_catalog.csv) (**`601`** unique EN/AR videos)
- [`access_sharepoint_youtube_urls_plain.txt`](data/research_catalogs/access_sharepoint_youtube_urls_plain.txt)
- [`docs/research/access-sharepoint-youtube-analysis.md`](docs/research/access-sharepoint-youtube-analysis.md)

MIT License © 2026 **Husam Jad** · `husam.jad@outlook.com`
