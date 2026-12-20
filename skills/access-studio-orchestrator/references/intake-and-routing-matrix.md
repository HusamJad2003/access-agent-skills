# 10-Dimension Discovery Gate & 11-Skill Routing Matrix

Run this **mandatory 2-round discovery interview** before building any `.accdb` / `.accde`, SharePoint List, or Excel/PowerPoint database bridge. Fast-track with **"use recommended defaults"** only when the user confirms scope.

---

## 1. The 10-Dimension Discovery Hard Gate

| # | Dimension | Question to Ask | Recommended Default | Risk if Skipped |
| :-: | :--- | :--- | :--- | :--- |
| **1** | **Company Sector & Workflows** | Sales/POS, Wholesale, Clinic, HR/Payroll, Inventory, Accounting, or Service CMMS? | Wholesale / Inventory / Invoicing | Wrong entity keys (`Lot`/`Expiry` vs `Serial`) |
| **2** | **Concurrent Users & Network** | How many simultaneous writers? Wired Gigabit LAN, Wi-Fi, or remote branches? | `1–10` wired LAN users | Sharing `.accdb` over Wi-Fi corrupts ACE pages! |
| **3** | **Data Volume & Growth** | Current rows/GB and 3-year projection (`<500 MB`, `1.2 GB`, `>2 GB`)? | `<300 MB` / `<250K` rows/yr | Hitting `2 GB` hard cap mid-year |
| **4** | **Deployment Topology** | Split FE/BE local `.accde` + UNC, SharePoint Lists, or SQL Server/Azure SQL BE? | Split FE/BE (`%LOCALAPPDATA%` + UNC) | Multi-user lockups & corruption |
| **5** | **Cross-Office Outputs** | Feeds Excel dashboards, PowerPoint board packs, Power BI, or Outlook PDFs? | Excel `.xlsx` + PowerPoint `{{TOKEN}}` + PDF | Manual copy-paste (EuSpRIG silent errors) |
| **6** | **Language & Direction** | English LTR, Arabic RTL, French, bilingual toggle? `A4`, `Letter`, or `80mm`? | Single active language per screen + `A4` | BiDi garbling, clipped RTL margins |
| **7** | **Security & Roles** | Roles (`Admin`, `Cashier`, `Accountant`, `Viewer`), PII/GDPR, or audit log rules? | Salted SHA-256 UX login + `sys_AuditLog` | Misleading claim of DRM security in `.accdb` |
| **8** | **Backup & Recovery** | RPO/RTO target, off-line backup window, 3-2-1 off-site destination? | Nightly offline `CompactDatabase` (7D/4W) | Corrupting live `.laccdb` BE during backup |
| **9** | **Hardware & Printers** | Barcode scanner (`USB HID`), thermal `80mm` printer, specific A4 tray? | `USB HID` keyboard wedge + A4 PDF fallback | Broken thermal layout on non-POS PCs |
| **10** | **Upsize Horizon** | When does the business move to SQL Server / Azure SQL / Dataverse / ERP? | Design `SSMA`-clean schema on day 1 | Rewrite triggered by Lookup fields / MVFs |

### Pre-Build Brief Lock (Output Before Editing Tables/Code)
```text
BRIEF LOCK:
- Platform: [Split Access FE/BE | SharePoint Lists | SQL Server BE + Access FE]
- Users/Net: [N writers, Wired LAN / Remote] | Vol: [X MB -> Y GB/3yr]
- Language/Print: [EN LTR | AR RTL | Bilingual], [A4 | Letter | 80mm]
- Security/Audit: [Roles + sys_AuditLog + offline 3-2-1]
- Outputs: [Excel Power Query | PPT {{TOKEN}} | PDF | Email Draft]
- Upsize Trigger: [>= 1.2 GB OR > 15 writers OR remote Wi-Fi]
```

---

## 2. Platform Selection Matrix (Avoid Wrong-Tool Failures!)

| Scenario | Winning Architecture | Why |
| :--- | :--- | :--- |
| `1–15` wired LAN users, complex relational forms, `A4/80mm` reports | **Split Access FE/BE** (`.accde` local + UNC `.accdb` BE) | Sub-millisecond DAO speed, rich desktop UI |
| Distributed remote team, mobile intake, `<5K` active rows/view | **SharePoint Lists + Power Automate / Power Apps** | Zero VPN, native M365 RBAC & cloud backup |
| `20+` concurrent writers OR `>1.2 GB` data OR internet-facing | **SQL Server / Azure SQL / Dataverse BE** + Access/Web FE | Removes `2 GB` cap & Wi-Fi corruption risk |
| Executive KPI visuals, What-If, DCF, ad-hoc BI | **Excel (`excel-agent-skills`) / Power BI** | Native dynamic arrays, charts & Power Pivot |
| Board presentations & automated monthly slide packs | **PowerPoint (`powerpoint-agent-skills`)** | Clean executive storytelling + `{{TOKEN}}` updates |
| Quick relational tracker inside Google Workspace only | **Google Sheets + AppSheet / Apps Script** | Zero Microsoft licensing; beware `10M` cell cap |

---

## 3. Exact 11-Skill Routing Matrix

| User Request Keyword / Task | Route First To | Pair With |
| :--- | :--- | :--- |
| Tables, PK/FK, 3NF, AutoNumber, `2 GB` cap, `StockMoves` | `access-relational-schema-and-normalization` | `access-queries-sql-and-parameters` |
| SQL `JOIN`, `PARAMETERS`, Crosstab, running sum, slow query | `access-queries-sql-and-parameters` | `access-vba-dao-ado-and-error-handling` |
| Import `.xlsx`/CSV, `Schema.ini`, Arabic UTF-8, ERP export | `access-data-import-export-and-cleaning` | `access-vba-dao-ado-and-error-handling` |
| Navigation Form, Subform, live search, `BeforeUpdate`, `Dirty` | `access-forms-subforms-and-app-shell` | `access-arabic-rtl-and-theme-design` |
| Invoice, statement, `Running Sum`, `80mm` POS, PDF batch | `access-reports-invoices-and-print-pdf` | `access-arabic-rtl-and-theme-design` |
| Arabic RTL mirroring, `CanGrow` RTL, WCAG palette, flat UI | `access-arabic-rtl-and-theme-design` | `access-forms-subforms-and-app-shell` |
| `AutoExec`, `AutoKeys`, Table Data Macros, Trusted Location | `access-macros-events-and-data-macros` | `access-vba-dao-ado-and-error-handling` |
| `DAO`/`ADO`, `BeginTrans`, `QueryDef`, Late Binding, `sys_ErrorLog` | `access-vba-dao-ado-and-error-handling` | `access-split-fe-be-security-and-backup` |
| Split FE/BE, UNC relink, `.ACCDE`, auto-updater, RBAC, backup | `access-split-fe-be-security-and-backup` | `access-vba-dao-ado-and-error-handling` |
| SharePoint Lists, `5K LVT`, OData `$filter`, Power Automate, PBI | `access-excel-sharepoint-and-power-bi-bridge` | `excel-agent-skills` |
| Monthly PowerPoint deck, `{{TOKEN}}`, `SSMA` -> SQL/Azure/Dataverse | `access-powerpoint-reporting-and-sql-migration` | `powerpoint-agent-skills` |

---

## 4. Native `/swarm` 5-Role Team & Sequential Handoff

1. **`orchestrator`**: Runs 10-Dim Discovery Gate & architecture choice.
2. **`schema-sql`**: Designs 3NF tables, indexes, relationships & parameterized queries.
3. **`ui-forms-reports`**: Builds RTL/LTR Navigation Forms, Subforms & PDF/80mm Reports.
4. **`vba-security`**: Writes pure-ASCII DAO/ADO VBA, FE/BE split, `.ACCDE` & backups.
5. **`office-bridge-qa`**: Wires Excel/SharePoint/PowerPoint links & verifies row counts + zero errors.

### Compact `<150`-Token Sequential Handoff Block (When `/swarm` Unavailable)
```text
HANDOFF [Role->NextRole]:
- App/Mode: Split FE/BE | AR RTL | A4+80mm
- Schema: tblCustomers, tblOrders, tblOrderLines, tblStockMoves, sys_AuditLog
- Done: [exact objects created/verified]
- Risks/Guards: [e.g., 5K LVT indexed col OrderDate; no Cascade Delete]
- Next Task: [1 concrete action]
```

---

## 5. Top Verified Arabic & English Starter Courses
- [How to use Microsoft Access - Beginner Tutorial](https://www.youtube.com/watch?v=ubmwp8kbfPc) — *Kevin Stratvert* (`5,041,499` views, `EN`, `17` ch)
- [Microsoft Access Tutorial - Beginners Level 1 (Quick Start)](https://www.youtube.com/watch?v=Sxp8YjKu_Tc) — *Teacher's Tech* (`692,055` views, `EN`, `14` ch)
- [MS Access Full Course One Shot in Just 45 Minutes - MS Access Tutori](https://www.youtube.com/watch?v=aQEAslCCfc0) — *Computer Tech Academy* (`523,659` views, `EN`, `9` ch)
- [Microsoft Office Full Crash Course With Certificate.Word, Excel, Pow](https://www.youtube.com/watch?v=SH4oyV5AJ6A) — *Complete Technology* (`2,338,296` views, `EN`, `24` ch)
