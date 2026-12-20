# AGENTS.md — `access-agent-skills` Rules & Ecosystem Hub

Standalone **Microsoft Access, SharePoint & Cross-Office Database Integration** AI skills library (**`12` skills**: `1` orchestrator + `11` specialists across 4 domains).

## Hard Execution Rules
1. **STOP & ASK FIRST (10-Dim Discovery Gate):** Before building any `.accdb`, SharePoint List, or integration bridge, interview the user across company sector, concurrent users, data volume, FE/BE split path, Excel/PowerPoint/Power BI outputs, language/RTL, security roles, backup cadence, and SQL upsize horizon.
2. **Hard Platform Limits:** Access `.accdb` = **`2 GB` max / `255` fields / `~15–20` practical concurrent LAN writers** (NEVER share one FE over Wi-Fi!). SharePoint Lists = **`30M` items storage / `5,000` List View Threshold** (index filtered columns + OData server-side filtering!).
3. **Zero Silent Failures:** Always `Option Explicit`, explicit `DAO.Recordset`, transactional `BeginTrans/CommitTrans/Rollback`, parameterized queries (`QueryDef.Parameters`), and zero unvalidated SQL string concatenation.
4. **Pure-ASCII VBA & Secrets Hygiene:** Use `ChrW$()` for Arabic/Unicode inside `.bas` files; keep passwords salted-hashed (`SHA-256`) and API/SharePoint tokens outside tables/code.

## Connected Office Skills Ecosystem
- **Excel (`28` skills):** `https://github.com/HusamJad2003/excel-agent-skills` — Dashboards, Company UI, Accounting/GL, Power Query, VBA, Google Sheets (`Code.gs`).
- **PowerPoint (`27` skills):** `https://github.com/HusamJad2003/powerpoint-agent-skills` — Executive Decks, Morph/3D, Excel-linked charts & batch decks (`ppt-excel-linked-charts-and-batch-decks`).
- **Access & SharePoint (`12` skills — this repo):** `https://github.com/HusamJad2003/access-agent-skills`
