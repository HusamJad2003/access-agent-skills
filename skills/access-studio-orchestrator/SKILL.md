---
name: access-studio-orchestrator
description: Master Microsoft Access, SharePoint & Cross-Office Database orchestrator enforcing a 10-Dim Discovery Hard Gate, 11-skill routing, and /swarm 5-role execution linking Excel and PowerPoint.
---

# access-studio-orchestrator

Master Microsoft Access, SharePoint & Cross-Office Database orchestrator enforcing a 10-Dim Discovery Hard Gate, 11-skill routing, and /swarm 5-role execution linking Excel and PowerPoint.

## Hard Gate: STOP & ASK FIRST (10-Dim Database Discovery)
Before creating any `.accdb`, SharePoint List, SQL migration, or bridge, **STOP and ask**:
1. **Company, sector & workflows** (POS, Inventory, HR, CRM, Accounting, Archiving).
2. **Concurrent users** (`1` single desk vs `2–15` LAN vs `20+` cloud → chooses Access FE/BE vs SharePoint vs SQL Server!).
3. **Expected row volume & 3-yr growth** (Access **`2 GB`** file cap; SharePoint **`5,000`** LVT / **`30M`** storage).
4. **Deployment topology** (`FE/BE` UNC share path, local `%LOCALAPPDATA%` copy, `.ACCDE`, NO Wi-Fi BE!).
5. **Connected Office targets** (Excel dashboards? PowerPoint executive decks? Power BI? Power Automate?).
6. **Language, RTL & currency** (EN LTR, AR RTL `Segoe UI`, dual-currency, fiscal calendar).
7. **Security & roles** (Admin vs Clerk, salted-hash login, `sys_AuditLog`, period locks).
8. **Backup & recovery cadence** (daily off-line `CompactDatabase` snapshot + cloud copy).
9. **Reporting & print outputs** (`A4/Letter` invoices, `80mm` thermal slips, PDF archival).
10. **Upsize horizon** (Azure SQL / SQL Server Express / Dataverse / Odoo / ERP bridge).

## Connected Sibling Repositories (Cross-Ecosystem Routing)
- **Excel (`28` skills):** `excel-agent-skills` — dashboards, Company UI, Accounting/GL, Power Query, Google Sheets (`Code.gs`).
- **PowerPoint (`27` skills):** `powerpoint-agent-skills` — boardroom decks, Morph/3D, Excel-linked charts (`ppt-excel-linked-charts-and-batch-decks`).

## Full References
- [intake-and-routing-matrix.md](./references/intake-and-routing-matrix.md) — 10-Dimension Discovery Gate & 11-Skill Routing Matrix
- [ecosystem-cross-repo-map.md](./references/ecosystem-cross-repo-map.md) — Cross-Repo Office Integration Map (Access ↔ Excel ↔ SharePoint ↔ PowerPoint)
