---
name: access-excel-sharepoint-and-power-bi-bridge
description: Bridge Microsoft Access, SharePoint Lists, Excel, Power Query, Power Automate, and Power BI cleanly — solving the 5,000-item LVT, OData filtering, pagination & sync caps.
---

# access-excel-sharepoint-and-power-bi-bridge

Bridge Microsoft Access, SharePoint Lists, Excel, Power Query, Power Automate, and Power BI cleanly — solving the 5,000-item LVT, OData filtering, pagination & sync caps.

## Hard Engineering Guards
- **ALWAYS:** Index filtered/sorted **SharePoint List** columns **before** crossing **`5,000` items** (`LVT` blocks unindexed views even though SharePoint stores up to **`30M` items**!).
- **ALWAYS:** Filter server-side in **Power Query (`OData $filter`)** and **Power Automate (`Get items > Filter Query` + `Pagination` ON above default `100` rows!)**.
- **NEVER:** Link Access directly to huge (`>5K`) unindexed SharePoint lists expecting LAN DAO speed — normalize or escalate to **Dataverse / Azure SQL**!
- **Verify:** Row-count parity (`Source == Target`), zero manual copy-paste hops, Excel/PBI refresh succeeds cleanly without `429` throttling.

## Full References
- [sharepoint-lists-lvt-and-power-automate.md](./references/sharepoint-lists-lvt-and-power-automate.md) — SharePoint Lists 5,000 LVT, Indexing, OData & Power Automate
- [excel-power-bi-sync-and-cross-repo.md](./references/excel-power-bi-sync-and-cross-repo.md) — Access ↔ Excel ↔ Power BI Live Pipeline (Links to excel-agent-skills)
