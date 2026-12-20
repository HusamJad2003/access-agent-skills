---
name: access-powerpoint-reporting-and-sql-migration
description: Automate Access-to-PowerPoint board decks ({{TOKEN}} replacement & linked Excel charts w/ powerpoint-agent-skills) and migrate/upsize Access BE to SQL Server, Azure SQL, or Dataverse.
---

# access-powerpoint-reporting-and-sql-migration

Automate Access-to-PowerPoint board decks ({{TOKEN}} replacement & linked Excel charts w/ powerpoint-agent-skills) and migrate/upsize Access BE to SQL Server, Azure SQL, or Dataverse.

## Hard Engineering Guards
- **ALWAYS:** Use the **3-tier reporting chain** (`Access/SQL BE` → `Excel Charts/KPI Model` → `PowerPoint Deck`) — never copy-paste static screenshot tables every month!
- **ALWAYS:** Run **`SSMA for Access`** (*SQL Server Migration Assistant*) assessment **before** upsizing: remove MVFs/Attachment blobs, replace Access VBA functions inside queries with T-SQL Views, and convert heavy queries to **Pass-Through Queries**!
- **NEVER:** Mix `32-bit` Office with `64-bit` ODBC drivers without matching DSN bitness!
- **Verify:** Zero `{{UNREPLACED_TOKEN}}` slides, PDF exported cleanly, post-migration row-count & sum totals match `.accdb` `0.00`!

## Full References
- [access-to-powerpoint-deck-automation.md](./references/access-to-powerpoint-deck-automation.md) — Automated Monthly Board Decks (Links to powerpoint-agent-skills)
- [sql-server-azure-and-dataverse-upsize.md](./references/sql-server-azure-and-dataverse-upsize.md) — Upsizing Access BE to SQL Server Express / Azure SQL / Dataverse
