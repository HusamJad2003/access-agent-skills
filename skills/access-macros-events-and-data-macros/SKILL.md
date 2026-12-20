---
name: access-macros-events-and-data-macros
description: "Use Access Macros cleanly: embedded event macros, AutoExec startup, AutoKeys shortcuts, Table Data Macros (triggers), Trusted Locations, and Macro-to-VBA conversion."
---

# access-macros-events-and-data-macros

Use Access Macros cleanly: embedded event macros, AutoExec startup, AutoKeys shortcuts, Table Data Macros (triggers), Trusted Locations, and Macro-to-VBA conversion.

## Hard Engineering Guards
- **ALWAYS:** Use **Table Data Macros (`BeforeChange`, `AfterInsert`, `AfterUpdate`)** for audit stamps (`UpdatedAt`, `StockDelta` invariants) that MUST fire even if a user edits a table directly or imports via SharePoint/query!
- **ALWAYS:** Convert complex branching/loops/error-handling macros to **VBA** (`Convert Macros to Visual Basic`) for debuggability & transactions.
- **NEVER:** Rely on `AutoExec` alone without configuring a signed **Trusted Location** — otherwise macros silently halt under Yellow Security Bar!
- **Verify:** Zero infinite recursion loops in `AfterUpdate` Data Macros (`If Updated("Field") Then ...`), clean `AutoKeys` (`^k`, `{F12}`) avoiding conflicts with `Ctrl+C/V/Z`.

## Full References
- [embedded-autoexec-and-data-macros.md](./references/embedded-autoexec-and-data-macros.md) — AutoExec, AutoKeys & Table Data Macros (Access Triggers)
- [trusted-locations-and-macro-to-vba.md](./references/trusted-locations-and-macro-to-vba.md) — Trusted Locations, Bypass Shift Key & VBA Migration
