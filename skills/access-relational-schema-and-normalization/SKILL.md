---
name: access-relational-schema-and-normalization
description: "Design normalized 1NF-3NF Microsoft Access schemas: AutoNumber PK/FK, Referential Integrity, indexes, field types, naming prefixes, and 255-column/2 GB limit guards."
---

# access-relational-schema-and-normalization

Design normalized 1NF-3NF Microsoft Access schemas: AutoNumber PK/FK, Referential Integrity, indexes, field types, naming prefixes, and 255-column/2 GB limit guards.

## Hard Engineering Guards
- **ALWAYS:** Use surrogate **`AutoNumber` PK** (`Long Integer`), explicit **Foreign Keys**, **`Enforce Referential Integrity`**, and indexes on every FK & search/sort field (`<= 32` indexes/table).
- **ALWAYS:** Use **`Currency`** (exact 4-decimal fixed point) for money — **NEVER `Single`/`Double`** (floating-point rounding drift!).
- **NEVER:** Use table-level **Lookup Fields**, **Multi-Valued Fields (MVF)**, or **Attachment blobs** (they bloat the `2 GB` `.accdb` cap and break SQL Server upsizing!).
- **Verify:** Zero repeated `Item1/Item2/Item3` columns, every M:N uses a junction table, zero spaces/reserved words in field names (`tblCustomers`, `CustomerID`).

## Full References
- [normalization-datatypes-and-limits.md](./references/normalization-datatypes-and-limits.md) — 1NF–3NF Rules, Data Types & Microsoft Access Hard Limits
- [junction-tables-and-audit-patterns.md](./references/junction-tables-and-audit-patterns.md) — Junction Tables, Soft Deletes & Immutable Ledger Design
