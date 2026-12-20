# Token Budget & Context Benchmarks (`access-agent-skills` v1.0 — 12 Skills)

Measured live across **`12` `SKILL.md` files + `24` `references/*.md` files (`48,235` bytes)** plus **`3` pure-ASCII VBA `.bas` modules (`10,865` bytes)**.

| Layer | `chars/4` (incl. `---`) | YAML-payload-only | `words×1.33` | Files |
| :--- | ---: | ---: | ---: | ---: |
| **Startup (`-Lean` Orchestrator Only)** | **`61`** | **`58`** | — | `1` header |
| **Startup Discovery (All 12 YAML Headers)** | **`714`** | **`682`** | **`439`** | `12` headers |
| **All Active (`fm + body` sum)** | **`4,560`** | — | **`2,809`** | `12` `SKILL.md` |
| **On-Demand `references/`** *(1 at a time)* | **`7,270`** | — | **`5,135`** | `24` `.md` files |
| **Reusable VBA Templates (`templates/vba_modules/`)** | **`2,715`** | — | — | `3` `.bas` files |

## Full 12-Skill Token Table

| # | Skill | `fm` (`c/4`) | Payload | Body | Active (`w×1.33`) | Refs (`#` / `c/4`) | Total |
| :-: | :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| 1 | `access-arabic-rtl-and-theme-design` | **60** | 57.2 | 320 | **380** (243) | 2 / 346 | 726 |
| 2 | `access-data-import-export-and-cleaning` | **60** | 57.8 | 284 | **344** (207) | 2 / 358 | 702 |
| 3 | `access-excel-sharepoint-and-power-bi-bridge` | **61** | 58.2 | 313 | **374** (239) | 2 / 742 | 1,116 |
| 4 | `access-forms-subforms-and-app-shell` | **59** | 56.2 | 305 | **364** (214) | 2 / 643 | 1,007 |
| 5 | `access-macros-events-and-data-macros` | **58** | 55.2 | 315 | **373** (222) | 2 / 512 | 885 |
| 6 | `access-powerpoint-reporting-and-sql-migration` | **65** | 62.0 | 316 | **381** (227) | 2 / 696 | 1,077 |
| 7 | `access-queries-sql-and-parameters` | **58** | 55.2 | 302 | **360** (218) | 2 / 675 | 1,035 |
| 8 | `access-relational-schema-and-normalization` | **59** | 56.8 | 310 | **369** (217) | 2 / 759 | 1,128 |
| 9 | `access-reports-invoices-and-print-pdf` | **57** | 54.5 | 286 | **343** (214) | 2 / 583 | 926 |
| 10 | `access-split-fe-be-security-and-backup` | **58** | 55.2 | 288 | **346** (210) | 2 / 586 | 932 |
| 11 | `access-studio-orchestrator` | **61** | 58.5 | 504 | **565** (375) | 2 / 813 | 1,378 |
| 12 | `access-vba-dao-ado-and-error-handling` | **58** | 55.0 | 303 | **361** (223) | 2 / 557 | 918 |
| **Σ** | **All 12 Skills** | **714** | **682.0** | **3,846** | **4,560** (2,809) | **24 / 7,270** | **11,830** |
