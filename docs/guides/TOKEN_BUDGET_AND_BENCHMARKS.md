# Token Budget & Context Benchmarks (`access-agent-skills` v1.1.0 — 12 Skills)

Measured live (LF-normalized `chars/4`) across **`12` `SKILL.md` files + `24` `references/*.md` files (`106,440` bytes — 3.58× deeper than `v1.0.0`'s `29,706` bytes!)** plus **`4` pure-ASCII VBA `.bas` modules (`25,069` bytes)**.

| Layer | `chars/4` (incl. `---`) | YAML-payload-only | `words×1.33` | Files |
| :--- | ---: | ---: | ---: | ---: |
| **Startup (`-Lean` Orchestrator Only)** | **`61`** | **`58`** | — | `1` header |
| **Startup Discovery (All 12 YAML Headers)** | **`709`** | **`682`** | — | `12` headers |
| **All Active (`fm + body` sum)** | **`4,551`** | — | **`2,796`** | `12` `SKILL.md` |
| **On-Demand `references/`** *(1 at a time)* | **`26,479`** | — | — | `24` `.md` files (`106.4 KB`) |
| **Reusable VBA Templates (`templates/vba_modules/`)** | **`6,267`** | — | — | `4` `.bas` files (`25.1 KB`) |

## Full 12-Skill Token Table (`v1.1.0`)

| # | Skill | `fm` (`c/4`) | Payload | Body | Active (`w×1.33`) | Refs (`#` / Bytes / `c/4`) | Total |
| :-: | :--- | ---: | ---: | ---: | ---: | ---: | ---: |
| 1 | `access-arabic-rtl-and-theme-design` | **60** | 57.2 | 320 | **380** (243) | 2 / 8,599 B / 2,119 | 2,499 |
| 2 | `access-data-import-export-and-cleaning` | **60** | 57.8 | 284 | **344** (207) | 2 / 8,462 B / 2,108 | 2,452 |
| 3 | `access-excel-sharepoint-and-power-bi-bridge` | **61** | 58.2 | 313 | **374** (239) | 2 / 7,775 B / 1,929 | 2,303 |
| 4 | `access-forms-subforms-and-app-shell` | **59** | 56.2 | 305 | **363** (214) | 2 / 9,029 B / 2,253 | 2,616 |
| 5 | `access-macros-events-and-data-macros` | **58** | 55.2 | 314 | **372** (222) | 2 / 8,548 B / 2,134 | 2,506 |
| 6 | `access-powerpoint-reporting-and-sql-migration` | **64** | 62.0 | 316 | **380** (227) | 2 / 7,274 B / 1,811 | 2,191 |
| 7 | `access-queries-sql-and-parameters` | **58** | 55.2 | 302 | **360** (218) | 2 / 10,158 B / 2,534 | 2,894 |
| 8 | `access-relational-schema-and-normalization` | **59** | 56.8 | 310 | **369** (217) | 2 / 10,735 B / 2,674 | 3,043 |
| 9 | `access-reports-invoices-and-print-pdf` | **57** | 54.5 | 285 | **342** (214) | 2 / 9,155 B / 2,278 | 2,620 |
| 10 | `access-split-fe-be-security-and-backup` | **58** | 55.2 | 288 | **345** (210) | 2 / 6,333 B / 1,579 | 1,924 |
| 11 | `access-studio-orchestrator` | **61** | 58.5 | 504 | **565** (375) | 2 / 12,026 B / 2,996 | 3,561 |
| 12 | `access-vba-dao-ado-and-error-handling` | **57** | 55.0 | 303 | **360** (223) | 2 / 8,346 B / 2,064 | 2,424 |
| **Σ** | **All 12 Skills (`v1.1.0`)** | **709** | **682.0** | **3,842** | **4,551** (2,796) | **24 / 106,440 B / 26,479** | **31,030** |

## `v1.0.0` → `v1.1.0` Depth Delta
- `SKILL.md` startup YAML: **`709` tok** (unchanged ultra-lean footprint, `-Lean`: **`61` tok**!).
- Deep on-demand `references/`: **`29,706 B` → `106,440 B` (`+258%` / `3.58×` richer engineering specs)** — loaded strictly 1 file on demand!
- Pure-ASCII VBA templates (`templates/vba_modules/`): **`3` files (`11,130 B`) → `4` files (`25,069 B`)**, adding **`modSharePointOData.bas`** (`13,939 B`, zero hardcoded secrets).
