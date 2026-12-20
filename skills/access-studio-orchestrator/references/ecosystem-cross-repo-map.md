# Cross-Repo Office Integration Map (Access ↔ Excel ↔ SharePoint ↔ PowerPoint)

## End-to-End Enterprise Data Flow
`Forms / Barcode / POS` → **Access BE / SharePoint Lists / SQL Server** *(Single Source of Truth)* → **Excel (`Power Query` / `DAX`)** *(Analytics & GL Reconciliation)* → **PowerPoint (`powerpoint-agent-skills`)** *(Executive Deck + PDF Pack)* → **Outlook / Teams / Telegram Alerts**.

## Sibling Repo Pointers
- **Access & SharePoint (this repo, `12` skills):** `https://github.com/HusamJad2003/access-agent-skills`
- **Excel & Google Sheets (`28` skills):** `https://github.com/HusamJad2003/excel-agent-skills`
- **PowerPoint & Morph (`27` skills):** `https://github.com/HusamJad2003/powerpoint-agent-skills`

## Hard Interoperability Rules
- **NEVER** manually copy-paste between Access, Excel, and PowerPoint (*EuSpRIG London Whale lesson*).
- **ALWAYS** assert `LoadedRows == SourceRows` on every `TransferSpreadsheet` import (`modExcelSharePointBridge.bas`).
- **BAN `.xls` (`65,536` row cap)** — use `.xlsx`, `.csv` UTF-8, or ODBC/OData exclusively.
