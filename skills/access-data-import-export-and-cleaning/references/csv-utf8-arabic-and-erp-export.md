# UTF-8 Arabic CSV Export & Odoo/Zoho/ERP Bridge Specs

## Clean Arabic UTF-8 CSV Export (Zero Garbled `????`)
- Avoid default ANSI `TransferText` on Arabic machines lacking UTF-8 codepage!
- Use **`ADODB.Stream`** (`Charset = "utf-8"`) writing UTF-8 BOM (`EF BB BF`) when exporting CSVs destined for **Excel double-click**, or BOM-less UTF-8 for **Odoo / Zoho / PostgreSQL / Python**!
- Always double-quote text fields containing commas/newlines and escape embedded quotes (`""`).
