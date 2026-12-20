# Automated Monthly Board Decks (Links to `powerpoint-agent-skills`)

## 1. Two Proven Access → PowerPoint Pipelines
1. **Direct KPI Push (`modPowerPointExportBridge.bas`):** Run Access summary query -> pass token keys/values (`REVENUE`, `CASH_VAR`, `OVERDUE_AR`, `RUN_DATE`) -> replaces `{{TOKEN}}` across a branded `.pptx` template + auto-exports executive `.pdf`!
2. **Access → Excel Chart → PowerPoint Linked Deck (`Recommended for Charts!`):** Export clean summary table to Excel (`excel-agent-skills` McKinsey/Executive chart templates) -> update PowerPoint slides via **`ppt-excel-linked-charts-and-batch-decks`** in **`powerpoint-agent-skills`** (`https://github.com/HusamJad2003/powerpoint-agent-skills`)!
   - *Cloud Google Workspace alternative:* Export Access summary -> Google Sheets -> **`templates/google_slides_bridge/SlidesFromSheets.gs`** inside `powerpoint-agent-skills`!

## 2. Executive KPI Summary SQL (Feeds `{{TOKEN}}` Dictionary!)
```sql
PARAMETERS [pFrom] DateTime, [pTo] DateTime;
SELECT SUM(l.Qty * l.UnitPrice) AS RawRevenue,
       SUM(l.Qty * (l.UnitPrice - l.UnitCostSnapshot)) AS RawGrossProfit,
       IIf(NZ(SUM(l.Qty * l.UnitPrice), 0) = 0, 0,
           SUM(l.Qty * (l.UnitPrice - l.UnitCostSnapshot)) / SUM(l.Qty * l.UnitPrice)) AS MarginPct
FROM tblOrders AS o
INNER JOIN tblOrderLines AS l ON o.OrderID = l.OrderID
WHERE o.OrderDate >= [pFrom] AND o.OrderDate < [pTo]
  AND o.IsVoid = False;

-- Distinct order count in ACE SQL (no COUNT(DISTINCT col) syntax!)
SELECT COUNT(*) AS OrderCount
FROM (
    SELECT DISTINCT o.OrderID
    FROM tblOrders AS o
    WHERE o.OrderDate >= [pFrom] AND o.OrderDate < [pTo]
      AND o.IsVoid = False
) AS d;
```
*(Format `RawRevenue` / `RawGrossProfit` as `"#,##0.00"` and `MarginPct` as `"0.0%"` inside VBA right before passing to `PushKpiToPowerPointTemplate`!)*

## 3. PowerPoint Template Preparation & Arabic RTL Checks
- **Selection Pane Naming (`Alt + F10`):** Prefix dynamic shapes cleanly (e.g., `.ChartRevenue`, `.TblTop5`) or place exact `{{TOKEN}}` strings inside template text boxes (avoid splitting `{{TOKEN}}` across two bold/color runs — PPT stores them as separate XML runs!).
- **Arabic RTL Token Replacement:** Pre-align placeholder textbox **`Right-to-Left` + `Align Right`** + **`Segoe UI`** in the `.pptx` master — VBA swaps `.Text` inside the existing RTL paragraph properties cleanly without breaking glyph shaping!
- **Client Share Hygiene:** Always export a companion **`.pdf`** for external stakeholders and **break external Excel chart links** before emailing editable `.pptx` copies!

## 4. Monthly Board Pack Pre-Flight Checklist
1. Assert Access source `SUM(Revenue)` ties **`0.00` diff** to GL / Excel Trial Balance.
2. Refresh `ExportQueryToExcelPro` -> update linked charts -> run `PushKpiToPowerPointTemplate`.
3. Inspect Slide 1, KPI slide, Chart slide, and Last slide visually (`0` overflow, `0` `#REF!`, `0` orphan `POWERPNT.EXE`!).

## 5. Top Verified PowerPoint / Power BI Videos
- [Use This Trick to Automate Any Excel Task (Better Than Macros)](https://www.youtube.com/watch?v=xQk9qVSBFqo) — *Kenji Explains* (`682,412` views, `EN`, `7` ch)
- [Learn Power BI Service in Just 15 Minutes](https://www.youtube.com/watch?v=0W6zT_tNSpU) — *Chandoo* (`53,788` views, `EN`, `20` ch)
- [💥 NEW Power BI + PowerPoint Integration: Full Demo & Tutorial!](https://www.youtube.com/watch?v=7LD9PRU7sKc) — *Access Analytic Learn* (`14,405` views, `EN`, `17` ch)
