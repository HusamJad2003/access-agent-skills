# AutoExec, AutoKeys & Table Data Macros (Access Triggers)

## 1. Essential Table Data Macros (Database-Level Integrity!)
Unlike Form events (bypassed by direct table edits or Append Queries!), **Table Data Macros execute inside the ACE Engine itself** — equivalent to SQL Server Triggers!

| Event | Fires When | Best Production Use |
| :--- | :--- | :--- |
| **`Before Change`** | Before insert or update commits | Stamp `ModifiedAt = Now()`, enforce `UnitPrice >= 0`, block closed fiscal-period edits via `RaiseError`! |
| **`Before Delete`** | Before row deletion | **Block deletion** of posted invoices (`If [IsPosted]=True Then RaiseError`)! |
| **`After Insert`** | After new row commits | Append immutable `"INSERT"` row to `sys_AuditLog` |
| **`After Update`** | After update commits | Log old vs new values via `If Updated("UnitPrice")` anti-recursion guard! |
| **`After Delete`** | After delete commits | Snapshot deleted record key into `sys_AuditLog` using `[Old].[OrderNo]` |
| **Named Data Macro** | Called explicitly from Query/Form/VBA (`RunDataMacro`) | Parameterized reusable logic (e.g., `dmPostStockMove(pProdID, pQty, pRef)`) |

### Data Macro Recipe 1: `Before Change` Closed-Period & Price Guard (Logic XML View)
Paste/translate into **`Table Tools > Table > Before Change`**:
```xml
<DataMacro xmlns="http://schemas.microsoft.com/office/accessservices/2009/11/application">
  <Statements>
    <ConditionalBlock>
      <If>
        <Condition>[UnitPrice]&lt;0</Condition>
        <Statements>
          <Action Name="RaiseError">
            <Argument Name="Number">50001</Argument>
            <Argument Name="Description">UnitPrice cannot be negative.</Argument>
          </Action>
        </Statements>
      </If>
    </ConditionalBlock>
    <Action Name="SetField">
      <Argument Name="Name">ModifiedAt</Argument>
      <Argument Name="Value">Now()</Argument>
    </Action>
  </Statements>
</DataMacro>
```

### Data Macro Recipe 2: `After Update` Immutable Audit Log (`Updated()` Anti-Recursion Guard!)
```xml
<DataMacro xmlns="http://schemas.microsoft.com/office/accessservices/2009/11/application">
  <Statements>
    <ConditionalBlock>
      <If>
        <Condition>Updated("UnitPrice")</Condition>
        <Statements>
          <Action Name="CreateRecord">
            <Argument Name="Alias">sys_AuditLog</Argument>
            <Statements>
              <Action Name="SetField"><Argument Name="Name">TableName</Argument><Argument Name="Value">"tblOrderLines"</Argument></Action>
              <Action Name="SetField"><Argument Name="Name">RecordPK</Argument><Argument Name="Value">CStr([LineID])</Argument></Action>
              <Action Name="SetField"><Argument Name="Name">ActionType</Argument><Argument Name="Value">"UPDATE"</Argument></Action>
              <Action Name="SetField"><Argument Name="Name">FieldName</Argument><Argument Name="Value">"UnitPrice"</Argument></Action>
              <Action Name="SetField"><Argument Name="Name">OldValue</Argument><Argument Name="Value">CStr([Old].[UnitPrice])</Argument></Action>
              <Action Name="SetField"><Argument Name="Name">NewValue</Argument><Argument Name="Value">CStr([UnitPrice])</Argument></Action>
              <Action Name="SetField"><Argument Name="Name">ChangedAt</Argument><Argument Name="Value">Now()</Argument></Action>
            </Statements>
          </Action>
        </Statements>
      </If>
    </ConditionalBlock>
  </Statements>
</DataMacro>
```
> **Data Macro Gotchas:** Cannot read **VBA functions** or **`Environ$()`** (runs headless inside ACE!), maximum `10` recursion levels, and does **NOT** trigger on SQL Server linked tables (migrate to SQL `AFTER UPDATE` triggers during `SSMA` upsize!).

## 2. `AutoExec` Startup Macro & `AutoKeys` Global Shortcuts
- **`AutoExec`:** Name a macro exactly `AutoExec` -> runs automatically on open (unless held **`Shift`** bypass key!). Keep it tiny: call `RunCode("InitApplication()")` which checks **FE version, verifies UNC BE link, opens `frmLogin`**.
- **`AutoKeys`:** Bind global app shortcuts using `SendKeys` key notation:
  - `^q` (`Ctrl+Q`) -> Quick Search form
  - `{F12}` -> Safe Daily Backup prompt
  - `^+{R}` (`Ctrl+Shift+R`) -> Relink Back-End Admin popup

## 3. Useful Macro Actions (`No-VBA`)
- `OpenForm` / `OpenReport` (`Where Condition`), `BrowseTo` (Navigation Control tab swap), `SetTempVar` / `RemoveTempVar` (pass session user/role safely across forms & queries: `[TempVars]![CurrentRole]`), `ExportWithFormatting` (PDF), `MessageBox`, `OnError` (`Next` / `Macro Name`).
- Use **`Embedded Macros`** on simple button clicks (`On Click`) so copying a form preserves its buttons automatically without orphan module references!

## 4. Top Verified Video References
- [How to Create Cascading Combo Boxes in Microsoft Access - Step-by-St](https://www.youtube.com/watch?v=WFSvnT9LHn0) — *TecKnowledge LLC* (`111,071` views, `EN`, `11` ch)
- [How to Automatically Update Fields in Microsoft Access - Data Macros](https://www.youtube.com/watch?v=gtQUIpIKJZc) — *TecKnowledge LLC* (`9,836` views, `EN`, `19` ch)
- [How to Auto-Fill Fields in Microsoft Access Using Macros - SetValue ](https://www.youtube.com/watch?v=_RwN0vp4khE) — *TecKnowledge LLC* (`12,041` views, `EN`, `10` ch)
- [How to Create a Login Form in Access using VBA (Step by Step for Beg](https://www.youtube.com/watch?v=EHDlMUXgG6s) — *Programming For Everybody* (`196,003` views, `EN`, `0` ch)
