# Trusted Locations, Bypass Shift Key & VBA Migration

## Trusted Deployment Checklist
1. Register local FE folder (e.g., `%LOCALAPPDATA%\CompanyApp\`) under **`Trust Center > Trusted Locations`** (never trust `C:\` or `Downloads\`!).
2. Use `Shift` bypass key **only** in master `.accdb` dev copy; disable `AllowBypassKey` carefully in `.accde` production copy (keep an Admin recovery script!).
3. When a macro exceeds `~10` steps or needs `BeginTrans/Rollback` / API / Excel COM, click **`Database Tools > Convert Macros to Visual Basic`** and add `Option Explicit` + `ErrHandler`.
