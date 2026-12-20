# Offline Compact & Repair, Security Honesty & RBAC Login

## 1. Honest Access Security Boundary Matrix
| Layer | What It Protects | What It Does **NOT** Protect |
| :--- | :--- | :--- |
| **`.accdb` AES-128/256 File Password** (`File > Info > Encrypt`) | Stops casual opening of the BE file at rest | Anyone who knows the shared DB password has full read/write |
| **`.ACCDE` + `AllowBypassKey=False` + Hidden Ribbons** | Operational UX gating (stops accidental edits/deletion) | Determined local admins with hex/ODBC tools! |
| **Custom `tblUsers` Salted SHA-256 Login** | Role-based menus, form gating, user attribution in `sys_AuditLog` | True cryptographic DRM or Row-Level Security |
| **SQL Server / Azure SQL / Dataverse / Entra ID** | **Enterprise RBAC, RLS, SSO, TLS, immutable logs, GDPR/SOC2** | *(Recommended whenever compliance mandates DRM!)* |

- **Never** store plaintext passwords or real cloud API keys inside Access tables or VBA modules! Read bearer tokens from `Environ$()` (see `modSharePointOData.bas`).

## 2. Clean RBAC Tables (`tblUsers`, `tblRoles`, `sys_AuditLog`)
- `tblRoles` (`RoleID PK`, `RoleCode UNIQUE`: `ADMIN/MANAGER/CASHIER/VIEWER`, `CanVoid Yes/No`, `CanExport Yes/No`, `CanEditPrices Yes/No`)
- `tblUsers` (`UserID PK`, `Username UNIQUE`, `DisplayName`, `RoleID FK`, `PasswordSalt Text(36)`, `PasswordHashHex Text(64)`, `IsActive Yes/No`, `FailedAttempts Long`, `LockedUntil DateTime`)
- **Login Flow:**
  1. Look up user row via parameterized query (`IsActive = True`).
  2. Reject if `LockedUntil > Now()` (`5` failed attempts -> `15 min` cooldown!).
  3. Compute `SaltedHash(passwordInput & ":" & salt)` — store **only** hash + salt!
  4. On match, set `[TempVars]![UserID]`, `[TempVars]![RoleCode]`, write `LOGIN_OK` row to `sys_AuditLog`!

## 3. Backup Rule (`3-2-1`) & `.laccdb` Active-Lock Detector
**NEVER run `Compact & Repair` on a live multi-user BE!** Check for the `.laccdb` lock file first (via `FSO`), copy BE off-line, compact the **copy** via `BackupBackendSafe` (`modAccessErrorAndSpeed.bas`), and verify it opens cleanly!
```powershell
# Nightly Windows Task Scheduler backup (safe copy + lock check + 7-day rotation)
$BePath    = "\\FILESRV\Data\Company_BE.accdb"
$LockPath  = "\\FILESRV\Data\Company_BE.laccdb"
$BackupDir = "D:\AccessBackups\Daily"
New-Item -ItemType Directory -Path $BackupDir -Force | Out-Null

if (Test-Path $LockPath) {
    Write-Warning "Active users detected (.laccdb present). Use VSS snapshot or schedule off-hours!"
    exit 1
}
$Stamp = Get-Date -Format "yyyyMMdd_HHmmss"
Copy-Item $BePath "$BackupDir\Company_BE_$Stamp.accdb" -Force
# Retain newest 7 daily snapshots
Get-ChildItem "$BackupDir\Company_BE_*.accdb" | Sort-Object LastWriteTime -Descending | Select-Object -Skip 7 | Remove-Item -Force
```
- **3-2-1 Cadence:** Keep **`7` daily** + **`4` weekly** + **`12` monthly** + **`1` encrypted off-site copy** (cloud/NAS) and run a **quarterly restore drill** (open backup on isolated test PC, verify `COUNT(*)` & `SUM(Money)`!).
