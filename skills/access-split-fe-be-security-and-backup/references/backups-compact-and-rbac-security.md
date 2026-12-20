# Offline Compact & Repair, Security Honesty & RBAC Login

## Honest Access Security Boundary
- Built-in `.accdb` encryption (`AES-128/256` file password) protects data-at-rest; **UI locking / `AllowBypassKey=False` / `.accde`** is operational UX gating, NOT enterprise row-level DRM against a local admin.
- For strict **Row-Level Security, Active Directory / Entra ID SSO, GDPR/SOC2, or immutable server logs**, host the **Back-End in SQL Server / Azure SQL / Dataverse / PostgreSQL**!
## Backup Rule (`3-2-1`)
Never run `Compact & Repair` on a live multi-user file! Copy BE off-line (when `0` `.laccdb` users, or via VSS snapshot) → run `DBEngine.CompactDatabase` → verify file opens cleanly → keep `7` daily + `4` weekly + `1` encrypted off-site copy.
