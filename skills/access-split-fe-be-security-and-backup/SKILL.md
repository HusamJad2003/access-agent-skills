---
name: access-split-fe-be-security-and-backup
description: "Deploy multi-user Access safely: Split FE/BE over wired LAN UNC paths, local FE per user, .ACCDE compilation, auto-updater, offline CompactDatabase backups & RBAC."
---

# access-split-fe-be-security-and-backup

Deploy multi-user Access safely: Split FE/BE over wired LAN UNC paths, local FE per user, .ACCDE compilation, auto-updater, offline CompactDatabase backups & RBAC.

## Hard Engineering Guards
- **ALWAYS:** **Split every multi-user app** into **Back-End (`BE.accdb`, tables only on wired server share)** + **Front-End (`FE.accde`, local PC copy per user!)**.
- **ALWAYS:** Link via **UNC paths** (`\\Server\Share\App_BE.accdb`), NEVER mapped drives (`Z:\`)!
- **NEVER:** Put an `.accdb` BE on **OneDrive/Dropbox/Google Drive sync folders** or serve concurrent users over **Wi-Fi** (guaranteed corruption / `.laccdb` conflicts!).
- **Verify:** Automated FE version check/updater, scheduled off-line `CompactDatabase` backup (`BE_Backup_yyyymmdd.accdb`), salted `SHA-256` passwords + RBAC audit trail.

## Full References
- [split-fe-be-unc-and-accde.md](./references/split-fe-be-unc-and-accde.md) — Split FE/BE Architecture, UNC Relinking & .ACCDE Deployment
- [backups-compact-and-rbac-security.md](./references/backups-compact-and-rbac-security.md) — Offline Compact & Repair, Security Honesty & RBAC Login
