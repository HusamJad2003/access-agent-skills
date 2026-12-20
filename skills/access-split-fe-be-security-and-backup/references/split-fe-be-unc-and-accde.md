# Split FE/BE Architecture, UNC Relinking & `.ACCDE` Deployment

## 1. The 5 Golden Multi-User Rules
1. **1 User = 1 Local FE Copy:** Copy `.accde` to `%LOCALAPPDATA%\CompanyApp\` — sharing 1 FE over the LAN is the **#1 cause of Access database corruption**!
2. **Wired Gigabit Ethernet Only:** Even 1 flaky Wi-Fi packet drop mid-write corrupts ACE pages; use **SharePoint / SQL Server / Web App** for remote/Wi-Fi users!
3. **Compile to `.ACCDE`:** Strips editable VBA source & Design View (keep the master `.accdb` safely backed up in Git/encrypted vault — you **CANNOT** reverse-engineer `.accde`!).
4. **UNC Auto-Relinker:** Call `RelinkBackendUNC("\\FILESRV\Data\Company_BE.accdb")` from `modExcelSharePointBridge.bas` (NEVER mapped drives like `Z:\`, which fail across PCs and services!).
5. **Automatic Version Launcher (Zero Manual Reinstalls):** Small script checks `\\FILESRV\Release\Version.txt` vs local `Version.txt`, copies newest `.accde` locally if newer, then launches!

## 2. Ready-to-Use PowerShell Auto-Updater Launcher (`Launch_CompanyApp.ps1`)
```powershell
$ServerDir = "\\FILESRV\CompanyApp\Release"
$LocalDir  = "$env:LOCALAPPDATA\CompanyApp"
$AppFile   = "Company_FE.accde"

New-Item -ItemType Directory -Path $LocalDir -Force | Out-Null
$srvVer = (Get-Content "$ServerDir\Version.txt" -ErrorAction Stop).Trim()
$locVerFile = "$LocalDir\Version.txt"
$locVer = if (Test-Path $locVerFile) { (Get-Content $locVerFile).Trim() } else { "" }

if ($srvVer -ne $locVer -or -not (Test-Path "$LocalDir\$AppFile")) {
    Copy-Item "$ServerDir\$AppFile" "$LocalDir\$AppFile" -Force
    Unblock-File "$LocalDir\$AppFile" -ErrorAction SilentlyContinue
    Set-Content $locVerFile $srvVer
}
Start-Process "$LocalDir\$AppFile"
```

## 3. Manual Split & `.ACCDE` Pre-Release Checklist
1. Backup master monolithic `.accdb` first (`Company_Master_BACKUP.accdb`).
2. Run **`Database Tools > Move Data > Access Database`** (Database Splitter) -> places tables in `Company_BE.accdb`.
3. Move `Company_BE.accdb` to **wired UNC share** (`\\FILESRV\Data\`) — grant NTFS `Modify` (NOT `Full Control` delete folder!).
4. Disable **Track Name AutoCorrect**, set **Subdatasheet Name = `[None]`** on BE tables, set **Startup Form = `frmLogin`**.
5. In VBA Editor (`Alt+F11`): **`Debug > Compile`** -> fix ALL warnings/errors (`0` errors required!).
6. Verify **`Compact & Repair`** cleanly -> **`File > Save As > Make ACCDE`**.
7. Test `.accde` under a **standard non-admin user account** with `AllowBypassKey = False`!
8. Record `Version.txt` (`1.1.0`) + copy `.accde` to `$ServerDir`.

## 4. Top Verified Video References
- [Partager une application Access, Front et Back-End](https://www.youtube.com/watch?v=1YWBrGRzoyo) — *Formations Excel, Access et bien d'autres* (`22,091` views, `EN`, `4` ch)
- [Ultimate Login System in Access Database Project Part-1](https://www.youtube.com/watch?v=Qacbvt54Djo) — *SkillHeader* (`141,787` views, `EN`, `0` ch)
- [Microsoft Access Login Form: Build a Multi-User Login System](https://www.youtube.com/watch?v=AMmoFu6vAkc) — *Computer Learning Zone* (`5,266` views, `EN`, `18` ch)
- [How and Why to Split Your Microsoft Access Database - Linked Table, ](https://www.youtube.com/watch?v=olj2aO-se8E) — *Computer Learning Zone* (`153,288` views, `EN`, `0` ch)
