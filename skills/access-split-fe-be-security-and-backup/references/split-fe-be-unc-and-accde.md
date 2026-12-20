# Split FE/BE Architecture, UNC Relinking & .ACCDE Deployment

## The 5 Golden Multi-User Rules
1. **1 User = 1 Local FE Copy:** Copy `.accde` to `%LOCALAPPDATA%\CompanyApp\` — sharing 1 FE over the LAN is the **#1 cause of Access database corruption**!
2. **Wired Gigabit Ethernet Only:** Even 1 flaky Wi-Fi packet drop mid-write corrupts ACE pages; use **SharePoint / SQL Server / Web App** for remote/Wi-Fi users!
3. **Compile to `.ACCDE`:** Strips editable VBA source & Design View (keep the master `.accdb` safely backed up in Git/encrypted vault — you CANNOT reverse-engineer `.accde`!).
4. **UNC Auto-Relinker:** Call `RelinkBackendUNC("\\FILESRV\Data\Company_BE.accdb")` from `modExcelSharePointBridge.bas`!
5. **Simple Auto-Updater (VBScript/Batch):** Launcher checks `Server\Version.txt` vs local `Version.txt`, copies newest `.accde` locally if newer, then launches!

## Top Verified Video References
- [Partager une application Access, Front et Back-End](https://www.youtube.com/watch?v=1YWBrGRzoyo) — *Formations Excel, Access et bien d'autres* (`22,091` views, `EN`, `4` ch)
- [Ultimate Login System in Access Database Project Part-1](https://www.youtube.com/watch?v=Qacbvt54Djo) — *SkillHeader* (`141,787` views, `EN`, `0` ch)
- [Microsoft Access Login Form: Build a Multi-User Login System](https://www.youtube.com/watch?v=AMmoFu6vAkc) — *Computer Learning Zone* (`5,266` views, `EN`, `18` ch)
- [How and Why to Split Your Microsoft Access Database - Linked Table, ](https://www.youtube.com/watch?v=olj2aO-se8E) — *Computer Learning Zone* (`153,288` views, `EN`, `0` ch)
