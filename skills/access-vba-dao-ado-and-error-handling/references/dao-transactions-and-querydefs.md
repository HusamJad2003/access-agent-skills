# DAO vs ADO, Transactions & Parameterized QueryDefs

## `DAO` vs `ADO` Decision Rule
- **Use `DAO` (`CurrentDb`, `DAO.Recordset`)** as default for local/linked Access `.accdb` tables — faster, native ACE engine, `QueryDef.Parameters`, zero extra driver issues.
- **Use `ADO` (`ADODB.Connection`)** only for direct SQL Server / PostgreSQL stored procedures, detached recordsets, or `ADODB.Stream` UTF-8 CSV I/O!
- Always disambiguate: `Dim rs As DAO.Recordset` (never bare `Recordset`!).

## Production Template Reference
Reuse [`templates/vba_modules/modAccessErrorAndSpeed.bas`](../../../templates/vba_modules/modAccessErrorAndSpeed.bas) — provides `LogAccessError`, `RunParamActionQuery` (transactional!), `BackupBackendSafe`, and `SqlTextSafe`.

## Top Verified Video References
- [【2009年版】Access VBA DAOで2つのテーブルの差分（不一致）を抽出・削除・追加する方法](https://www.youtube.com/watch?v=DatUH2smAGk) — *ken3video* (`1,291` views, `EN`, `5` ch)
- [Microsoft Access Error 3021 No Current Record Causes and Fixes](https://www.youtube.com/watch?v=ftvdgYIqRrE) — *Computer Learning Zone* (`2,035` views, `EN`, `9` ch)
- [33. VBA - Frames and Arithmetic (Programming In Microsoft Access 201](https://www.youtube.com/watch?v=EiZJtMKeuzM) — *Programming Made EZ* (`65,667` views, `EN`, `0` ch)
- [How much do you know about CurrentDb?](https://www.youtube.com/watch?v=PRPWg1wIrkc) — *Alessandro Grimaldi* (`200` views, `EN`, `16` ch)
