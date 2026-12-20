Attribute VB_Name = "modAccessErrorAndSpeed"
Option Explicit

' =============================================================================
' modAccessErrorAndSpeed.bas (Pure ASCII - Access Agent Skills v1.0)
' Purpose: Safe DAO transactions, parameterized QueryDefs (zero SQL injection),
'          error logging, and timestamped Back-End backup helper.
' =============================================================================

Public Sub LogAccessError(ByVal procName As String, ByVal errNum As Long, ByVal errDesc As String)
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    On Error Resume Next
    Set db = CurrentDb
    Set rs = db.OpenRecordset("sys_ErrorLog", dbOpenDynaset)
    If Err.Number = 0 Then
        rs.AddNew
        rs!LoggedAt = Now()
        rs!ProcName = Left$(procName, 120)
        rs!ErrNumber = errNum
        rs!ErrDescription = Left$(errDesc, 255)
        rs!UserName = Environ$("USERNAME")
        rs.Update
        rs.Close
    End If
    Set rs = Nothing
    Set db = Nothing
End Sub

Public Function RunParamActionQuery(ByVal queryName As String, ByVal paramNames As Variant, ByVal paramVals As Variant) As Long
    ' Executes a saved Action Query (INSERT/UPDATE/DELETE) safely with QueryDef.Parameters
    ' inside an explicit DAO transaction (Rollback automatically on any failure!).
    Dim db As DAO.Database
    Dim ws As DAO.Workspace
    Dim qdf As DAO.QueryDef
    Dim i As Long
    Dim inTrans As Boolean

    On Error GoTo ErrHandler
    Set ws = DBEngine.Workspaces(0)
    Set db = CurrentDb
    Set qdf = db.QueryDefs(queryName)

    If IsArray(paramNames) Then
        For i = LBound(paramNames) To UBound(paramNames)
            qdf.Parameters(CStr(paramNames(i))).Value = paramVals(i)
        Next i
    End If

    ws.BeginTrans
    inTrans = True
    qdf.Execute dbFailOnError
    RunParamActionQuery = qdf.RecordsAffected
    ws.CommitTrans
    inTrans = False

CleanExit:
    Set qdf = Nothing
    Set db = Nothing
    Set ws = Nothing
    Exit Function

ErrHandler:
    If inTrans Then ws.Rollback
    LogAccessError "modAccessErrorAndSpeed.RunParamActionQuery:" & queryName, Err.Number, Err.Description
    MsgBox "Database error " & Err.Number & ": " & Err.Description, vbExclamation, "Access App"
    Resume CleanExit
End Function

Public Function BackupBackendSafe(ByVal beFullPath As String, ByVal backupFolder As String) As String
    ' Creates a dated, compacted snapshot of the Back-End .accdb (never compacts live open file!).
    Dim fso As Object
    Dim stamp As String
    Dim rawCopy As String
    Dim finalCopy As String

    On Error GoTo ErrHandler
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(beFullPath) Then Err.Raise vbObjectError + 201, , "Back-End not found: " & beFullPath
    If Not fso.FolderExists(backupFolder) Then fso.CreateFolder backupFolder

    stamp = Format$(Now(), "yyyymmdd_hhnnss")
    rawCopy = backupFolder & "\BE_Temp_" & stamp & ".accdb"
    finalCopy = backupFolder & "\BE_Backup_" & stamp & ".accdb"

    fso.CopyFile beFullPath, rawCopy, True
    DBEngine.CompactDatabase rawCopy, finalCopy
    fso.DeleteFile rawCopy, True
    BackupBackendSafe = finalCopy
    Exit Function

ErrHandler:
    LogAccessError "modAccessErrorAndSpeed.BackupBackendSafe", Err.Number, Err.Description
    BackupBackendSafe = ""
End Function

Public Function SqlTextSafe(ByVal s As String) As String
    ' Use QueryDef.Parameters wherever possible; fallback escape for literals only.
    SqlTextSafe = "'" & Replace$(s, "'", "''") & "'"
End Function
