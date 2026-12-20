Attribute VB_Name = "modSharePointOData"
Option Explicit

' =============================================================================
' modSharePointOData.bas (Pure ASCII - Access Agent Skills v1.1.0)
' Purpose: Safe SharePoint List relinker, LVT row-count auditor, sys_AuditLog
'          writer, UTF-8 OData URL builder, and zero-secret HTTP GET helper
'          reading bearer tokens STRICTLY from Environ$().
' Depends: modAccessErrorAndSpeed.bas (LogAccessError)
' Notes:   Pure ASCII source (non_ascii=0, zero BOM, CRLF). Zero hardcoded
'          credentials or tokens. Late-bound (zero MISSING reference crashes).
' =============================================================================

Public Const SP_LVT_WARNING As Long = 4500
Public Const SP_LVT_HARD_CAP As Long = 5000
Public Const DEFAULT_TOKEN_ENV_VAR As String = "SHAREPOINT_ACCESS_TOKEN"

' -----------------------------------------------------------------------------
' Safely updates/relinks an existing SharePoint List linked table (WSS;...).
' Captures original Connect string and rolls back cleanly if RefreshLink fails.
' -----------------------------------------------------------------------------
Public Function RelinkSharePointListSafe(ByVal localTableName As String, _
                                         ByVal siteUrl As String, _
                                         ByVal listGuidOrName As String, _
                                         Optional ByVal viewGuid As String = "") As Boolean
    Const PROC_NAME As String = "modSharePointOData.RelinkSharePointListSafe"
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim origConnect As String
    Dim cleanSite As String
    Dim newConnect As String

    On Error GoTo ErrHandler
    cleanSite = Trim$(siteUrl)
    If LCase$(Left$(cleanSite, 8)) <> "https://" Then
        Err.Raise vbObjectError + 501, , "SharePoint site URL must use HTTPS."
    End If
    If Right$(cleanSite, 1) = "/" Then
        cleanSite = Left$(cleanSite, Len(cleanSite) - 1)
    End If

    Set db = CurrentDb
    Set tdf = db.TableDefs(localTableName)
    origConnect = tdf.Connect

    If Len(origConnect) = 0 Then
        Err.Raise vbObjectError + 502, , "Table is local, not linked: " & localTableName
    End If

    newConnect = "WSS;HDR=NO;IMEX=0;ACCDB=YES;DATABASE=" & cleanSite & ";LIST=" & Trim$(listGuidOrName)
    If Len(Trim$(viewGuid)) > 0 Then
        newConnect = newConnect & ";VIEW=" & Trim$(viewGuid)
    End If
    newConnect = newConnect & ";"

    tdf.Connect = newConnect
    tdf.RefreshLink

    WriteAuditLogEntry "TableDef", localTableName, "RELINK_SP", "Connect", _
                       Left$(origConnect, 200), Left$(newConnect, 200)
    RelinkSharePointListSafe = True

CleanExit:
    Set tdf = Nothing
    Set db = Nothing
    Exit Function

ErrHandler:
    On Error Resume Next
    If Not tdf Is Nothing And Len(origConnect) > 0 Then
        tdf.Connect = origConnect
        tdf.RefreshLink
    End If
    On Error GoTo 0
    LogAccessError PROC_NAME & ":" & localTableName, Err.Number, Err.Description
    RelinkSharePointListSafe = False
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Counts rows in a local or linked table and flags SharePoint 5,000 LVT risk.
' Returns row count (>= 0) or -1 on error.
' -----------------------------------------------------------------------------
Public Function AuditTableRowCount(ByVal tableName As String, _
                                   Optional ByVal warnThreshold As Long = SP_LVT_WARNING) As Long
    Const PROC_NAME As String = "modSharePointOData.AuditTableRowCount"
    Dim db As DAO.Database
    Dim rs As DAO.Recordset
    Dim rowTotal As Long
    Dim statusTag As String

    On Error GoTo ErrHandler
    Set db = CurrentDb
    Set rs = db.OpenRecordset("SELECT COUNT(*) AS RowCnt FROM [" & Replace$(tableName, "]", "]]") & "];", _
                              dbOpenSnapshot)
    If Not (rs.BOF And rs.EOF) Then
        rowTotal = CLng(Nz(rs!RowCnt, 0))
    End If

    If rowTotal >= SP_LVT_HARD_CAP Then
        statusTag = "LVT_BREACH"
    ElseIf rowTotal >= warnThreshold Then
        statusTag = "LVT_WARNING"
    Else
        statusTag = "OK"
    End If

    If statusTag <> "OK" Then
        WriteAuditLogEntry tableName, "COUNT", statusTag, "RowCount", _
                           CStr(warnThreshold), CStr(rowTotal)
    End If

    AuditTableRowCount = rowTotal

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function

ErrHandler:
    LogAccessError PROC_NAME & ":" & tableName, Err.Number, Err.Description
    AuditTableRowCount = -1
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Audits all linked SharePoint (WSS;) and Access (;DATABASE=) tables and
' returns a pipe-delimited summary report string.
' -----------------------------------------------------------------------------
Public Function AuditAllLinkedTables(Optional ByVal warnThreshold As Long = SP_LVT_WARNING) As String
    Const PROC_NAME As String = "modSharePointOData.AuditAllLinkedTables"
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim cnt As Long
    Dim linkKind As String
    Dim buf As String

    On Error GoTo ErrHandler
    Set db = CurrentDb
    For Each tdf In db.TableDefs
        If Left$(tdf.Name, 4) <> "MSys" And Len(tdf.Connect) > 0 Then
            If Left$(tdf.Connect, 4) = "WSS;" Then
                linkKind = "SP"
            ElseIf Left$(tdf.Connect, 5) = "ODBC;" Then
                linkKind = "SQL"
            Else
                linkKind = "BE"
            End If
            cnt = AuditTableRowCount(tdf.Name, warnThreshold)
            If Len(buf) > 0 Then buf = buf & vbCrLf
            buf = buf & tdf.Name & "|" & linkKind & "|" & CStr(cnt)
            If linkKind = "SP" And cnt >= warnThreshold Then
                buf = buf & "|LVT_CHECK"
            End If
        End If
    Next tdf
    AuditAllLinkedTables = buf

CleanExit:
    Set tdf = Nothing
    Set db = Nothing
    Exit Function

ErrHandler:
    LogAccessError PROC_NAME, Err.Number, Err.Description
    AuditAllLinkedTables = ""
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Appends an immutable audit row to sys_AuditLog (no crash if table absent).
' Never pass passwords or bearer tokens in oldVal/newVal!
' -----------------------------------------------------------------------------
Public Function WriteAuditLogEntry(ByVal tableName As String, _
                                   ByVal recordPK As String, _
                                   ByVal actionType As String, _
                                   Optional ByVal fieldName As String = "", _
                                   Optional ByVal oldVal As String = "", _
                                   Optional ByVal newVal As String = "") As Boolean
    Dim db As DAO.Database
    Dim rs As DAO.Recordset

    On Error GoTo ErrHandler
    Set db = CurrentDb
    Set rs = db.OpenRecordset("sys_AuditLog", dbOpenDynaset)
    rs.AddNew
    rs!TableName = Left$(tableName, 60)
    rs!RecordPK = Left$(recordPK, 40)
    rs!ActionType = Left$(actionType, 16)
    rs!FieldName = Left$(fieldName, 60)
    rs!OldValue = Left$(oldVal, 255)
    rs!NewValue = Left$(newVal, 255)
    rs!ChangedBy = Left$(Environ$("USERNAME"), 60)
    rs!ChangedAt = Now()
    rs.Update
    WriteAuditLogEntry = True

CleanExit:
    On Error Resume Next
    If Not rs Is Nothing Then rs.Close
    Set rs = Nothing
    Set db = Nothing
    Exit Function

ErrHandler:
    LogAccessError "modSharePointOData.WriteAuditLogEntry", Err.Number, Err.Description
    WriteAuditLogEntry = False
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Builds a SharePoint REST OData items URL with optional $select/$filter/$orderby/$top.
' Caller should encode Arabic/special filter literals via UrlEncodeUtf8().
' -----------------------------------------------------------------------------
Public Function BuildODataListUrl(ByVal siteUrl As String, _
                                  ByVal listTitle As String, _
                                  Optional ByVal selectCols As String = "", _
                                  Optional ByVal filterExpr As String = "", _
                                  Optional ByVal orderByExpr As String = "", _
                                  Optional ByVal topRows As Long = 500) As String
    Dim cleanSite As String
    Dim qs As String

    cleanSite = Trim$(siteUrl)
    If Right$(cleanSite, 1) = "/" Then
        cleanSite = Left$(cleanSite, Len(cleanSite) - 1)
    End If

    If Len(Trim$(selectCols)) > 0 Then
        qs = AppendQueryParam(qs, "$select=" & Trim$(selectCols))
    End If
    If Len(Trim$(filterExpr)) > 0 Then
        qs = AppendQueryParam(qs, "$filter=" & Trim$(filterExpr))
    End If
    If Len(Trim$(orderByExpr)) > 0 Then
        qs = AppendQueryParam(qs, "$orderby=" & Trim$(orderByExpr))
    End If
    If topRows > 0 Then
        If topRows > SP_LVT_HARD_CAP Then topRows = SP_LVT_HARD_CAP
        qs = AppendQueryParam(qs, "$top=" & CStr(topRows))
    End If

    BuildODataListUrl = cleanSite & "/_api/web/lists/getbytitle('" & _
                        UrlEncodeUtf8(Replace$(listTitle, "'", "''")) & _
                        "')/items" & IIf(Len(qs) > 0, "?" & qs, "")
End Function

' -----------------------------------------------------------------------------
' Executes an HTTPS OData GET request reading the bearer token STRICTLY from
' the OS environment variable tokenEnvVar (default: SHAREPOINT_ACCESS_TOKEN).
' Returns JSON response text on HTTP 200, or "" on failure (details logged).
' -----------------------------------------------------------------------------
Public Function SharePointODataGet(ByVal odataUrl As String, _
                                   Optional ByVal tokenEnvVar As String = DEFAULT_TOKEN_ENV_VAR, _
                                   Optional ByVal timeoutMs As Long = 15000, _
                                   Optional ByRef outHttpStatus As Long = 0) As String
    Const PROC_NAME As String = "modSharePointOData.SharePointODataGet"
    Dim token As String
    Dim http As Object
    Dim cleanUrl As String

    On Error GoTo ErrHandler
    outHttpStatus = 0
    cleanUrl = Trim$(odataUrl)

    If LCase$(Left$(cleanUrl, 8)) <> "https://" Then
        Err.Raise vbObjectError + 510, , "Refusing non-HTTPS OData URL."
    End If

    token = Trim$(Environ$(tokenEnvVar))
    If Len(token) = 0 Then
        Err.Raise vbObjectError + 511, , "Missing bearer token environment variable: " & tokenEnvVar
    End If

    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts timeoutMs, timeoutMs, timeoutMs, timeoutMs
    http.Open "GET", cleanUrl, False
    http.setRequestHeader "Authorization", "Bearer " & token
    http.setRequestHeader "Accept", "application/json;odata=nometadata"
    http.send

    outHttpStatus = CLng(http.Status)
    If outHttpStatus >= 200 And outHttpStatus < 300 Then
        SharePointODataGet = CStr(http.responseText)
    Else
        ' Never log bearer token or full response body!
        LogAccessError PROC_NAME, outHttpStatus, "HTTP status " & CStr(outHttpStatus) & " for " & Left$(cleanUrl, 120)
        SharePointODataGet = ""
    End If

CleanExit:
    token = ""
    Set http = Nothing
    Exit Function

ErrHandler:
    token = ""
    LogAccessError PROC_NAME, Err.Number, Err.Description
    SharePointODataGet = ""
    Resume CleanExit
End Function

' -----------------------------------------------------------------------------
' Pure-ASCII UTF-8 percent-encoder via ADODB.Stream (safe for Arabic filters).
' -----------------------------------------------------------------------------
Public Function UrlEncodeUtf8(ByVal rawText As String) As String
    Dim txtStm As Object
    Dim bytes() As Byte
    Dim i As Long
    Dim b As Long
    Dim res As String

    If Len(rawText) = 0 Then Exit Function
    On Error GoTo Fallback

    Set txtStm = CreateObject("ADODB.Stream")
    txtStm.Type = 2 ' adTypeText
    txtStm.Charset = "utf-8"
    txtStm.Open
    txtStm.WriteText rawText

    txtStm.Position = 0
    txtStm.Type = 1 ' adTypeBinary
    ' Skip 3-byte UTF-8 BOM emitted by ADODB.Stream
    If txtStm.Size > 3 Then txtStm.Position = 3
    bytes = txtStm.Read
    txtStm.Close

    For i = LBound(bytes) To UBound(bytes)
        b = CLng(bytes(i))
        If (b >= 48 And b <= 57) Or (b >= 65 And b <= 90) Or (b >= 97 And b <= 122) _
           Or b = 45 Or b = 46 Or b = 95 Or b = 126 Then
            res = res & Chr$(b)
        Else
            res = res & "%" & Right$("0" & Hex$(b), 2)
        End If
    Next i
    UrlEncodeUtf8 = res
    Set txtStm = Nothing
    Exit Function

Fallback:
    On Error Resume Next
    If Not txtStm Is Nothing Then txtStm.Close
    Set txtStm = Nothing
    On Error GoTo 0
    UrlEncodeUtf8 = rawText
End Function

' -----------------------------------------------------------------------------
' Private helper
' -----------------------------------------------------------------------------
Private Function AppendQueryParam(ByVal existingQs As String, ByVal kvPair As String) As String
    If Len(existingQs) = 0 Then
        AppendQueryParam = kvPair
    Else
        AppendQueryParam = existingQs & "&" & kvPair
    End If
End Function
