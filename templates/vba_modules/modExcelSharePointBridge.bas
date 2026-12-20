Attribute VB_Name = "modExcelSharePointBridge"
Option Explicit

' =============================================================================
' modExcelSharePointBridge.bas (Pure ASCII - Access Agent Skills v1.0)
' Purpose: Clean bridge linking Microsoft Access <-> Excel <-> SharePoint Lists
'          (late-bound Excel COM, row-count guard, UNC/SharePoint relinker).
' =============================================================================

Public Function ExportQueryToExcelPro(ByVal queryOrTableName As String, _
                                      ByVal outXlsxPath As String, _
                                      Optional ByVal sheetTitle As String = "Data", _
                                      Optional ByVal setRtl As Boolean = False) As Long
    ' Exports a table/query to .xlsx, formats header, AutoFits columns, enables
    ' AutoFilter & freezes row 1 - closes COM cleanly (zero orphan EXCEL.EXE!).
    Dim xlApp As Object, xlWb As Object, xlWs As Object
    Dim lastRow As Long, lastCol As Long

    On Error GoTo ErrHandler
    DoCmd.TransferSpreadsheet acExport, acSpreadsheetTypeExcel12Xml, queryOrTableName, outXlsxPath, True, sheetTitle

    Set xlApp = CreateObject("Excel.Application")
    xlApp.Visible = False
    xlApp.DisplayAlerts = False
    Set xlWb = xlApp.Workbooks.Open(outXlsxPath)
    Set xlWs = xlWb.Worksheets(1)

    xlWs.DisplayRightToLeft = setRtl
    lastRow = xlWs.Cells(xlWs.Rows.Count, 1).End(-4162).Row ' xlUp
    lastCol = xlWs.Cells(1, xlWs.Columns.Count).End(-4159).Column ' xlToLeft

    If lastCol >= 1 And lastRow >= 1 Then
        With xlWs.Range(xlWs.Cells(1, 1), xlWs.Cells(1, lastCol))
            .Font.Name = "Segoe UI"
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Interior.Color = RGB(15, 23, 42)
            .RowHeight = 24
        End With
        xlWs.Range(xlWs.Cells(1, 1), xlWs.Cells(lastRow, lastCol)).AutoFilter
        xlWs.Columns.AutoFit
        xlWs.Activate
        xlWs.Range("A2").Select
        xlApp.ActiveWindow.FreezePanes = True
    End If

    xlWb.Save
    ExportQueryToExcelPro = IIf(lastRow > 1, lastRow - 1, 0)

CleanExit:
    On Error Resume Next
    If Not xlWb Is Nothing Then xlWb.Close SaveChanges:=False
    If Not xlApp Is Nothing Then xlApp.Quit
    Set xlWs = Nothing: Set xlWb = Nothing: Set xlApp = Nothing
    Exit Function

ErrHandler:
    LogAccessError "modExcelSharePointBridge.ExportQueryToExcelPro", Err.Number, Err.Description
    ExportQueryToExcelPro = -1
    Resume CleanExit
End Function

Public Function RelinkBackendUNC(ByVal uncBackEndPath As String) As Long
    ' Relinks every local Back-End table using a UNC path (NEVER mapped drive Z:\!).
    Dim db As DAO.Database
    Dim tdf As DAO.TableDef
    Dim countFixed As Long

    On Error GoTo ErrHandler
    If Left$(uncBackEndPath, 2) <> "\\" Then
        Err.Raise vbObjectError + 301, , "Use UNC path (\\Server\Share\BE.accdb), not mapped drive."
    End If

    Set db = CurrentDb
    For Each tdf In db.TableDefs
        If Len(tdf.Connect) > 0 And Left$(tdf.Connect, 10) = ";DATABASE=" Then
            tdf.Connect = ";DATABASE=" & uncBackEndPath
            tdf.RefreshLink
            countFixed = countFixed + 1
        End If
    Next tdf
    RelinkBackendUNC = countFixed
    Exit Function

ErrHandler:
    LogAccessError "modExcelSharePointBridge.RelinkBackendUNC", Err.Number, Err.Description
    RelinkBackendUNC = -1
End Function

Public Function ImportExcelStagingWithCountCheck(ByVal xlsxPath As String, _
                                                 ByVal rangeOrSheet As String, _
                                                 ByVal stagingTable As String, _
                                                 ByVal expectedRows As Long) As Boolean
    ' Anti-EuSpRIG silent-truncation guard: rejects import if row count mismatches expectedRows.
    Dim db As DAO.Database
    Dim actualRows As Long

    On Error GoTo ErrHandler
    If LCase$(Right$(xlsxPath, 4)) = ".xls" Then
        Err.Raise vbObjectError + 302, , "Legacy .xls (65K row cap) banned. Save as .xlsx first."
    End If

    Set db = CurrentDb
    db.Execute "DELETE FROM [" & stagingTable & "];", dbFailOnError
    DoCmd.TransferSpreadsheet acImport, acSpreadsheetTypeExcel12Xml, stagingTable, xlsxPath, True, rangeOrSheet
    actualRows = DCount("*", stagingTable)

    If expectedRows >= 0 And actualRows <> expectedRows Then
        Err.Raise vbObjectError + 303, , "Row count mismatch: expected " & expectedRows & ", loaded " & actualRows
    End If
    ImportExcelStagingWithCountCheck = True
    Exit Function

ErrHandler:
    LogAccessError "modExcelSharePointBridge.ImportExcelStagingWithCountCheck", Err.Number, Err.Description
    ImportExcelStagingWithCountCheck = False
End Function
