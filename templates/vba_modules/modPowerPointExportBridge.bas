Attribute VB_Name = "modPowerPointExportBridge"
Option Explicit

' =============================================================================
' modPowerPointExportBridge.bas (Pure ASCII - Access Agent Skills v1.0)
' Purpose: Push live Access KPIs/query tables & PDF reports into a PowerPoint
'          deck template (pairs with powerpoint-agent-skills!).
' =============================================================================

Public Function PushKpiToPowerPointTemplate(ByVal templatePptx As String, _
                                            ByVal outPptx As String, _
                                            ByVal tokenKeys As Variant, _
                                            ByVal tokenValues As Variant, _
                                            Optional ByVal exportPdfToo As Boolean = False) As Boolean
    ' Replaces {{KEY}} placeholders across ALL slides cleanly (late-bound PPT COM)
    ' and optionally saves a companion executive PDF.
    Dim pptApp As Object, pptPres As Object, sld As Object, shp As Object
    Dim i As Long, txt As String, pdfOut As String

    On Error GoTo ErrHandler
    Set pptApp = CreateObject("PowerPoint.Application")
    Set pptPres = pptApp.Presentations.Open(templatePptx, ReadOnly:=True, WithWindow:=False)

    For Each sld In pptPres.Slides
        For Each shp In sld.Shapes
            If shp.HasTextFrame Then
                If shp.TextFrame.HasText Then
                    txt = shp.TextFrame.TextRange.Text
                    For i = LBound(tokenKeys) To UBound(tokenKeys)
                        txt = Replace$(txt, "{{" & CStr(tokenKeys(i)) & "}}", CStr(tokenValues(i)))
                    Next i
                    shp.TextFrame.TextRange.Text = txt
                End If
            End If
        Next shp
    Next sld

    pptPres.SaveCopyAs outPptx
    If exportPdfToo Then
        pdfOut = Left$(outPptx, InStrRev(outPptx, ".") - 1) & ".pdf"
        pptPres.SaveCopyAs pdfOut, 32 ' ppSaveAsPDF
    End If
    PushKpiToPowerPointTemplate = True

CleanExit:
    On Error Resume Next
    If Not pptPres Is Nothing Then pptPres.Close
    If Not pptApp Is Nothing Then pptApp.Quit
    Set shp = Nothing: Set sld = Nothing: Set pptPres = Nothing: Set pptApp = Nothing
    Exit Function

ErrHandler:
    LogAccessError "modPowerPointExportBridge.PushKpiToPowerPointTemplate", Err.Number, Err.Description
    PushKpiToPowerPointTemplate = False
    Resume CleanExit
End Function
