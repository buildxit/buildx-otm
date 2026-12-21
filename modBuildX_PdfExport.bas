Attribute VB_Name = "modBuildX_PdfExport"
Option Explicit

Private Const PW As String = "S@3700"

Private Function SanitizeFilePart(ByVal s As String) As String
    Dim badChars As Variant, ch As Variant
    s = Trim$(s)
    If s = "" Then
        SanitizeFilePart = ""
        Exit Function
    End If
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In badChars
        s = Replace$(s, CStr(ch), "_")
    Next ch
    SanitizeFilePart = s
End Function

Private Function GetDefaultFolder() As String
    Dim fldr As String
    fldr = ThisWorkbook.Path
    If fldr = "" Then fldr = Environ$("USERPROFILE") & "\Documents"
    GetDefaultFolder = fldr
End Function

Private Function SafeUnprotectData(ByVal ws As Worksheet) As Boolean
    On Error Resume Next
    If Not ws.ProtectContents Then
        SafeUnprotectData = True
        Exit Function
    End If
    ws.Unprotect Password:=PW
    If ws.ProtectContents Then ws.Unprotect
    SafeUnprotectData = (Not ws.ProtectContents)
    On Error GoTo 0
End Function

Private Sub SafeProtectData(ByVal ws As Worksheet, Optional ByVal allowFilter As Boolean = True)
    On Error Resume Next
    If Not ws.ProtectContents Then
        ws.Protect Password:=PW, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
                   UserInterfaceOnly:=True, AllowFiltering:=allowFilter, AllowSorting:=False
    End If
    On Error GoTo 0
End Sub

Private Sub ReportPdfResult(ByVal savePath As String)
    Dim kbSize As Double
    kbSize = FileLen(savePath) / 1024#
    If kbSize > 300# Then
        MsgBox "PDF exported (" & Format$(kbSize, "0.0") & " KB)." & vbCrLf & _
               "Warning: File size exceeds 300 KB e-GP limit.", vbExclamation, "PDF Export Warning"
    Else
        MsgBox "PDF exported successfully (" & Format$(kbSize, "0.0") & " KB) — Ready for e-GP upload!", _
               vbInformation, "Export PDF Complete"
    End If
End Sub

'-----------------------------------------------------------------------------
' 1. Export Evaluation Result PDF (<300 KB Vector)
'-----------------------------------------------------------------------------
Public Sub ExportDashboardPDF()
    ExportEvaluationResultPDF
End Sub

Public Sub ExportEvaluationResultPDF()
    If Not modBuildX_License.IsSubscriptionActive(True) Then Exit Sub
    Dim wsDash As Worksheet, wsData As Worksheet
    Dim tid As String, defaultPath As String
    Dim savePath As Variant
    Dim wasVis As XlSheetVisibility

    On Error GoTo ErrHandler
    Set wsDash = ThisWorkbook.Worksheets("Evaluation Result")
    Set wsData = ThisWorkbook.Worksheets("Data Sheet")

    tid = SanitizeFilePart(CStr(wsData.Range("C3").Value))
    If tid <> "" Then
        defaultPath = GetDefaultFolder() & "\Tender Evaluation sheet " & tid & ".pdf"
    Else
        defaultPath = GetDefaultFolder() & "\Tender Evaluation sheet.pdf"
    End If

    savePath = Application.GetSaveAsFilename( _
        InitialFileName:=defaultPath, _
        FileFilter:="PDF Files (*.pdf), *.pdf", _
        Title:="Export Evaluation Result PDF (<300 KB)")
    If VarType(savePath) = vbBoolean And savePath = False Then Exit Sub

    Application.ScreenUpdating = False
    wasVis = wsDash.Visible
    wsDash.Visible = xlSheetVisible

    With wsDash.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlLandscape
        .PrintArea = "$A$1:$H$40"
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
    End With

    wsDash.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=CStr(savePath), _
        Quality:=xlQualityMinimum, _
        IncludeDocProperties:=False, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True

    ReportPdfResult CStr(savePath)

CleanExit:
    On Error Resume Next
    If Not wsDash Is Nothing Then wsDash.Visible = wasVis
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Dashboard PDF Export Error: " & Err.Description, vbCritical, "Export Error"
    Resume CleanExit
End Sub

'-----------------------------------------------------------------------------
' 2. Export Data Sheet PDF (<300 KB Vector, Hides Trailing Blank Rows)
'-----------------------------------------------------------------------------
Public Sub ExportDataSheetPDF()
    If Not modBuildX_License.IsSubscriptionActive(True) Then Exit Sub
    Dim wsData As Worksheet
    Dim tid As String, defaultPath As String
    Dim savePath As Variant
    Dim r As Long, lastPopRow As Long
    Dim wasVis As XlSheetVisibility

    On Error GoTo ErrHandler
    Set wsData = ThisWorkbook.Worksheets("Data Sheet")

    tid = SanitizeFilePart(CStr(wsData.Range("C3").Value))
    If tid <> "" Then
        defaultPath = GetDefaultFolder() & "\Tender Evaluation data sheet " & tid & ".pdf"
    Else
        defaultPath = GetDefaultFolder() & "\Tender Evaluation data sheet.pdf"
    End If

    savePath = Application.GetSaveAsFilename( _
        InitialFileName:=defaultPath, _
        FileFilter:="PDF Files (*.pdf), *.pdf", _
        Title:="Export Evaluation Sheet PDF (<300 KB)")
    If VarType(savePath) = vbBoolean And savePath = False Then Exit Sub

    Application.ScreenUpdating = False
    wasVis = wsData.Visible
    wsData.Visible = xlSheetVisible

    lastPopRow = 15
    For r = 260 To 11 Step -1
        If Trim$(CStr(wsData.Cells(r, "B").Value)) <> "" Or Trim$(CStr(wsData.Cells(r, "C").Value)) <> "" Then
            lastPopRow = r
            Exit For
        End If
    Next r

    SafeUnprotectData wsData
    modBuildX_OTM.ApplyDataSheetInputHighlight False
    SafeUnprotectData wsData
    wsData.Rows("11:260").Hidden = False
    If lastPopRow < 260 Then
        wsData.Rows((lastPopRow + 1) & ":260").Hidden = True
    End If

    With wsData.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlLandscape
        .PrintArea = "$A$1:$L$261"
        .PrintTitleRows = "$10:$10"
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .CenterHorizontally = True
    End With

    wsData.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=CStr(savePath), _
        Quality:=xlQualityMinimum, _
        IncludeDocProperties:=False, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True

    ReportPdfResult CStr(savePath)

CleanExit:
    On Error Resume Next
    If Not wsData Is Nothing Then
        wsData.Rows("11:260").Hidden = False
        modBuildX_OTM.ApplyDataSheetInputHighlight True
        SafeProtectData wsData, True
        wsData.Visible = wasVis
    End If
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Data Sheet PDF Export Error: " & Err.Description, vbCritical, "Export Error"
    Resume CleanExit
End Sub
