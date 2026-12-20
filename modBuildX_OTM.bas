Attribute VB_Name = "modBuildX_OTM"
Option Explicit

Private Const PW As String = "S@3700"

'-----------------------------------------------------------------------------
' Helper: Safely Unprotect / Re-Protect Sheets
'-----------------------------------------------------------------------------
Private Sub SafeUnprotect(ByVal ws As Worksheet)
    On Error Resume Next
    If ws.ProtectContents Then ws.Unprotect Password:=PW
    If ws.ProtectContents Then ws.Unprotect
    On Error GoTo 0
End Sub

Private Sub SafeProtect(ByVal ws As Worksheet, Optional ByVal allowFilter As Boolean = False)
    On Error Resume Next
    ws.Protect Password:=PW, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
               UserInterfaceOnly:=True, AllowFiltering:=allowFilter, AllowSorting:=False
    On Error GoTo 0
End Sub

'-----------------------------------------------------------------------------
' Helper: Refresh Saved Tenders Directory on Saved Tenders Sheet (A8:H107)
'-----------------------------------------------------------------------------
Public Sub RefreshSavedList()
    Dim wsDir As Worksheet
    Dim wsDB As Worksheet
    Dim lastMaster As Long
    Dim r As Long, outRow As Long

    On Error GoTo CleanExit
    Application.ScreenUpdating = False

    Set wsDir = ThisWorkbook.Worksheets("Saved Tenders")
    Set wsDB = ThisWorkbook.Worksheets("Database")

    SafeUnprotect wsDir
    wsDir.Range("A8:H107").ClearContents

    lastMaster = wsDB.Cells(wsDB.Rows.Count, "A").End(xlUp).Row
    outRow = 8

    For r = 2 To lastMaster
        If Trim(CStr(wsDB.Cells(r, "A").Value)) <> "" Then
            If outRow <= 107 Then
                wsDir.Cells(outRow, "A").Value = CStr(wsDB.Cells(r, "A").Value)
                wsDir.Cells(outRow, "B").Value = wsDB.Cells(r, "B").Value
                wsDir.Cells(outRow, "C").Value = wsDB.Cells(r, "C").Value
                wsDir.Cells(outRow, "D").Value = wsDB.Cells(r, "D").Value
                wsDir.Cells(outRow, "E").Value = wsDB.Cells(r, "E").Value
                wsDir.Cells(outRow, "F").Value = wsDB.Cells(r, "F").Value
                wsDir.Cells(outRow, "G").Value = wsDB.Cells(r, "H").Value
                wsDir.Cells(outRow, "H").Value = wsDB.Cells(r, "G").Value
                outRow = outRow + 1
            End If
        End If
    Next r

    Dim printLastRow As Long
    printLastRow = outRow - 1
    If printLastRow < 25 Then printLastRow = 25
    wsDir.PageSetup.PrintArea = "$A$1:$H$" & printLastRow

CleanExit:
    If Not wsDir Is Nothing Then SafeProtect wsDir, True
    Application.ScreenUpdating = True
End Sub

Public Sub RefreshSavedTendersList()
    RefreshSavedList
End Sub

'-----------------------------------------------------------------------------
' 1. Save or Update Current Tender in Database
'-----------------------------------------------------------------------------
Public Sub SaveOrUpdateTender()
    Dim wsData As Worksheet
    Dim wsDash As Worksheet
    Dim wsDB As Worksheet
    Dim tenderID As String, workName As String, firstLowest As String
    Dim estVal As Variant, nppiVal As Variant, firstAmt As Variant
    Dim r As Long, masterRow As Long, lastMaster As Long, lastDetail As Long
    Dim bidderCount As Long
    Dim foundMaster As Long

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    Set wsData = ThisWorkbook.Worksheets("Data Sheet")
    Set wsDash = ThisWorkbook.Worksheets("Dashboard")
    Set wsDB = ThisWorkbook.Worksheets("Database")

    tenderID = Trim(CStr(wsData.Range("C3").Value))
    If tenderID = "" Then
        MsgBox "Please enter a Tender ID in Data Sheet cell C3 before saving.", vbExclamation, "Missing Tender ID"
        GoTo CleanExit
    End If

    workName = Trim(CStr(wsData.Range("C4").Value))
    estVal = wsData.Range("C5").Value
    nppiVal = wsData.Range("C6").Value

    firstLowest = Trim(CStr(wsDash.Range("B20").Value))
    If firstLowest = "" Or firstLowest = "-" Then firstLowest = "-"
    If IsNumeric(wsDash.Range("E20").Value) And wsDash.Range("E20").Value <> "" Then
        firstAmt = CDbl(wsDash.Range("E20").Value)
    Else
        firstAmt = 0
    End If

    ' Count non-empty bidders in Rows 11:260
    bidderCount = 0
    For r = 11 To 260
        If Trim(CStr(wsData.Cells(r, "B").Value)) <> "" Or Trim(CStr(wsData.Cells(r, "C").Value)) <> "" Then
            bidderCount = bidderCount + 1
        End If
    Next r

    ' Check if TenderID already exists in Master Index (Cols A:H)
    lastMaster = wsDB.Cells(wsDB.Rows.Count, "A").End(xlUp).Row
    foundMaster = 0
    For r = 2 To lastMaster
        If StrComp(Trim(CStr(wsDB.Cells(r, "A").Value)), tenderID, vbTextCompare) = 0 Then
            foundMaster = r
            Exit For
        End If
    Next r

    If foundMaster > 0 Then
        masterRow = foundMaster
        lastDetail = wsDB.Cells(wsDB.Rows.Count, "I").End(xlUp).Row
        For r = lastDetail To 2 Step -1
            If StrComp(Trim(CStr(wsDB.Cells(r, "I").Value)), tenderID, vbTextCompare) = 0 Then
                wsDB.Range("I" & r & ":M" & r).Delete Shift:=xlUp
            End If
        Next r
    Else
        masterRow = lastMaster + 1
        If masterRow < 2 Then masterRow = 2
    End If

    ' Write Master record (Cols A:H)
    wsDB.Cells(masterRow, "A").Value = tenderID
    wsDB.Cells(masterRow, "B").Value = workName
    wsDB.Cells(masterRow, "C").Value = estVal
    wsDB.Cells(masterRow, "D").Value = nppiVal
    wsDB.Cells(masterRow, "E").Value = bidderCount
    wsDB.Cells(masterRow, "F").Value = firstLowest
    wsDB.Cells(masterRow, "G").Value = Now
    wsDB.Cells(masterRow, "H").Value = firstAmt

    ' Append Bidder records (Cols I:M)
    lastDetail = wsDB.Cells(wsDB.Rows.Count, "I").End(xlUp).Row
    If lastDetail < 1 Then lastDetail = 1
    For r = 11 To 260
        If Trim(CStr(wsData.Cells(r, "B").Value)) <> "" Or Trim(CStr(wsData.Cells(r, "C").Value)) <> "" Then
            lastDetail = lastDetail + 1
            wsDB.Cells(lastDetail, "I").Value = tenderID
            wsDB.Cells(lastDetail, "J").Value = r
            wsDB.Cells(lastDetail, "K").Value = wsData.Cells(r, "B").Value
            wsDB.Cells(lastDetail, "L").Value = wsData.Cells(r, "C").Value
            wsDB.Cells(lastDetail, "M").Value = wsData.Cells(r, "E").Value
        End If
    Next r

    RefreshSavedList
    If Not ThisWorkbook.ReadOnly Then ThisWorkbook.Save
    MsgBox "Tender [" & tenderID & "] saved successfully! (" & bidderCount & " bidders)", vbInformation, "BuildX OTM Pro"

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Error saving tender: " & Err.Description, vbCritical, "Save Error"
    Resume CleanExit
End Sub

'-----------------------------------------------------------------------------
' 2. Load Tender by ID from Database into Data Sheet
'-----------------------------------------------------------------------------
Public Sub LoadTenderByID(ByVal tenderID As String)
    Dim wsData As Worksheet
    Dim wsDB As Worksheet
    Dim lastMaster As Long, lastDetail As Long
    Dim r As Long, foundMaster As Long, targetRow As Long, nextSeqRow As Long

    On Error GoTo ErrHandler
    tenderID = Trim(tenderID)
    If tenderID = "" Then Exit Sub

    Application.ScreenUpdating = False
    Set wsData = ThisWorkbook.Worksheets("Data Sheet")
    Set wsDB = ThisWorkbook.Worksheets("Database")

    lastMaster = wsDB.Cells(wsDB.Rows.Count, "A").End(xlUp).Row
    foundMaster = 0
    For r = 2 To lastMaster
        If StrComp(Trim(CStr(wsDB.Cells(r, "A").Value)), tenderID, vbTextCompare) = 0 Then
            foundMaster = r
            Exit For
        End If
    Next r

    If foundMaster = 0 Then
        MsgBox "Tender ID [" & tenderID & "] not found in Database.", vbExclamation, "Not Found"
        GoTo CleanExit
    End If

    SafeUnprotect wsData

    wsData.Range("C3:C6").ClearContents
    wsData.Range("B11:C260").ClearContents
    wsData.Range("E11:E260").ClearContents

    wsData.Range("C3").Value = CStr(wsDB.Cells(foundMaster, "A").Value)
    wsData.Range("C4").Value = wsDB.Cells(foundMaster, "B").Value
    wsData.Range("C5").Value = wsDB.Cells(foundMaster, "C").Value
    wsData.Range("C6").Value = wsDB.Cells(foundMaster, "D").Value

    lastDetail = wsDB.Cells(wsDB.Rows.Count, "I").End(xlUp).Row
    nextSeqRow = 11
    For r = 2 To lastDetail
        If StrComp(Trim(CStr(wsDB.Cells(r, "I").Value)), tenderID, vbTextCompare) = 0 Then
            If IsNumeric(wsDB.Cells(r, "J").Value) Then
                targetRow = CLng(wsDB.Cells(r, "J").Value)
            Else
                targetRow = nextSeqRow
            End If
            If targetRow < 11 Or targetRow > 260 Then
                targetRow = nextSeqRow
            End If
            If targetRow <= 260 Then
                wsData.Cells(targetRow, "B").Value = wsDB.Cells(r, "K").Value
                wsData.Cells(targetRow, "C").Value = wsDB.Cells(r, "L").Value
                wsData.Cells(targetRow, "E").Value = wsDB.Cells(r, "M").Value
                nextSeqRow = targetRow + 1
            End If
        End If
    Next r

    Application.Calculate
    SafeProtect wsData, True
    wsData.Activate
    wsData.Range("A1").Select
    MsgBox "Loaded Tender [" & tenderID & "] successfully!", vbInformation, "BuildX OTM Pro"

CleanExit:
    If Not wsData Is Nothing Then SafeProtect wsData, True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Error loading tender: " & Err.Description, vbCritical, "Load Error"
    Resume CleanExit
End Sub

Public Sub LoadSelectedFromDirectory()
    Dim wsDir As Worksheet
    Dim selRow As Long
    Dim tenderID As String

    Set wsDir = ThisWorkbook.Worksheets("Saved Tenders")
    If ActiveSheet.Name <> "Saved Tenders" Then
        MsgBox "Please select a tender row in Saved Tenders (Rows 8–107) first.", vbExclamation, "Select Tender"
        Exit Sub
    End If

    selRow = ActiveCell.Row
    If selRow < 8 Or selRow > 107 Then
        MsgBox "Please click a saved tender row in Rows 8–107 to load.", vbExclamation, "Select Tender"
        Exit Sub
    End If

    tenderID = Trim(CStr(wsDir.Cells(selRow, 1).Value))
    If tenderID = "" Then
        MsgBox "Selected row does not contain a saved Tender ID.", vbExclamation, "Empty Row"
        Exit Sub
    End If

    LoadTenderByID tenderID
End Sub

'-----------------------------------------------------------------------------
' 3. Start New Blank Tender (Clears Data Sheet and switches to Data Sheet!C3)
'-----------------------------------------------------------------------------
Public Sub NewBlankTender()
    Dim wsData As Worksheet
    Dim resp As VbMsgBoxResult

    resp = MsgBox("Clear current tender inputs and start a fresh blank tender?" & vbCrLf & _
                  "(Unsaved changes to the current tender will be lost.)", _
                  vbYesNo + vbQuestion, "New Tender")
    If resp <> vbYes Then Exit Sub

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Set wsData = ThisWorkbook.Worksheets("Data Sheet")

    SafeUnprotect wsData
    wsData.Range("C3:C5").ClearContents
    wsData.Range("C6").Value = 0.93
    wsData.Range("B11:C260").ClearContents
    wsData.Range("E11:E260").ClearContents
    Application.Calculate
    SafeProtect wsData, True

    wsData.Activate
    wsData.Range("C3").Select

CleanExit:
    If Not wsData Is Nothing Then SafeProtect wsData, True
    Application.ScreenUpdating = True
    Exit Sub

    ErrHandler:
    MsgBox "Error clearing tender: " & Err.Description, vbCritical, "New Tender Error"
    Resume CleanExit
End Sub

Public Sub ResetDataSheetInputs()
    Dim ans As VbMsgBoxResult
    ans = MsgBox("Clear all unsaved inputs on Data Sheet? Saved tenders and formulas will remain safe.", _
                 vbYesNo + vbQuestion, "Confirm Reset")
    If ans <> vbYes Then Exit Sub
    ResetDataSheetInputsCore False
End Sub

Public Sub ResetDataSheetInputsCore(Optional ByVal silentMode As Boolean = False)
    Dim wsData As Worksheet
    Dim rngTarget As Range
    Dim cell As Range

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False
    Set wsData = ThisWorkbook.Worksheets("Data Sheet")
    SafeUnprotect wsData

    ' Clear ONLY editable user-input cells where HasFormula = False (never formulas, headers, or Saved Tenders)
    Set rngTarget = Application.Union( _
        wsData.Range("C3:C6"), _
        wsData.Range("B11:C260"), _
        wsData.Range("E11:E260") _
    )
    For Each cell In rngTarget.Cells
        If Not cell.HasFormula Then
            cell.ClearContents
        End If
    Next cell

    Application.Calculate
    SafeProtect wsData, True
    If wsData.Visible = xlSheetVisible Then
        wsData.Activate
        wsData.Range("C3").Select
    End If

    If Not silentMode Then
        MsgBox "Data Sheet inputs cleared. Formulas and Saved Tenders remain intact.", vbInformation, "Reset Complete"
    End If

CleanExit:
    On Error Resume Next
    If Not wsData Is Nothing Then SafeProtect wsData, True
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    If Not silentMode Then MsgBox "Reset Error: " & Err.Description, vbCritical, "Reset Error"
    Resume CleanExit
End Sub

'-----------------------------------------------------------------------------
' 4. Delete Selected Tender from Saved Tenders Directory (Rows 8:107)
'-----------------------------------------------------------------------------
Public Sub DeleteSelectedTender()
    Dim wsDir As Worksheet
    Dim wsDB As Worksheet
    Dim selRow As Long, r As Long, lastMaster As Long, lastDetail As Long
    Dim tenderID As String
    Dim resp As VbMsgBoxResult

    Set wsDir = ThisWorkbook.Worksheets("Saved Tenders")
    Set wsDB = ThisWorkbook.Worksheets("Database")

    If ActiveSheet.Name <> "Saved Tenders" Then
        MsgBox "Please select a tender row in Saved Tenders (Rows 8–107) first.", vbExclamation, "Select Tender"
        Exit Sub
    End If

    selRow = Selection.Row
    If selRow < 8 Or selRow > 107 Then
        MsgBox "Please click a saved tender row inside Rows 8–107 to delete.", vbExclamation, "Select Tender"
        Exit Sub
    End If

    tenderID = Trim(CStr(wsDir.Cells(selRow, "A").Value))
    If tenderID = "" Then
        MsgBox "Selected row does not contain a saved Tender ID.", vbExclamation, "Empty Row"
        Exit Sub
    End If

    resp = MsgBox("Permanently delete saved Tender [" & tenderID & "] from the database?", _
                  vbYesNo + vbExclamation, "Confirm Delete")
    If resp <> vbYes Then Exit Sub

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    ' Delete Master row (Cols A:H)
    lastMaster = wsDB.Cells(wsDB.Rows.Count, "A").End(xlUp).Row
    For r = lastMaster To 2 Step -1
        If StrComp(Trim(CStr(wsDB.Cells(r, "A").Value)), tenderID, vbTextCompare) = 0 Then
            wsDB.Range("A" & r & ":H" & r).Delete Shift:=xlUp
        End If
    Next r

    ' Delete Bidder rows (Cols I:M)
    lastDetail = wsDB.Cells(wsDB.Rows.Count, "I").End(xlUp).Row
    For r = lastDetail To 2 Step -1
        If StrComp(Trim(CStr(wsDB.Cells(r, "I").Value)), tenderID, vbTextCompare) = 0 Then
            wsDB.Range("I" & r & ":M" & r).Delete Shift:=xlUp
        End If
    Next r

    RefreshSavedList
    If Not ThisWorkbook.ReadOnly Then ThisWorkbook.Save
    MsgBox "Tender [" & tenderID & "] deleted.", vbInformation, "Deleted"

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    MsgBox "Error deleting tender: " & Err.Description, vbCritical, "Delete Error"
    Resume CleanExit
End Sub

'-----------------------------------------------------------------------------
' 5. Ultra-Fast e-GP Opening Report PDF Auto-Import (<1s Python + Quick-Paste Fallback)
'-----------------------------------------------------------------------------
Public Sub ImportOpeningPDF()
    Dim fd As FileDialog
    Dim pdfPath As String

    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Select Bangladesh e-GP Tender Opening Report PDF"
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "PDF Files (*.pdf)", "*.pdf"
        If .Show <> -1 Then Exit Sub
        pdfPath = .SelectedItems(1)
    End With

    ImportOpeningPDFCore pdfPath, False
End Sub

Public Function ImportOpeningPDFCore(ByVal pdfPath As String, Optional ByVal silentMode As Boolean = False) As String
    Dim wsData As Worksheet
    Dim docText As String, tenderID As String
    Dim importedCount As Long
    Dim tStart As Double, elapsed As Double
    Dim ok As Boolean
    Dim msg As String

    On Error GoTo ErrHandler
    tStart = Timer

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.StatusBar = "BuildX: Extracting e-GP Opening Report PDF..."

    ok = ExtractPdfTextViaPython(pdfPath, docText)

    If Not ok Or Len(Trim$(docText)) < 20 Then
        If silentMode Then
            ImportOpeningPDFCore = "ERR:Python extraction failed"
            GoTo CleanExit
        End If
        Application.ScreenUpdating = True
        Application.StatusBar = False
        docText = ShowQuickPasteDialog()
        If Len(Trim$(docText)) < 20 Then GoTo CleanExit
        Application.ScreenUpdating = False
        tStart = Timer
    End If

    Set wsData = ThisWorkbook.Worksheets("Data Sheet")
    If Not ParseAndPopulateOpeningReport(docText, wsData, importedCount, tenderID) Then
        msg = "Could not find e-GP Opening Report 2 bidder rows in the selected PDF."
        ImportOpeningPDFCore = "ERR:" & msg
        If Not silentMode Then MsgBox msg, vbExclamation, "PDF Import"
        GoTo CleanExit
    End If

    Application.Calculate
    SafeProtect wsData, True
    wsData.Activate
    wsData.Range("A1").Select

    elapsed = Timer - tStart
    If elapsed < 0 Then elapsed = 0.1
    msg = "Imported " & importedCount & " bidders" & _
          IIf(tenderID <> "", " for Tender ID " & tenderID, "") & _
          " in " & Format$(elapsed, "0.0") & "s!"
    ImportOpeningPDFCore = "OK:" & msg
    If Not silentMode Then MsgBox msg, vbInformation, "PDF Auto-Import Complete"

CleanExit:
    On Error Resume Next
    If Not wsData Is Nothing Then SafeProtect wsData, True
    Application.StatusBar = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Function

ErrHandler:
    ImportOpeningPDFCore = "ERR:" & Err.Description
    If Not silentMode Then MsgBox "PDF Import Error: " & Err.Description, vbCritical, "Import Error"
    Resume CleanExit
End Function

Private Function ShowQuickPasteDialog() As String
    Dim frm As Object
    On Error GoTo FallbackInput
    Set frm = VBA.UserForms.Add("frmPdfPaste")
    frm.Show vbModal
    If Not frm.Cancelled Then
        ShowQuickPasteDialog = frm.PastedText
    End If
    Unload frm
    Exit Function
FallbackInput:
    ShowQuickPasteDialog = ""
End Function

Private Function ExtractPdfTextViaPython(ByVal pdfPath As String, ByRef outText As String) As Boolean
    Dim fso As Object, wsh As Object, stm As Object
    Dim tmpDir As String, pyPath As String, txtPath As String
    Dim cmd As String, rc As Long
    Dim ts As Object

    On Error GoTo FailExit
    Set fso = CreateObject("Scripting.FileSystemObject")
    tmpDir = fso.GetSpecialFolder(2)
    pyPath = tmpDir & "\bx_fast_pdf.py"
    txtPath = tmpDir & "\bx_fast_pdf.txt"

    If fso.FileExists(txtPath) Then fso.DeleteFile txtPath, True

    Set ts = fso.CreateTextFile(pyPath, True, False)
    ts.WriteLine "import sys, re, zlib"
    ts.WriteLine "pdf_p, out_p = sys.argv[1], sys.argv[2]"
    ts.WriteLine "def try_libs():"
    ts.WriteLine "    try:"
    ts.WriteLine "        import fitz"
    ts.WriteLine "        doc = fitz.open(pdf_p)"
    ts.WriteLine "        return '\n'.join(p.get_text('text') for p in doc)"
    ts.WriteLine "    except Exception: pass"
    ts.WriteLine "    try:"
    ts.WriteLine "        import pdfplumber"
    ts.WriteLine "        with pdfplumber.open(pdf_p) as doc:"
    ts.WriteLine "            return '\n'.join((p.extract_text() or '') for p in doc.pages)"
    ts.WriteLine "    except Exception: pass"
    ts.WriteLine "    try:"
    ts.WriteLine "        from pypdf import PdfReader"
    ts.WriteLine "        r = PdfReader(pdf_p)"
    ts.WriteLine "        return '\n'.join((p.extract_text() or '') for p in r.pages)"
    ts.WriteLine "    except Exception: pass"
    ts.WriteLine "    return None"
    ts.WriteLine "def pure_pdf():"
    ts.WriteLine "    data = open(pdf_p, 'rb').read()"
    ts.WriteLine "    objs = dict(re.findall(rb'(\d+)\s+\d+\s+obj\b(.*?)endobj', data, re.S))"
    ts.WriteLine "    def get_st(oid, seen=None):"
    ts.WriteLine "        seen = seen or set()"
    ts.WriteLine "        if oid in seen: return b''"
    ts.WriteLine "        seen.add(oid)"
    ts.WriteLine "        b = objs.get(oid, b'')"
    ts.WriteLine "        m = re.search(rb'stream\r?\n(.*?)endstream', b, re.S)"
    ts.WriteLine "        if not m:"
    ts.WriteLine "            refs = re.findall(rb'(\d+)\s+\d+\s+R', b)"
    ts.WriteLine "            return b'\n'.join(get_st(r, seen) for r in refs) if refs else b''"
    ts.WriteLine "        raw = m.group(1)"
    ts.WriteLine "        if b'/FlateDecode' in b:"
    ts.WriteLine "            for cand in (raw, raw.rstrip(b'\r\n')):"
    ts.WriteLine "                try: return zlib.decompress(cand)"
    ts.WriteLine "                except Exception: pass"
    ts.WriteLine "            return b''"
    ts.WriteLine "        return raw"
    ts.WriteLine "    def parse_cmap(cb):"
    ts.WriteLine "        t = cb.decode('latin1', errors='replace')"
    ts.WriteLine "        mp, step = {}, 2"
    ts.WriteLine "        for blk in re.findall(r'beginbfchar(.*?)endbfchar', t, re.S):"
    ts.WriteLine "            for s, d in re.findall(r'<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>', blk):"
    ts.WriteLine "                if len(s) == 4: step = 4"
    ts.WriteLine "                mp[int(s, 16)] = bytes.fromhex(d).decode('utf-16-be', errors='replace')"
    ts.WriteLine "        for blk in re.findall(r'beginbfrange(.*?)endbfrange', t, re.S):"
    ts.WriteLine "            for s1, s2, arr in re.findall(r'<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*\[([^\]]+)\]', blk):"
    ts.WriteLine "                if len(s1) == 4: step = 4"
    ts.WriteLine "                a = int(s1, 16)"
    ts.WriteLine "                for idx, dhex in enumerate(re.findall(r'<([0-9A-Fa-f]+)>', arr)):"
    ts.WriteLine "                    mp[a + idx] = bytes.fromhex(dhex).decode('utf-16-be', errors='replace')"
    ts.WriteLine "            blk_no_arr = re.sub(r'\[[^\]]*\]', '', blk)"
    ts.WriteLine "            for s1, s2, d1 in re.findall(r'<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>', blk_no_arr):"
    ts.WriteLine "                if len(s1) == 4: step = 4"
    ts.WriteLine "                a, b2, d = int(s1, 16), int(s2, 16), int(d1, 16)"
    ts.WriteLine "                for k in range(a, b2 + 1): mp[k] = chr(d + (k - a))"
    ts.WriteLine "        return (step, mp)"
    ts.WriteLine "    fc = {}"
    ts.WriteLine "    for oid, b in objs.items():"
    ts.WriteLine "        m = re.search(rb'/ToUnicode\s+(\d+)\s+\d+\s+R', b)"
    ts.WriteLine "        if m: fc[oid] = parse_cmap(get_st(m.group(1)))"
    ts.WriteLine "    pages = []"
    ts.WriteLine "    for oid, b in objs.items():"
    ts.WriteLine "        if re.search(rb'/Type\s*/Page\b', b) and not re.search(rb'/Type\s*/Pages\b', b):"
    ts.WriteLine "            res_b = b"
    ts.WriteLine "            rm = re.search(rb'/Resources\s+(\d+)\s+\d+\s+R', b)"
    ts.WriteLine "            if rm: res_b = res_b + b'\n' + objs.get(rm.group(1), b'')"
    ts.WriteLine "            fm = {fn.decode(): fc[fo] for fn, fo in re.findall(rb'/(F\w+)\s+(\d+)\s+\d+\s+R', res_b) if fo in fc}"
    ts.WriteLine "            cm = re.search(rb'/Contents\s+(\d+)\s+\d+\s+R', b)"
    ts.WriteLine "            cids = [cm.group(1)] if cm else re.findall(rb'(\d+)\s+\d+\s+R', (re.search(rb'/Contents\s*\[(.*?)\]', b, re.S) or [b'', b''])[1])"
    ts.WriteLine "            pages.append((int(oid), fm, cids))"
    ts.WriteLine "    pages.sort(key=lambda x: x[0])"
    ts.WriteLine "    def dec_hex(hx, cm_info):"
    ts.WriteLine "        st, mp = cm_info"
    ts.WriteLine "        return ''.join(mp.get(int(hx[i:i+st], 16), chr(int(hx[i:i+st], 16)) if 32 <= int(hx[i:i+st], 16) < 127 else '') for i in range(0, len(hx), st))"
    ts.WriteLine "    out = []"
    ts.WriteLine "    for _, fm, cids in pages:"
    ts.WriteLine "        rs = b'\n'.join(get_st(c) for c in cids).decode('latin1', errors='replace')"
    ts.WriteLine "        rows = {}"
    ts.WriteLine "        for bt in re.findall(r'BT\b(.*?)\bET', rs, re.S):"
    ts.WriteLine "            cf, fs, x, y = '', 12.0, 0.0, 0.0"
    ts.WriteLine "            for ln in bt.splitlines():"
    ts.WriteLine "                ln = ln.strip()"
    ts.WriteLine "                f0 = re.search(r'/(F\w+)\s+([\d.]+)\s+Tf', ln)"
    ts.WriteLine "                if f0: cf, fs = f0.group(1), float(f0.group(2))"
    ts.WriteLine "                tm = re.search(r'([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+([-\d.]+)\s+Tm', ln)"
    ts.WriteLine "                if tm: x, y = float(tm.group(5)), float(tm.group(6))"
    ts.WriteLine "                td = re.search(r'([-\d.]+)\s+([-\d.]+)\s+T[dD]', ln)"
    ts.WriteLine "                if td: x += float(td.group(1)); y += float(td.group(2))"
    ts.WriteLine "                if 'Tj' in ln or 'TJ' in ln:"
    ts.WriteLine "                    cm_info = fm.get(cf, (2, {}))"
    ts.WriteLine "                    for hx in re.findall(r'<([0-9A-Fa-f]+)>', ln):"
    ts.WriteLine "                        t = dec_hex(hx, cm_info)"
    ts.WriteLine "                        if t: rows.setdefault(round(y, 1), []).append((x, t, fs))"
    ts.WriteLine "                    for lit in re.findall(r'\(([^()]*)\)', ln):"
    ts.WriteLine "                        if lit: rows.setdefault(round(y, 1), []).append((x, lit, fs))"
    ts.WriteLine "        if not rows: continue"
    ts.WriteLine "        rev = (min(rows.keys()) < 0)"
    ts.WriteLine "        for yk in sorted(rows.keys(), reverse=rev):"
    ts.WriteLine "            items = sorted(rows[yk], key=lambda t: t[0])"
    ts.WriteLine "            s, px = '', None"
    ts.WriteLine "            for ix, it, ifs in items:"
    ts.WriteLine "                gap = 28 if ifs > 16 else 16"
    ts.WriteLine "                if px is not None and ix - px > gap: s += ' | '"
    ts.WriteLine "                s += it; px = ix"
    ts.WriteLine "            out.append(s.strip())"
    ts.WriteLine "    return '\n'.join(out)"
    ts.WriteLine "txt = try_libs()"
    ts.WriteLine "if not txt or len(txt.strip()) < 40: txt = pure_pdf()"
    ts.WriteLine "open(out_p, 'w', encoding='utf-8').write(txt or '')"
    ts.Close

    Set wsh = CreateObject("WScript.Shell")
    cmd = "python """ & pyPath & """ """ & pdfPath & """ """ & txtPath & """"
    rc = wsh.Run(cmd, 0, True)
    If Not fso.FileExists(txtPath) Then
        cmd = "py -3 """ & pyPath & """ """ & pdfPath & """ """ & txtPath & """"
        rc = wsh.Run(cmd, 0, True)
    End If

    If fso.FileExists(txtPath) Then
        Set stm = CreateObject("ADODB.Stream")
        stm.Type = 2
        stm.Charset = "utf-8"
        stm.Open
        stm.LoadFromFile txtPath
        outText = stm.ReadText(-1)
        stm.Close
        ExtractPdfTextViaPython = (Len(Trim$(outText)) > 20)
    End If

FailExit:
    On Error Resume Next
    If Not fso Is Nothing Then
        If fso.FileExists(pyPath) Then fso.DeleteFile pyPath, True
        If fso.FileExists(txtPath) Then fso.DeleteFile txtPath, True
    End If
End Function

'-----------------------------------------------------------------------------
' PDF Parsing Helpers (e-GP Opening Report 2)
'-----------------------------------------------------------------------------
Private Function ParseAndPopulateOpeningReport(ByVal docText As String, ByVal wsData As Worksheet, _
                                               ByRef importedCount As Long, ByRef tenderID As String) As Boolean
    Dim norm As String, workDesc As String
    Dim lines() As String
    Dim i As Long, targetRow As Long
    Dim names(1 To 250) As String
    Dim amts(1 To 250) As Double

    norm = Replace(docText, vbCrLf, vbLf)
    norm = Replace(norm, vbCr, vbLf)
    lines = Split(norm, vbLf)

    tenderID = ExtractTenderID(norm)
    workDesc = ExtractLotDescription(lines)

    ' Primary path: Standard Opening Report 2 (multi-column financial table, minNums = 3)
    ExtractBiddersFromLines lines, 3, names, amts, importedCount

    ' Fallback path: TOR2 format (3-column Name + Quoted Amount, repeating S. No, minNums = 1)
    If importedCount = 0 Then
        ExtractBiddersFromLines lines, 1, names, amts, importedCount
    End If

    If importedCount = 0 Then Exit Function

    SafeUnprotect wsData
    wsData.Range("B11:C260").ClearContents
    wsData.Range("E11:E260").ClearContents
    If tenderID <> "" Then wsData.Range("C3").Value = tenderID
    If workDesc <> "" Then wsData.Range("C4").Value = workDesc

    targetRow = 11
    For i = 1 To importedCount
        wsData.Cells(targetRow, "B").Value = names(i)
        wsData.Cells(targetRow, "C").Value = amts(i)
        wsData.Cells(targetRow, "E").Value = "Responsive"
        targetRow = targetRow + 1
    Next i

    EnsureDataSheetLessAboveFormulas wsData
    ParseAndPopulateOpeningReport = True
End Function

Private Sub ExtractBiddersFromLines(ByRef lines() As String, ByVal minNums As Long, _
                                    ByRef names() As String, ByRef amts() As Double, _
                                    ByRef importedCount As Long)
    Dim i As Long, sNo As Long
    Dim ln As String, cont As String
    Dim inOpeningTbl As Boolean
    Dim curName As String, curAmt As Double
    Dim rowName As String, rowAmt As Double

    importedCount = 0
    inOpeningTbl = False
    curName = ""
    curAmt = 0

    For i = LBound(lines) To UBound(lines)
        ln = NormalizeSpaces(lines(i))
        If ln = "" Then GoTo NextLine

        If Not inOpeningTbl Then
            If InStr(1, ln, "Opening Report Header", vbTextCompare) > 0 Or _
               InStr(1, ln, "with Discount and", vbTextCompare) > 0 Then
                inOpeningTbl = True
            End If
            GoTo NextLine
        End If

        If InStr(1, ln, "Opening Report Footer", vbTextCompare) > 0 Then
            Exit For
        End If

        If IsOpeningHeaderLine(ln) Then GoTo NextLine

        If TryParseBidderRowStart(ln, minNums, sNo, rowName, rowAmt) Then
            If curName <> "" And curAmt > 0 And importedCount < 250 Then
                importedCount = importedCount + 1
                names(importedCount) = NormalizeSpaces(curName)
                amts(importedCount) = curAmt
            End If
            curName = rowName
            curAmt = rowAmt
        ElseIf curName <> "" Then
            cont = NormalizeSpaces(Replace(ln, "|", " "))
            If cont <> "" And Not IsPurelyNumericOrSymbols(cont) Then
                curName = curName & " " & cont
            End If
        End If

NextLine:
    Next i

    If curName <> "" And curAmt > 0 And importedCount < 250 Then
        importedCount = importedCount + 1
        names(importedCount) = NormalizeSpaces(curName)
        amts(importedCount) = curAmt
    End If
End Sub

Private Sub EnsureDataSheetLessAboveFormulas(ByVal wsData As Worksheet)
    wsData.Range("D11:D260").FormulaR1C1 = _
        "=IF(OR(RC[-1]="""",RC[-1]=0,R5C3="""",R5C3=0),"""",IFERROR((RC[-1]-R5C3)*100/R5C3,""""))"
    wsData.Range("D11:D260").NumberFormat = "0.00""%"""
End Sub

Private Function IsOpeningHeaderLine(ByVal ln As String) As Boolean
    Dim u As String
    u = LCase$(ln)
    If InStr(u, "quoted amount") > 0 Or InStr(u, "name of tenderer") > 0 Or _
       InStr(u, "provisional") > 0 Or InStr(u, "(7) =") > 0 Or _
       InStr(u, "discount in") > 0 Or InStr(u, "percentage") > 0 Or _
       Left$(u, 3) = "s. " Or u = "no" Or u = "sum" Or u = "bdt)" Or _
       InStr(u, "no | bdt)") > 0 Or _
       InStr(u, "(1)") > 0 Or InStr(u, "(2)") > 0 Or InStr(u, "(3)") > 0 Then
        IsOpeningHeaderLine = True
    End If
End Function

Private Function TryParseBidderRowStart(ByVal ln As String, ByVal minNums As Long, _
                                        ByRef sNo As Long, ByRef bidderName As String, _
                                        ByRef amtOut As Double) As Boolean
    Dim cleanLn As String, toks() As String
    Dim numIdx() As Long, numCount As Long
    Dim i As Long, firstNumIdx As Long

    cleanLn = NormalizeSpaces(Replace(ln, "|", " "))
    If cleanLn = "" Then Exit Function
    toks = Split(cleanLn, " ")
    If UBound(toks) < 2 Then Exit Function

    If Not IsIntegerToken(toks(0), sNo) Then Exit Function
    If sNo < 1 Or sNo > 999 Then Exit Function

    ReDim numIdx(0 To UBound(toks))
    numCount = 0
    For i = 1 To UBound(toks)
        If IsDecimalToken(toks(i)) Then
            numIdx(numCount) = i
            numCount = numCount + 1
        End If
    Next i

    If numCount < minNums Then Exit Function

    firstNumIdx = numIdx(0)
    If firstNumIdx <= 1 Then Exit Function

    amtOut = ParseAmount(toks(numIdx(numCount - 1)))
    If amtOut <= 100 Then Exit Function

    bidderName = ""
    For i = 1 To firstNumIdx - 1
        bidderName = bidderName & " " & toks(i)
    Next i
    bidderName = Trim$(bidderName)
    If bidderName = "" Then Exit Function

    TryParseBidderRowStart = True
End Function

Private Function IsIntegerToken(ByVal tok As String, ByRef valOut As Long) As Boolean
    Dim i As Long, ch As String
    If tok = "" Or Len(tok) > 4 Then Exit Function
    For i = 1 To Len(tok)
        ch = Mid$(tok, i, 1)
        If ch < "0" Or ch > "9" Then Exit Function
    Next i
    valOut = CLng(tok)
    IsIntegerToken = True
End Function

Private Function IsDecimalToken(ByVal tok As String) As Boolean
    Dim i As Long, ch As String, hasDigit As Boolean, dotCount As Long
    If tok = "" Then Exit Function
    For i = 1 To Len(tok)
        ch = Mid$(tok, i, 1)
        If ch >= "0" And ch <= "9" Then
            hasDigit = True
        ElseIf ch = "." Then
            dotCount = dotCount + 1
            If dotCount > 1 Then Exit Function
        ElseIf ch <> "," Then
            Exit Function
        End If
    Next i
    IsDecimalToken = hasDigit And (dotCount = 1 Or Len(Replace(tok, ",", "")) >= 5)
End Function

Private Function IsPurelyNumericOrSymbols(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "A" And ch <= "Z") Or (ch >= "a" And ch <= "z") Then
            IsPurelyNumericOrSymbols = False
            Exit Function
        End If
    Next i
    IsPurelyNumericOrSymbols = True
End Function

Private Function NormalizeSpaces(ByVal txt As String) As String
    Dim s As String
    s = Replace(txt, vbTab, " ")
    s = Replace(s, Chr$(160), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormalizeSpaces = Trim$(s)
End Function

Private Function ParseAmount(ByVal txt As String) As Double
    Dim i As Long, ch As String, cleaned As String
    cleaned = ""
    For i = 1 To Len(txt)
        ch = Mid$(txt, i, 1)
        If (ch >= "0" And ch <= "9") Or ch = "." Then
            cleaned = cleaned & ch
        End If
    Next i
    If cleaned <> "" And IsNumeric(cleaned) Then
        ParseAmount = CDbl(cleaned)
    Else
        ParseAmount = 0
    End If
End Function

Private Function ExtractTenderID(ByVal docText As String) As String
    Dim pos As Long, i As Long, ch As String, digits As String
    pos = InStr(1, docText, "Tender/Proposal ID", vbTextCompare)
    If pos = 0 Then pos = InStr(1, docText, "Tender ID", vbTextCompare)
    If pos = 0 Then pos = InStr(1, docText, "Tender/Proposal", vbTextCompare)
    If pos = 0 Then Exit Function

    digits = ""
    For i = pos To Application.Min(Len(docText), pos + 120)
        ch = Mid$(docText, i, 1)
        If ch >= "0" And ch <= "9" Then
            digits = digits & ch
        ElseIf Len(digits) >= 6 Then
            Exit For
        Else
            digits = ""
        End If
    Next i
    If Len(digits) >= 6 Then ExtractTenderID = digits
End Function

Private Function ExtractLotDescription(ByRef lines() As String) As String
    Dim i As Long, j As Long, ln As String, nextLn As String, lotDesc As String
    Dim p As Long, rest As String

    For i = LBound(lines) To UBound(lines)
        ln = NormalizeSpaces(lines(i))
        If InStr(1, ln, "Lot No. and Description", vbTextCompare) > 0 Or _
           InStr(1, ln, "Lot No and Description", vbTextCompare) > 0 Or _
           InStr(1, ln, "Lot No. and", vbTextCompare) > 0 Then
            p = InStr(ln, ":")
            If p > 0 Then
                rest = NormalizeSpaces(Replace(Mid$(ln, p + 1), "|", " "))
            Else
                p = InStr(ln, "|")
                If p > 0 Then rest = NormalizeSpaces(Replace(Mid$(ln, p + 1), "|", " "))
            End If
            lotDesc = rest

            For j = i + 1 To Application.Min(UBound(lines), i + 4)
                nextLn = NormalizeSpaces(lines(j))
                If nextLn = "" Then Exit For
                If LCase$(nextLn) = "description :" Or LCase$(nextLn) = "description:" Then GoTo NextLotLn
                If InStr(nextLn, ":") > 0 Or InStr(nextLn, "|") > 0 Then Exit For
                If InStr(1, nextLn, "Tender Date", vbTextCompare) > 0 Or _
                   InStr(1, nextLn, "Tender Document", vbTextCompare) > 0 Or _
                   InStr(1, nextLn, "Opening Date", vbTextCompare) > 0 Or _
                   InStr(1, nextLn, "Tender Package", vbTextCompare) > 0 Or _
                   InStr(1, nextLn, "Organization/", vbTextCompare) > 0 Or _
                   Left$(LCase$(nextLn), 5) = "brief" Then Exit For
                lotDesc = NormalizeSpaces(lotDesc & " " & nextLn)
NextLotLn:
            Next j
            Exit For
        End If
    Next i

    ExtractLotDescription = lotDesc
End Function

'-----------------------------------------------------------------------------
' App Navigation Macros (5-Button Tab-Free Desktop Experience)
'-----------------------------------------------------------------------------
Public Sub NavToDashboard()
    On Error Resume Next
    If ThisWorkbook.Worksheets("Dashboard").Visible = xlSheetVisible Then
        ThisWorkbook.Worksheets("Dashboard").Activate
        ThisWorkbook.Worksheets("Dashboard").Range("A1").Select
        modBuildX_AppMode.ApplySheetAppView ActiveSheet
    Else
        MsgBox "Please activate your license or start the 10-Day Free Trial first.", _
               vbInformation, "Activation Required"
    End If
    On Error GoTo 0
End Sub

Public Sub NavToDataSheet()
    On Error Resume Next
    If ThisWorkbook.Worksheets("Data Sheet").Visible = xlSheetVisible Then
        ThisWorkbook.Worksheets("Data Sheet").Activate
        ThisWorkbook.Worksheets("Data Sheet").Range("A1").Select
        modBuildX_AppMode.ApplySheetAppView ActiveSheet
    Else
        MsgBox "Please activate your license or start the 10-Day Free Trial first.", _
               vbInformation, "Activation Required"
    End If
    On Error GoTo 0
End Sub

Public Sub NavToSavedTenders()
    On Error Resume Next
    If ThisWorkbook.Worksheets("Saved Tenders").Visible = xlSheetVisible Then
        ThisWorkbook.Worksheets("Saved Tenders").Activate
        ThisWorkbook.Worksheets("Saved Tenders").Range("A8").Select
        modBuildX_AppMode.ApplySheetAppView ActiveSheet
    Else
        MsgBox "Please activate your license or start the 10-Day Free Trial first.", _
               vbInformation, "Activation Required"
    End If
    On Error GoTo 0
End Sub

Public Sub NavToActivation()
    On Error Resume Next
    With ThisWorkbook.Worksheets("Activation")
        .Visible = xlSheetVisible
        .Activate
        .Range("C10").Select
    End With
    modBuildX_AppMode.ApplySheetAppView ActiveSheet
    On Error GoTo 0
End Sub

Public Sub NavToAboutUs()
    On Error Resume Next
    With ThisWorkbook.Worksheets("About Us")
        .Visible = xlSheetVisible
        .Activate
        .Range("A1").Select
    End With
    modBuildX_AppMode.ApplySheetAppView ActiveSheet
    On Error GoTo 0
End Sub
