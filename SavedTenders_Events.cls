Option Explicit

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Dim tid As String

    If Target.Cells.CountLarge > 1 Then Exit Sub
    If Intersect(Target, Me.Range("A8:H107")) Is Nothing Then Exit Sub

    tid = Trim(CStr(Me.Cells(Target.Row, 1).Value))
    If tid <> "" Then
        Cancel = True
        modBuildX_OTM.LoadTenderByID tid
    End If
End Sub
