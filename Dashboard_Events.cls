Option Explicit

Private Sub Worksheet_BeforeDoubleClick(ByVal Target As Range, Cancel As Boolean)
    Dim tid As String

    If Target.Cells.CountLarge > 1 Then Exit Sub
    If Intersect(Target, Me.Range("J9:J40")) Is Nothing Then Exit Sub

    tid = Trim(CStr(Target.Value))
    If tid <> "" Then
        Cancel = True
        modBuildX_OTM.LoadTenderByID tid
    End If
End Sub
