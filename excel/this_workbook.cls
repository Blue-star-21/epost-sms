Private Sub Workbook_Open()
    ResumePending
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    StopPoll
End Sub
