Option Explicit

Public WithEvents App As Application

Private Sub App_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    If TypeOf Sh Is Worksheet Then
        Call UpdateSoiHighlight(Sh, Target)
    End If
End Sub

Private Sub App_SheetDeactivate(ByVal Sh As Object)
    If TypeOf Sh Is Worksheet Then
        Call ClearSoiFromSheet(Sh)
    End If
End Sub

Private Sub App_WorkbookBeforeSave(ByVal Wb As Workbook, ByVal SaveAsUI As Boolean, Cancel As Boolean)
    Call ClearSoiFromWorkbook(Wb)
End Sub
