Attribute VB_Name = "ModSoiDongCot"
Option Explicit

' ==============================================================================
' MODULE: SOI DONG COT (CROSSHAIR HIGHLIGHTER KHONG LAM MAT MAU NEN GOC)
' Dung Conditional Formatting tam voi dau hieu "13579=13579" de khong dung cham
' bat ky dinh dang hay mau nen nao cua bang du lieu.
' ==============================================================================

Private gSoiEvents As ClsSoiDongCot
Private gSoiActive As Boolean
Private gSoiMode As Integer ' 1 = Dong & Cot, 2 = Chi Dong Ngang
Private gSoiColor As Long
Private gLastSheet As Worksheet

Private Const SOI_TAG As String = "13579=13579"

' ==============================================================================
' RIBBON CALLBACKS
' ==============================================================================
Public Sub Ribbon_SoiDongCot(control As IRibbonControl)
    Call BatSoiDongCot(1)
End Sub

Public Sub Ribbon_SoiDongNgang(control As IRibbonControl)
    Call BatSoiDongCot(2)
End Sub

Public Sub Ribbon_SoiMauVang(control As IRibbonControl)
    Call DoiMauSoi(RGB(255, 242, 117))
End Sub

Public Sub Ribbon_SoiMauXanhDuong(control As IRibbonControl)
    Call DoiMauSoi(RGB(179, 229, 252))
End Sub

Public Sub Ribbon_SoiMauXanhLa(control As IRibbonControl)
    Call DoiMauSoi(RGB(200, 230, 201))
End Sub

Public Sub Ribbon_SoiMauCam(control As IRibbonControl)
    Call DoiMauSoi(RGB(255, 204, 153))
End Sub

Public Sub Ribbon_TatSoiDongCot(control As IRibbonControl)
    Call TatSoiDongCot
End Sub

' ==============================================================================
' BAT / DOI MAU / TAT CHE DO SOI
' ==============================================================================
Public Sub BatSoiDongCot(ByVal mode As Integer)
    If gSoiColor = 0 Then gSoiColor = RGB(255, 242, 117) ' Vang noi bat mac dinh
    gSoiMode = mode
    gSoiActive = True

    If gSoiEvents Is Nothing Then
        Set gSoiEvents = New ClsSoiDongCot
        Set gSoiEvents.App = Application
    End If

    If Not ActiveSheet Is Nothing Then
        If TypeOf ActiveSheet Is Worksheet And Not ActiveCell Is Nothing Then
            Call UpdateSoiHighlight(ActiveSheet, ActiveCell)
        End If
    End If
End Sub

Public Sub DoiMauSoi(ByVal newColor As Long)
    gSoiColor = newColor
    If Not gSoiActive Then
        Call BatSoiDongCot(IIf(gSoiMode = 2, 2, 1))
    Else
        If Not ActiveSheet Is Nothing Then
            If TypeOf ActiveSheet Is Worksheet And Not ActiveCell Is Nothing Then
                Call UpdateSoiHighlight(ActiveSheet, ActiveCell)
            End If
        End If
    End If
End Sub

Public Sub TatSoiDongCot()
    Dim wb As Workbook
    gSoiActive = False
    On Error Resume Next
    If Not gLastSheet Is Nothing Then
        Call ClearSoiFromSheet(gLastSheet)
        Set gLastSheet = Nothing
    End If
    For Each wb In Application.Workbooks
        Call ClearSoiFromWorkbook(wb)
    Next wb
    Set gSoiEvents = Nothing
    On Error GoTo 0
End Sub

' ==============================================================================
' CAP NHAT & XOA RULE SOI (AN TOAN TUYET DOI, KHONG CHAM RULE CUA NGUOI DUNG)
' ==============================================================================
Public Sub UpdateSoiHighlight(ByVal ws As Worksheet, ByVal Target As Range)
    Dim fStr As String, fc As FormatCondition, foundFc As FormatCondition
    Dim rNum As Long, cNum As Long

    If Not gSoiActive Then Exit Sub
    If ws Is Nothing Or Target Is Nothing Then Exit Sub
    If ws.ProtectContents Then Exit Sub

    On Error Resume Next
    If Not gLastSheet Is Nothing Then
        If gLastSheet.Parent.Name <> ws.Parent.Name Or gLastSheet.Name <> ws.Name Then
            Call ClearSoiFromSheet(gLastSheet)
        End If
    End If
    Set gLastSheet = ws

    rNum = Target.Cells(1, 1).Row
    cNum = Target.Cells(1, 1).Column

    ' Dung bieu thuc toan hoc khong chua dau phay (,) hay cham phay (;)
    ' de chay muot 100% tren moi Windows/Excel (ke ca locale Viet Nam dung dau ';')
    If gSoiMode = 2 Then
        fStr = "=(ROW()=" & rNum & ")*(" & SOI_TAG & ")"
    Else
        fStr = "=((ROW()=" & rNum & ")+(COLUMN()=" & cNum & "))*(" & SOI_TAG & ")"
    End If

    Set foundFc = Nothing
    For Each fc In ws.Cells.FormatConditions
        If fc.Type = xlExpression Then
            If InStr(1, fc.Formula1, SOI_TAG, vbBinaryCompare) > 0 Then
                Set foundFc = fc
                Exit For
            End If
        End If
    Next fc

    If Not foundFc Is Nothing Then
        foundFc.Delete
    End If

    Set foundFc = ws.Cells.FormatConditions.Add(Type:=xlExpression, Formula1:=fStr)
    foundFc.SetFirstPriority
    foundFc.StopIfTrue = False
    foundFc.Interior.Color = gSoiColor
    On Error GoTo 0
End Sub

Public Sub ClearSoiFromSheet(ByVal ws As Worksheet)
    Dim i As Long, fc As FormatCondition
    If ws Is Nothing Then Exit Sub
    If ws.ProtectContents Then Exit Sub
    On Error Resume Next
    For i = ws.Cells.FormatConditions.Count To 1 Step -1
        Set fc = ws.Cells.FormatConditions(i)
        If fc.Type = xlExpression Then
            If InStr(1, fc.Formula1, SOI_TAG, vbBinaryCompare) > 0 Then
                fc.Delete
            End If
        End If
    Next i
    On Error GoTo 0
End Sub

Public Sub ClearSoiFromWorkbook(ByVal wb As Workbook)
    Dim ws As Worksheet
    If wb Is Nothing Then Exit Sub
    On Error Resume Next
    For Each ws In wb.Worksheets
        Call ClearSoiFromSheet(ws)
    Next ws
    On Error GoTo 0
End Sub
