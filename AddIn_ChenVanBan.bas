Attribute VB_Name = "ModChenVanBan"
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function MessageBoxW Lib "user32" ( _
        ByVal hWnd As LongPtr, _
        ByVal lpText As LongPtr, _
        ByVal lpCaption As LongPtr, _
        ByVal wType As Long) As Long
#Else
    Private Declare Function MessageBoxW Lib "user32" ( _
        ByVal hWnd As Long, _
        ByVal lpText As Long, _
        ByVal lpCaption As Long, _
        ByVal wType As Long) As Long
#End If

Private Const REG_APP_VB As String = "TienIchK3_VanBan"
Private Const REG_SEC_VB As String = "MauMacDinh"

Public gTargetTextRange As Range
Public gExistingTextContent As String

' ==============================================================================
' RIBBON CALLBACK
' ==============================================================================
Public Sub Ribbon_ChenVanBan(control As IRibbonControl)
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then
        ShowMsgVB "Vui l" & ChrW(242) & "ng khoanh v" & ChrW(249) & "ng " & ChrW(244) & " tr" & ChrW(234) & "n b" & ChrW(7843) & "ng tr" & ChrW(432) & ChrW(7899) & "c khi b" & ChrW(7845) & "m Ch" & ChrW(232) & "n V" & ChrW(259) & "n B" & ChrW(7843) & "n.", vbExclamation
        Exit Sub
    End If

    Dim sel As Range
    Set sel = Selection
    If sel.Areas.Count > 1 Then Set sel = sel.Areas(1)

    Set gTargetTextRange = sel
    gExistingTextContent = TimNoiDungCuTrongVung(sel)

    FrmChenVanBan.Show vbModal
    Exit Sub
ErrHandler:
    ShowMsgVB "L" & ChrW(7895) & "i m" & ChrW(7903) & " h" & ChrW(7897) & "p tho" & ChrW(7841) & "i Ch" & ChrW(232) & "n V" & ChrW(259) & "n B" & ChrW(7843) & "n: " & Err.Description, vbCritical
End Sub

Public Sub ShowMsgVB(ByVal msg As String, Optional ByVal flags As Long = vbInformation)
    Dim ttl As String
    ttl = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3 - Ch" & ChrW(232) & "n V" & ChrW(259) & "n B" & ChrW(7843) & "n"
    MessageBoxW Application.hWnd, StrPtr(msg), StrPtr(ttl), flags
End Sub

' Tu dong doc lai noi dung cu neu nguoi dung khoanh trung vung da chen truoc do
Private Function TimNoiDungCuTrongVung(ByVal rng As Range) As String
    On Error Resume Next
    Dim ws As Worksheet
    Set ws = rng.Worksheet
    Dim shp As Shape
    For Each shp In ws.Shapes
        If Left(shp.Name, 10) = "K3_VanBan_" Then
            If shp.Left >= rng.Left - 8 And shp.Left <= rng.Left + rng.Width + 8 And _
               shp.Top >= rng.Top - 8 And shp.Top <= rng.Top + rng.Height + 8 Then
                Dim sTxt As String
                sTxt = shp.TextFrame2.TextRange.Text
                If Len(sTxt) > 0 Then
                    TimNoiDungCuTrongVung = Replace(sTxt, vbCr, vbCrLf)
                    Exit Function
                End If
            End If
        End If
    Next shp

    ' Neu khong co shape, kiem tra o dau tien cua vung khoanh
    Dim cellVal As String
    cellVal = CStr(rng.Cells(1, 1).Value)
    If Len(Trim(cellVal)) > 0 Then
        TimNoiDungCuTrongVung = Replace(cellVal, vbLf, vbCrLf)
    Else
        TimNoiDungCuTrongVung = ""
    End If
End Function

' ==============================================================================
' LUU / DOC THIET LAP MAC DINH
' ==============================================================================
Public Sub LuuCauHinhVanBan(ByVal coChu As Single, ByVal canLe As Long, _
                            ByVal dam As Boolean, ByVal nghieng As Boolean, ByVal gachChan As Boolean, _
                            ByVal thutDauDong As Boolean, ByVal coVien As Boolean, ByVal kieuShape As Boolean)
    SaveSetting REG_APP_VB, REG_SEC_VB, "CoChu", CStr(coChu)
    SaveSetting REG_APP_VB, REG_SEC_VB, "CanLe", CStr(canLe)
    SaveSetting REG_APP_VB, REG_SEC_VB, "Dam", IIf(dam, "1", "0")
    SaveSetting REG_APP_VB, REG_SEC_VB, "Nghieng", IIf(nghieng, "1", "0")
    SaveSetting REG_APP_VB, REG_SEC_VB, "GachChan", IIf(gachChan, "1", "0")
    SaveSetting REG_APP_VB, REG_SEC_VB, "ThutDauDong", IIf(thutDauDong, "1", "0")
    SaveSetting REG_APP_VB, REG_SEC_VB, "CoVien", IIf(coVien, "1", "0")
    SaveSetting REG_APP_VB, REG_SEC_VB, "KieuShape", IIf(kieuShape, "1", "0")
End Sub

Public Function DocCauHinhVanBan(ByVal keyName As String, ByVal defaultVal As String) As String
    DocCauHinhVanBan = GetSetting(REG_APP_VB, REG_SEC_VB, keyName, defaultVal)
End Function

' ==============================================================================
' KIEU 1: KHUNG VAN BAN TU CAN CHUAN (SHAPE - HO TRO CAN DEU 2 BEN & THUT DAU DONG)
' ==============================================================================
Public Sub ThucHienChenVanBan_Shape(ByVal targetRng As Range, ByVal noiDung As String, _
                                    ByVal coChu As Single, ByVal canLe As Long, _
                                    ByVal dam As Boolean, ByVal nghieng As Boolean, ByVal gachChan As Boolean, _
                                    ByVal thutDauDong As Boolean, ByVal coVien As Boolean)
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = targetRng.Worksheet

    Dim baseLeft As Double, baseTop As Double, baseW As Double, baseH As Double
    baseLeft = targetRng.Left
    baseTop = targetRng.Top
    baseW = targetRng.Width
    baseH = targetRng.Height

    ' Xoa khung van ban cu nam trung vung nay (neu sua lai)
    Dim shpOld As Shape
    For Each shpOld In ws.Shapes
        If Left(shpOld.Name, 10) = "K3_VanBan_" Then
            If shpOld.Left >= baseLeft - 8 And shpOld.Left <= baseLeft + baseW + 8 And _
               shpOld.Top >= baseTop - 8 And shpOld.Top <= baseTop + baseH + 8 Then
                shpOld.Delete
            End If
        End If
    Next shpOld

    If Len(Trim(noiDung)) = 0 Then Exit Sub

    ' Chuan hoa xuong dong
    Dim cleanTxt As String
    cleanTxt = Replace(noiDung, vbCrLf, vbCr)
    cleanTxt = Replace(cleanTxt, vbLf, vbCr)

    Dim tagId As String
    tagId = Format(Now, "hhmmss") & "_" & Int(Rnd * 900 + 100)

    Dim shp As Shape
    Set shp = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, baseLeft, baseTop, baseW, baseH)
    shp.Name = "K3_VanBan_" & tagId
    shp.Placement = xlMove

    ' Nen trong suot & vien tuy chon
    shp.Fill.Visible = msoFalse
    If coVien Then
        shp.Line.Visible = msoTrue
        shp.Line.ForeColor.RGB = RGB(0, 0, 0)
        shp.Line.Weight = 0.75
    Else
        shp.Line.Visible = msoFalse
    End If

    Dim alignMso As Long
    Select Case canLe
        Case 0: alignMso = msoAlignLeft
        Case 1: alignMso = msoAlignCenter
        Case 2: alignMso = msoAlignRight
        Case 3: alignMso = msoAlignJustify
        Case Else: alignMso = msoAlignJustify
    End Select

    With shp.TextFrame2
        .WordWrap = msoTrue
        .AutoSize = msoAutoSizeNone
        .MarginLeft = 4
        .MarginRight = 4
        .MarginTop = 2
        .MarginBottom = 2
        .VerticalAnchor = msoAnchorTop
        .TextRange.Text = cleanTxt

        With .TextRange.Font
            .Name = "Times New Roman"
            .Size = coChu
            .Bold = IIf(dam, msoTrue, msoFalse)
            .Italic = IIf(nghieng, msoTrue, msoFalse)
            .UnderlineStyle = IIf(gachChan, msoUnderlineSingleLine, msoNoUnderline)
            .Fill.ForeColor.RGB = RGB(0, 0, 0)
        End With

        ' Dinh dang tung doan van ban
        Dim pCount As Long, p As Long
        pCount = .TextRange.Paragraphs.Count
        For p = 1 To pCount
            With .TextRange.Paragraphs(p).ParagraphFormat
                .Alignment = alignMso
                .SpaceAfter = 3
                If thutDauDong And (canLe = 0 Or canLe = 3) Then
                    .FirstLineIndent = 28 ' ~1 cm chuan hanh chinh
                Else
                    .FirstLineIndent = 0
                End If
            End With
        Next p

        ' Tu dong co nhe co chu neu van ban vuot chieu cao vung khoanh de KHONG BI CAT CHU
        Dim curSize As Single
        curSize = coChu
        On Error Resume Next
        Do While .TextRange.BoundHeight > (baseH - 4) And curSize > 8
            curSize = curSize - 0.5
            .TextRange.Font.Size = curSize
        Loop
        On Error GoTo 0
    End With

    Exit Sub
ErrHandler:
    ShowMsgVB "L" & ChrW(7895) & "i ch" & ChrW(232) & "n khung v" & ChrW(259) & "n b" & ChrW(7843) & "n: " & Err.Description, vbCritical
End Sub

' ==============================================================================
' KIEU 2: O EXCEL GOP (MERGE VUNG KHOANH + TU GIAN DONG KHONG TRAN CHU)
' ==============================================================================
Public Sub ThucHienChenVanBan_Cells(ByVal targetRng As Range, ByVal noiDung As String, _
                                    ByVal coChu As Single, ByVal canLe As Long, _
                                    ByVal dam As Boolean, ByVal nghieng As Boolean, ByVal gachChan As Boolean, _
                                    ByVal thutDauDong As Boolean, ByVal coVien As Boolean)
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = targetRng.Worksheet

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    targetRng.UnMerge
    targetRng.ClearContents
    targetRng.Merge

    Dim finalTxt As String
    finalTxt = Replace(noiDung, vbCrLf, vbLf)
    finalTxt = Replace(finalTxt, vbCr, vbLf)

    If thutDauDong And (canLe = 0 Or canLe = 3) And Len(Trim(finalTxt)) > 0 Then
        Dim lines() As String, idx As Long
        lines = Split(finalTxt, vbLf)
        For idx = LBound(lines) To UBound(lines)
            If Len(Trim(lines(idx))) > 0 Then
                lines(idx) = "      " & LTrim(lines(idx))
            End If
        Next idx
        finalTxt = Join(lines, vbLf)
    End If

    Dim hAlign As Long
    Select Case canLe
        Case 0: hAlign = xlLeft
        Case 1: hAlign = xlCenter
        Case 2: hAlign = xlRight
        Case 3: hAlign = xlJustify
        Case Else: hAlign = xlLeft
    End Select

    With targetRng
        .Value = finalTxt
        .Font.Name = "Times New Roman"
        .Font.Size = coChu
        .Font.Bold = dam
        .Font.Italic = nghieng
        .Font.Underline = IIf(gachChan, xlUnderlineStyleSingle, xlUnderlineStyleNone)
        .HorizontalAlignment = hAlign
        .VerticalAlignment = xlTop
        .WrapText = True
        If coVien Then
            .BorderAround LineStyle:=xlContinuous, Weight:=xlThin, Color:=RGB(0, 0, 0)
        End If
    End With

    ' Uoc luong chieu cao can thiet de gian dong cuoi neu chu dai hon vung khoanh
    Dim totalW As Double, totalH As Double
    totalW = targetRng.Width
    totalH = targetRng.Height

    Dim estLines As Long, pArr() As String, k As Long, charsPerLine As Double
    charsPerLine = (totalW - 10) / (coChu * 0.52)
    If charsPerLine < 10 Then charsPerLine = 10
    pArr = Split(finalTxt, vbLf)
    estLines = 0
    For k = LBound(pArr) To UBound(pArr)
        If Len(pArr(k)) = 0 Then
            estLines = estLines + 1
        Else
            estLines = estLines + Int((Len(pArr(k)) - 1) / charsPerLine) + 1
        End If
    Next k

    Dim needH As Double
    needH = estLines * (coChu * 1.48) + 8
    If needH > totalH Then
        Dim lastRowIdx As Long
        lastRowIdx = targetRng.Row + targetRng.Rows.Count - 1
        ws.Rows(lastRowIdx).RowHeight = ws.Rows(lastRowIdx).RowHeight + (needH - totalH)
    End If

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ShowMsgVB "L" & ChrW(7895) & "i ch" & ChrW(232) & "n v" & ChrW(259) & "n b" & ChrW(7843) & "n v" & ChrW(224) & "o " & ChrW(244) & " Excel: " & Err.Description, vbCritical
End Sub
