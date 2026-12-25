Attribute VB_Name = "ModChenChuKy"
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

Private Const REG_APP As String = "TienIchK3_ChuKy"
Private Const REG_SEC As String = "MauMacDinh"

Public gTargetSignatureRange As Range

' ==============================================================================
' RIBBON CALLBACK
' ==============================================================================
Public Sub Ribbon_ChenChuKy(control As IRibbonControl)
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then
        ShowMsgU "Vui l" & ChrW(242) & "ng khoanh v" & ChrW(249) & "ng " & ChrW(244) & " " & ChrW(7903) & " cu" & ChrW(7889) & "i b" & ChrW(7843) & "ng tr" & ChrW(432) & ChrW(7899) & "c khi b" & ChrW(7845) & "m Ch" & ChrW(232) & "n Ch" & ChrW(7919) & " K" & ChrW(253) & ".", vbExclamation
        Exit Sub
    End If

    Dim sel As Range
    Set sel = Selection
    If sel.Areas.Count > 1 Then Set sel = sel.Areas(1)

    If sel.Columns.Count < 2 Or sel.Rows.Count < 2 Then
        ShowMsgU "V" & ChrW(249) & "ng b" & ChrW(7841) & "n ch" & ChrW(7885) & "n qu" & ChrW(225) & " nh" & ChrW(7887) & " (" & sel.Address(False, False) & ")." & vbCrLf & _
                 "H" & ChrW(227) & "y qu" & ChrW(233) & "t khoanh v" & ChrW(249) & "ng t" & ChrW(7915) & " c" & ChrW(7897) & "t " & ChrW(273) & ChrW(7847) & "u " & ChrW(273) & ChrW(7871) & "n c" & ChrW(7897) & "t cu" & ChrW(7889) & "i c" & ChrW(7911) & "a b" & ChrW(7843) & "ng (cao kho" & ChrW(7843) & "ng 5 - 7 d" & ChrW(242) & "ng) r" & ChrW(7891) & "i b" & ChrW(7845) & "m l" & ChrW(7841) & "i!", vbInformation
        Exit Sub
    End If

    Set gTargetSignatureRange = sel
    FrmChenChuKy.Show vbModal
    Exit Sub
ErrHandler:
    ShowMsgU "L" & ChrW(7895) & "i m" & ChrW(7903) & " h" & ChrW(7897) & "p tho" & ChrW(7841) & "i Ch" & ChrW(232) & "n Ch" & ChrW(7919) & " K" & ChrW(253) & ": " & Err.Description, vbCritical
End Sub

Public Sub ShowMsgU(ByVal msg As String, Optional ByVal flags As Long = vbInformation)
    Dim ttl As String
    ttl = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3 - Ch" & ChrW(232) & "n Ch" & ChrW(7919) & " K" & ChrW(253)
    MessageBoxW Application.hWnd, StrPtr(msg), StrPtr(ttl), flags
End Sub

' ==============================================================================
' LUU / TAI MAU MAC DINH QUA REGISTRY
' ==============================================================================
Public Sub LuuMauChuKy(ByVal soNguoi As Long, ByVal coNgay As Boolean, ByVal diaDanh As String, _
                       ByVal kieuShape As Boolean, ByVal coChu As Single, _
                       ByRef chucVu() As String, ByRef hoTen() As String)
    Dim i As Long
    SaveSetting REG_APP, REG_SEC, "SoNguoi", CStr(soNguoi)
    SaveSetting REG_APP, REG_SEC, "CoNgay", IIf(coNgay, "1", "0")
    SaveSetting REG_APP, REG_SEC, "DiaDanh", diaDanh
    SaveSetting REG_APP, REG_SEC, "KieuShape", IIf(kieuShape, "1", "0")
    SaveSetting REG_APP, REG_SEC, "CoChu", CStr(coChu)
    For i = 1 To 5
        SaveSetting REG_APP, REG_SEC, "CV_" & i, chucVu(i)
        SaveSetting REG_APP, REG_SEC, "HT_" & i, hoTen(i)
    Next i
End Sub

Public Function DocMauChuKy(ByVal keyName As String, ByVal defaultVal As String) As String
    DocMauChuKy = GetSetting(REG_APP, REG_SEC, keyName, defaultVal)
End Function

Public Function TaoChuoiNgayHomNay(ByVal diaDanh As String) As String
    Dim d As String, m As String, y As String
    d = Format(Date, "dd")
    m = Format(Date, "mm")
    y = Format(Date, "yyyy")
    If Len(Trim(diaDanh)) = 0 Then
        diaDanh = "Qu" & ChrW(7843) & "ng Ninh"
    End If
    TaoChuoiNgayHomNay = Trim(diaDanh) & ", ng" & ChrW(224) & "y " & d & " th" & ChrW(225) & "ng " & m & " n" & ChrW(259) & "m " & y
End Function

' ==============================================================================
' CHEN KHOI CHU KY: KIEU 1 - KHUNG SHAPE CHIA DEU TUYET DOI (KHUYEN DUNG)
' ==============================================================================
Public Sub ThucHienChenChuKy_Shape(ByVal targetRng As Range, ByVal soNguoi As Long, _
                                   ByVal coNgay As Boolean, ByVal chuoiNgay As String, _
                                   ByVal coChu As Single, _
                                   ByRef chucVu() As String, ByRef hoTen() As String)
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = targetRng.Worksheet

    Dim baseLeft As Double, baseTop As Double, baseW As Double, baseH As Double
    baseLeft = targetRng.Left
    baseTop = targetRng.Top
    baseW = targetRng.Width
    baseH = targetRng.Height

    ' Xoa cac shape chu ky cu nam trung trong vung nay (neu chay lai)
    Dim shpOld As Shape
    For Each shpOld In ws.Shapes
        If Left(shpOld.Name, 9) = "K3_ChuKy_" Then
            If shpOld.Left >= baseLeft - 5 And shpOld.Left <= baseLeft + baseW + 5 And _
               shpOld.Top >= baseTop - 5 And shpOld.Top <= baseTop + baseH + 5 Then
                shpOld.Delete
            End If
        End If
    Next shpOld

    Dim slotW As Double
    slotW = baseW / soNguoi

    Dim yOffset As Double
    yOffset = 0

    Dim createdNames() As String
    Dim nCreated As Long
    nCreated = 0

    Dim tagId As String
    tagId = Format(Now, "hhmmss") & "_" & Int(Rnd * 900 + 100)

    ' 1. Dong Dia danh, ngay thang (neu bat)
    If coNgay And Len(Trim(chuoiNgay)) > 0 Then
        Dim dateH As Double, dateW As Double, dateLeft As Double
        dateH = Application.WorksheetFunction.Max(18, coChu * 1.65)
        dateW = slotW * 1.45
        If dateW > baseW Then dateW = baseW
        ' Can giua phia tren nguoi ky cuoi cung, nhung khong vuot qua mep phai baseLeft + baseW
        dateLeft = baseLeft + baseW - dateW
        If soNguoi = 1 Then dateLeft = baseLeft

        Dim shpDate As Shape
        Set shpDate = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, dateLeft, baseTop, dateW, dateH)
        shpDate.Name = "K3_ChuKy_Ngay_" & tagId
        FormatSignatureBox shpDate, Trim(chuoiNgay), coChu, False, True, msoAlignCenter, dateH
        nCreated = nCreated + 1
        ReDim Preserve createdNames(1 To nCreated)
        createdNames(nCreated) = shpDate.Name

        yOffset = dateH + 2
    End If

    ' 2. Tinh chieu cao cho khoi Chuc vu (tren) va Ho ten (duoi)
    Dim remainH As Double
    remainH = baseH - yOffset
    If remainH < 45 Then remainH = 45

    Dim titleH As Double, nameH As Double
    titleH = Application.WorksheetFunction.Min(remainH * 0.42, Application.WorksheetFunction.Max(26, coChu * 2.6))
    nameH = Application.WorksheetFunction.Min(remainH * 0.35, Application.WorksheetFunction.Max(22, coChu * 2.1))
    Dim nameTop As Double
    nameTop = baseTop + baseH - nameH
    If nameTop < baseTop + yOffset + titleH + 4 Then
        nameTop = baseTop + yOffset + titleH + 4
    End If

    ' 3. Tao tung cap Chuc vu + Ho ten chia deu tuyet doi
    Dim i As Long, boxLeft As Double, boxW As Double
    Dim padX As Double
    padX = 3 ' Le 3pt moi ben de 2 cot canh nhau khong bao gio dinh chu
    If slotW < 40 Then padX = 1

    For i = 1 To soNguoi
        boxLeft = baseLeft + (i - 1) * slotW + padX
        boxW = slotW - (padX * 2)
        If boxW < 10 Then boxW = slotW

        ' Chuc vu (IN HOA, Dam)
        If Len(Trim(chucVu(i))) > 0 Then
            Dim shpCV As Shape
            Set shpCV = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, boxLeft, baseTop + yOffset, boxW, titleH)
            shpCV.Name = "K3_ChuKy_CV" & i & "_" & tagId
            FormatSignatureBox shpCV, UCase(Trim(chucVu(i))), coChu, True, False, msoAlignCenter, titleH
            nCreated = nCreated + 1
            ReDim Preserve createdNames(1 To nCreated)
            createdNames(nCreated) = shpCV.Name
        End If

        ' Ho ten (Dam)
        If Len(Trim(hoTen(i))) > 0 Then
            Dim shpHT As Shape
            Set shpHT = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, boxLeft, nameTop, boxW, nameH)
            shpHT.Name = "K3_ChuKy_HT" & i & "_" & tagId
            FormatSignatureBox shpHT, Trim(hoTen(i)), coChu, True, False, msoAlignCenter, nameH
            nCreated = nCreated + 1
            ReDim Preserve createdNames(1 To nCreated)
            createdNames(nCreated) = shpHT.Name
        End If
    Next i

    ' 4. Nhom thanh 1 khoi thong nhat de de di chuyen / xoa
    If nCreated >= 2 Then
        Dim grp As Shape
        Set grp = ws.Shapes.Range(createdNames).Group
        grp.Name = "K3_ChuKy_Grp_" & tagId
        grp.Placement = xlMove
    ElseIf nCreated = 1 Then
        ws.Shapes(createdNames(1)).Placement = xlMove
    End If

    Exit Sub
ErrHandler:
    ShowMsgU "L" & ChrW(7895) & "i ch" & ChrW(232) & "n khung ch" & ChrW(7919) & " k" & ChrW(253) & ": " & Err.Description, vbCritical
End Sub

Private Sub FormatSignatureBox(ByVal shp As Shape, ByVal txt As String, ByVal fontSize As Single, _
                               ByVal isBold As Boolean, ByVal isItalic As Boolean, _
                               ByVal alignMode As Long, ByVal maxH As Double)
    shp.Fill.Visible = msoFalse
    shp.Line.Visible = msoFalse
    shp.Placement = xlMove

    With shp.TextFrame2
        .WordWrap = msoTrue
        .AutoSize = msoAutoSizeNone
        .MarginLeft = 1
        .MarginRight = 1
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorTop
        .TextRange.Text = txt
        .TextRange.ParagraphFormat.Alignment = alignMode
        With .TextRange.Font
            .Name = "Times New Roman"
            .Size = fontSize
            .Bold = IIf(isBold, msoTrue, msoFalse)
            .Italic = IIf(isItalic, msoTrue, msoFalse)
            .Fill.ForeColor.RGB = RGB(0, 0, 0)
        End With

        ' Tu dong co nhe co chu neu chu van tran chieu cao hoac chieu rong khung
        Dim curSize As Single
        curSize = fontSize
        On Error Resume Next
        Do While (.TextRange.BoundHeight > maxH + 1 Or .TextRange.BoundWidth > shp.Width + 1) And curSize > 7.5
            curSize = curSize - 0.5
            .TextRange.Font.Size = curSize
        Loop
        On Error GoTo 0
    End With
End Sub

' ==============================================================================
' CHEN KHOI CHU KY: KIEU 2 - O EXCEL GOP THONG MINH THEO DO RONG THUC (POINTS)
' ==============================================================================
Public Sub ThucHienChenChuKy_Cells(ByVal targetRng As Range, ByVal soNguoi As Long, _
                                   ByVal coNgay As Boolean, ByVal chuoiNgay As String, _
                                   ByVal coChu As Single, _
                                   ByRef chucVu() As String, ByRef hoTen() As String)
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = targetRng.Worksheet

    Dim nCols As Long, nRows As Long
    nCols = targetRng.Columns.Count
    nRows = targetRng.Rows.Count

    If nCols < soNguoi Then
        ShowMsgU "V" & ChrW(249) & "ng khoanh ch" & ChrW(7881) & " c" & ChrW(243) & " " & nCols & " c" & ChrW(7897) & "t, kh" & ChrW(244) & "ng " & ChrW(273) & ChrW(7911) & " g" & ChrW(7897) & "p " & ChrW(244) & " cho " & soNguoi & " ng" & ChrW(432) & ChrW(7901) & "i k" & ChrW(253) & "." & vbCrLf & _
                 "H" & ChrW(227) & "y ch" & ChrW(7885) & "n ki" & ChrW(7875) & "u 'Khung chia " & ChrW(273) & ChrW(7873) & "u tuy" & ChrW(7879) & "t " & ChrW(273) & ChrW(7889) & "i (Shape)' ho" & ChrW(7863) & "c khoanh th" & ChrW(234) & "m c" & ChrW(7897) & "t!", vbExclamation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' Bo merge cu va xoa noi dung trong vung khoanh
    targetRng.UnMerge
    targetRng.ClearContents

    ' Chia nCols cot thanh soNguoi nhom theo TONG BE RONG THUC (points) gan bang nhau nhat
    Dim colStart() As Long, colEnd() As Long
    ReDim colStart(1 To soNguoi)
    ReDim colEnd(1 To soNguoi)

    Dim cumW() As Double
    ReDim cumW(0 To nCols)
    cumW(0) = 0
    Dim c As Long
    For c = 1 To nCols
        cumW(c) = cumW(c - 1) + targetRng.Columns(c).Width
    Next c

    Dim totalW As Double
    totalW = cumW(nCols)

    Dim i As Long, prevEnd As Long, targetEdge As Double, bestC As Long, bestDiff As Double, diff As Double
    prevEnd = 0
    For i = 1 To soNguoi
        colStart(i) = prevEnd + 1
        If i = soNguoi Then
            colEnd(i) = nCols
        Else
            targetEdge = totalW * (i / soNguoi)
            bestC = colStart(i)
            bestDiff = 1E+30
            ' Dam bao con it nhat (soNguoi - i) cot cho cac nhom sau
            For c = colStart(i) To nCols - (soNguoi - i)
                diff = Abs(cumW(c) - targetEdge)
                If diff < bestDiff Then
                    bestDiff = diff
                    bestC = c
                End If
            Next c
            colEnd(i) = bestC
        End If
        prevEnd = colEnd(i)
    Next i

    Dim firstRow As Long, firstCol As Long
    firstRow = targetRng.Row
    firstCol = targetRng.Column

    Dim rowDate As Long, rowTitle As Long, rowName As Long
    If coNgay And Len(Trim(chuoiNgay)) > 0 And nRows >= 3 Then
        rowDate = firstRow
        rowTitle = firstRow + 1
        rowName = firstRow + nRows - 1
    Else
        rowDate = 0
        rowTitle = firstRow
        rowName = firstRow + nRows - 1
    End If

    ' 1. Dong Dia danh, ngay thang
    If rowDate > 0 Then
        Dim dateStartCol As Long
        dateStartCol = colStart(soNguoi)
        ' Neu nhom cuoi hoi hep, mo rong them sang nhom ke truoc neu co
        If soNguoi >= 2 And (cumW(colEnd(soNguoi)) - cumW(colStart(soNguoi) - 1)) < 170 Then
            dateStartCol = colStart(soNguoi - 1)
        End If
        Dim rngDate As Range
        Set rngDate = ws.Range(ws.Cells(rowDate, firstCol + dateStartCol - 1), ws.Cells(rowDate, firstCol + nCols - 1))
        rngDate.Merge
        rngDate.Value = Trim(chuoiNgay)
        With rngDate
            .Font.Name = "Times New Roman"
            .Font.Size = coChu
            .Font.Italic = True
            .Font.Bold = False
            .HorizontalAlignment = IIf(dateStartCol = colStart(soNguoi), xlCenter, xlRight)
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
    End If

    ' 2. Dong Chuc vu & Dong Ho ten
    Dim rCV As Range, rHT As Range
    Dim maxTitleLines As Long, maxNameLines As Long
    maxTitleLines = 1
    maxNameLines = 1

    For i = 1 To soNguoi
        Dim grpW As Double
        grpW = cumW(colEnd(i)) - cumW(colStart(i) - 1)

        ' Chuc vu
        Set rCV = ws.Range(ws.Cells(rowTitle, firstCol + colStart(i) - 1), ws.Cells(rowTitle, firstCol + colEnd(i) - 1))
        rCV.Merge
        rCV.Value = UCase(Trim(chucVu(i)))
        With rCV
            .Font.Name = "Times New Roman"
            .Font.Size = coChu
            .Font.Bold = True
            .Font.Italic = False
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
        Dim estLines As Long
        estLines = EstimateLines(UCase(Trim(chucVu(i))), grpW, coChu * 0.62)
        If estLines > maxTitleLines Then maxTitleLines = estLines

        ' Ho ten
        Set rHT = ws.Range(ws.Cells(rowName, firstCol + colStart(i) - 1), ws.Cells(rowName, firstCol + colEnd(i) - 1))
        rHT.Merge
        rHT.Value = Trim(hoTen(i))
        With rHT
            .Font.Name = "Times New Roman"
            .Font.Size = coChu
            .Font.Bold = True
            .Font.Italic = False
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
        End With
        estLines = EstimateLines(Trim(hoTen(i)), grpW, coChu * 0.54)
        If estLines > maxNameLines Then maxNameLines = estLines
    Next i

    ' Tu dong gian chieu cao dong Chuc vu & Ho ten de khong bao gio bi cat chu
    Dim needTitleH As Double, needNameH As Double
    needTitleH = maxTitleLines * (coChu * 1.45) + 4
    needNameH = maxNameLines * (coChu * 1.45) + 4
    If ws.Rows(rowTitle).RowHeight < needTitleH Then ws.Rows(rowTitle).RowHeight = needTitleH
    If ws.Rows(rowName).RowHeight < needNameH Then ws.Rows(rowName).RowHeight = needNameH

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ShowMsgU "L" & ChrW(7895) & "i ch" & ChrW(232) & "n ch" & ChrW(7919) & " k" & ChrW(253) & " v" & ChrW(224) & "o " & ChrW(244) & " Excel: " & Err.Description, vbCritical
End Sub

Private Function EstimateLines(ByVal txt As String, ByVal widthPts As Double, ByVal avgCharPt As Double) As Long
    If Len(txt) = 0 Or widthPts <= 0 Then
        EstimateLines = 1
        Exit Function
    End If
    Dim charsPerLine As Double
    charsPerLine = (widthPts - 6) / avgCharPt
    If charsPerLine < 5 Then charsPerLine = 5
    EstimateLines = Int((Len(txt) - 1) / charsPerLine) + 1
    If EstimateLines < 1 Then EstimateLines = 1
    If EstimateLines > 4 Then EstimateLines = 4
End Function
