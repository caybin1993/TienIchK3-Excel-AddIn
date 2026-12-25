Attribute VB_Name = "ModChenTieuDe"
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

Private Const REG_APP_TD As String = "TienIchK3_TieuDe"
Private Const REG_SEC_TD As String = "MauMacDinh"

Public gTargetHeaderRange As Range

' ==============================================================================
' RIBBON CALLBACK
' ==============================================================================
Public Sub Ribbon_ChenTieuDe(control As IRibbonControl)
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then
        ShowMsgTD "Vui l" & ChrW(242) & "ng khoanh v" & ChrW(249) & "ng " & ChrW(244) & " " & ChrW(7903) & " " & ChrW(273) & ChrW(7847) & "u b" & ChrW(7843) & "ng tr" & ChrW(432) & ChrW(7899) & "c khi b" & ChrW(7845) & "m Ch" & ChrW(232) & "n Ti" & ChrW(234) & "u " & ChrW(272) & ChrW(7873) & ".", vbExclamation
        Exit Sub
    End If

    Dim sel As Range
    Set sel = Selection
    If sel.Areas.Count > 1 Then Set sel = sel.Areas(1)

    If sel.Columns.Count < 2 Or sel.Rows.Count < 3 Then
        ShowMsgTD "V" & ChrW(249) & "ng b" & ChrW(7841) & "n ch" & ChrW(7885) & "n qu" & ChrW(225) & " nh" & ChrW(7887) & " (" & sel.Address(False, False) & ")." & vbCrLf & _
                  "H" & ChrW(227) & "y qu" & ChrW(233) & "t khoanh v" & ChrW(249) & "ng t" & ChrW(7915) & " c" & ChrW(7897) & "t " & ChrW(273) & ChrW(7847) & "u " & ChrW(273) & ChrW(7871) & "n c" & ChrW(7897) & "t cu" & ChrW(7889) & "i c" & ChrW(7911) & "a b" & ChrW(7843) & "ng (cao kho" & ChrW(7843) & "ng 4 - 6 d" & ChrW(242) & "ng) r" & ChrW(7891) & "i b" & ChrW(7845) & "m l" & ChrW(7841) & "i!", vbInformation
        Exit Sub
    End If

    Set gTargetHeaderRange = sel
    FrmChenTieuDe.Show vbModal
    Exit Sub
ErrHandler:
    ShowMsgTD "L" & ChrW(7895) & "i m" & ChrW(7903) & " h" & ChrW(7897) & "p tho" & ChrW(7841) & "i Ch" & ChrW(232) & "n Ti" & ChrW(234) & "u " & ChrW(272) & ChrW(7873) & ": " & Err.Description, vbCritical
End Sub

Public Sub ShowMsgTD(ByVal msg As String, Optional ByVal flags As Long = vbInformation)
    Dim ttl As String
    ttl = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3 - Ch" & ChrW(232) & "n Ti" & ChrW(234) & "u " & ChrW(272) & ChrW(7873)
    MessageBoxW Application.hWnd, StrPtr(msg), StrPtr(ttl), flags
End Sub

' ==============================================================================
' LUU / TAI MAU MAC DINH QUA REGISTRY
' ==============================================================================
Public Sub LuuMauTieuDe(ByVal cqCapTren As String, ByVal donVi As String, _
                        ByVal coQuocHieu As Boolean, ByVal quocHieu As String, ByVal tieuNgu As String, _
                        ByVal tieuDeChinh As String, ByVal dongPhu As String, _
                        ByVal coChuQH As Single, ByVal coChuTD As Single, ByVal kieuShape As Boolean)
    SaveSetting REG_APP_TD, REG_SEC_TD, "CQCapTren", cqCapTren
    SaveSetting REG_APP_TD, REG_SEC_TD, "DonVi", donVi
    SaveSetting REG_APP_TD, REG_SEC_TD, "CoQuocHieu", IIf(coQuocHieu, "1", "0")
    SaveSetting REG_APP_TD, REG_SEC_TD, "QuocHieu", quocHieu
    SaveSetting REG_APP_TD, REG_SEC_TD, "TieuNgu", tieuNgu
    SaveSetting REG_APP_TD, REG_SEC_TD, "TieuDeChinh", tieuDeChinh
    SaveSetting REG_APP_TD, REG_SEC_TD, "DongPhu", dongPhu
    SaveSetting REG_APP_TD, REG_SEC_TD, "CoChuQH", CStr(coChuQH)
    SaveSetting REG_APP_TD, REG_SEC_TD, "CoChuTD", CStr(coChuTD)
    SaveSetting REG_APP_TD, REG_SEC_TD, "KieuShape", IIf(kieuShape, "1", "0")
End Sub

Public Function DocMauTieuDe(ByVal keyName As String, ByVal defaultVal As String) As String
    DocMauTieuDe = GetSetting(REG_APP_TD, REG_SEC_TD, keyName, defaultVal)
End Function

' ==============================================================================
' KIEU 1: KHUNG CHUAN HANH CHINH (SHAPE CHIA TY LE 42% / 58% + GACH CHAN CHUAN)
' ==============================================================================
Public Sub ThucHienChenTieuDe_Shape(ByVal targetRng As Range, _
                                    ByVal cqCapTren As String, ByVal donVi As String, _
                                    ByVal coQuocHieu As Boolean, ByVal quocHieu As String, ByVal tieuNgu As String, _
                                    ByVal tieuDeChinh As String, ByVal dongPhu As String, _
                                    ByVal coChuQH As Single, ByVal coChuTD As Single)
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = targetRng.Worksheet

    Dim baseLeft As Double, baseTop As Double, baseW As Double, baseH As Double
    baseLeft = targetRng.Left
    baseTop = targetRng.Top
    baseW = targetRng.Width
    baseH = targetRng.Height

    ' Xoa khoi tieu de cu nam trong vung nay (neu chay lai)
    Dim shpOld As Shape
    For Each shpOld In ws.Shapes
        If Left(shpOld.Name, 10) = "K3_TieuDe_" Then
            If shpOld.Left >= baseLeft - 5 And shpOld.Left <= baseLeft + baseW + 5 And _
               shpOld.Top >= baseTop - 5 And shpOld.Top <= baseTop + baseH + 5 Then
                shpOld.Delete
            End If
        End If
    Next shpOld

    Dim createdNames() As String
    Dim nCreated As Long
    nCreated = 0
    Dim tagId As String
    tagId = Format(Now, "hhmmss") & "_" & Int(Rnd * 900 + 100)

    Dim lineH As Double
    lineH = Application.WorksheetFunction.Max(16, coChuQH * 1.48)

    Dim topBlockBottom As Double
    topBlockBottom = baseTop

    ' --- PHAN TREN: CO QUAN (TRAI 42%) & QUOC HIEU - TIEU NGU (PHAI 58%) ---
    Dim leftW As Double, rightW As Double, rightLeft As Double
    If coQuocHieu Then
        leftW = baseW * 0.42
        rightW = baseW * 0.56
        rightLeft = baseLeft + baseW - rightW
    Else
        leftW = baseW
        rightW = 0
        rightLeft = baseLeft
    End If

    ' 1. Ben trai: Co quan cap tren + Don vi truc thuoc + Gach chan chuan
    Dim curLeftTop As Double
    curLeftTop = baseTop + 1

    If Len(Trim(cqCapTren)) > 0 Then
        Dim shpCQ As Shape
        Set shpCQ = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, baseLeft + 2, curLeftTop, leftW - 4, lineH)
        shpCQ.Name = "K3_TieuDe_CQ_" & tagId
        FormatHeaderBox shpCQ, UCase(Trim(cqCapTren)), coChuQH, False, False, msoAlignCenter, lineH
        nCreated = nCreated + 1
        ReDim Preserve createdNames(1 To nCreated)
        createdNames(nCreated) = shpCQ.Name
        curLeftTop = curLeftTop + lineH - 1
    End If

    Dim leftRuleBaseW As Double
    leftRuleBaseW = 0
    If Len(Trim(donVi)) > 0 Then
        Dim shpDV As Shape
        Set shpDV = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, baseLeft + 2, curLeftTop, leftW - 4, lineH)
        shpDV.Name = "K3_TieuDe_DV_" & tagId
        FormatHeaderBox shpDV, UCase(Trim(donVi)), coChuQH, True, False, msoAlignCenter, lineH
        nCreated = nCreated + 1
        ReDim Preserve createdNames(1 To nCreated)
        createdNames(nCreated) = shpDV.Name
        On Error Resume Next
        leftRuleBaseW = shpDV.TextFrame2.TextRange.BoundWidth
        On Error GoTo ErrHandler
        curLeftTop = curLeftTop + lineH + 1
    ElseIf Len(Trim(cqCapTren)) > 0 Then
        On Error Resume Next
        leftRuleBaseW = ws.Shapes("K3_TieuDe_CQ_" & tagId).TextFrame2.TextRange.BoundWidth
        On Error GoTo ErrHandler
        curLeftTop = curLeftTop + 2
    End If

    ' Duong gach chan duoi ten don vi (dai khoang 55% do rong chu, chuan Nghi dinh 30)
    If leftRuleBaseW > 10 Then
        Dim ruleLW As Double, ruleLX As Double
        ruleLW = Application.WorksheetFunction.Min(leftW - 12, Application.WorksheetFunction.Max(36, leftRuleBaseW * 0.6))
        ruleLX = baseLeft + (leftW - ruleLW) / 2
        Dim lnLeft As Shape
        Set lnLeft = ws.Shapes.AddLine(ruleLX, curLeftTop, ruleLX + ruleLW, curLeftTop)
        lnLeft.Name = "K3_TieuDe_LnL_" & tagId
        lnLeft.Line.ForeColor.RGB = RGB(0, 0, 0)
        lnLeft.Line.Weight = 0.75
        lnLeft.Placement = xlMove
        nCreated = nCreated + 1
        ReDim Preserve createdNames(1 To nCreated)
        createdNames(nCreated) = lnLeft.Name
        curLeftTop = curLeftTop + 5
    End If

    If curLeftTop > topBlockBottom Then topBlockBottom = curLeftTop

    ' 2. Ben phai: Quoc hieu + Tieu ngu + Gach chan chuan
    If coQuocHieu And (Len(Trim(quocHieu)) > 0 Or Len(Trim(tieuNgu)) > 0) Then
        Dim curRightTop As Double
        curRightTop = baseTop + 1

        If Len(Trim(quocHieu)) > 0 Then
            Dim shpQH As Shape
            Set shpQH = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, rightLeft + 2, curRightTop, rightW - 4, lineH)
            shpQH.Name = "K3_TieuDe_QH_" & tagId
            FormatHeaderBox shpQH, UCase(Trim(quocHieu)), coChuQH, True, False, msoAlignCenter, lineH
            nCreated = nCreated + 1
            ReDim Preserve createdNames(1 To nCreated)
            createdNames(nCreated) = shpQH.Name
            curRightTop = curRightTop + lineH - 1
        End If

        Dim rightRuleBaseW As Double
        rightRuleBaseW = 0
        If Len(Trim(tieuNgu)) > 0 Then
            Dim shpTN As Shape
            Set shpTN = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, rightLeft + 2, curRightTop, rightW - 4, lineH + 1)
            shpTN.Name = "K3_TieuDe_TN_" & tagId
            FormatHeaderBox shpTN, Trim(tieuNgu), coChuQH + 0.5, True, False, msoAlignCenter, lineH + 1
            nCreated = nCreated + 1
            ReDim Preserve createdNames(1 To nCreated)
            createdNames(nCreated) = shpTN.Name
            On Error Resume Next
            rightRuleBaseW = shpTN.TextFrame2.TextRange.BoundWidth
            On Error GoTo ErrHandler
            curRightTop = curRightTop + lineH + 2
        End If

        ' Duong gach chan duoi Tieu ngu (dai bang 98% do rong dong Doc lap - Tu do - Hanh phuc)
        If rightRuleBaseW > 10 Then
            Dim ruleRW As Double, ruleRX As Double
            ruleRW = Application.WorksheetFunction.Min(rightW - 10, rightRuleBaseW * 0.98)
            ruleRX = rightLeft + (rightW - ruleRW) / 2
            Dim lnRight As Shape
            Set lnRight = ws.Shapes.AddLine(ruleRX, curRightTop, ruleRX + ruleRW, curRightTop)
            lnRight.Name = "K3_TieuDe_LnR_" & tagId
            lnRight.Line.ForeColor.RGB = RGB(0, 0, 0)
            lnRight.Line.Weight = 0.75
            lnRight.Placement = xlMove
            nCreated = nCreated + 1
            ReDim Preserve createdNames(1 To nCreated)
            createdNames(nCreated) = lnRight.Name
            curRightTop = curRightTop + 5
        End If

        If curRightTop > topBlockBottom Then topBlockBottom = curRightTop
    End If

    ' --- PHAN DUOI: TIEU DE CHINH + DONG PHU (CAN GIUA 100% VUNG KHOANH) ---
    Dim remainH As Double
    remainH = (baseTop + baseH) - topBlockBottom
    If remainH < 24 Then remainH = 24

    Dim hasSub As Boolean
    hasSub = (Len(Trim(dongPhu)) > 0)

    Dim titleTop As Double, titleH As Double, subH As Double
    If hasSub Then
        subH = Application.WorksheetFunction.Max(16, (coChuTD - 2) * 1.45)
        titleH = remainH - subH - 4
        If titleH < 20 Then titleH = 20
        titleTop = topBlockBottom + 3
    Else
        titleH = Application.WorksheetFunction.Min(remainH - 2, Application.WorksheetFunction.Max(22, coChuTD * 2.1))
        If titleH < 20 Then titleH = 20
        titleTop = topBlockBottom + Application.WorksheetFunction.Max(3, (remainH - titleH) / 2)
    End If

    If Len(Trim(tieuDeChinh)) > 0 Then
        Dim shpTD As Shape
        Set shpTD = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, baseLeft + 4, titleTop, baseW - 8, titleH)
        shpTD.Name = "K3_TieuDe_Main_" & tagId
        FormatHeaderBox shpTD, UCase(Trim(tieuDeChinh)), coChuTD, True, False, msoAlignCenter, titleH
        nCreated = nCreated + 1
        ReDim Preserve createdNames(1 To nCreated)
        createdNames(nCreated) = shpTD.Name
    End If

    If hasSub Then
        Dim subTop As Double
        subTop = titleTop + titleH + 1
        Dim shpSub As Shape
        Set shpSub = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, baseLeft + 4, subTop, baseW - 8, subH)
        shpSub.Name = "K3_TieuDe_Sub_" & tagId
        FormatHeaderBox shpSub, Trim(dongPhu), Application.WorksheetFunction.Max(10, coChuTD - 2), False, True, msoAlignCenter, subH
        nCreated = nCreated + 1
        ReDim Preserve createdNames(1 To nCreated)
        createdNames(nCreated) = shpSub.Name
    End If

    ' Nhom tat ca thanh 1 Group de de di chuyen / xoa
    If nCreated >= 2 Then
        Dim grp As Shape
        Set grp = ws.Shapes.Range(createdNames).Group
        grp.Name = "K3_TieuDe_Grp_" & tagId
        grp.Placement = xlMove
    ElseIf nCreated = 1 Then
        ws.Shapes(createdNames(1)).Placement = xlMove
    End If

    Exit Sub
ErrHandler:
    ShowMsgTD "L" & ChrW(7895) & "i ch" & ChrW(232) & "n khung ti" & ChrW(234) & "u " & ChrW(273) & ChrW(7873) & ": " & Err.Description, vbCritical
End Sub

Private Sub FormatHeaderBox(ByVal shp As Shape, ByVal txt As String, ByVal fontSize As Single, _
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
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = txt
        .TextRange.ParagraphFormat.Alignment = alignMode
        With .TextRange.Font
            .Name = "Times New Roman"
            .Size = fontSize
            .Bold = IIf(isBold, msoTrue, msoFalse)
            .Italic = IIf(isItalic, msoTrue, msoFalse)
            .Fill.ForeColor.RGB = RGB(0, 0, 0)
        End With

        ' Tu dong co nhe co chu neu chu van tran khung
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
' KIEU 2: O EXCEL GOP THONG MINH THEO TY LE 42% / 58% DO RONG THUC
' ==============================================================================
Public Sub ThucHienChenTieuDe_Cells(ByVal targetRng As Range, _
                                    ByVal cqCapTren As String, ByVal donVi As String, _
                                    ByVal coQuocHieu As Boolean, ByVal quocHieu As String, ByVal tieuNgu As String, _
                                    ByVal tieuDeChinh As String, ByVal dongPhu As String, _
                                    ByVal coChuQH As Single, ByVal coChuTD As Single)
    On Error GoTo ErrHandler
    Dim ws As Worksheet
    Set ws = targetRng.Worksheet

    Dim nCols As Long, nRows As Long
    nCols = targetRng.Columns.Count
    nRows = targetRng.Rows.Count

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    targetRng.UnMerge
    targetRng.ClearContents

    ' Tim cot chia gan ty le 42% / 58% nhat theo do rong thuc (points)
    Dim cumW() As Double, c As Long
    ReDim cumW(0 To nCols)
    cumW(0) = 0
    For c = 1 To nCols
        cumW(c) = cumW(c - 1) + targetRng.Columns(c).Width
    Next c

    Dim splitCol As Long
    If coQuocHieu And nCols >= 2 Then
        Dim targetSplit As Double, bestDiff As Double, diff As Double
        targetSplit = cumW(nCols) * 0.42
        splitCol = 1
        bestDiff = 1E+30
        For c = 1 To nCols - 1
            diff = Abs(cumW(c) - targetSplit)
            If diff < bestDiff Then
                bestDiff = diff
                splitCol = c
            End If
        Next c
    Else
        splitCol = nCols
    End If

    Dim r0 As Long, c0 As Long
    r0 = targetRng.Row
    c0 = targetRng.Column

    ' Dong 1: Co quan cap tren (trai) & Quoc hieu (phai)
    Dim rCQ As Range, rDV As Range, rQH As Range, rTN As Range
    Set rCQ = ws.Range(ws.Cells(r0, c0), ws.Cells(r0, c0 + splitCol - 1))
    rCQ.Merge
    rCQ.Value = UCase(Trim(cqCapTren))
    StyleHeaderCell rCQ, coChuQH, False, False

    Set rDV = ws.Range(ws.Cells(r0 + 1, c0), ws.Cells(r0 + 1, c0 + splitCol - 1))
    rDV.Merge
    rDV.Value = UCase(Trim(donVi))
    StyleHeaderCell rDV, coChuQH, True, False

    If coQuocHieu And splitCol < nCols Then
        Set rQH = ws.Range(ws.Cells(r0, c0 + splitCol), ws.Cells(r0, c0 + nCols - 1))
        rQH.Merge
        rQH.Value = UCase(Trim(quocHieu))
        StyleHeaderCell rQH, coChuQH, True, False

        Set rTN = ws.Range(ws.Cells(r0 + 1, c0 + splitCol), ws.Cells(r0 + 1, c0 + nCols - 1))
        rTN.Merge
        rTN.Value = Trim(tieuNgu)
        StyleHeaderCell rTN, coChuQH + 0.5, True, False
    End If

    ' Dong gach chan (neu du >= 4 dong thi dung dong r0+2 lam dong ke ngan cach)
    Dim rowTitle As Long
    If nRows >= 4 Then
        Dim rLineL As Range, rLineR As Range
        Set rLineL = ws.Range(ws.Cells(r0 + 2, c0), ws.Cells(r0 + 2, c0 + splitCol - 1))
        rLineL.Merge
        rLineL.Value = "____________"
        StyleHeaderCell rLineL, 9, False, False
        rLineL.VerticalAlignment = xlTop

        If coQuocHieu And splitCol < nCols Then
            Set rLineR = ws.Range(ws.Cells(r0 + 2, c0 + splitCol), ws.Cells(r0 + 2, c0 + nCols - 1))
            rLineR.Merge
            rLineR.Value = "_______________________"
            StyleHeaderCell rLineR, 9, False, False
            rLineR.VerticalAlignment = xlTop
        End If
        rowTitle = r0 + 3
    Else
        rowTitle = r0 + 2
    End If

    ' Tieu de chinh
    Dim rMain As Range
    Set rMain = ws.Range(ws.Cells(rowTitle, c0), ws.Cells(rowTitle, c0 + nCols - 1))
    rMain.Merge
    rMain.Value = UCase(Trim(tieuDeChinh))
    StyleHeaderCell rMain, coChuTD, True, False
    If ws.Rows(rowTitle).RowHeight < coChuTD * 1.65 Then ws.Rows(rowTitle).RowHeight = coChuTD * 1.65

    ' Dong phu (neu co va con dong trong vung khoanh)
    If Len(Trim(dongPhu)) > 0 And (rowTitle + 1) <= (r0 + nRows - 1) Then
        Dim rSub As Range
        Set rSub = ws.Range(ws.Cells(rowTitle + 1, c0), ws.Cells(rowTitle + 1, c0 + nCols - 1))
        rSub.Merge
        rSub.Value = Trim(dongPhu)
        StyleHeaderCell rSub, Application.WorksheetFunction.Max(10, coChuTD - 2), False, True
    End If

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub
ErrHandler:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    ShowMsgTD "L" & ChrW(7895) & "i ch" & ChrW(232) & "n ti" & ChrW(234) & "u " & ChrW(273) & ChrW(7873) & " v" & ChrW(224) & "o " & ChrW(244) & " Excel: " & Err.Description, vbCritical
End Sub

Private Sub StyleHeaderCell(ByVal rng As Range, ByVal fontSize As Single, ByVal isBold As Boolean, ByVal isItalic As Boolean)
    With rng
        .Font.Name = "Times New Roman"
        .Font.Size = fontSize
        .Font.Bold = isBold
        .Font.Italic = isItalic
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
End Sub
