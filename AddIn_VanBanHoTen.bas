Attribute VB_Name = "ModVanBanHoTen"
Option Explicit

' ==============================================================================
' MODULE: VAN BAN & HO TEN TIENG VIET (TICH HOP TRONG ADD-IN XEP LOAI PN)
' Gom: Hoan Tac, Tach Ho Ten, Ghep Ho Ten, Sap Xep VN, Doi Kieu Chu,
'      Chuyen Ma Font (Unicode <-> TCVN3 <-> VNI), Xoa Dau VN, Lam Sach Chu
' ==============================================================================

' Bo nho dem cho chuc nang Hoan Tac (Undo)
Private gUndoBookName As String
Private gUndoSheetName As String
Private gUndoAddr As String
Private gUndoValues As Variant
Private gUndoFonts As Variant
Private gHasUndo As Boolean

' ==============================================================================
' RIBBON CALLBACKS
' ==============================================================================
Public Sub Ribbon_HoanTac(control As IRibbonControl)
    Call HoanTacVanBan
End Sub

Public Sub Ribbon_TachHoTen(control As IRibbonControl)
    Call TachHoTen
End Sub

Public Sub Ribbon_TachHoTenNamSinh2(control As IRibbonControl)
    Call TachFullHoTenVaNamSinh
End Sub

Public Sub Ribbon_TachHoTenNamSinh(control As IRibbonControl)
    Call TachHoTenVaNamSinh
End Sub

Public Sub Ribbon_GhepHoTen(control As IRibbonControl)
    Call GhepHoTen
End Sub

Public Sub Ribbon_SapXepVN(control As IRibbonControl)
    Call SapXepVN
End Sub

Public Sub Ribbon_ChuHoa(control As IRibbonControl)
    Call DoiKieuChu(1)
End Sub

Public Sub Ribbon_ChuThuong(control As IRibbonControl)
    Call DoiKieuChu(2)
End Sub

Public Sub Ribbon_HoaDauTu(control As IRibbonControl)
    Call DoiKieuChu(3)
End Sub

Public Sub Ribbon_HoaDauCau(control As IRibbonControl)
    Call DoiKieuChu(4)
End Sub

Public Sub Ribbon_TCVN3ToUni(control As IRibbonControl)
    Call ChuyenMaFont(1)
End Sub

Public Sub Ribbon_VNIToUni(control As IRibbonControl)
    Call ChuyenMaFont(2)
End Sub

Public Sub Ribbon_UniToTCVN3(control As IRibbonControl)
    Call ChuyenMaFont(3)
End Sub

Public Sub Ribbon_UniToVNI(control As IRibbonControl)
    Call ChuyenMaFont(4)
End Sub

Public Sub Ribbon_XoaDauVN(control As IRibbonControl)
    Call XoaDauVN
End Sub

Public Sub Ribbon_LamSachChu(control As IRibbonControl)
    Call LamSachChu
End Sub

Public Sub Ribbon_LamSachToanBo(control As IRibbonControl)
    Call LamSachChuVaDinhDang
End Sub

Public Sub Ribbon_DinhDangSo(control As IRibbonControl)
    Call DinhDangSoVN
End Sub

Public Sub Ribbon_DanhSTT(control As IRibbonControl)
    Call DanhSTT
End Sub

Public Sub Ribbon_SaoChepTinhThanh(control As IRibbonControl)
    Call SaoChepTinhThanh
End Sub

Public Sub Ribbon_DienSTTNgangDoc(control As IRibbonControl)
    Call DienSTTNgangDoc
End Sub

Public Sub Ribbon_DienThuTuDong(control As IRibbonControl)
    Call DienThuTuDong
End Sub

Public Sub Ribbon_DienOTrongTuyChon(control As IRibbonControl)
    Call DienOTrongTuyChon
End Sub

Public Sub Ribbon_DanhDauOTrong(control As IRibbonControl)
    Call DanhDauOTrong
End Sub

' ==============================================================================
' HAM HO TRO: LUU TRANG THAI DE HOAN TAC (UNDO)
' ==============================================================================
Private Sub SaveUndoState(ByVal rng As Range, Optional ByVal saveFont As Boolean = False)
    Dim r As Long, c As Long, rowsCnt As Long, colsCnt As Long
    Dim fArr() As String
    On Error GoTo ErrHandler
    gUndoBookName = rng.Worksheet.Parent.Name
    gUndoSheetName = rng.Worksheet.Name
    gUndoAddr = rng.Address
    If rng.Cells.CountLarge = 1 Then
        ReDim gUndoValues(1 To 1, 1 To 1)
        gUndoValues(1, 1) = rng.Formula
    Else
        gUndoValues = rng.Formula
    End If

    If saveFont Then
        rowsCnt = rng.Rows.Count
        colsCnt = rng.Columns.Count
        ReDim fArr(1 To rowsCnt, 1 To colsCnt)
        For r = 1 To rowsCnt
            For c = 1 To colsCnt
                On Error Resume Next
                fArr(r, c) = CStr(rng.Cells(r, c).Font.Name)
                On Error GoTo ErrHandler
            Next c
        Next r
        gUndoFonts = fArr
    Else
        gUndoFonts = Empty
    End If

    gHasUndo = True
    Exit Sub
ErrHandler:
    gHasUndo = False
End Sub

Private Sub RegisterNativeUndo()
    On Error Resume Next
    Application.OnUndo "Hoan tac Van Ban Ho Ten", "'" & ThisWorkbook.Name & "'!HoanTacVanBan"
    On Error GoTo 0
End Sub

Public Sub HoanTacVanBan()
    Dim wb As Workbook, ws As Worksheet, rng As Range
    Dim r As Long, c As Long
    If Not gHasUndo Then
        MsgBox "Chua co thao tac van ban nao gan day de hoan tac!", vbInformation, "Hoan Tac"
        Exit Sub
    End If

    On Error Resume Next
    Set wb = Workbooks(gUndoBookName)
    If Not wb Is Nothing Then Set ws = wb.Sheets(gUndoSheetName)
    If Not ws Is Nothing Then Set rng = ws.Range(gUndoAddr)
    On Error GoTo 0

    If rng Is Nothing Then
        MsgBox "Khong tim thay vung du lieu cu de hoan tac (file hoac sheet da dong).", vbExclamation, "Hoan Tac"
        gHasUndo = False
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    If rng.Cells.CountLarge = 1 Then
        rng.Formula = gUndoValues(1, 1)
    Else
        rng.Formula = gUndoValues
    End If

    If Not IsEmpty(gUndoFonts) Then
        For r = 1 To rng.Rows.Count
            For c = 1 To rng.Columns.Count
                If gUndoFonts(r, c) <> "" Then rng.Cells(r, c).Font.Name = gUndoFonts(r, c)
            Next c
        Next r
    End If

    gHasUndo = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da hoan tac vung " & gUndoAddr & " thanh cong!", vbInformation, "Hoan Tac"
End Sub

' ==============================================================================
' HAM HO TRO: LAY VUNG CHON AN TOAN (TU CAT THEO USED RANGE NEU CHON CA COT)
' ==============================================================================
Private Function GetSafeSelection() As Range
    Dim rng As Range
    If ActiveWindow Is Nothing Then Exit Function
    If TypeName(Selection) <> "Range" Then
        MsgBox "Vui long boi den vung o du lieu truoc khi chay!", vbExclamation, "Thong bao"
        Exit Function
    End If
    Set rng = Selection
    If rng.Cells.CountLarge > 100000 Then
        Set rng = Intersect(rng, ActiveSheet.UsedRange)
    End If
    If rng Is Nothing Then
        MsgBox "Vung chon khong co du lieu!", vbExclamation, "Thong bao"
        Exit Function
    End If
    Set GetSafeSelection = rng
End Function

' ==============================================================================
' 1. TACH HO TEN (HO TRO CA O CO NAM SINH O DONG DUOI NHU: Nguyen Van An \n (1988))
' ==============================================================================
Public Sub TachHoTen()
    Dim rng As Range, dstRng As Range, ws As Worksheet
    Dim r As Long, rawVal As String, firstLine As String, cleanStr As String
    Dim posSp As Long, hoDem As String, ten As String
    Dim hasDataRight As Boolean, ans As VbMsgBoxResult

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub
    If rng.Columns.Count > 1 Then
        MsgBox "Vui long chi boi den 1 cot chua Ho va Ten can tach!", vbExclamation, "Tach Ho Ten"
        Exit Sub
    End If

    Set ws = rng.Worksheet
    Set dstRng = rng.Offset(0, 1).Resize(rng.Rows.Count, 2)

    hasDataRight = (Application.WorksheetFunction.CountA(dstRng) > 0)
    If hasDataRight Then
        ans = MsgBox("2 cot ben phai (" & dstRng.Address(False, False) & ") dang co du lieu." & vbCrLf & _
                     "Ban co muon GHI DE ket qua Tach Ho Dem & Ten vao do khong?", vbYesNo + vbQuestion, "Xac nhan")
        If ans <> vbYes Then Exit Sub
    End If

    Call SaveUndoState(dstRng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For r = 1 To rng.Rows.Count
        rawVal = CStr(rng.Cells(r, 1).Value)
        If Trim(rawVal) <> "" Then
            rawVal = Replace(rawVal, vbCrLf, vbLf)
            rawVal = Replace(rawVal, vbCr, vbLf)
            If InStr(1, rawVal, vbLf) > 0 Then
                firstLine = Left(rawVal, InStr(1, rawVal, vbLf) - 1)
            Else
                firstLine = rawVal
            End If
            cleanStr = CleanSpacesText(firstLine)
            posSp = InStrRev(cleanStr, " ")
            If posSp > 0 Then
                hoDem = Left(cleanStr, posSp - 1)
                ten = Mid(cleanStr, posSp + 1)
            Else
                hoDem = ""
                ten = cleanStr
            End If
            dstRng.Cells(r, 1).Value = hoDem
            dstRng.Cells(r, 2).Value = ten
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da tach xong Ho dem va Ten vao " & dstRng.Address(False, False) & "!", vbInformation, "Tach Ho Ten"
End Sub

' ==============================================================================
' 1A. TACH HO VA TEN + NAM SINH (2 COT: HO VA TEN | NAM SINH)
' Vi du: "NGUYEN VAN A" xuong dong "1990" -> "NGUYEN VAN A" | "1990"
' ==============================================================================
Public Sub TachFullHoTenVaNamSinh()
    Dim rng As Range, dstRng As Range
    Dim r As Long, rawVal As String, lines() As String
    Dim namePart As String, yearPart As String
    Dim pOpen As Long, pClose As Long, innerTxt As String, posSp As Long, lastWord As String
    Dim hasDataRight As Boolean, ans As VbMsgBoxResult

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub
    If rng.Columns.Count > 1 Then
        MsgBox "Vui long chi boi den 1 cot chua Ho va Ten / Nam sinh can tach!", vbExclamation, "Tach Ho va Ten + Nam Sinh"
        Exit Sub
    End If

    Set dstRng = rng.Offset(0, 1).Resize(rng.Rows.Count, 2)

    hasDataRight = (Application.WorksheetFunction.CountA(dstRng) > 0)
    If hasDataRight Then
        ans = MsgBox("2 cot ben phai (" & dstRng.Address(False, False) & ") dang co du lieu." & vbCrLf & _
                     "Ban co muon GHI DE ket qua Tach Ho va Ten + Nam sinh vao do khong?", vbYesNo + vbQuestion, "Xac nhan")
        If ans <> vbYes Then Exit Sub
    End If

    Call SaveUndoState(dstRng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For r = 1 To rng.Rows.Count
        rawVal = CStr(rng.Cells(r, 1).Value)
        If Trim(rawVal) <> "" Then
            rawVal = Replace(rawVal, vbCrLf, vbLf)
            rawVal = Replace(rawVal, vbCr, vbLf)
            lines = Split(rawVal, vbLf)

            namePart = CleanSpacesText(lines(0))
            yearPart = ""

            If UBound(lines) >= 1 Then
                yearPart = CleanSpacesText(lines(1))
                yearPart = Replace(yearPart, "(", "")
                yearPart = Replace(yearPart, ")", "")
                yearPart = Trim(yearPart)
            End If

            If yearPart = "" Then
                pOpen = InStrRev(namePart, "(")
                pClose = InStrRev(namePart, ")")
                If pOpen > 0 And pClose > pOpen Then
                    innerTxt = Trim(Mid(namePart, pOpen + 1, pClose - pOpen - 1))
                    If IsNumeric(innerTxt) And Len(innerTxt) = 4 Then
                        yearPart = innerTxt
                        namePart = Trim(Left(namePart, pOpen - 1))
                    End If
                End If
            End If

            If yearPart = "" Then
                posSp = InStrRev(namePart, " ")
                If posSp > 0 Then
                    lastWord = Trim(Mid(namePart, posSp + 1))
                    If IsNumeric(lastWord) And Len(lastWord) = 4 Then
                        If Val(lastWord) >= 1900 And Val(lastWord) <= 2100 Then
                            yearPart = lastWord
                            namePart = Trim(Left(namePart, posSp - 1))
                        End If
                    End If
                End If
            End If

            dstRng.Cells(r, 1).Value = CleanSpacesText(namePart)
            dstRng.Cells(r, 2).Value = yearPart
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da tach xong Ho va Ten + Nam sinh vao " & dstRng.Address(False, False) & "!", vbInformation, "Tach Ho va Ten + Nam Sinh"
End Sub

' ==============================================================================
' 1B. TACH HO DEM + TEN + NAM SINH (3 COT: HO DEM | TEN | NAM SINH)
' Ho tro: "NGUYEN VAN A" xuong dong "1990", "Nguyen Van An" xuong dong "(1988)",
'         hoac "NGUYEN VAN A (1990)" tren cung 1 dong.
' ==============================================================================
Public Sub TachHoTenVaNamSinh()
    Dim rng As Range, dstRng As Range
    Dim r As Long, rawVal As String, lines() As String
    Dim namePart As String, yearPart As String, cleanName As String
    Dim posSp As Long, hoDem As String, ten As String
    Dim pOpen As Long, pClose As Long, innerTxt As String, lastWord As String
    Dim hasDataRight As Boolean, ans As VbMsgBoxResult

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub
    If rng.Columns.Count > 1 Then
        MsgBox "Vui long chi boi den 1 cot chua Ho Ten / Nam sinh can tach!", vbExclamation, "Tach Ho Ten + Nam Sinh"
        Exit Sub
    End If

    Set dstRng = rng.Offset(0, 1).Resize(rng.Rows.Count, 3)

    hasDataRight = (Application.WorksheetFunction.CountA(dstRng) > 0)
    If hasDataRight Then
        ans = MsgBox("3 cot ben phai (" & dstRng.Address(False, False) & ") dang co du lieu." & vbCrLf & _
                     "Ban co muon GHI DE ket qua Tach Ho dem, Ten, Nam sinh vao do khong?", vbYesNo + vbQuestion, "Xac nhan")
        If ans <> vbYes Then Exit Sub
    End If

    Call SaveUndoState(dstRng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For r = 1 To rng.Rows.Count
        rawVal = CStr(rng.Cells(r, 1).Value)
        If Trim(rawVal) <> "" Then
            rawVal = Replace(rawVal, vbCrLf, vbLf)
            rawVal = Replace(rawVal, vbCr, vbLf)
            lines = Split(rawVal, vbLf)

            namePart = CleanSpacesText(lines(0))
            yearPart = ""

            ' Neu co dong thu 2 -> lay lam Nam sinh (bo ngoac tron neu co, vd (1988) -> 1988)
            If UBound(lines) >= 1 Then
                yearPart = CleanSpacesText(lines(1))
                yearPart = Replace(yearPart, "(", "")
                yearPart = Replace(yearPart, ")", "")
                yearPart = Trim(yearPart)
            End If

            ' Neu dong 2 trong, kiem tra xem nam sinh co nam cuoi dong 1 khong (vd: Nguyen Van A (1990) hoac Nguyen Van A 1990)
            If yearPart = "" Then
                pOpen = InStrRev(namePart, "(")
                pClose = InStrRev(namePart, ")")
                If pOpen > 0 And pClose > pOpen Then
                    innerTxt = Trim(Mid(namePart, pOpen + 1, pClose - pOpen - 1))
                    If IsNumeric(innerTxt) And Len(innerTxt) = 4 Then
                        yearPart = innerTxt
                        namePart = Trim(Left(namePart, pOpen - 1))
                    End If
                End If
            End If

            If yearPart = "" Then
                posSp = InStrRev(namePart, " ")
                If posSp > 0 Then
                    lastWord = Trim(Mid(namePart, posSp + 1))
                    If IsNumeric(lastWord) And Len(lastWord) = 4 Then
                        If Val(lastWord) >= 1900 And Val(lastWord) <= 2100 Then
                            yearPart = lastWord
                            namePart = Trim(Left(namePart, posSp - 1))
                        End If
                    End If
                End If
            End If

            cleanName = CleanSpacesText(namePart)
            posSp = InStrRev(cleanName, " ")
            If posSp > 0 Then
                hoDem = Left(cleanName, posSp - 1)
                ten = Mid(cleanName, posSp + 1)
            Else
                hoDem = ""
                ten = cleanName
            End If

            dstRng.Cells(r, 1).Value = hoDem
            dstRng.Cells(r, 2).Value = ten
            dstRng.Cells(r, 3).Value = yearPart
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da tach xong Ho dem, Ten va Nam sinh vao " & dstRng.Address(False, False) & "!", vbInformation, "Tach Ho Ten + Nam Sinh"
End Sub

' ==============================================================================
' 2. GHEP HO TEN
' ==============================================================================
Public Sub GhepHoTen()
    Dim rng As Range, dstRng As Range
    Dim r As Long, c As Long, partStr As String, fullStr As String
    Dim ans As VbMsgBoxResult

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub
    If rng.Columns.Count < 2 Then
        MsgBox "Vui long boi den tu 2 cot tro len (vi du cot Ho dem va cot Ten) de ghep!", vbExclamation, "Ghep Ho Ten"
        Exit Sub
    End If

    Set dstRng = rng.Columns(rng.Columns.Count).Offset(0, 1)
    If Application.WorksheetFunction.CountA(dstRng) > 0 Then
        ans = MsgBox("Cot ben phai (" & dstRng.Address(False, False) & ") dang co du lieu." & vbCrLf & _
                     "Ban co muon GHI DE ket qua Ghep Ho Ten vao do khong?", vbYesNo + vbQuestion, "Xac nhan")
        If ans <> vbYes Then Exit Sub
    End If

    Call SaveUndoState(dstRng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For r = 1 To rng.Rows.Count
        fullStr = ""
        For c = 1 To rng.Columns.Count
            partStr = CleanSpacesText(CStr(rng.Cells(r, c).Value))
            If partStr <> "" Then
                If fullStr <> "" Then fullStr = fullStr & " "
                fullStr = fullStr & partStr
            End If
        Next c
        If fullStr <> "" Then dstRng.Cells(r, 1).Value = fullStr
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da ghep Ho va Ten vao cot " & dstRng.Address(False, False) & "!", vbInformation, "Ghep Ho Ten"
End Sub

' ==============================================================================
' 3. SAP XEP CHUAN TIENG VIET (TU MO RONG CA BANG + QUICKSORT + BAO TOAN CONG THUC)
' ==============================================================================
Public Sub SapXepVN()
    Dim rng As Range, sortRng As Range, expRng As Range
    Dim keyColRel As Long, r As Long, c As Long, nRows As Long, nCols As Long
    Dim sortByLastName As Boolean, ans As VbMsgBoxResult
    Dim rawVal As String, firstLine As String, expandNote As String
    Dim arrData As Variant, arrOut() As Variant
    Dim keys() As String, order() As Long

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    If rng.Areas.Count > 1 Then
        MsgBox "Vui long chi boi den 1 vung lien tuc de sap xep!", vbExclamation, "Sap Xep VN"
        Exit Sub
    End If

    If rng.Rows.Count < 2 Then
        MsgBox "Vui long boi den tu 2 dong tro len de sap xep!", vbExclamation, "Sap Xep VN"
        Exit Sub
    End If

    ' Neu nguoi dung chi boi den 1 cot -> TU DONG MO RONG SANG CA BANG (cung cac dong da chon)
    ' de tat ca cac cot ben canh (Doi, Dia chi, Toi danh, Xep loai...) di chuyen theo dung nguoi!
    Set sortRng = rng
    expandNote = ""
    If rng.Columns.Count = 1 Then
        On Error Resume Next
        Set expRng = Intersect(rng.CurrentRegion, rng.EntireRow)
        On Error GoTo 0
        If Not expRng Is Nothing Then
            If expRng.Columns.Count > 1 And expRng.Areas.Count = 1 Then
                Set sortRng = expRng
                expandNote = "Da tu dong mo rong sang ca bang (" & sortRng.Address(False, False) & ") de cac cot ben canh sap xep theo." & vbCrLf & vbCrLf
            End If
        End If
    End If

    nRows = sortRng.Rows.Count
    nCols = sortRng.Columns.Count

    ' Xac dinh cot lam khoa sap xep (cot goc nguoi dung chon / ActiveCell)
    If rng.Columns.Count = 1 Then
        keyColRel = rng.Column - sortRng.Column + 1
    Else
        keyColRel = ActiveCell.Column - sortRng.Column + 1
    End If
    If keyColRel < 1 Or keyColRel > nCols Then keyColRel = 1

    ans = MsgBox(expandNote & _
                 "Ban co muon sap xep theo TEN (tu cuoi cung) truoc, sau do moi den Ho dem khong?" & vbCrLf & _
                 "- Chon YES: Sap xep theo TEN (chuan danh sach Ho Ten VN)" & vbCrLf & _
                 "- Chon NO: Sap xep chu cai tieng Viet tu trai sang phai", vbYesNoCancel + vbQuestion, "Sap Xep VN")
    If ans = vbCancel Then Exit Sub
    sortByLastName = (ans = vbYes)

    Call SaveUndoState(sortRng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    ' Dung FormulaR1C1 de giu nguyen cong thuc tuong doi theo tung dong khi doi vi tri
    arrData = sortRng.FormulaR1C1
    ReDim keys(1 To nRows)
    ReDim order(1 To nRows)

    For r = 1 To nRows
        order(r) = r
        rawVal = CStr(sortRng.Cells(r, keyColRel).Value)
        rawVal = Replace(rawVal, vbCrLf, vbLf)
        rawVal = Replace(rawVal, vbCr, vbLf)
        If InStr(1, rawVal, vbLf) > 0 Then
            firstLine = Left(rawVal, InStr(1, rawVal, vbLf) - 1)
        Else
            firstLine = rawVal
        End If
        keys(r) = MakeVNSortKey(firstLine, sortByLastName)
    Next r

    Call QuickSortVNIdx(keys, order, 1, nRows)

    ReDim arrOut(1 To nRows, 1 To nCols)
    For r = 1 To nRows
        For c = 1 To nCols
            arrOut(r, c) = arrData(order(r), c)
        Next c
    Next r

    sortRng.FormulaR1C1 = arrOut

    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da sap xep chuan tieng Viet xong vung " & sortRng.Address(False, False) & " (" & nRows & " dong)!", vbInformation, "Sap Xep VN"
End Sub

Private Sub QuickSortVNIdx(ByRef keys() As String, ByRef order() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, pivotKey As String, tmpIdx As Long
    If lo >= hi Then Exit Sub
    i = lo
    j = hi
    pivotKey = keys(order((lo + hi) \ 2))
    Do While i <= j
        Do While StrComp(keys(order(i)), pivotKey, vbBinaryCompare) < 0
            i = i + 1
        Loop
        Do While StrComp(keys(order(j)), pivotKey, vbBinaryCompare) > 0
            j = j - 1
        Loop
        If i <= j Then
            tmpIdx = order(i)
            order(i) = order(j)
            order(j) = tmpIdx
            i = i + 1
            j = j - 1
        End If
    Loop
    If lo < j Then Call QuickSortVNIdx(keys, order, lo, j)
    If i < hi Then Call QuickSortVNIdx(keys, order, i, hi)
End Sub

' ==============================================================================
' 4. DOI KIEU CHU TIENG VIET (1=HOA, 2=thuong, 3=Hoa Dau Tu, 4=Hoa dau cau)
' ==============================================================================
Public Sub DoiKieuChu(ByVal mode As Integer)
    Dim rng As Range, cell As Range, s As String
    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    Call SaveUndoState(rng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For Each cell In rng.Cells
        If Not cell.HasFormula And VarType(cell.Value) = vbString Then
            s = CStr(cell.Value)
            If s <> "" Then
                Select Case mode
                    Case 1: cell.Value = VNUpper(s)
                    Case 2: cell.Value = VNLower(s)
                    Case 3: cell.Value = VNProper(s)
                    Case 4: cell.Value = VNSentence(s)
                End Select
            End If
        End If
    Next cell

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
End Sub

' ==============================================================================
' 5. CHUYEN MA FONT (1=TCVN3->Uni, 2=VNI->Uni, 3=Uni->TCVN3, 4=Uni->VNI)
' ==============================================================================
Public Sub ChuyenMaFont(ByVal mode As Integer)
    Dim rng As Range, cell As Range, s As String, targetFont As String
    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    Call SaveUndoState(rng, True)

    Select Case mode
        Case 1, 2: targetFont = "Times New Roman"
        Case 3: targetFont = ".VnTime"
        Case 4: targetFont = "VNI-Times"
    End Select

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For Each cell In rng.Cells
        If Not cell.HasFormula And VarType(cell.Value) = vbString Then
            s = CStr(cell.Value)
            If s <> "" Then
                Select Case mode
                    Case 1: cell.Value = ConvertTCVN3ToUnicode(s)
                    Case 2: cell.Value = ConvertVNIToUnicode(s)
                    Case 3: cell.Value = ConvertUnicodeToTCVN3(s)
                    Case 4: cell.Value = ConvertUnicodeToVNI(s)
                End Select
                cell.Font.Name = targetFont
            End If
        End If
    Next cell

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da chuyen ma font xong (Font: " & targetFont & ")!", vbInformation, "Chuyen Ma Font"
End Sub

' ==============================================================================
' 6. XOA DAU TIENG VIET
' ==============================================================================
Public Sub XoaDauVN()
    Dim rng As Range, cell As Range, s As String
    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    Call SaveUndoState(rng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For Each cell In rng.Cells
        If Not cell.HasFormula And VarType(cell.Value) = vbString Then
            s = CStr(cell.Value)
            If s <> "" Then cell.Value = StripVietnameseAccents(s)
        End If
    Next cell

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
End Sub

' ==============================================================================
' 7. LAM SACH CHU (XOA KHOANG TRANG THUA, KY TU AN UNICODE, DONG TRONG, DAU CAU)
' ==============================================================================
Public Sub LamSachChu()
    Dim rng As Range, cell As Range
    Dim s As String, cleaned As String
    Dim changedCnt As Long, checkedCnt As Long
    Dim hasLineBreak As Boolean, flattenLines As Boolean, ans As VbMsgBoxResult

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    ' Kiem tra xem vung chon co chua dau xuong dong (Alt+Enter) khong
    hasLineBreak = False
    On Error Resume Next
    For Each cell In rng.Cells
        If Not cell.HasFormula And VarType(cell.Value) = vbString Then
            s = CStr(cell.Value)
            If InStr(1, s, vbLf) > 0 Or InStr(1, s, vbCr) > 0 Then
                hasLineBreak = True
                Exit For
            End If
        End If
    Next cell
    On Error GoTo 0

    flattenLines = False
    If hasLineBreak Then
        ans = MsgBox("Phat hien co o chua dau xuong dong (Alt+Enter)." & vbCrLf & _
                     "- Chon YES: Gop bo xuong dong thanh 1 dong lien mach" & vbCrLf & _
                     "- Chon NO: Giu nguyen xuong dong, chi xoa dau cach va dong trong thua", _
                     vbYesNoCancel + vbQuestion, "Lam Sach Chu")
        If ans = vbCancel Then Exit Sub
        flattenLines = (ans = vbYes)
    End If

    Call SaveUndoState(rng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    changedCnt = 0
    checkedCnt = 0

    On Error Resume Next
    For Each cell In rng.Cells
        If Not cell.HasFormula Then
            If VarType(cell.Value) = vbString Then
                s = CStr(cell.Value)
                If s <> "" Then
                    checkedCnt = checkedCnt + 1
                    If flattenLines Then
                        s = Replace(s, vbCrLf, " ")
                        s = Replace(s, vbCr, " ")
                        s = Replace(s, vbLf, " ")
                        cleaned = CleanSpacesText(s)
                    Else
                        cleaned = CleanMultilineText(s)
                    End If
                    If StrComp(cleaned, CStr(cell.Value), vbBinaryCompare) <> 0 Then
                        cell.Value = cleaned
                        changedCnt = changedCnt + 1
                    End If
                End If
            End If
        End If
    Next cell
    On Error GoTo 0

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da lam sach " & changedCnt & " / " & checkedCnt & " o van ban!", vbInformation, "Lam Sach Chu"
End Sub

' ==============================================================================
' 7B. LAM SACH CHU + XOA DINH DANG (VE CHUAN TIMES NEW ROMAN 12, XOA MAU & VIEN)
' ==============================================================================
Public Sub LamSachChuVaDinhDang()
    Dim rng As Range, cell As Range
    Dim s As String, cleaned As String

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    Call SaveUndoState(rng, True)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    On Error Resume Next
    ' 1. Xoa sach mau nen, vien ke, can le va dua font ve Times New Roman 12
    With rng
        .Interior.ColorIndex = xlNone
        .Borders.LineStyle = xlNone
        .HorizontalAlignment = xlGeneral
        .VerticalAlignment = xlCenter
        .WrapText = False
        With .Font
            .Name = "Times New Roman"
            .Size = 12
            .Bold = False
            .Italic = False
            .Underline = xlUnderlineStyleNone
            .ColorIndex = xlAutomatic
        End With
    End With

    ' 2. Lam sach khoang trang thua & ky tu an trong cac o van ban
    For Each cell In rng.Cells
        If Not cell.HasFormula And VarType(cell.Value) = vbString Then
            s = CStr(cell.Value)
            If s <> "" Then
                cleaned = CleanMultilineText(s)
                If StrComp(cleaned, s, vbBinaryCompare) <> 0 Then
                    cell.Value = cleaned
                End If
            End If
        End If
    Next cell
    On Error GoTo 0

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da lam sach chu va dua dinh dang vung " & rng.Address(False, False) & " ve chuan Times New Roman 12!", vbInformation, "Lam Sach Chu"
End Sub

' ==============================================================================
' 8. DINH DANG SO (CHUYEN SO DANG CHU VE SO THUC & DINH DANG PHAN CACH NGHIN)
' ==============================================================================
Public Sub DinhDangSoVN()
    Dim rng As Range, cell As Range
    Dim s As String, cleanNum As String, numVal As Double
    Dim cntDot As Long, cntComma As Long, decPos As Long

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    Call SaveUndoState(rng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For Each cell In rng.Cells
        If Not cell.HasFormula And Not IsEmpty(cell.Value) Then
            If IsNumeric(cell.Value) And VarType(cell.Value) <> vbString Then
                numVal = CDbl(cell.Value)
                If numVal = Fix(numVal) Then
                    cell.NumberFormat = "#,##0"
                Else
                    cell.NumberFormat = "#,##0.##"
                End If
            ElseIf VarType(cell.Value) = vbString Then
                s = CleanSpacesText(CStr(cell.Value))
                s = Replace(s, " ", "")
                If s <> "" Then
                    ' Kiem tra chuoi chi gom so, dau cham, dau phay, dau tru
                    cleanNum = s
                    cntDot = Len(cleanNum) - Len(Replace(cleanNum, ".", ""))
                    cntComma = Len(cleanNum) - Len(Replace(cleanNum, ",", ""))

                    ' Xu ly cac dang: 1.500.000 hoac 1,500,000 hoac 1.500.000,5
                    If cntDot > 1 And cntComma = 0 Then
                        cleanNum = Replace(cleanNum, ".", "")
                    ElseIf cntComma > 1 And cntDot = 0 Then
                        cleanNum = Replace(cleanNum, ",", "")
                    ElseIf cntDot >= 1 And cntComma = 1 Then
                        If InStrRev(cleanNum, ",") > InStrRev(cleanNum, ".") Then
                            cleanNum = Replace(cleanNum, ".", "")
                            cleanNum = Replace(cleanNum, ",", ".")
                        Else
                            cleanNum = Replace(cleanNum, ",", "")
                        End If
                    ElseIf cntDot = 1 And cntComma = 0 Then
                        decPos = InStr(1, cleanNum, ".")
                        If Len(cleanNum) - decPos = 3 Then
                            cleanNum = Replace(cleanNum, ".", "")
                        End If
                    ElseIf cntComma = 1 And cntDot = 0 Then
                        decPos = InStr(1, cleanNum, ",")
                        If Len(cleanNum) - decPos = 3 Then
                            cleanNum = Replace(cleanNum, ",", "")
                        Else
                            cleanNum = Replace(cleanNum, ",", ".")
                        End If
                    End If

                    On Error Resume Next
                    If IsNumeric(cleanNum) Then
                        numVal = Val(cleanNum)
                        If Err.Number = 0 Then
                            cell.Value = numVal
                            If numVal = Fix(numVal) Then
                                cell.NumberFormat = "#,##0"
                            Else
                                cell.NumberFormat = "#,##0.##"
                            End If
                        End If
                    End If
                    Err.Clear
                    On Error GoTo 0
                End If
            End If
        End If
    Next cell

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
End Sub

' ==============================================================================
' 9. DANH STT TU DONG (HO TRO CA NGANG & DOC, BO QUA DONG/COT AN)
' ==============================================================================
Public Sub DanhSTT()
    Call DienSTTNgangDoc
End Sub

Public Sub DienSTTNgangDoc()
    Dim rng As Range, r As Long, c As Long, stt As Long
    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    Call SaveUndoState(rng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    stt = 0
    For r = 1 To rng.Rows.Count
        If Not rng.Cells(r, 1).EntireRow.Hidden Then
            For c = 1 To rng.Columns.Count
                If Not rng.Cells(1, c).EntireColumn.Hidden Then
                    stt = stt + 1
                    rng.Cells(r, c).Value = stt
                    rng.Cells(r, c).NumberFormat = "0"
                End If
            Next c
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
End Sub

' ==============================================================================
' 9B. DIEN THU TU DONG (THU 2, THU 3, ..., CHU NHAT - HO TRO CA NGANG & DOC)
' ==============================================================================
Public Sub DienThuTuDong()
    Dim rng As Range, r As Long, c As Long
    Dim daysArr As Variant, startIdx As Long, idx As Long
    Dim firstVal As String, k As Long

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    ' Thu 2, Thu 3, Thu 4, Thu 5, Thu 6, Thu 7, Chu nhat
    daysArr = Array( _
        "Th" & ChrW(7913) & " 2", _
        "Th" & ChrW(7913) & " 3", _
        "Th" & ChrW(7913) & " 4", _
        "Th" & ChrW(7913) & " 5", _
        "Th" & ChrW(7913) & " 6", _
        "Th" & ChrW(7913) & " 7", _
        "Ch" & ChrW(7911) & " nh" & ChrW(7853) & "t")

    ' Neu o dau tien da co san mot Thu (VD: Thu 4) thi bat dau tu Thu do, khong thi mac dinh Thu 2
    startIdx = 0
    firstVal = UCase(StripVietnameseAccents(Trim(CStr(rng.Cells(1, 1).Value))))
    If firstVal <> "" Then
        If InStr(1, firstVal, "CN") > 0 Or InStr(1, firstVal, "CHU NHAT") > 0 Then
            startIdx = 6
        Else
            For k = 2 To 7
                If InStr(1, firstVal, CStr(k)) > 0 Then
                    startIdx = k - 2
                    Exit For
                End If
            Next k
        End If
    End If

    Call SaveUndoState(rng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    idx = startIdx
    For r = 1 To rng.Rows.Count
        If Not rng.Cells(r, 1).EntireRow.Hidden Then
            For c = 1 To rng.Columns.Count
                If Not rng.Cells(1, c).EntireColumn.Hidden Then
                    rng.Cells(r, c).Value = daysArr(idx Mod 7)
                    idx = idx + 1
                End If
            Next c
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
End Sub

' ==============================================================================
' 9C. DIEN O TRONG BANG GIA TRI TUY CHON (KHONG GHI DE O DA CO DU LIEU)
' ==============================================================================
Public Sub DienOTrongTuyChon()
    Dim rng As Range, cell As Range
    Dim fillVal As String, filledCnt As Long

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    fillVal = InputBox("Nhap gia tri can dien vao tat ca cac O TRONG trong vung " & rng.Address(False, False) & ":" & vbCrLf & _
                       "(Vi du: 0, Kha, -, Khong... - Cac o da co du lieu se duoc giu nguyen)", "DIEN O TRONG", "0")
    If StrPtr(fillVal) = 0 Then Exit Sub ' Nhan Cancel

    Call SaveUndoState(rng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    filledCnt = 0

    For Each cell In rng.Cells
        If Not cell.HasFormula Then
            If IsEmpty(cell.Value) Or Trim(CStr(cell.Value)) = "" Then
                If IsNumeric(fillVal) Then
                    cell.Value = CDbl(fillVal)
                Else
                    cell.Value = fillVal
                End If
                filledCnt = filledCnt + 1
            End If
        End If
    Next cell

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da dien '" & fillVal & "' vao " & filledCnt & " o trong!", vbInformation, "Dien O Trong"
End Sub

' ==============================================================================
' 9D. DANH DAU (TO MAU VANG NHAT) TAT CA CAC O TRONG TRONG VUNG CHON
' ==============================================================================
Public Sub DanhDauOTrong()
    Dim rng As Range, cell As Range, blankCnt As Long
    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    blankCnt = 0

    For Each cell In rng.Cells
        If Not cell.HasFormula Then
            If IsEmpty(cell.Value) Or Trim(CStr(cell.Value)) = "" Then
                cell.Interior.Color = RGB(255, 242, 153) ' Vang nhat noi bat
                blankCnt = blankCnt + 1
            End If
        End If
    Next cell

    Application.ScreenUpdating = True
    If blankCnt > 0 Then
        MsgBox "Phat hien va da to mau vang " & blankCnt & " o trong!", vbInformation, "Danh Dau O Trong"
    Else
        MsgBox "Khong co o trong nao trong vung chon!", vbInformation, "Danh Dau O Trong"
    End If
End Sub

' ==============================================================================
' 10. SAO CHEP TINH/THANH SANG COT BEN PHAI
' Vi du: "So 150, Quynh Cu, phuong Hong Bang, TP. Hai Phong" -> "TP. Hai Phong"
' ==============================================================================
Public Sub SaoChepTinhThanh()
    Dim rng As Range, dstRng As Range
    Dim r As Long, rawAddr As String, prov As String
    Dim parts() As String, idx As Long
    Dim ans As VbMsgBoxResult

    Set rng = GetSafeSelection()
    If rng Is Nothing Then Exit Sub

    If rng.Columns.Count > 1 Then
        MsgBox "Vui long chi boi den 1 cot chua dia chi can trich xuat Tinh/Thanh!", vbExclamation, "Sao Chep Tinh/Thanh"
        Exit Sub
    End If

    Set dstRng = rng.Offset(0, 1)
    If Application.WorksheetFunction.CountA(dstRng) > 0 Then
        ans = MsgBox("Cot ben phai (" & dstRng.Address(False, False) & ") dang co du lieu." & vbCrLf & _
                     "Ban co muon GHI DE ket qua Tinh/Thanh vao do khong?", vbYesNo + vbQuestion, "Xac nhan")
        If ans <> vbYes Then Exit Sub
    End If

    Call SaveUndoState(dstRng)

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    For r = 1 To rng.Rows.Count
        rawAddr = CStr(rng.Cells(r, 1).Value)
        rawAddr = Replace(rawAddr, vbCrLf, " ")
        rawAddr = Replace(rawAddr, vbCr, " ")
        rawAddr = Replace(rawAddr, vbLf, " ")
        rawAddr = CleanSpacesText(rawAddr)

        If rawAddr <> "" Then
            prov = ""
            If InStr(1, rawAddr, ",") > 0 Then
                parts = Split(rawAddr, ",")
            ElseIf InStr(1, rawAddr, "-") > 0 Then
                parts = Split(rawAddr, "-")
            Else
                ReDim parts(0 To 0)
                parts(0) = rawAddr
            End If

            For idx = UBound(parts) To LBound(parts) Step -1
                prov = CleanSpacesText(parts(idx))
                If prov <> "" Then Exit For
            Next idx

            ' Bo dau cham hoac dau phay du thua o cuoi cung (van giu dau cham trong TP.)
            Do While Len(prov) > 0 And (Right(prov, 1) = "." Or Right(prov, 1) = "," Or Right(prov, 1) = ";")
                prov = Trim(Left(prov, Len(prov) - 1))
            Loop

            dstRng.Cells(r, 1).Value = prov
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Call RegisterNativeUndo
    MsgBox "Da sao chep Tinh/Thanh sang cot " & dstRng.Address(False, False) & "!", vbInformation, "Sao Chep Tinh/Thanh"
End Sub

' ==============================================================================
' CAC HAM XU LY CHUOI TIENG VIET UNICODE (AN TOAN TUYET DOI VOI VBA ANSI)
' ==============================================================================
Private Function CleanSpacesText(ByVal s As String) As String
    Dim i As Long, ch As String, code As Long, outStr As String
    ' Loai bo ky tu trang an & ky tu dieu khien Unicode
    outStr = ""
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        If code = 160 Or code = 9 Or code = 8239 Or code = 12288 Or (code >= 8192 And code <= 8202) Then
            outStr = outStr & " "
        ElseIf code = 173 Or (code >= 8203 And code <= 8207) Or code = 65279 Or (code >= 0 And code <= 31) Then
            ' Bo qua ky tu an / dieu khien
        Else
            outStr = outStr & ch
        End If
    Next i

    s = Trim(outStr)
    Do While InStr(1, s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    ' Xoa khoang trang thua truoc dau cau & sau dau mo ngoac
    s = Replace(s, " ,", ",")
    s = Replace(s, " ;", ";")
    s = Replace(s, " :", ":")
    s = Replace(s, " !", "!")
    s = Replace(s, " ?", "?")
    s = Replace(s, " )", ")")
    s = Replace(s, "( ", "(")
    CleanSpacesText = Trim(s)
End Function

Private Function CleanMultilineText(ByVal s As String) As String
    Dim lines() As String, i As Long, res As String, ln As String
    s = Replace(s, vbCrLf, vbLf)
    s = Replace(s, vbCr, vbLf)
    lines = Split(s, vbLf)
    res = ""
    For i = LBound(lines) To UBound(lines)
        ln = CleanSpacesText(lines(i))
        If ln <> "" Then
            If res <> "" Then res = res & vbLf
            res = res & ln
        End If
    Next i
    CleanMultilineText = res
End Function

Private Sub GetVNUnicodeArrays(ByRef arrLo As Variant, ByRef arrHi As Variant, ByRef arrBaseLo As Variant, ByRef arrBaseHi As Variant)
    arrLo = Array( _
        224, 225, 7843, 227, 7841, 259, 7857, 7855, 7859, 7861, 7863, 226, 7847, 7845, 7849, 7851, 7853, _
        273, _
        232, 233, 7867, 7869, 7865, 234, 7873, 7871, 7875, 7877, 7879, _
        236, 237, 7881, 297, 7883, _
        242, 243, 7887, 245, 7885, 244, 7891, 7889, 7893, 7895, 7897, 417, 7901, 7899, 7903, 7905, 7907, _
        249, 250, 7911, 361, 7909, 432, 7915, 7913, 7917, 7919, 7921, _
        7923, 253, 7927, 7929, 7925)

    arrHi = Array( _
        192, 193, 7842, 195, 7840, 258, 7856, 7854, 7858, 7860, 7862, 194, 7846, 7844, 7848, 7850, 7852, _
        272, _
        200, 201, 7866, 7868, 7864, 202, 7872, 7870, 7874, 7876, 7878, _
        204, 205, 7880, 296, 7882, _
        210, 211, 7886, 213, 7884, 212, 7890, 7888, 7892, 7894, 7896, 416, 7900, 7898, 7902, 7904, 7906, _
        217, 218, 7910, 360, 7908, 431, 7914, 7912, 7916, 7918, 7920, _
        7922, 221, 7926, 7928, 7924)

    arrBaseLo = Array( _
        "a", "a", "a", "a", "a", "a", "a", "a", "a", "a", "a", "a", "a", "a", "a", "a", "a", _
        "d", _
        "e", "e", "e", "e", "e", "e", "e", "e", "e", "e", "e", _
        "i", "i", "i", "i", "i", _
        "o", "o", "o", "o", "o", "o", "o", "o", "o", "o", "o", "o", "o", "o", "o", "o", "o", _
        "u", "u", "u", "u", "u", "u", "u", "u", "u", "u", "u", _
        "y", "y", "y", "y", "y")

    arrBaseHi = Array( _
        "A", "A", "A", "A", "A", "A", "A", "A", "A", "A", "A", "A", "A", "A", "A", "A", "A", _
        "D", _
        "E", "E", "E", "E", "E", "E", "E", "E", "E", "E", "E", _
        "I", "I", "I", "I", "I", _
        "O", "O", "O", "O", "O", "O", "O", "O", "O", "O", "O", "O", "O", "O", "O", "O", "O", _
        "U", "U", "U", "U", "U", "U", "U", "U", "U", "U", "U", _
        "Y", "Y", "Y", "Y", "Y")
End Sub

Private Function VNUpper(ByVal s As String) As String
    Dim arrLo As Variant, arrHi As Variant, arrBLo As Variant, arrBHi As Variant
    Dim i As Long
    Call GetVNUnicodeArrays(arrLo, arrHi, arrBLo, arrBHi)
    s = UCase(s)
    For i = LBound(arrLo) To UBound(arrLo)
        If InStr(1, s, ChrW(arrLo(i)), vbBinaryCompare) > 0 Then
            s = Replace(s, ChrW(arrLo(i)), ChrW(arrHi(i)), 1, -1, vbBinaryCompare)
        End If
    Next i
    VNUpper = s
End Function

Private Function VNLower(ByVal s As String) As String
    Dim arrLo As Variant, arrHi As Variant, arrBLo As Variant, arrBHi As Variant
    Dim i As Long
    Call GetVNUnicodeArrays(arrLo, arrHi, arrBLo, arrBHi)
    s = LCase(s)
    For i = LBound(arrHi) To UBound(arrHi)
        If InStr(1, s, ChrW(arrHi(i)), vbBinaryCompare) > 0 Then
            s = Replace(s, ChrW(arrHi(i)), ChrW(arrLo(i)), 1, -1, vbBinaryCompare)
        End If
    Next i
    VNLower = s
End Function

Private Function VNProper(ByVal s As String) As String
    Dim i As Long, ch As String, prevSep As Boolean, res As String
    s = VNLower(s)
    prevSep = True
    res = ""
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch = " " Or ch = vbLf Or ch = vbCr Or ch = vbTab Or ch = "-" Or ch = "(" Or ch = "/" Or ch = "." Then
            res = res & ch
            prevSep = True
        ElseIf prevSep Then
            res = res & VNUpper(ch)
            prevSep = False
        Else
            res = res & ch
        End If
    Next i
    VNProper = res
End Function

Private Function VNSentence(ByVal s As String) As String
    Dim i As Long, ch As String, needCap As Boolean, res As String
    s = VNLower(s)
    needCap = True
    res = ""
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If ch = "." Or ch = "!" Or ch = "?" Or ch = vbLf Or ch = vbCr Then
            res = res & ch
            needCap = True
        ElseIf needCap And ch <> " " And ch <> vbTab Then
            res = res & VNUpper(ch)
            needCap = False
        Else
            res = res & ch
        End If
    Next i
    VNSentence = res
End Function

Private Function StripVietnameseAccents(ByVal s As String) As String
    Dim arrLo As Variant, arrHi As Variant, arrBLo As Variant, arrBHi As Variant
    Dim i As Long
    Call GetVNUnicodeArrays(arrLo, arrHi, arrBLo, arrBHi)
    For i = LBound(arrLo) To UBound(arrLo)
        If InStr(1, s, ChrW(arrLo(i)), vbBinaryCompare) > 0 Then
            s = Replace(s, ChrW(arrLo(i)), arrBLo(i), 1, -1, vbBinaryCompare)
        End If
        If InStr(1, s, ChrW(arrHi(i)), vbBinaryCompare) > 0 Then
            s = Replace(s, ChrW(arrHi(i)), arrBHi(i), 1, -1, vbBinaryCompare)
        End If
    Next i
    StripVietnameseAccents = s
End Function

' ==============================================================================
' TAO KHOA SAP XEP CHUAN TIENG VIET:
' a à ả ã á ạ ă ằ ẳ ẵ ắ ặ â ầ ẩ ẫ ấ ậ b c d đ e è ẻ ẽ é ẹ ê ề ể ễ ế ệ
' f g h i ì ỉ ĩ í ị j k l m n o ò ỏ õ ó ọ ô ồ ổ ỗ ố ộ ơ ờ ở ỡ ớ ợ
' p q r s t u ù ủ ũ ú ụ ư ừ ử ữ ứ ự v w x y ỳ ỷ ỹ ý ỵ z
' ==============================================================================
Private Function MakeVNSortKey(ByVal s As String, ByVal byLastName As Boolean) As String
    Dim cleanStr As String, posSp As Long, hoDem As String, ten As String
    cleanStr = CleanSpacesText(s)
    If cleanStr = "" Then
        MakeVNSortKey = "~~~"
        Exit Function
    End If
    If byLastName Then
        posSp = InStrRev(cleanStr, " ")
        If posSp > 0 Then
            hoDem = Left(cleanStr, posSp - 1)
            ten = Mid(cleanStr, posSp + 1)
            ' Dau cach (ASCII 32) nho hon "0" (ASCII 48) -> dam bao "An" dung truoc "Anh"
            MakeVNSortKey = VNWordKey(ten) & " " & VNWordKey(hoDem)
        Else
            MakeVNSortKey = VNWordKey(cleanStr) & " "
        End If
    Else
        MakeVNSortKey = VNWordKey(cleanStr)
    End If
End Function

Private Function VNWordKey(ByVal s As String) As String
    Dim i As Long, ch As String, code As Long
    Dim res As String, rankStr As String
    s = VNLower(s)
    res = ""
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        code = AscW(ch)
        If code < 0 Then code = code + 65536
        Select Case code
            Case 32: rankStr = "000" ' space
            Case 48 To 57: rankStr = Format(code - 47, "000") ' 0..9 -> 001..010
            Case 97: rankStr = "011"   ' a
            Case 224: rankStr = "012"  ' à
            Case 7843: rankStr = "013" ' ả
            Case 227: rankStr = "014"  ' ã
            Case 225: rankStr = "015"  ' á
            Case 7841: rankStr = "016" ' ạ
            Case 259: rankStr = "017"  ' ă
            Case 7857: rankStr = "018" ' ằ
            Case 7859: rankStr = "019" ' ẳ
            Case 7861: rankStr = "020" ' ẵ
            Case 7855: rankStr = "021" ' ắ
            Case 7863: rankStr = "022" ' ặ
            Case 226: rankStr = "023"  ' â
            Case 7847: rankStr = "024" ' ầ
            Case 7849: rankStr = "025" ' ẩ
            Case 7851: rankStr = "026" ' ẫ
            Case 7845: rankStr = "027" ' ấ
            Case 7853: rankStr = "028" ' ậ
            Case 98: rankStr = "029"   ' b
            Case 99: rankStr = "030"   ' c
            Case 100: rankStr = "031"  ' d
            Case 273: rankStr = "032"  ' đ
            Case 101: rankStr = "033"  ' e
            Case 232: rankStr = "034"  ' è
            Case 7867: rankStr = "035" ' ẻ
            Case 7869: rankStr = "036" ' ẽ
            Case 233: rankStr = "037"  ' é
            Case 7865: rankStr = "038" ' ẹ
            Case 234: rankStr = "039"  ' ê
            Case 7873: rankStr = "040" ' ề
            Case 7875: rankStr = "041" ' ể
            Case 7877: rankStr = "042" ' ễ
            Case 7871: rankStr = "043" ' ế
            Case 7879: rankStr = "044" ' ệ
            Case 102: rankStr = "045"  ' f
            Case 103: rankStr = "046"  ' g
            Case 104: rankStr = "047"  ' h
            Case 105: rankStr = "048"  ' i
            Case 236: rankStr = "049"  ' ì
            Case 7881: rankStr = "050" ' ỉ
            Case 297: rankStr = "051"  ' ĩ
            Case 237: rankStr = "052"  ' í
            Case 7883: rankStr = "053" ' ị
            Case 106: rankStr = "054"  ' j
            Case 107: rankStr = "055"  ' k
            Case 108: rankStr = "056"  ' l
            Case 109: rankStr = "057"  ' m
            Case 110: rankStr = "058"  ' n
            Case 111: rankStr = "059"  ' o
            Case 242: rankStr = "060"  ' ò
            Case 7887: rankStr = "061" ' ỏ
            Case 245: rankStr = "062"  ' õ
            Case 243: rankStr = "063"  ' ó
            Case 7885: rankStr = "064" ' ọ
            Case 244: rankStr = "065"  ' ô
            Case 7891: rankStr = "066" ' ồ
            Case 7893: rankStr = "067" ' ổ
            Case 7895: rankStr = "068" ' ỗ
            Case 7889: rankStr = "069" ' ố
            Case 7897: rankStr = "070" ' ộ
            Case 417: rankStr = "071"  ' ơ
            Case 7901: rankStr = "072" ' ờ
            Case 7903: rankStr = "073" ' ở
            Case 7905: rankStr = "074" ' ỡ
            Case 7899: rankStr = "075" ' ớ
            Case 7907: rankStr = "076" ' ợ
            Case 112: rankStr = "077"  ' p
            Case 113: rankStr = "078"  ' q
            Case 114: rankStr = "079"  ' r
            Case 115: rankStr = "080"  ' s
            Case 116: rankStr = "081"  ' t
            Case 117: rankStr = "082"  ' u
            Case 249: rankStr = "083"  ' ù
            Case 7911: rankStr = "084" ' ủ
            Case 361: rankStr = "085"  ' ũ
            Case 250: rankStr = "086"  ' ú
            Case 7909: rankStr = "087" ' ụ
            Case 432: rankStr = "088"  ' ư
            Case 7915: rankStr = "089" ' ừ
            Case 7917: rankStr = "090" ' ử
            Case 7919: rankStr = "091" ' ữ
            Case 7913: rankStr = "092" ' ứ
            Case 7921: rankStr = "093" ' ự
            Case 118: rankStr = "094"  ' v
            Case 119: rankStr = "095"  ' w
            Case 120: rankStr = "096"  ' x
            Case 121: rankStr = "097"  ' y
            Case 7923: rankStr = "098" ' ỳ
            Case 7927: rankStr = "099" ' ỷ
            Case 7929: rankStr = "100" ' ỹ
            Case 253: rankStr = "101"  ' ý
            Case 7925: rankStr = "102" ' ỵ
            Case 122: rankStr = "103"  ' z
            Case Else
                rankStr = "9" & ch
        End Select
        res = res & rankStr
    Next i
    VNWordKey = res
End Function

' ==============================================================================
' CHUYEN MA FONT: TCVN3 <-> UNICODE & VNI-WINDOWS <-> UNICODE
' ==============================================================================
Private Sub GetTCVN3Arrays(ByRef tcvnCodes As Variant, ByRef uniCodes As Variant)
    ' 67 ky tu thuong + 7 ky tu hoa dac trung cua TCVN3 (AW, AA, EE, OO, OW, UW, DD)
    tcvnCodes = Array( _
        181, 184, 182, 183, 185, 168, 187, 190, 188, 189, 198, 169, 199, 202, 200, 201, 203, _
        174, _
        204, 208, 206, 207, 209, 170, 210, 213, 211, 212, 214, _
        215, 221, 216, 220, 222, _
        223, 227, 225, 226, 228, 171, 229, 232, 230, 231, 233, 172, 234, 237, 235, 236, 238, _
        239, 243, 241, 242, 244, 173, 245, 248, 246, 247, 249, _
        250, 253, 251, 252, 254, _
        161, 162, 163, 164, 165, 166, 167)

    uniCodes = Array( _
        224, 225, 7843, 227, 7841, 259, 7857, 7855, 7859, 7861, 7863, 226, 7847, 7845, 7849, 7851, 7853, _
        273, _
        232, 233, 7867, 7869, 7865, 234, 7873, 7871, 7875, 7877, 7879, _
        236, 237, 7881, 297, 7883, _
        242, 243, 7887, 245, 7885, 244, 7891, 7889, 7893, 7895, 7897, 417, 7901, 7899, 7903, 7905, 7907, _
        249, 250, 7911, 361, 7909, 432, 7915, 7913, 7917, 7919, 7921, _
        7923, 253, 7927, 7929, 7925, _
        258, 194, 202, 212, 416, 431, 272)
End Sub

Private Function ConvertTCVN3ToUnicode(ByVal s As String) As String
    Dim tcvnCodes As Variant, uniCodes As Variant
    Dim i As Long, ch As String, code As Long, idx As Long, res As String
    Call GetTCVN3Arrays(tcvnCodes, uniCodes)
    res = ""
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        code = AscW(ch)
        If code >= 161 And code <= 254 Then
            For idx = LBound(tcvnCodes) To UBound(tcvnCodes)
                If tcvnCodes(idx) = code Then
                    ch = ChrW(uniCodes(idx))
                    Exit For
                End If
            Next idx
        End If
        res = res & ch
    Next i
    ConvertTCVN3ToUnicode = res
End Function

Private Function ConvertUnicodeToTCVN3(ByVal s As String) As String
    Dim tcvnCodes As Variant, uniCodes As Variant
    Dim arrLo As Variant, arrHi As Variant, arrBLo As Variant, arrBHi As Variant
    Dim i As Long
    Call GetTCVN3Arrays(tcvnCodes, uniCodes)
    Call GetVNUnicodeArrays(arrLo, arrHi, arrBLo, arrBHi)

    ' Chuyen 7 ky tu hoa dac trung truoc
    For i = 67 To 73
        s = Replace(s, ChrW(uniCodes(i)), ChrW(tcvnCodes(i)), 1, -1, vbBinaryCompare)
    Next i
    ' Chuyen cac ky tu hoa co dau ve ma TCVN3 tuong ung
    For i = LBound(arrHi) To UBound(arrHi)
        If InStr(1, s, ChrW(arrHi(i)), vbBinaryCompare) > 0 Then
            s = Replace(s, ChrW(arrHi(i)), ChrW(tcvnCodes(i)), 1, -1, vbBinaryCompare)
        End If
    Next i
    ' Chuyen 67 ky tu thuong
    For i = 0 To 66
        If InStr(1, s, ChrW(uniCodes(i)), vbBinaryCompare) > 0 Then
            s = Replace(s, ChrW(uniCodes(i)), ChrW(tcvnCodes(i)), 1, -1, vbBinaryCompare)
        End If
    Next i
    ConvertUnicodeToTCVN3 = s
End Function

Private Sub GetVNILists(ByRef vniArr() As String, ByRef uniArr() As Long)
    ' Sap xep 2-ky-tu truoc, 1-ky-tu sau de chuyen VNI -> Unicode khong bi thay nham
    Dim idx As Long
    ReDim vniArr(0 To 133)
    ReDim uniArr(0 To 133)
    idx = 0

    ' --- 2-CHAR LOWERCASE ---
    vniArr(idx) = "a" & ChrW(248): uniArr(idx) = 224: idx = idx + 1 ' à
    vniArr(idx) = "a" & ChrW(249): uniArr(idx) = 225: idx = idx + 1 ' á
    vniArr(idx) = "a" & ChrW(251): uniArr(idx) = 7843: idx = idx + 1 ' ả
    vniArr(idx) = "a" & ChrW(245): uniArr(idx) = 227: idx = idx + 1 ' ã
    vniArr(idx) = "a" & ChrW(239): uniArr(idx) = 7841: idx = idx + 1 ' ạ
    vniArr(idx) = "a" & ChrW(234): uniArr(idx) = 259: idx = idx + 1 ' ă
    vniArr(idx) = "a" & ChrW(232): uniArr(idx) = 7857: idx = idx + 1 ' ằ
    vniArr(idx) = "a" & ChrW(233): uniArr(idx) = 7855: idx = idx + 1 ' ắ
    vniArr(idx) = "a" & ChrW(250): uniArr(idx) = 7859: idx = idx + 1 ' ẳ
    vniArr(idx) = "a" & ChrW(252): uniArr(idx) = 7861: idx = idx + 1 ' ẵ
    vniArr(idx) = "a" & ChrW(235): uniArr(idx) = 7863: idx = idx + 1 ' ặ
    vniArr(idx) = "a" & ChrW(226): uniArr(idx) = 226: idx = idx + 1 ' â
    vniArr(idx) = "a" & ChrW(224): uniArr(idx) = 7847: idx = idx + 1 ' ầ
    vniArr(idx) = "a" & ChrW(225): uniArr(idx) = 7845: idx = idx + 1 ' ấ
    vniArr(idx) = "a" & ChrW(229): uniArr(idx) = 7849: idx = idx + 1 ' ẩ
    vniArr(idx) = "a" & ChrW(227): uniArr(idx) = 7851: idx = idx + 1 ' ẫ
    vniArr(idx) = "a" & ChrW(228): uniArr(idx) = 7853: idx = idx + 1 ' ậ

    vniArr(idx) = "e" & ChrW(248): uniArr(idx) = 232: idx = idx + 1 ' è
    vniArr(idx) = "e" & ChrW(249): uniArr(idx) = 233: idx = idx + 1 ' é
    vniArr(idx) = "e" & ChrW(251): uniArr(idx) = 7867: idx = idx + 1 ' ẻ
    vniArr(idx) = "e" & ChrW(245): uniArr(idx) = 7869: idx = idx + 1 ' ẽ
    vniArr(idx) = "e" & ChrW(239): uniArr(idx) = 7865: idx = idx + 1 ' ẹ
    vniArr(idx) = "e" & ChrW(226): uniArr(idx) = 234: idx = idx + 1 ' ê
    vniArr(idx) = "e" & ChrW(224): uniArr(idx) = 7873: idx = idx + 1 ' ề
    vniArr(idx) = "e" & ChrW(225): uniArr(idx) = 7871: idx = idx + 1 ' ế
    vniArr(idx) = "e" & ChrW(229): uniArr(idx) = 7875: idx = idx + 1 ' ể
    vniArr(idx) = "e" & ChrW(227): uniArr(idx) = 7877: idx = idx + 1 ' ễ
    vniArr(idx) = "e" & ChrW(228): uniArr(idx) = 7879: idx = idx + 1 ' ệ

    vniArr(idx) = "o" & ChrW(248): uniArr(idx) = 242: idx = idx + 1 ' ò
    vniArr(idx) = "o" & ChrW(249): uniArr(idx) = 243: idx = idx + 1 ' ó
    vniArr(idx) = "o" & ChrW(251): uniArr(idx) = 7887: idx = idx + 1 ' ỏ
    vniArr(idx) = "o" & ChrW(245): uniArr(idx) = 245: idx = idx + 1 ' õ
    vniArr(idx) = "o" & ChrW(239): uniArr(idx) = 7885: idx = idx + 1 ' ọ
    vniArr(idx) = "o" & ChrW(226): uniArr(idx) = 244: idx = idx + 1 ' ô
    vniArr(idx) = "o" & ChrW(224): uniArr(idx) = 7891: idx = idx + 1 ' ồ
    vniArr(idx) = "o" & ChrW(225): uniArr(idx) = 7889: idx = idx + 1 ' ố
    vniArr(idx) = "o" & ChrW(229): uniArr(idx) = 7893: idx = idx + 1 ' ổ
    vniArr(idx) = "o" & ChrW(227): uniArr(idx) = 7895: idx = idx + 1 ' ỗ
    vniArr(idx) = "o" & ChrW(228): uniArr(idx) = 7897: idx = idx + 1 ' ộ
    vniArr(idx) = ChrW(244) & ChrW(248): uniArr(idx) = 7901: idx = idx + 1 ' ờ
    vniArr(idx) = ChrW(244) & ChrW(249): uniArr(idx) = 7899: idx = idx + 1 ' ớ
    vniArr(idx) = ChrW(244) & ChrW(251): uniArr(idx) = 7903: idx = idx + 1 ' ở
    vniArr(idx) = ChrW(244) & ChrW(245): uniArr(idx) = 7905: idx = idx + 1 ' ỡ
    vniArr(idx) = ChrW(244) & ChrW(239): uniArr(idx) = 7907: idx = idx + 1 ' ợ

    vniArr(idx) = "u" & ChrW(248): uniArr(idx) = 249: idx = idx + 1 ' ù
    vniArr(idx) = "u" & ChrW(249): uniArr(idx) = 250: idx = idx + 1 ' ú
    vniArr(idx) = "u" & ChrW(251): uniArr(idx) = 7911: idx = idx + 1 ' ủ
    vniArr(idx) = "u" & ChrW(245): uniArr(idx) = 361: idx = idx + 1 ' ũ
    vniArr(idx) = "u" & ChrW(239): uniArr(idx) = 7909: idx = idx + 1 ' ụ
    vniArr(idx) = ChrW(246) & ChrW(248): uniArr(idx) = 7915: idx = idx + 1 ' ừ
    vniArr(idx) = ChrW(246) & ChrW(249): uniArr(idx) = 7913: idx = idx + 1 ' ứ
    vniArr(idx) = ChrW(246) & ChrW(251): uniArr(idx) = 7917: idx = idx + 1 ' ử
    vniArr(idx) = ChrW(246) & ChrW(245): uniArr(idx) = 7919: idx = idx + 1 ' ữ
    vniArr(idx) = ChrW(246) & ChrW(239): uniArr(idx) = 7921: idx = idx + 1 ' ự

    vniArr(idx) = "y" & ChrW(248): uniArr(idx) = 7923: idx = idx + 1 ' ỳ
    vniArr(idx) = "y" & ChrW(249): uniArr(idx) = 253: idx = idx + 1 ' ý
    vniArr(idx) = "y" & ChrW(251): uniArr(idx) = 7927: idx = idx + 1 ' ỷ
    vniArr(idx) = "y" & ChrW(245): uniArr(idx) = 7929: idx = idx + 1 ' ỹ
    vniArr(idx) = "y" & ChrW(238): uniArr(idx) = 7925: idx = idx + 1 ' ỵ

    ' --- 2-CHAR UPPERCASE ---
    vniArr(idx) = "A" & ChrW(216): uniArr(idx) = 192: idx = idx + 1 ' À
    vniArr(idx) = "A" & ChrW(217): uniArr(idx) = 193: idx = idx + 1 ' Á
    vniArr(idx) = "A" & ChrW(219): uniArr(idx) = 7842: idx = idx + 1 ' Ả
    vniArr(idx) = "A" & ChrW(213): uniArr(idx) = 195: idx = idx + 1 ' Ã
    vniArr(idx) = "A" & ChrW(207): uniArr(idx) = 7840: idx = idx + 1 ' Ạ
    vniArr(idx) = "A" & ChrW(202): uniArr(idx) = 258: idx = idx + 1 ' Ă
    vniArr(idx) = "A" & ChrW(200): uniArr(idx) = 7856: idx = idx + 1 ' Ằ
    vniArr(idx) = "A" & ChrW(201): uniArr(idx) = 7854: idx = idx + 1 ' Ắ
    vniArr(idx) = "A" & ChrW(218): uniArr(idx) = 7858: idx = idx + 1 ' Ẳ
    vniArr(idx) = "A" & ChrW(220): uniArr(idx) = 7860: idx = idx + 1 ' Ẵ
    vniArr(idx) = "A" & ChrW(203): uniArr(idx) = 7862: idx = idx + 1 ' Ặ
    vniArr(idx) = "A" & ChrW(194): uniArr(idx) = 194: idx = idx + 1 ' Â
    vniArr(idx) = "A" & ChrW(192): uniArr(idx) = 7846: idx = idx + 1 ' Ầ
    vniArr(idx) = "A" & ChrW(193): uniArr(idx) = 7844: idx = idx + 1 ' Ấ
    vniArr(idx) = "A" & ChrW(197): uniArr(idx) = 7848: idx = idx + 1 ' Ẩ
    vniArr(idx) = "A" & ChrW(195): uniArr(idx) = 7850: idx = idx + 1 ' Ẫ
    vniArr(idx) = "A" & ChrW(196): uniArr(idx) = 7852: idx = idx + 1 ' Ậ

    vniArr(idx) = "E" & ChrW(216): uniArr(idx) = 200: idx = idx + 1 ' È
    vniArr(idx) = "E" & ChrW(217): uniArr(idx) = 201: idx = idx + 1 ' É
    vniArr(idx) = "E" & ChrW(219): uniArr(idx) = 7866: idx = idx + 1 ' Ẻ
    vniArr(idx) = "E" & ChrW(213): uniArr(idx) = 7868: idx = idx + 1 ' Ẽ
    vniArr(idx) = "E" & ChrW(207): uniArr(idx) = 7864: idx = idx + 1 ' Ẹ
    vniArr(idx) = "E" & ChrW(194): uniArr(idx) = 202: idx = idx + 1 ' Ê
    vniArr(idx) = "E" & ChrW(192): uniArr(idx) = 7872: idx = idx + 1 ' Ề
    vniArr(idx) = "E" & ChrW(193): uniArr(idx) = 7870: idx = idx + 1 ' Ế
    vniArr(idx) = "E" & ChrW(197): uniArr(idx) = 7874: idx = idx + 1 ' Ể
    vniArr(idx) = "E" & ChrW(195): uniArr(idx) = 7876: idx = idx + 1 ' Ễ
    vniArr(idx) = "E" & ChrW(196): uniArr(idx) = 7878: idx = idx + 1 ' Ệ

    vniArr(idx) = "O" & ChrW(216): uniArr(idx) = 210: idx = idx + 1 ' Ò
    vniArr(idx) = "O" & ChrW(217): uniArr(idx) = 211: idx = idx + 1 ' Ó
    vniArr(idx) = "O" & ChrW(219): uniArr(idx) = 7886: idx = idx + 1 ' Ỏ
    vniArr(idx) = "O" & ChrW(213): uniArr(idx) = 213: idx = idx + 1 ' Õ
    vniArr(idx) = "O" & ChrW(207): uniArr(idx) = 7884: idx = idx + 1 ' Ọ
    vniArr(idx) = "O" & ChrW(194): uniArr(idx) = 212: idx = idx + 1 ' Ô
    vniArr(idx) = "O" & ChrW(192): uniArr(idx) = 7890: idx = idx + 1 ' Ồ
    vniArr(idx) = "O" & ChrW(193): uniArr(idx) = 7888: idx = idx + 1 ' Ố
    vniArr(idx) = "O" & ChrW(197): uniArr(idx) = 7892: idx = idx + 1 ' Ổ
    vniArr(idx) = "O" & ChrW(195): uniArr(idx) = 7894: idx = idx + 1 ' Ỗ
    vniArr(idx) = "O" & ChrW(196): uniArr(idx) = 7896: idx = idx + 1 ' Ộ
    vniArr(idx) = ChrW(212) & ChrW(216): uniArr(idx) = 7900: idx = idx + 1 ' Ờ
    vniArr(idx) = ChrW(212) & ChrW(217): uniArr(idx) = 7898: idx = idx + 1 ' Ớ
    vniArr(idx) = ChrW(212) & ChrW(219): uniArr(idx) = 7902: idx = idx + 1 ' Ở
    vniArr(idx) = ChrW(212) & ChrW(213): uniArr(idx) = 7904: idx = idx + 1 ' Ỡ
    vniArr(idx) = ChrW(212) & ChrW(207): uniArr(idx) = 7906: idx = idx + 1 ' Ợ

    vniArr(idx) = "U" & ChrW(216): uniArr(idx) = 217: idx = idx + 1 ' Ù
    vniArr(idx) = "U" & ChrW(217): uniArr(idx) = 218: idx = idx + 1 ' Ú
    vniArr(idx) = "U" & ChrW(219): uniArr(idx) = 7910: idx = idx + 1 ' Ủ
    vniArr(idx) = "U" & ChrW(213): uniArr(idx) = 360: idx = idx + 1 ' Ũ
    vniArr(idx) = "U" & ChrW(207): uniArr(idx) = 7908: idx = idx + 1 ' Ụ
    vniArr(idx) = ChrW(214) & ChrW(216): uniArr(idx) = 7914: idx = idx + 1 ' Ừ
    vniArr(idx) = ChrW(214) & ChrW(217): uniArr(idx) = 7912: idx = idx + 1 ' Ứ
    vniArr(idx) = ChrW(214) & ChrW(219): uniArr(idx) = 7916: idx = idx + 1 ' Ử
    vniArr(idx) = ChrW(214) & ChrW(213): uniArr(idx) = 7918: idx = idx + 1 ' Ữ
    vniArr(idx) = ChrW(214) & ChrW(207): uniArr(idx) = 7920: idx = idx + 1 ' Ự

    vniArr(idx) = "Y" & ChrW(216): uniArr(idx) = 7922: idx = idx + 1 ' Ỳ
    vniArr(idx) = "Y" & ChrW(217): uniArr(idx) = 221: idx = idx + 1 ' Ý
    vniArr(idx) = "Y" & ChrW(219): uniArr(idx) = 7926: idx = idx + 1 ' Ỷ
    vniArr(idx) = "Y" & ChrW(213): uniArr(idx) = 7928: idx = idx + 1 ' Ỹ
    vniArr(idx) = "Y" & ChrW(206): uniArr(idx) = 7924: idx = idx + 1 ' Ỵ

    ' --- 1-CHAR (LOWERCASE & UPPERCASE) ---
    vniArr(idx) = ChrW(241): uniArr(idx) = 273: idx = idx + 1 ' đ
    vniArr(idx) = ChrW(209): uniArr(idx) = 272: idx = idx + 1 ' Đ
    vniArr(idx) = ChrW(236): uniArr(idx) = 236: idx = idx + 1 ' ì
    vniArr(idx) = ChrW(237): uniArr(idx) = 237: idx = idx + 1 ' í
    vniArr(idx) = ChrW(230): uniArr(idx) = 7881: idx = idx + 1 ' ỉ
    vniArr(idx) = ChrW(243): uniArr(idx) = 297: idx = idx + 1 ' ĩ
    vniArr(idx) = ChrW(242): uniArr(idx) = 7883: idx = idx + 1 ' ị
    vniArr(idx) = ChrW(204): uniArr(idx) = 204: idx = idx + 1 ' Ì
    vniArr(idx) = ChrW(205): uniArr(idx) = 205: idx = idx + 1 ' Í
    vniArr(idx) = ChrW(198): uniArr(idx) = 7880: idx = idx + 1 ' Ỉ
    vniArr(idx) = ChrW(211): uniArr(idx) = 296: idx = idx + 1 ' Ĩ
    vniArr(idx) = ChrW(210): uniArr(idx) = 7882: idx = idx + 1 ' Ị
    vniArr(idx) = ChrW(244): uniArr(idx) = 417: idx = idx + 1 ' ơ
    vniArr(idx) = ChrW(212): uniArr(idx) = 416: idx = idx + 1 ' Ơ
    vniArr(idx) = ChrW(246): uniArr(idx) = 432: idx = idx + 1 ' ư
    vniArr(idx) = ChrW(214): uniArr(idx) = 431: idx = idx + 1 ' Ư
End Sub

Private Function ConvertVNIToUnicode(ByVal s As String) As String
    Dim vniArr() As String, uniArr() As Long, i As Long
    Call GetVNILists(vniArr, uniArr)
    For i = LBound(vniArr) To UBound(vniArr)
        If InStr(1, s, vniArr(i), vbBinaryCompare) > 0 Then
            s = Replace(s, vniArr(i), ChrW(uniArr(i)), 1, -1, vbBinaryCompare)
        End If
    Next i
    ConvertVNIToUnicode = s
End Function

Private Function ConvertUnicodeToVNI(ByVal s As String) As String
    Dim vniArr() As String, uniArr() As Long, i As Long
    Call GetVNILists(vniArr, uniArr)
    ' Duyet tu cuoi ve dau (1-char truoc hay 2-char truoc deu an toan vi nguon la Unicode,
    ' nhung tranh thay nham ky tu Unicode trung ma 192..255 bang cach duyet tung ky tu)
    Dim pos As Long, ch As String, code As Long, res As String, found As Boolean
    res = ""
    For pos = 1 To Len(s)
        ch = Mid(s, pos, 1)
        code = AscW(ch)
        If code > 127 Then
            found = False
            For i = LBound(uniArr) To UBound(uniArr)
                If uniArr(i) = code Then
                    res = res & vniArr(i)
                    found = True
                    Exit For
                End If
            Next i
            If Not found Then res = res & ch
        Else
            res = res & ch
        End If
    Next pos
    ConvertUnicodeToVNI = res
End Function
