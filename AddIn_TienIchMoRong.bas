Attribute VB_Name = "ModTienIchMoRong"
Option Explicit

#If VBA7 Then
    Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
#Else
    Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal uType As Long) As Long
#End If

Public gIn2MatMode As Long ' 0 = In 2 mat, 1 = Chi in Le, 2 = Chi in Chan
Public gIn2MatSheet As Worksheet
Public gIn2MatTotalPages As Long

' ==============================================================================
' MODULE: RA SOAT DINH DANG, QUAN LY BAO MAT & IN AN XUAT BAN (IN 2 MAT)
' ==============================================================================

' --- RIBBON CALLBACKS: RA SOAT DINH DANG ---
Public Sub Ribbon_ToMauTrungLap(control As IRibbonControl)
    Call ToMauTrungLap
End Sub

Public Sub Ribbon_XoaDongTrong(control As IRibbonControl)
    Call XoaDongTrong
End Sub

Public Sub Ribbon_KeKhungChuan(control As IRibbonControl)
    Call KeKhungChuan
End Sub

Public Sub Ribbon_AutoFitDong(control As IRibbonControl)
    Call AutoFitDong
End Sub

Public Sub Ribbon_XoaMauNen(control As IRibbonControl)
    Call XoaMauNen
End Sub

' --- RIBBON CALLBACKS: QUAN LY BAO MAT ---
Public Sub Ribbon_KhoaSheet(control As IRibbonControl)
    Call KhoaSheetHienTai
End Sub

Public Sub Ribbon_MoKhoaSheet(control As IRibbonControl)
    Call MoKhoaSheetHienTai
End Sub

Public Sub Ribbon_KhoaCongThuc(control As IRibbonControl)
    Call KhoaChiCongThuc
End Sub

Public Sub Ribbon_HienTatCaSheet(control As IRibbonControl)
    Call HienTatCaSheet
End Sub

Public Sub Ribbon_TaoMucLucSheet(control As IRibbonControl)
    Call TaoMucLucSheet
End Sub

' --- RIBBON CALLBACKS: IN AN XUAT BAN ---
Public Sub Ribbon_In2MatThuCong(control As IRibbonControl)
    Call In2MatThuCong
End Sub

Public Sub Ribbon_InTrangLe(control As IRibbonControl)
    Call InTrangLeHoacChan(True)
End Sub

Public Sub Ribbon_InTrangChan(control As IRibbonControl)
    Call InTrangLeHoacChan(False)
End Sub

Public Sub Ribbon_XuatPDFSheet(control As IRibbonControl)
    Call XuatPDF(False)
End Sub

Public Sub Ribbon_XuatPDFAll(control As IRibbonControl)
    Call XuatPDF(True)
End Sub

Public Sub Ribbon_CanTrangIn(control As IRibbonControl)
    Call CanTrangInVuaNgang
End Sub

' --- RIBBON CALLBACK: THONG TIN TAC GIA ---
Public Sub Ribbon_ThongTinTacGia(control As IRibbonControl)
    Call HienThongTinTacGia
End Sub

' --- RIBBON CALLBACKS: HOAN DOI (SWAP) ---
Public Sub Ribbon_HoanDoiMau2O(control As IRibbonControl)
    Call HoanDoiMau2O
End Sub

Public Sub Ribbon_HoanDoi2Vung(control As IRibbonControl)
    Call HoanDoi2Vung
End Sub

Public Sub Ribbon_HoanDoi2Hang(control As IRibbonControl)
    Call HoanDoi2Hang
End Sub

Public Sub Ribbon_HoanDoi2Cot(control As IRibbonControl)
    Call HoanDoi2Cot
End Sub

' --- RIBBON CALLBACKS: DI CHUYEN HANG / COT / PHAM VI ---
Public Sub Ribbon_DiChuyenLen(control As IRibbonControl)
    Call DiChuyenHang(-1)
End Sub

Public Sub Ribbon_DiChuyenXuong(control As IRibbonControl)
    Call DiChuyenHang(1)
End Sub

Public Sub Ribbon_DiChuyenTrai(control As IRibbonControl)
    Call DiChuyenCot(-1)
End Sub

Public Sub Ribbon_DiChuyenPhai(control As IRibbonControl)
    Call DiChuyenCot(1)
End Sub

Public Sub Ribbon_MoveRangeUp(control As IRibbonControl)
    Call DiChuyenPhamVi(-1, 0)
End Sub

Public Sub Ribbon_MoveRangeDown(control As IRibbonControl)
    Call DiChuyenPhamVi(1, 0)
End Sub

Public Sub Ribbon_MoveRangeLeft(control As IRibbonControl)
    Call DiChuyenPhamVi(0, -1)
End Sub

Public Sub Ribbon_MoveRangeRight(control As IRibbonControl)
    Call DiChuyenPhamVi(0, 1)
End Sub

Public Sub Ribbon_MoveRangeToTarget(control As IRibbonControl)
    Call DiChuyenPhamViDenViTri
End Sub

' --- RIBBON CALLBACKS: THEM COT / THEM HANG NHANH ---
Public Sub Ribbon_ThemCotTrai(control As IRibbonControl)
    Call ThemCotNhanh(1, False)
End Sub

Public Sub Ribbon_ThemCotPhai(control As IRibbonControl)
    Call ThemCotNhanh(1, True)
End Sub

Public Sub Ribbon_ThemNhieuCot(control As IRibbonControl)
    Call ThemNhieuCotTuyChon
End Sub

Public Sub Ribbon_ThemHangTren(control As IRibbonControl)
    Call ThemHangNhanh(False)
End Sub

Public Sub Ribbon_ThemHangDuoi(control As IRibbonControl)
    Call ThemHangNhanh(True)
End Sub

' ==============================================================================
' HAM HO TRO: LAY VUNG CHON AN TOAN
' ==============================================================================
Private Function GetSafeRng() As Range
    Dim rng As Range
    If ActiveWindow Is Nothing Then Exit Function
    If TypeName(Selection) <> "Range" Then
        MsgBox "Vui long boi den vung o du lieu truoc khi chay!", vbExclamation, "Thong bao"
        Exit Function
    End If
    Set rng = Selection
    If rng.Cells.Count > 100000 Then
        Set rng = Intersect(rng, ActiveSheet.UsedRange)
    End If
    If rng Is Nothing Then
        MsgBox "Vung chon khong co du lieu!", vbExclamation, "Thong bao"
        Exit Function
    End If
    Set GetSafeRng = rng
End Function

' ==============================================================================
' NHOM 1: RA SOAT DINH DANG
' ==============================================================================
Public Sub ToMauTrungLap()
    Dim rng As Range, cell As Range, dict As Object, key As String
    Dim dupCount As Long
    Set rng = GetSafeRng()
    If rng Is Nothing Then Exit Sub

    Set dict = CreateObject("Scripting.Dictionary")
    Application.ScreenUpdating = False

    For Each cell In rng.Cells
        key = UCase(Trim(CStr(cell.Value)))
        If key <> "" Then
            If dict.exists(key) Then
                dict(key) = dict(key) + 1
            Else
                dict.Add key, 1
            End If
        End If
    Next cell

    dupCount = 0
    For Each cell In rng.Cells
        key = UCase(Trim(CStr(cell.Value)))
        If key <> "" Then
            If dict(key) > 1 Then
                cell.Interior.Color = RGB(255, 230, 153) ' Vang nhat noi bat
                dupCount = dupCount + 1
            End If
        End If
    Next cell

    Application.ScreenUpdating = True
    If dupCount > 0 Then
        MsgBox "Phat hien va da to mau vang " & dupCount & " o bi trung lap!", vbInformation, "Ra Soat Trung Lap"
    Else
        MsgBox "Khong co gia tri nao bi trung lap trong vung chon!", vbInformation, "Ra Soat Trung Lap"
    End If
End Sub

Public Sub XoaDongTrong()
    Dim rng As Range, r As Long, delCnt As Long
    Dim ans As VbMsgBoxResult
    Set rng = GetSafeRng()
    If rng Is Nothing Then Exit Sub

    ans = MsgBox("Ban co chac chan muon XOA cac dong trong hoan toan trong vung " & rng.Address(False, False) & " khong?", vbYesNo + vbQuestion, "Xoa Dong Trong")
    If ans <> vbYes Then Exit Sub

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    delCnt = 0
    For r = rng.Rows.Count To 1 Step -1
        If Application.WorksheetFunction.CountA(rng.Rows(r)) = 0 Then
            rng.Rows(r).EntireRow.Delete
            delCnt = delCnt + 1
        End If
    Next r
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da xoa " & delCnt & " dong trong!", vbInformation, "Xoa Dong Trong"
End Sub

Public Sub KeKhungChuan()
    Dim rng As Range
    Set rng = GetSafeRng()
    If rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    With rng
        .Font.Name = "Times New Roman"
        .VerticalAlignment = xlCenter
        .WrapText = True
        With .Borders
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(0, 0, 0)
        End With
        .BorderAround xlContinuous, xlMedium, xlColorIndexAutomatic
    End With
    Application.ScreenUpdating = True
End Sub

Public Sub AutoFitDong()
    Dim rng As Range, r As Range
    Set rng = GetSafeRng()
    If rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    rng.WrapText = True
    rng.EntireRow.AutoFit
    For Each r In rng.Rows
        If r.RowHeight < 400 Then
            r.RowHeight = r.RowHeight + 4
        End If
    Next r
    Application.ScreenUpdating = True
End Sub

Public Sub XoaMauNen()
    Dim rng As Range
    Set rng = GetSafeRng()
    If rng Is Nothing Then Exit Sub
    rng.Interior.ColorIndex = xlNone
End Sub

' ==============================================================================
' NHOM 2: QUAN LY BAO MAT
' ==============================================================================
Public Sub KhoaSheetHienTai()
    Dim ws As Worksheet, pwd As String
    If ActiveSheet Is Nothing Then Exit Sub
    Set ws = ActiveSheet

    If ws.ProtectContents Then
        MsgBox "Sheet '" & ws.Name & "' dang duoc khoa san!", vbInformation, "Bao Mat"
        Exit Sub
    End If

    pwd = InputBox("Nhap mat khau khoa Sheet '" & ws.Name & "' (de trong neu khoa khong can mat khau):", "KHOA SHEET")
    If StrPtr(pwd) = 0 Then Exit Sub ' Nhan Cancel

    ws.Protect Password:=pwd, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
               AllowFiltering:=True, AllowSorting:=True, AllowFormattingRows:=True, AllowFormattingColumns:=True
    MsgBox "Da khoa bao ve Sheet '" & ws.Name & "'!", vbInformation, "Bao Mat"
End Sub

Public Sub MoKhoaSheetHienTai()
    Dim ws As Worksheet, pwd As String
    If ActiveSheet Is Nothing Then Exit Sub
    Set ws = ActiveSheet

    If Not ws.ProtectContents Then
        MsgBox "Sheet '" & ws.Name & "' dang mo, khong bi khoa!", vbInformation, "Bao Mat"
        Exit Sub
    End If

    On Error Resume Next
    ws.Unprotect Password:=""
    If Not ws.ProtectContents Then
        On Error GoTo 0
        MsgBox "Da mo khoa Sheet '" & ws.Name & "'!", vbInformation, "Bao Mat"
        Exit Sub
    End If
    On Error GoTo 0

    pwd = InputBox("Nhap mat khau de mo khoa Sheet '" & ws.Name & "':", "MO KHOA SHEET")
    If StrPtr(pwd) = 0 Then Exit Sub

    On Error Resume Next
    ws.Unprotect Password:=pwd
    If ws.ProtectContents Then
        MsgBox "Mat khau khong dung! Khong the mo khoa Sheet.", vbCritical, "Loi"
    Else
        MsgBox "Da mo khoa Sheet '" & ws.Name & "' thanh cong!", vbInformation, "Bao Mat"
    End If
    On Error GoTo 0
End Sub

Public Sub KhoaChiCongThuc()
    Dim ws As Worksheet, rngF As Range, pwd As String
    If ActiveSheet Is Nothing Then Exit Sub
    Set ws = ActiveSheet

    If ws.ProtectContents Then
        MsgBox "Vui long mo khoa Sheet truoc khi thiet lap khoa cong thuc!", vbExclamation, "Bao Mat"
        Exit Sub
    End If

    On Error Resume Next
    Set rngF = ws.Cells.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0

    If rngF Is Nothing Then
        MsgBox "Sheet '" & ws.Name & "' khong co o cong thuc nao!", vbInformation, "Khoa Cong Thuc"
        Exit Sub
    End If

    pwd = InputBox("Nhap mat khau khoa cac o cong thuc tren Sheet '" & ws.Name & "' (co the de trong):", "KHOA CONG THUC")
    If StrPtr(pwd) = 0 Then Exit Sub

    Application.ScreenUpdating = False
    ws.Cells.Locked = False
    rngF.Locked = True
    ws.Protect Password:=pwd, DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True
    Application.ScreenUpdating = True

    MsgBox "Da khoa " & rngF.Cells.Count & " o cong thuc! Cac o du lieu khac van nhap sua binh thuong.", vbInformation, "Khoa Cong Thuc"
End Sub

Public Sub HienTatCaSheet()
    Dim wb As Workbook, ws As Worksheet, cnt As Long
    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    cnt = 0
    Application.ScreenUpdating = False
    For Each ws In wb.Worksheets
        If ws.Visible <> xlSheetVisible Then
            ws.Visible = xlSheetVisible
            cnt = cnt + 1
        End If
    Next ws
    Application.ScreenUpdating = True
    MsgBox "Da hien " & cnt & " sheet bi an!", vbInformation, "Quan Ly Sheet"
End Sub

Public Sub TaoMucLucSheet()
    Dim wb As Workbook, wsIdx As Worksheet, ws As Worksheet
    Dim r As Long
    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error Resume Next
    Set wsIdx = wb.Sheets("MUC LUC")
    On Error GoTo 0

    If wsIdx Is Nothing Then
        Set wsIdx = wb.Sheets.Add(Before:=wb.Sheets(1))
        wsIdx.Name = "MUC LUC"
    Else
        wsIdx.Cells.Clear
        wsIdx.Move Before:=wb.Sheets(1)
    End If

    With wsIdx.Range("A1:B1")
        .Merge
        .Value = "MUC LUC CAC SHEET TRONG FILE"
        .Font.Name = "Times New Roman"
        .Font.Size = 14
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .Interior.Color = RGB(83, 141, 213)
        .Font.Color = RGB(255, 255, 255)
    End With
    wsIdx.Rows(1).RowHeight = 28

    wsIdx.Cells(2, 1).Value = "STT"
    wsIdx.Cells(2, 2).Value = "TEN SHEET (BAM DE MO NHANH)"
    With wsIdx.Range("A2:B2")
        .Font.Name = "Times New Roman"
        .Font.Size = 12
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .Interior.Color = RGB(220, 230, 241)
    End With
    wsIdx.Rows(2).RowHeight = 24

    r = 3
    For Each ws In wb.Worksheets
        If ws.Name <> "MUC LUC" And ws.Visible = xlSheetVisible Then
            wsIdx.Cells(r, 1).Value = r - 2
            wsIdx.Cells(r, 1).HorizontalAlignment = xlCenter
            wsIdx.Hyperlinks.Add Anchor:=wsIdx.Cells(r, 2), Address:="", _
                SubAddress:="'" & Replace(ws.Name, "'", "''") & "'!A1", TextToDisplay:=ws.Name
            wsIdx.Range(wsIdx.Cells(r, 1), wsIdx.Cells(r, 2)).Font.Name = "Times New Roman"
            wsIdx.Range(wsIdx.Cells(r, 1), wsIdx.Cells(r, 2)).Font.Size = 12
            wsIdx.Rows(r).RowHeight = 22
            r = r + 1
        End If
    Next ws

    With wsIdx.Range(wsIdx.Cells(2, 1), wsIdx.Cells(r - 1, 2)).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
    End With
    wsIdx.Columns("A").ColumnWidth = 8
    wsIdx.Columns("B").ColumnWidth = 38
    wsIdx.Activate

    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Da tao Muc Luc cho " & (r - 3) & " sheet!", vbInformation, "Muc Luc Sheet"
End Sub

' ==============================================================================
' NHOM 3: IN AN XUAT BAN (IN 2 MAT THU CONG & CHAN LE - HOP THOAI CHUYEN NGHIEP)
' ==============================================================================
Public Function GetSheetPageCount(ByVal ws As Worksheet) As Long
    Dim cnt As Long, cntMacro As Long
    On Error Resume Next
    ws.Activate
    Application.PrintCommunication = True
    cnt = ws.PageSetup.Pages.Count
    If cnt <= 0 Then
        cntMacro = CLng(Application.ExecuteExcel4Macro("GET.DOCUMENT(50)"))
        If cntMacro > 0 Then cnt = cntMacro
    End If
    On Error GoTo 0
    GetSheetPageCount = cnt
End Function

Public Function BuildPageList(ByVal fromP As Long, ByVal toP As Long, ByVal wantOdd As Boolean, ByVal reverseOrder As Boolean) As String
    Dim p As Long, res As String, isMatch As Boolean
    res = ""
    If toP < fromP Then
        BuildPageList = ""
        Exit Function
    End If
    If reverseOrder Then
        For p = toP To fromP Step -1
            isMatch = IIf(wantOdd, (p Mod 2 = 1), (p Mod 2 = 0))
            If isMatch Then
                If res <> "" Then res = res & ", "
                res = res & p
            End If
        Next p
    Else
        For p = fromP To toP
            isMatch = IIf(wantOdd, (p Mod 2 = 1), (p Mod 2 = 0))
            If isMatch Then
                If res <> "" Then res = res & ", "
                res = res & p
            End If
        Next p
    End If
    BuildPageList = res
End Function

Public Sub ShowMsgInAn(ByVal msg As String, Optional ByVal flags As Long = vbInformation)
    Dim ttl As String
    ttl = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3 - In 2 M" & ChrW(7863) & "t & Ch" & ChrW(7861) & "n / L" & ChrW(7867)
    MessageBoxW Application.hWnd, StrPtr(msg), StrPtr(ttl), flags
End Sub

Public Function ShowConfirmInAn(ByVal msg As String, ByVal flags As Long) As Long
    Dim ttl As String
    ttl = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3 - In 2 M" & ChrW(7863) & "t & Ch" & ChrW(7861) & "n / L" & ChrW(7867)
    ShowConfirmInAn = MessageBoxW(Application.hWnd, StrPtr(msg), StrPtr(ttl), flags)
End Function

Public Sub MoHopThoaiIn2Mat(ByVal defaultMode As Long)
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Then Exit Sub
    Set gIn2MatSheet = ActiveSheet
    gIn2MatTotalPages = GetSheetPageCount(gIn2MatSheet)
    If gIn2MatTotalPages <= 0 Then
        ShowMsgInAn "Kh" & ChrW(244) & "ng c" & ChrW(243) & " trang n" & ChrW(224) & "o " & ChrW(273) & ChrW(7875) & " in tr" & ChrW(234) & "n Sheet '" & gIn2MatSheet.Name & "'!", vbExclamation
        Exit Sub
    End If
    gIn2MatMode = defaultMode
    FrmIn2Mat.Show vbModal
    Exit Sub
ErrHandler:
    ShowMsgInAn "L" & ChrW(7895) & "i m" & ChrW(7903) & " h" & ChrW(7897) & "p tho" & ChrW(7841) & "i In 2 M" & ChrW(7863) & "t: " & Err.Description, vbCritical
End Sub

Public Sub In2MatThuCong()
    MoHopThoaiIn2Mat 0
End Sub

Public Sub InTrangLeHoacChan(ByVal isOdd As Boolean)
    If isOdd Then
        MoHopThoaiIn2Mat 1
    Else
        MoHopThoaiIn2Mat 2
    End If
End Sub

Public Sub ThucHienInTuForm(ByVal ws As Worksheet, ByVal mode As Long, _
                            ByVal fromP As Long, ByVal toP As Long, _
                            ByVal copies As Long, ByVal reverseEven As Boolean)
    On Error GoTo PrintErr
    Dim p As Long, oddList As String, evenList As String
    Dim oddCount As Long, evenCount As Long, lastOdd As Long
    Dim ansFlip As Long, noteLastPage As String

    If ws Is Nothing Then Exit Sub
    If copies < 1 Then copies = 1

    oddCount = 0: evenCount = 0: lastOdd = 0
    For p = fromP To toP
        If p Mod 2 = 1 Then
            oddCount = oddCount + 1
            lastOdd = p
        Else
            evenCount = evenCount + 1
        End If
    Next p

    oddList = BuildPageList(fromP, toP, True, False)
    evenList = BuildPageList(fromP, toP, False, reverseEven)

    ' CHE DO 1: CHI IN TRANG LE (HO TRO CA IN NGUOC VA IN XUOI)
    If mode = 1 Then
        If oddCount = 0 Then
            ShowMsgInAn "Kh" & ChrW(244) & "ng c" & ChrW(243) & " trang l" & ChrW(7867) & " n" & ChrW(224) & "o trong kho" & ChrW(7843) & "ng " & fromP & " - " & toP & "!", vbExclamation
            Exit Sub
        End If
        oddList = BuildPageList(fromP, toP, True, reverseEven)
        If reverseEven Then
            For p = toP To fromP Step -1
                If p Mod 2 = 1 Then
                    ws.PrintOut From:=p, To:=p, Copies:=copies
                    DoEvents
                End If
            Next p
        Else
            For p = fromP To toP
                If p Mod 2 = 1 Then
                    ws.PrintOut From:=p, To:=p, Copies:=copies
                    DoEvents
                End If
            Next p
        End If
        ShowMsgInAn ChrW(272) & ChrW(227) & " g" & ChrW(7917) & "i l" & ChrW(7879) & "nh in xong " & oddCount & " TRANG L" & ChrW(7866) & " (" & oddList & ")!", vbInformation
        Exit Sub
    End If

    ' CHE DO 2: CHI IN TRANG CHAN
    If mode = 2 Then
        If evenCount = 0 Then
            ShowMsgInAn "Kh" & ChrW(244) & "ng c" & ChrW(243) & " trang ch" & ChrW(7861) & "n n" & ChrW(224) & "o trong kho" & ChrW(7843) & "ng " & fromP & " - " & toP & "!", vbExclamation
            Exit Sub
        End If
        If reverseEven Then
            For p = toP To fromP Step -1
                If p Mod 2 = 0 Then
                    ws.PrintOut From:=p, To:=p, Copies:=copies
                    DoEvents
                End If
            Next p
        Else
            For p = fromP To toP
                If p Mod 2 = 0 Then
                    ws.PrintOut From:=p, To:=p, Copies:=copies
                    DoEvents
                End If
            Next p
        End If
        ShowMsgInAn ChrW(272) & ChrW(227) & " g" & ChrW(7917) & "i l" & ChrW(7879) & "nh in xong " & evenCount & " TRANG CH" & ChrW(7860) & "N (" & evenList & ")!", vbInformation
        Exit Sub
    End If

    ' CHE DO 0: IN 2 MAT THU CONG (LE TRUOC -> NHAC LAT GIAY -> CHAN SAU)
    If oddCount > 0 Then
        For p = fromP To toP
            If p Mod 2 = 1 Then
                ws.PrintOut From:=p, To:=p, Copies:=copies
                DoEvents
            End If
        Next p
    End If

    If evenCount = 0 Then
        ShowMsgInAn ChrW(272) & ChrW(227) & " g" & ChrW(7917) & "i l" & ChrW(7879) & "nh in xong (kh" & ChrW(244) & "ng c" & ChrW(243) & " trang ch" & ChrW(7861) & "n trong kho" & ChrW(7843) & "ng " & fromP & " - " & toP & ")!", vbInformation
        Exit Sub
    End If

    noteLastPage = ""
    If oddCount > evenCount Then
        noteLastPage = vbCrLf & "* L" & ChrW(431) & "U " & ChrW(221) & " QUAN TR" & ChrW(7884) & "NG: T" & ChrW(7893) & "ng s" & ChrW(7889) & " trang l" & ChrW(7867) & " nhi" & ChrW(7873) & "u h" & ChrW(417) & "n trang ch" & ChrW(7861) & "n (" & oddCount & " l" & ChrW(7867) & " / " & evenCount & " ch" & ChrW(7861) & "n)." & vbCrLf & _
                       "Vui l" & ChrW(242) & "ng R" & ChrW(218) & "T B" & ChrW(7886) & " T" & ChrW(7900) & " CU" & ChrW(7888) & "I C" & ChrW(217) & "NG (trang " & lastOdd & ") ra ngo" & ChrW(224) & "i tr" & ChrW(432) & ChrW(7899) & "c khi l" & ChrW(7853) & "t gi" & ChrW(7845) & "y!" & vbCrLf
    End If

    ansFlip = ShowConfirmInAn( _
        ChrW(272) & ChrW(195) & " G" & ChrW(7916) & "I L" & ChrW(7878) & "NH IN XONG " & oddCount & " TRANG L" & ChrW(7866) & " (" & oddList & ")!" & vbCrLf & _
        noteLastPage & vbCrLf & _
        "Sau khi m" & ChrW(225) & "y in ch" & ChrW(7841) & "y xong m" & ChrW(7863) & "t l" & ChrW(7867) & ", h" & ChrW(227) & "y L" & ChrW(7852) & "T X" & ChrW(7844) & "P GI" & ChrW(7844) & "Y " & ChrW(273) & ChrW(432) & "a l" & ChrW(7841) & "i v" & ChrW(224) & "o khay." & vbCrLf & _
        "B" & ChrW(7845) & "m OK " & ChrW(273) & ChrW(7875) & " ti" & ChrW(7871) & "p t" & ChrW(7909) & "c in " & evenCount & " TRANG CH" & ChrW(7860) & "N (" & evenList & "), ho" & ChrW(7863) & "c Cancel " & ChrW(273) & ChrW(7875) & " d" & ChrW(7915) & "ng.", _
        vbOKCancel + vbExclamation)
    If ansFlip <> vbOK Then Exit Sub

    If reverseEven Then
        For p = toP To fromP Step -1
            If p Mod 2 = 0 Then
                ws.PrintOut From:=p, To:=p, Copies:=copies
                DoEvents
            End If
        Next p
    Else
        For p = fromP To toP
            If p Mod 2 = 0 Then
                ws.PrintOut From:=p, To:=p, Copies:=copies
                DoEvents
            End If
        Next p
    End If

    ShowMsgInAn ChrW(272) & ChrW(227) & " g" & ChrW(7917) & "i l" & ChrW(7879) & "nh in 2 m" & ChrW(7863) & "t ho" & ChrW(224) & "n t" & ChrW(7845) & "t t" & ChrW(7915) & " trang " & fromP & " " & ChrW(273) & ChrW(7871) & "n trang " & toP & "!", vbInformation
    Exit Sub

PrintErr:
    ShowMsgInAn "L" & ChrW(7895) & "i khi g" & ChrW(7917) & "i l" & ChrW(7879) & "nh in: " & Err.Description, vbCritical
End Sub

Public Sub XuatPDF(ByVal exportAll As Boolean)
    Dim wb As Workbook, ws As Worksheet
    Dim folderPath As String, pdfPath As String, baseName As String
    If ActiveWorkbook Is Nothing Then Exit Sub
    Set wb = ActiveWorkbook
    Set ws = ActiveSheet

    folderPath = wb.Path
    If folderPath = "" Then folderPath = CreateObject("WScript.Shell").SpecialFolders("Desktop")

    If exportAll Then
        baseName = Left(wb.Name, InStrRev(wb.Name, ".") - 1)
        If baseName = "" Then baseName = wb.Name
        pdfPath = folderPath & "\" & baseName & "_All.pdf"
    Else
        pdfPath = folderPath & "\" & Replace(ws.Name, "/", "-") & ".pdf"
    End If

    On Error GoTo PdfErr
    If exportAll Then
        wb.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
                               IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    Else
        ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, Quality:=xlQualityStandard, _
                               IncludeDocProperties:=True, IgnorePrintAreas:=False, OpenAfterPublish:=True
    End If
    Exit Sub

PdfErr:
    MsgBox "Khong the xuat PDF (co the file PDF cu dang mo): " & Err.Description, vbCritical, "Loi Xuat PDF"
End Sub

Public Sub CanTrangInVuaNgang()
    Dim ws As Worksheet
    If ActiveSheet Is Nothing Then Exit Sub
    Set ws = ActiveSheet

    Application.PrintCommunication = False
    With ws.PageSetup
        .PaperSize = xlPaperA4
        .CenterHorizontally = True
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
    End With
    Application.PrintCommunication = True
    MsgBox "Da can chinh Sheet '" & ws.Name & "' vua khit 1 trang ngang A4!", vbInformation, "Can Trang In"
End Sub

' ==============================================================================
' NHOM 4: THONG TIN TAC GIA (HIEN THI TIENG VIET UNICODE CHUAN QUA MessageBoxW)
' ==============================================================================
Public Sub HienThongTinTacGia()
    Dim titleStr As String, bodyStr As String

    ' Tieu de: Tien ich K3
    titleStr = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3"

    ' Noi dung:
    ' Tien ich K3
    ' Phien ban: 1.2.0, ngay 15/12/2026
    ' Tac gia: Vu Van Linh
    ' SDT / Zalo: 0963.379.550
    ' Moi gop y, ho tro hoac nang cap tien ich vui long lien he qua so dien thoai tren.
    bodyStr = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3" & vbCrLf & vbCrLf & _
              "Phi" & ChrW(234) & "n b" & ChrW(7843) & "n: " & K3_CURRENT_VERSION & ", ng" & ChrW(224) & "y " & K3_VERSION_DATE & vbCrLf & vbCrLf & _
              "T" & ChrW(225) & "c gi" & ChrW(7843) & ": V" & ChrW(361) & " V" & ChrW(259) & "n Linh" & vbCrLf & vbCrLf & _
              "S" & ChrW(272) & "T / Zalo: 0963.379.550" & vbCrLf & vbCrLf & _
              "M" & ChrW(7885) & "i g" & ChrW(243) & "p " & ChrW(253) & ", h" & ChrW(7895) & " tr" & ChrW(7907) & " ho" & ChrW(7863) & "c n" & ChrW(226) & "ng c" & ChrW(7845) & "p ti" & ChrW(7879) & "n " & ChrW(237) & "ch vui l" & ChrW(242) & "ng li" & ChrW(234) & "n h" & ChrW(7879) & " qua s" & ChrW(7889) & " " & ChrW(273) & "i" & ChrW(7879) & "n tho" & ChrW(7841) & "i tr" & ChrW(234) & "n."

    MessageBoxW Application.hWnd, StrPtr(bodyStr), StrPtr(titleStr), vbInformation
End Sub

' ==============================================================================
' NHOM 5: HOAN DOI (MAU 2 O, GIA TRI 2 VUNG, 2 HANG, 2 COT)
' Ho tro ca 2 cach: giu Ctrl chon san 2 doi tuong -> 1 click doi ngay,
' hoac bam nut -> dung chuot chon vung 1 & vung 2 qua InputBox(Type:=8).
' ==============================================================================
Public Sub HoanDoiMau2O()
    Dim c1 As Range, c2 As Range, sel As Range
    Dim bg1Idx As Variant, bg1Col As Long, bg2Idx As Variant, bg2Col As Long
    Dim f1Idx As Variant, f1Col As Long, f2Idx As Variant, f2Col As Long

    If ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) = "Range" Then
        Set sel = Selection
        If sel.Areas.Count = 2 And sel.Areas(1).Cells.CountLarge = 1 And sel.Areas(2).Cells.CountLarge = 1 Then
            Set c1 = sel.Areas(1).Cells(1, 1)
            Set c2 = sel.Areas(2).Cells(1, 1)
        ElseIf sel.Areas.Count = 1 And sel.Cells.CountLarge = 2 Then
            Set c1 = sel.Cells(1)
            Set c2 = sel.Cells(2)
        End If
    End If

    If c1 Is Nothing Or c2 Is Nothing Then
        On Error Resume Next
        Set c1 = Application.InputBox("Chon O THU 1 can hoan doi mau:", "Hoan Doi Mau 2 O", ActiveCell.Address, Type:=8)
        If c1 Is Nothing Then Exit Sub
        Set c2 = Application.InputBox("Chon O THU 2 can hoan doi mau:", "Hoan Doi Mau 2 O", Type:=8)
        If c2 Is Nothing Then Exit Sub
        On Error GoTo 0
        Set c1 = c1.Cells(1, 1)
        Set c2 = c2.Cells(1, 1)
    End If

    Application.ScreenUpdating = False
    bg1Idx = c1.Interior.ColorIndex: bg1Col = c1.Interior.Color
    bg2Idx = c2.Interior.ColorIndex: bg2Col = c2.Interior.Color
    f1Idx = c1.Font.ColorIndex: f1Col = c1.Font.Color
    f2Idx = c2.Font.ColorIndex: f2Col = c2.Font.Color

    If bg2Idx = xlNone Then
        c1.Interior.ColorIndex = xlNone
    Else
        c1.Interior.Color = bg2Col
    End If
    If bg1Idx = xlNone Then
        c2.Interior.ColorIndex = xlNone
    Else
        c2.Interior.Color = bg1Col
    End If

    If f2Idx = xlAutomatic Then
        c1.Font.ColorIndex = xlAutomatic
    Else
        c1.Font.Color = f2Col
    End If
    If f1Idx = xlAutomatic Then
        c2.Font.ColorIndex = xlAutomatic
    Else
        c2.Font.Color = f1Col
    End If
    Application.ScreenUpdating = True
End Sub

Public Sub HoanDoi2Vung()
    Dim r1 As Range, r2 As Range, sel As Range
    Dim v1 As Variant, v2 As Variant

    If ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) = "Range" Then
        Set sel = Selection
        If sel.Areas.Count = 2 Then
            Set r1 = sel.Areas(1)
            Set r2 = sel.Areas(2)
        End If
    End If

    If r1 Is Nothing Or r2 Is Nothing Then
        On Error Resume Next
        Set r1 = Application.InputBox("Quet chon VUNG THU 1 can hoan doi:", "Hoan Doi 2 Vung", Selection.Address, Type:=8)
        If r1 Is Nothing Then Exit Sub
        Set r2 = Application.InputBox("Quet chon VUNG THU 2 (cung kich thuoc voi " & r1.Address(False, False) & "):", "Hoan Doi 2 Vung", Type:=8)
        If r2 Is Nothing Then Exit Sub
        On Error GoTo 0
    End If

    If r1.Rows.Count <> r2.Rows.Count Or r1.Columns.Count <> r2.Columns.Count Then
        MsgBox "Hai vung phai co CUNG KICH THUOC (so dong va so cot bang nhau)!" & vbCrLf & _
               "- Vung 1: " & r1.Rows.Count & " dong x " & r1.Columns.Count & " cot" & vbCrLf & _
               "- Vung 2: " & r2.Rows.Count & " dong x " & r2.Columns.Count & " cot", vbExclamation, "Hoan Doi 2 Vung"
        Exit Sub
    End If

    If r1.Worksheet.Name = r2.Worksheet.Name And r1.Worksheet.Parent.Name = r2.Worksheet.Parent.Name Then
        If Not Intersect(r1, r2) Is Nothing Then
            MsgBox "Hai vung khong duoc chong len nhau!", vbExclamation, "Hoan Doi 2 Vung"
            Exit Sub
        End If
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    v1 = r1.Formula
    v2 = r2.Formula
    r1.Formula = v2
    r2.Formula = v1

    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da hoan doi gia tri giua " & r1.Address(False, False) & " va " & r2.Address(False, False) & "!", vbInformation, "Hoan Doi 2 Vung"
End Sub

Public Sub HoanDoi2Hang()
    Dim sel As Range, a1 As Range, a2 As Range
    Dim ws As Worksheet, r1 As Range, r2 As Range
    Dim rowIdx1 As Long, rowIdx2 As Long, lastCol As Long
    Dim v1 As Variant, v2 As Variant

    If ActiveWindow Is Nothing Then Exit Sub
    Set ws = ActiveSheet

    If TypeName(Selection) = "Range" Then
        Set sel = Selection
        If sel.Areas.Count = 2 And sel.Areas(1).Rows.Count = 1 And sel.Areas(2).Rows.Count = 1 Then
            Set a1 = sel.Areas(1)
            Set a2 = sel.Areas(2)
        ElseIf sel.Areas.Count = 1 And sel.Rows.Count = 2 Then
            Set a1 = sel.Rows(1)
            Set a2 = sel.Rows(2)
        End If
    End If

    If a1 Is Nothing Or a2 Is Nothing Then
        On Error Resume Next
        Set a1 = Application.InputBox("Chon 1 o (hoac vung) thuoc HANG THU 1:", "Hoan Doi 2 Hang", ActiveCell.Address, Type:=8)
        If a1 Is Nothing Then Exit Sub
        Set a2 = Application.InputBox("Chon 1 o (hoac vung) thuoc HANG THU 2:", "Hoan Doi 2 Hang", Type:=8)
        If a2 Is Nothing Then Exit Sub
        On Error GoTo 0
    End If

    rowIdx1 = a1.Row
    rowIdx2 = a2.Row
    If rowIdx1 = rowIdx2 Then
        MsgBox "Vui long chon 2 hang khac nhau!", vbExclamation, "Hoan Doi 2 Hang"
        Exit Sub
    End If

    ' Neu chon ca hang hoac chon 1 o dai dien -> hoan doi toan bo cac cot co du lieu cua 2 hang
    If a1.Columns.Count = ws.Columns.Count Or (a1.Columns.Count = 1 And a2.Columns.Count = 1) Then
        lastCol = ws.Cells.Find(What:="*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
        If lastCol < 1 Then lastCol = 1
        Set r1 = ws.Range(ws.Cells(rowIdx1, 1), ws.Cells(rowIdx1, lastCol))
        Set r2 = ws.Range(ws.Cells(rowIdx2, 1), ws.Cells(rowIdx2, lastCol))
    ElseIf a1.Columns.Count = a2.Columns.Count Then
        Set r1 = a1.Rows(1)
        Set r2 = a2.Rows(1)
    Else
        lastCol = ws.Cells.Find(What:="*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
        Set r1 = ws.Range(ws.Cells(rowIdx1, 1), ws.Cells(rowIdx1, lastCol))
        Set r2 = ws.Range(ws.Cells(rowIdx2, 1), ws.Cells(rowIdx2, lastCol))
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    v1 = r1.FormulaR1C1
    v2 = r2.FormulaR1C1
    r1.FormulaR1C1 = v2
    r2.FormulaR1C1 = v1

    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da hoan doi Hang " & rowIdx1 & " va Hang " & rowIdx2 & "!", vbInformation, "Hoan Doi 2 Hang"
End Sub

Public Sub HoanDoi2Cot()
    Dim sel As Range, a1 As Range, a2 As Range
    Dim ws As Worksheet, r1 As Range, r2 As Range
    Dim colIdx1 As Long, colIdx2 As Long, lastRow As Long
    Dim v1 As Variant, v2 As Variant

    If ActiveWindow Is Nothing Then Exit Sub
    Set ws = ActiveSheet

    If TypeName(Selection) = "Range" Then
        Set sel = Selection
        If sel.Areas.Count = 2 And sel.Areas(1).Columns.Count = 1 And sel.Areas(2).Columns.Count = 1 Then
            Set a1 = sel.Areas(1)
            Set a2 = sel.Areas(2)
        ElseIf sel.Areas.Count = 1 And sel.Columns.Count = 2 Then
            Set a1 = sel.Columns(1)
            Set a2 = sel.Columns(2)
        End If
    End If

    If a1 Is Nothing Or a2 Is Nothing Then
        On Error Resume Next
        Set a1 = Application.InputBox("Chon 1 o (hoac vung) thuoc COT THU 1:", "Hoan Doi 2 Cot", ActiveCell.Address, Type:=8)
        If a1 Is Nothing Then Exit Sub
        Set a2 = Application.InputBox("Chon 1 o (hoac vung) thuoc COT THU 2:", "Hoan Doi 2 Cot", Type:=8)
        If a2 Is Nothing Then Exit Sub
        On Error GoTo 0
    End If

    colIdx1 = a1.Column
    colIdx2 = a2.Column
    If colIdx1 = colIdx2 Then
        MsgBox "Vui long chon 2 cot khac nhau!", vbExclamation, "Hoan Doi 2 Cot"
        Exit Sub
    End If

    ' Neu chon ca cot hoac chon 1 o dai dien -> hoan doi toan bo cac dong co du lieu cua 2 cot
    If a1.Rows.Count = ws.Rows.Count Or (a1.Rows.Count = 1 And a2.Rows.Count = 1) Then
        lastRow = ws.Cells.Find(What:="*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
        If lastRow < 1 Then lastRow = 1
        Set r1 = ws.Range(ws.Cells(1, colIdx1), ws.Cells(lastRow, colIdx1))
        Set r2 = ws.Range(ws.Cells(1, colIdx2), ws.Cells(lastRow, colIdx2))
    ElseIf a1.Rows.Count = a2.Rows.Count Then
        Set r1 = a1.Columns(1)
        Set r2 = a2.Columns(1)
    Else
        lastRow = ws.Cells.Find(What:="*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
        Set r1 = ws.Range(ws.Cells(1, colIdx1), ws.Cells(lastRow, colIdx1))
        Set r2 = ws.Range(ws.Cells(1, colIdx2), ws.Cells(lastRow, colIdx2))
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    v1 = r1.FormulaR1C1
    v2 = r2.FormulaR1C1
    r1.FormulaR1C1 = v2
    r2.FormulaR1C1 = v1

    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da hoan doi Cot " & Split(ws.Cells(1, colIdx1).Address, "$")(1) & " va Cot " & Split(ws.Cells(1, colIdx2).Address, "$")(1) & "!", vbInformation, "Hoan Doi 2 Cot"
End Sub

' ==============================================================================
' NHOM 6: DI CHUYEN HANG / COT / PHAM VI (LEN, XUONG, TRAI, PHAI)
' ==============================================================================
Public Sub DiChuyenHang(ByVal direction As Long)
    Dim ws As Worksheet, sel As Range
    Dim r1 As Long, r2 As Long, c1 As Long, c2 As Long
    Dim isFullRow As Boolean

    If ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set ws = ActiveSheet
    Set sel = Selection
    If sel.Areas.Count > 1 Then
        MsgBox "Vui long chi chon 1 vung hang lien tuc de di chuyen!", vbExclamation, "Di Chuyen Hang"
        Exit Sub
    End If

    r1 = sel.Row
    r2 = r1 + sel.Rows.Count - 1
    c1 = sel.Column
    c2 = c1 + sel.Columns.Count - 1
    isFullRow = (sel.Columns.Count = ws.Columns.Count)

    If direction < 0 And r1 <= 1 Then Exit Sub
    If direction > 0 And r2 >= ws.Rows.Count Then Exit Sub

    On Error GoTo ErrMoveRow
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ws.Rows(r1 & ":" & r2).Cut
    If direction < 0 Then
        ws.Rows(r1 - 1).Insert Shift:=xlDown
        If isFullRow Then
            ws.Rows((r1 - 1) & ":" & (r2 - 1)).Select
        Else
            ws.Range(ws.Cells(r1 - 1, c1), ws.Cells(r2 - 1, c2)).Select
        End If
    Else
        ws.Rows(r2 + 2).Insert Shift:=xlDown
        If isFullRow Then
            ws.Rows((r1 + 1) & ":" & (r2 + 1)).Select
        Else
            ws.Range(ws.Cells(r1 + 1, c1), ws.Cells(r2 + 1, c2)).Select
        End If
    End If

    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrMoveRow:
    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Khong the di chuyen hang (co the do o gop ngang qua ranh gioi hoac Sheet dang khoa): " & Err.Description, vbExclamation, "Di Chuyen Hang"
End Sub

Public Sub DiChuyenCot(ByVal direction As Long)
    Dim ws As Worksheet, sel As Range
    Dim r1 As Long, r2 As Long, c1 As Long, c2 As Long
    Dim isFullCol As Boolean

    If ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set ws = ActiveSheet
    Set sel = Selection
    If sel.Areas.Count > 1 Then
        MsgBox "Vui long chi chon 1 vung cot lien tuc de di chuyen!", vbExclamation, "Di Chuyen Cot"
        Exit Sub
    End If

    r1 = sel.Row
    r2 = r1 + sel.Rows.Count - 1
    c1 = sel.Column
    c2 = c1 + sel.Columns.Count - 1
    isFullCol = (sel.Rows.Count = ws.Rows.Count)

    If direction < 0 And c1 <= 1 Then Exit Sub
    If direction > 0 And c2 >= ws.Columns.Count Then Exit Sub

    On Error GoTo ErrMoveCol
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ws.Range(ws.Columns(c1), ws.Columns(c2)).Cut
    If direction < 0 Then
        ws.Columns(c1 - 1).Insert Shift:=xlToRight
        If isFullCol Then
            ws.Range(ws.Columns(c1 - 1), ws.Columns(c2 - 1)).Select
        Else
            ws.Range(ws.Cells(r1, c1 - 1), ws.Cells(r2, c2 - 1)).Select
        End If
    Else
        ws.Columns(c2 + 2).Insert Shift:=xlToRight
        If isFullCol Then
            ws.Range(ws.Columns(c1 + 1), ws.Columns(c2 + 1)).Select
        Else
            ws.Range(ws.Cells(r1, c1 + 1), ws.Cells(r2, c2 + 1)).Select
        End If
    End If

    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrMoveCol:
    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Khong the di chuyen cot (co the do o gop ngang qua ranh gioi hoac Sheet dang khoa): " & Err.Description, vbExclamation, "Di Chuyen Cot"
End Sub

Public Sub DiChuyenPhamVi(ByVal dRow As Long, ByVal dCol As Long)
    Dim ws As Worksheet, sel As Range
    Dim nRows As Long, nCols As Long
    Dim bodyVals As Variant, edgeVals As Variant

    If ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set ws = ActiveSheet
    Set sel = Selection
    If sel.Areas.Count > 1 Then
        MsgBox "Vui long chi chon 1 pham vi lien tuc!", vbExclamation, "Di Chuyen Pham Vi"
        Exit Sub
    End If

    nRows = sel.Rows.Count
    nCols = sel.Columns.Count
    If dRow < 0 And sel.Row <= 1 Then Exit Sub
    If dRow > 0 And sel.Row + nRows - 1 >= ws.Rows.Count Then Exit Sub
    If dCol < 0 And sel.Column <= 1 Then Exit Sub
    If dCol > 0 And sel.Column + nCols - 1 >= ws.Columns.Count Then Exit Sub

    On Error GoTo ErrMoveRng
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    bodyVals = sel.FormulaR1C1
    If dRow = -1 Then
        edgeVals = sel.Offset(-1, 0).Resize(1, nCols).FormulaR1C1
        sel.Offset(-1, 0).FormulaR1C1 = bodyVals
        sel.Offset(nRows - 1, 0).Resize(1, nCols).FormulaR1C1 = edgeVals
        sel.Offset(-1, 0).Select
    ElseIf dRow = 1 Then
        edgeVals = sel.Offset(nRows, 0).Resize(1, nCols).FormulaR1C1
        sel.Offset(1, 0).FormulaR1C1 = bodyVals
        sel.Resize(1, nCols).FormulaR1C1 = edgeVals
        sel.Offset(1, 0).Select
    ElseIf dCol = -1 Then
        edgeVals = sel.Offset(0, -1).Resize(nRows, 1).FormulaR1C1
        sel.Offset(0, -1).FormulaR1C1 = bodyVals
        sel.Offset(0, nCols - 1).Resize(nRows, 1).FormulaR1C1 = edgeVals
        sel.Offset(0, -1).Select
    ElseIf dCol = 1 Then
        edgeVals = sel.Offset(0, nCols).Resize(nRows, 1).FormulaR1C1
        sel.Offset(0, 1).FormulaR1C1 = bodyVals
        sel.Resize(nRows, 1).FormulaR1C1 = edgeVals
        sel.Offset(0, 1).Select
    End If

    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrMoveRng:
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Khong the dich chuyen pham vi: " & Err.Description, vbExclamation, "Di Chuyen Pham Vi"
End Sub

Public Sub DiChuyenPhamViDenViTri()
    Dim srcRng As Range, dstCell As Range
    If ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set srcRng = Selection
    If srcRng.Areas.Count > 1 Then
        MsgBox "Vui long chi chon 1 pham vi lien tuc!", vbExclamation, "Di Chuyen Pham Vi"
        Exit Sub
    End If

    On Error Resume Next
    Set dstCell = Application.InputBox("Chon O DAU TIEN (goc tren ben trai) cua vi tri moi de di chuyen vung " & srcRng.Address(False, False) & " toi:", "Di Chuyen Pham Vi", Type:=8)
    On Error GoTo 0
    If dstCell Is Nothing Then Exit Sub
    Set dstCell = dstCell.Cells(1, 1)

    On Error GoTo ErrMoveTo
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    srcRng.Cut Destination:=dstCell
    dstCell.Resize(srcRng.Rows.Count, srcRng.Columns.Count).Select
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

ErrMoveTo:
    Application.CutCopyMode = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Khong the di chuyen pham vi toi vi tri da chon: " & Err.Description, vbExclamation, "Di Chuyen Pham Vi"
End Sub

' ==============================================================================
' NHOM 7: THEM COT / THEM HANG NHANH
' ==============================================================================
Public Sub ThemCotNhanh(ByVal soCot As Long, ByVal benPhai As Boolean)
    Dim ws As Worksheet, cIdx As Long, insertCol As Long
    If ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub
    If soCot < 1 Then Exit Sub

    Set ws = ActiveSheet
    cIdx = ActiveCell.Column
    If benPhai Then
        insertCol = cIdx + 1
    Else
        insertCol = cIdx
    End If
    If insertCol + soCot - 1 > ws.Columns.Count Then Exit Sub

    On Error GoTo ErrAddCol
    Application.ScreenUpdating = False
    ws.Range(ws.Columns(insertCol), ws.Columns(insertCol + soCot - 1)).Insert Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    ws.Cells(ActiveCell.Row, insertCol).Select
    Application.ScreenUpdating = True
    Exit Sub

ErrAddCol:
    Application.ScreenUpdating = True
    MsgBox "Khong the them cot (co the Sheet dang bi khoa): " & Err.Description, vbExclamation, "Them Cot"
End Sub

Public Sub ThemNhieuCotTuyChon()
    Dim sNum As String, n As Long, ans As VbMsgBoxResult
    If ActiveWindow Is Nothing Then Exit Sub
    sNum = InputBox("Nhap SO COT can them:", "THEM NHIEU COT", "2")
    If Trim(sNum) = "" Then Exit Sub
    n = CLng(Val(sNum))
    If n < 1 Or n > 100 Then
        MsgBox "Vui long nhap so cot tu 1 den 100!", vbExclamation, "Them Cot"
        Exit Sub
    End If

    ans = MsgBox("Ban muon them " & n & " cot vao ben PHAI cot hien tai khong?" & vbCrLf & _
                 "- Chon YES: Them ben PHAI" & vbCrLf & _
                 "- Chon NO: Them ben TRAI", vbYesNoCancel + vbQuestion, "THEM NHIEU COT")
    If ans = vbCancel Then Exit Sub
    Call ThemCotNhanh(n, (ans = vbYes))
End Sub

Public Sub ThemHangNhanh(ByVal benDuoi As Boolean)
    Dim ws As Worksheet, rIdx As Long, insertRow As Long
    If ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then Exit Sub

    Set ws = ActiveSheet
    rIdx = ActiveCell.Row
    insertRow = IIf(benDuoi, rIdx + 1, rIdx)
    If insertRow > ws.Rows.Count Then Exit Sub

    On Error GoTo ErrAddRow
    Application.ScreenUpdating = False
    ws.Rows(insertRow).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    ws.Cells(insertRow, ActiveCell.Column).Select
    Application.ScreenUpdating = True
    Exit Sub

ErrAddRow:
    Application.ScreenUpdating = True
    MsgBox "Khong the them hang (co the Sheet dang bi khoa): " & Err.Description, vbExclamation, "Them Hang"
End Sub
