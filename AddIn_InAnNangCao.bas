Attribute VB_Name = "ModInAnNangCao"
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

Private Const REG_APP_ST As String = "TienIchK3_SoTrang"
Private Const REG_SEC_ST As String = "MauMacDinh"

Public Sub ShowMsgST(ByVal msg As String, Optional ByVal flags As Long = vbInformation)
    Dim ttl As String
    ttl = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3 - In " & ChrW(7844) & "n & Xu" & ChrW(7845) & "t B" & ChrW(7843) & "n"
    MessageBoxW Application.hWnd, StrPtr(msg), StrPtr(ttl), flags
End Sub

' ==============================================================================
' 1. CAI LAP TIEU DE IN (PRINT TITLES) THEO DONG DANG CHON
' ==============================================================================
Public Sub Ribbon_CaiLapTieuDeIn(control As IRibbonControl)
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or ActiveWindow Is Nothing Then Exit Sub
    If TypeName(Selection) <> "Range" Then
        ShowMsgST "Vui l" & ChrW(242) & "ng ch" & ChrW(7885) & "n d" & ChrW(242) & "ng ti" & ChrW(234) & "u " & ChrW(273) & ChrW(7873) & " b" & ChrW(7843) & "ng c" & ChrW(7847) & "n l" & ChrW(7863) & "p l" & ChrW(7841) & "i khi in!", vbExclamation
        Exit Sub
    End If

    Dim sel As Range
    Set sel = Selection
    If sel.Areas.Count > 1 Then Set sel = sel.Areas(1)

    Dim r1 As Long, r2 As Long
    r1 = sel.Row
    r2 = sel.Row + sel.Rows.Count - 1

    Dim titleAddr As String
    titleAddr = "$" & r1 & ":$" & r2

    Application.PrintCommunication = False
    ActiveSheet.PageSetup.PrintTitleRows = titleAddr
    Application.PrintCommunication = True

    Dim msg As String
    If r1 = r2 Then
        msg = ChrW(272) & ChrW(227) & " c" & ChrW(224) & "i l" & ChrW(7863) & "p ti" & ChrW(234) & "u " & ChrW(273) & ChrW(7873) & " in cho d" & ChrW(242) & "ng " & r1 & " (" & titleAddr & ") tr" & ChrW(234) & "n m" & ChrW(7885) & "i trang in!"
    Else
        msg = ChrW(272) & ChrW(227) & " c" & ChrW(224) & "i l" & ChrW(7863) & "p ti" & ChrW(234) & "u " & ChrW(273) & ChrW(7873) & " in t" & ChrW(7915) & " d" & ChrW(242) & "ng " & r1 & " " & ChrW(273) & ChrW(7871) & "n d" & ChrW(242) & "ng " & r2 & " (" & titleAddr & ") tr" & ChrW(234) & "n m" & ChrW(7885) & "i trang in!"
    End If
    ShowMsgST msg, vbInformation
    Exit Sub
ErrHandler:
    On Error Resume Next
    Application.PrintCommunication = True
    On Error GoTo 0
    ShowMsgST "L" & ChrW(7895) & "i c" & ChrW(224) & "i l" & ChrW(7863) & "p ti" & ChrW(234) & "u " & ChrW(273) & ChrW(7873) & " in: " & Err.Description, vbCritical
End Sub

Public Sub Ribbon_XoaLapTieuDeIn(control As IRibbonControl)
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Then Exit Sub
    Application.PrintCommunication = False
    ActiveSheet.PageSetup.PrintTitleRows = ""
    Application.PrintCommunication = True
    ShowMsgST ChrW(272) & ChrW(227) & " x" & ChrW(243) & "a c" & ChrW(224) & "i " & ChrW(273) & ChrW(7863) & "t l" & ChrW(7863) & "p ti" & ChrW(234) & "u " & ChrW(273) & ChrW(7873) & " in cho Sheet hi" & ChrW(7879) & "n t" & ChrW(7841) & "i.", vbInformation
    Exit Sub
ErrHandler:
    On Error Resume Next
    Application.PrintCommunication = True
    On Error GoTo 0
    ShowMsgST "L" & ChrW(7895) & "i x" & ChrW(243) & "a l" & ChrW(7863) & "p ti" & ChrW(234) & "u " & ChrW(273) & ChrW(7873) & " in: " & Err.Description, vbCritical
End Sub

' ==============================================================================
' 2. MO HOP THOAI DANH SO TRANG
' ==============================================================================
Public Sub Ribbon_DanhSoTrang(control As IRibbonControl)
    On Error GoTo ErrHandler
    If ActiveSheet Is Nothing Or ActiveWorkbook Is Nothing Then Exit Sub
    FrmDanhSoTrang.Show vbModal
    Exit Sub
ErrHandler:
    ShowMsgST "L" & ChrW(7895) & "i m" & ChrW(7903) & " h" & ChrW(7897) & "p tho" & ChrW(7841) & "i " & ChrW(272) & ChrW(225) & "nh s" & ChrW(7889) & " trang: " & Err.Description, vbCritical
End Sub

Public Sub LuuMauSoTrang(ByVal viTri As Long, ByVal kieu As Long, ByVal coChu As Long, _
                         ByVal anTrangDau As Boolean, ByVal soBatDau As Long, ByVal toanBoFile As Boolean)
    SaveSetting REG_APP_ST, REG_SEC_ST, "ViTri", CStr(viTri)
    SaveSetting REG_APP_ST, REG_SEC_ST, "Kieu", CStr(kieu)
    SaveSetting REG_APP_ST, REG_SEC_ST, "CoChu", CStr(coChu)
    SaveSetting REG_APP_ST, REG_SEC_ST, "AnTrangDau", IIf(anTrangDau, "1", "0")
    SaveSetting REG_APP_ST, REG_SEC_ST, "SoBatDau", CStr(soBatDau)
    SaveSetting REG_APP_ST, REG_SEC_ST, "ToanBoFile", IIf(toanBoFile, "1", "0")
End Sub

Public Function DocMauSoTrang(ByVal keyName As String, ByVal defaultVal As String) As String
    DocMauSoTrang = GetSetting(REG_APP_ST, REG_SEC_ST, keyName, defaultVal)
End Function

' ==============================================================================
' 3. AP DUNG DANH SO TRANG (HO TRO 6 VI TRI, 5 KIEU, AN TRANG 1, SO BAT DAU)
' ==============================================================================
Public Sub ApDungDanhSoTrang(ByVal viTri As Long, ByVal kieu As Long, ByVal coChu As Long, _
                             ByVal anTrangDau As Boolean, ByVal soBatDau As Long, ByVal toanBoFile As Boolean)
    On Error GoTo ErrHandler
    If ActiveWorkbook Is Nothing Or ActiveSheet Is Nothing Then Exit Sub

    Dim fmtCode As String
    Select Case kieu
        Case 0: fmtCode = "&P"
        Case 1: fmtCode = "&P / &N"
        Case 2: fmtCode = "Trang &P"
        Case 3: fmtCode = "Trang &P / &N"
        Case 4: fmtCode = "- &P -"
        Case Else: fmtCode = "Trang &P / &N"
    End Select

    Dim fullText As String
    fullText = "&""Times New Roman,Regular""&" & CStr(coChu) & fmtCode

    Application.ScreenUpdating = False
    Application.PrintCommunication = True

    Dim cnt As Long
    cnt = 0
    Dim ws As Worksheet

    If toanBoFile Then
        For Each ws In ActiveWorkbook.Worksheets
            If ws.Visible = xlSheetVisible Then
                ApplyPageNumToSheet ws, viTri, fullText, anTrangDau, soBatDau
                cnt = cnt + 1
            End If
        Next ws
    Else
        ApplyPageNumToSheet ActiveSheet, viTri, fullText, anTrangDau, soBatDau
        cnt = 1
    End If

    Application.ScreenUpdating = True

    Dim msg As String
    msg = ChrW(272) & ChrW(227) & " c" & ChrW(224) & "i " & ChrW(273) & ChrW(7863) & "t " & ChrW(273) & ChrW(225) & "nh s" & ChrW(7889) & " trang cho " & cnt & " Sheet!"
    If anTrangDau Then
        msg = msg & vbCrLf & "(Trang " & ChrW(273) & ChrW(7847) & "u ti" & ChrW(234) & "n " & ChrW(273) & ChrW(227) & " " & ChrW(273) & ChrW(432) & ChrW(7907) & "c " & ChrW(7849) & "n s" & ChrW(7889) & " trang theo quy " & ChrW(273) & ChrW(7883) & "nh.)"
    End If
    ShowMsgST msg, vbInformation
    Exit Sub
ErrHandler:
    On Error Resume Next
    Application.PrintCommunication = True
    Application.ScreenUpdating = True
    On Error GoTo 0
    ShowMsgST "L" & ChrW(7895) & "i " & ChrW(273) & ChrW(225) & "nh s" & ChrW(7889) & " trang: " & Err.Description, vbCritical
End Sub

Private Sub ApplyPageNumToSheet(ByVal ws As Worksheet, ByVal viTri As Long, _
                                ByVal fullText As String, ByVal anTrangDau As Boolean, ByVal soBatDau As Long)
    ' Xoa sach toan bo Header/Footer cu (chinh, trang dau, trang chan) truoc khi gan vi tri moi
    ClearPageNumOnSheet ws

    With ws.PageSetup
        Select Case viTri
            Case 0: .LeftHeader = fullText
            Case 1: .CenterHeader = fullText
            Case 2: .RightHeader = fullText
            Case 3: .LeftFooter = fullText
            Case 4: .CenterFooter = fullText
            Case 5: .RightFooter = fullText
            Case Else: .CenterFooter = fullText
        End Select

        .DifferentFirstPageHeaderFooter = anTrangDau
        If anTrangDau Then
            .FirstPage.LeftHeader.Text = ""
            .FirstPage.CenterHeader.Text = ""
            .FirstPage.RightHeader.Text = ""
            .FirstPage.LeftFooter.Text = ""
            .FirstPage.CenterFooter.Text = ""
            .FirstPage.RightFooter.Text = ""
        End If

        If soBatDau <= 1 Then
            .FirstPageNumber = xlAutomatic
        Else
            .FirstPageNumber = soBatDau
        End If
    End With
End Sub

Public Sub XoaSoTrang(ByVal toanBoFile As Boolean)
    On Error GoTo ErrHandler
    If ActiveWorkbook Is Nothing Or ActiveSheet Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Application.PrintCommunication = True

    Dim ws As Worksheet, cnt As Long
    cnt = 0
    If toanBoFile Then
        For Each ws In ActiveWorkbook.Worksheets
            If ws.Visible = xlSheetVisible Then
                ClearPageNumOnSheet ws
                cnt = cnt + 1
            End If
        Next ws
    Else
        ClearPageNumOnSheet ActiveSheet
        cnt = 1
    End If

    Application.ScreenUpdating = True
    ShowMsgST ChrW(272) & ChrW(227) & " x" & ChrW(243) & "a s" & ChrW(7841) & "ch s" & ChrW(7889) & " trang (Header/Footer) cho " & cnt & " Sheet.", vbInformation
    Exit Sub
ErrHandler:
    On Error Resume Next
    Application.PrintCommunication = True
    Application.ScreenUpdating = True
    On Error GoTo 0
    ShowMsgST "L" & ChrW(7895) & "i x" & ChrW(243) & "a s" & ChrW(7889) & " trang: " & Err.Description, vbCritical
End Sub

Private Sub ClearPageNumOnSheet(ByVal ws As Worksheet)
    With ws.PageSetup
        ' Xoa Header/Footer chinh
        .LeftHeader = ""
        .CenterHeader = ""
        .RightHeader = ""
        .LeftFooter = ""
        .CenterFooter = ""
        .RightFooter = ""

        ' Xoa Header/Footer trang dau (FirstPage)
        On Error Resume Next
        .FirstPage.LeftHeader.Text = ""
        .FirstPage.CenterHeader.Text = ""
        .FirstPage.RightHeader.Text = ""
        .FirstPage.LeftFooter.Text = ""
        .FirstPage.CenterFooter.Text = ""
        .FirstPage.RightFooter.Text = ""

        ' Xoa Header/Footer trang chan (EvenPage)
        .EvenPage.LeftHeader.Text = ""
        .EvenPage.CenterHeader.Text = ""
        .EvenPage.RightHeader.Text = ""
        .EvenPage.LeftFooter.Text = ""
        .EvenPage.CenterFooter.Text = ""
        .EvenPage.RightFooter.Text = ""
        On Error GoTo 0

        .DifferentFirstPageHeaderFooter = False
        .OddAndEvenPagesHeaderFooter = False
        .FirstPageNumber = xlAutomatic
    End With
End Sub
