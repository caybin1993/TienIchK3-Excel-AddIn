Attribute VB_Name = "ModSoLieuNgayThang"
Option Explicit

' ==============================================================================
' MODULE: DOC SO RA CHU (THUAN TUY & TIEN VND), CHUAN HOA SDT, CCCD & NGAY THANG
' ==============================================================================

' --- RIBBON CALLBACKS ---
Public Sub Ribbon_DocSoThuanTuy(control As IRibbonControl)
    Call DocSoRaChuCotBenPhai(False)
End Sub

Public Sub Ribbon_DocTienVND(control As IRibbonControl)
    Call DocSoRaChuCotBenPhai(True)
End Sub

Public Sub Ribbon_ChuanHoaSDT(control As IRibbonControl)
    Call ChuanHoaSDT
End Sub

Public Sub Ribbon_ChuanHoaCCCD(control As IRibbonControl)
    Call ChuanHoaCCCD
End Sub

Public Sub Ribbon_ChuanHoaNgayThang(control As IRibbonControl)
    Call ChuanHoaNgayThang
End Sub

Public Sub Ribbon_TachNgayThangNam(control As IRibbonControl)
    Call TachNgayThangNam
End Sub

Public Sub Ribbon_DocNgayThang(control As IRibbonControl)
    Call DocNgayHanhChinh
End Sub

' ==============================================================================
' HAM HO TRO: LAY VUNG CHON AN TOAN
' ==============================================================================
Private Function GetSafeRngSL() As Range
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
    Set GetSafeRngSL = rng
End Function

' ==============================================================================
' 1. DOC SO RA CHU TIENG VIET (THUAN TUY & TIEN VND)
' ==============================================================================
Public Sub DocSoRaChuCotBenPhai(ByVal isVND As Boolean)
    Dim rng As Range, dstRng As Range
    Dim r As Long, rawVal As Variant, sNum As String, numVal As Double
    Dim txtOut As String, ans As VbMsgBoxResult, cnt As Long

    Set rng = GetSafeRngSL()
    If rng Is Nothing Then Exit Sub
    If rng.Columns.Count > 1 Then
        MsgBox "Vui long chi boi den 1 cot chua so can doc ra chu!", vbExclamation, "Doc So Ra Chu"
        Exit Sub
    End If

    Set dstRng = rng.Offset(0, 1)
    If Application.WorksheetFunction.CountA(dstRng) > 0 Then
        ans = MsgBox("Cot ben phai (" & dstRng.Address(False, False) & ") dang co du lieu." & vbCrLf & _
                     "Ban co muon GHI DE ket qua doc chu vao do khong?", vbYesNo + vbQuestion, "Xac nhan")
        If ans <> vbYes Then Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    cnt = 0

    For r = 1 To rng.Rows.Count
        rawVal = rng.Cells(r, 1).Value
        If Not IsEmpty(rawVal) And Trim(CStr(rawVal)) <> "" Then
            If TryParseNumberVN(rawVal, numVal) Then
                txtOut = NumberToVietnamese(numVal, isVND)
                dstRng.Cells(r, 1).Value = txtOut
                cnt = cnt + 1
            End If
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da doc xong " & cnt & " so ra chu vao cot " & dstRng.Address(False, False) & "!", vbInformation, "Doc So Ra Chu"
End Sub

Private Function TryParseNumberVN(ByVal v As Variant, ByRef outNum As Double) As Boolean
    Dim s As String, cntDot As Long, cntComma As Long, decPos As Long
    TryParseNumberVN = False
    If IsNumeric(v) And VarType(v) <> vbString Then
        outNum = CDbl(v)
        TryParseNumberVN = True
        Exit Function
    End If
    s = Trim(CStr(v))
    s = Replace(s, " ", "")
    s = Replace(s, ChrW(160), "")
    If s = "" Then Exit Function

    cntDot = Len(s) - Len(Replace(s, ".", ""))
    cntComma = Len(s) - Len(Replace(s, ",", ""))
    If cntDot > 1 And cntComma = 0 Then
        s = Replace(s, ".", "")
    ElseIf cntComma > 1 And cntDot = 0 Then
        s = Replace(s, ",", "")
    ElseIf cntDot >= 1 And cntComma = 1 Then
        If InStrRev(s, ",") > InStrRev(s, ".") Then
            s = Replace(s, ".", "")
            s = Replace(s, ",", ".")
        Else
            s = Replace(s, ",", "")
        End If
    ElseIf cntDot = 1 And cntComma = 0 Then
        decPos = InStr(1, s, ".")
        If Len(s) - decPos = 3 Then s = Replace(s, ".", "")
    ElseIf cntComma = 1 And cntDot = 0 Then
        decPos = InStr(1, s, ",")
        If Len(s) - decPos = 3 Then
            s = Replace(s, ",", "")
        Else
            s = Replace(s, ",", ".")
        End If
    End If

    If IsNumeric(s) Then
        outNum = Val(s)
        TryParseNumberVN = True
    End If
End Function

Private Function Read3DigitsVN(ByVal n As Long, ByVal readZeroHundred As Boolean) As String
    Dim d As Variant
    Dim tram As Long, chuc As Long, donvi As Long
    Dim res As String

    ' khong, mot, hai, ba, bon, nam, sau, bay, tam, chin
    d = Array( _
        "kh" & ChrW(244) & "ng", _
        "m" & ChrW(7897) & "t", _
        "hai", _
        "ba", _
        "b" & ChrW(7889) & "n", _
        "n" & ChrW(259) & "m", _
        "s" & ChrW(225) & "u", _
        "b" & ChrW(7843) & "y", _
        "t" & ChrW(225) & "m", _
        "ch" & ChrW(237) & "n")

    tram = n \ 100
    chuc = (n Mod 100) \ 10
    donvi = n Mod 10
    res = ""

    If tram > 0 Or readZeroHundred Then
        res = d(tram) & " tr" & ChrW(259) & "m"
    End If

    If chuc > 1 Then
        If res <> "" Then res = res & " "
        res = res & d(chuc) & " m" & ChrW(432) & ChrW(417) & "i"
        If donvi = 1 Then
            res = res & " m" & ChrW(7889) & "t"
        ElseIf donvi = 5 Then
            res = res & " l" & ChrW(259) & "m"
        ElseIf donvi > 0 Then
            res = res & " " & d(donvi)
        End If
    ElseIf chuc = 1 Then
        If res <> "" Then res = res & " "
        res = res & "m" & ChrW(432) & ChrW(7901) & "i"
        If donvi = 5 Then
            res = res & " l" & ChrW(259) & "m"
        ElseIf donvi > 0 Then
            res = res & " " & d(donvi)
        End If
    Else ' chuc = 0
        If donvi > 0 Then
            If res <> "" Then res = res & " linh "
            res = res & d(donvi)
        End If
    End If

    Read3DigitsVN = res
End Function

Private Function NumberToVietnamese(ByVal numVal As Double, ByVal isVND As Boolean) As String
    Dim isNeg As Boolean, intStr As String, decStr As String, dotPos As Long
    Dim groups() As Long, nGroups As Long, i As Long, gVal As Long
    Dim unitNames As Variant, partStr As String, res As String, hasHigher As Boolean
    Dim firstCh As String

    If numVal = 0 Then
        If isVND Then
            NumberToVietnamese = "Kh" & ChrW(244) & "ng " & ChrW(273) & ChrW(7891) & "ng"
        Else
            NumberToVietnamese = "Kh" & ChrW(244) & "ng"
        End If
        Exit Function
    End If

    isNeg = (numVal < 0)
    numVal = Abs(numVal)
    If isVND Then numVal = Round(numVal, 0)

    intStr = Format(Fix(numVal), "0")
    decStr = ""
    If Not isVND Then
        Dim fullS As String
        fullS = Trim(Str(numVal))
        dotPos = InStr(1, fullS, ".")
        If dotPos > 0 Then
            decStr = Mid(fullS, dotPos + 1)
            Do While Len(decStr) > 0 And Right(decStr, 1) = "0"
                decStr = Left(decStr, Len(decStr) - 1)
            Loop
        End If
    End If

    ' Chia thanh nhom 3 chu so tu phai sang trai
    nGroups = (Len(intStr) + 2) \ 3
    ReDim groups(1 To nGroups)
    Do While Len(intStr) < nGroups * 3
        intStr = "0" & intStr
    Loop
    For i = 1 To nGroups
        groups(i) = CLng(Mid(intStr, (i - 1) * 3 + 1, 3))
    Next i

    ' "", nghin, trieu, ty, nghin ty, trieu ty
    unitNames = Array( _
        "", _
        "ngh" & ChrW(236) & "n", _
        "tri" & ChrW(7879) & "u", _
        "t" & ChrW(7927), _
        "ngh" & ChrW(236) & "n t" & ChrW(7927), _
        "tri" & ChrW(7879) & "u t" & ChrW(7927))

    res = ""
    hasHigher = False
    For i = 1 To nGroups
        gVal = groups(i)
        If gVal > 0 Then
            partStr = Read3DigitsVN(gVal, hasHigher)
            If res <> "" Then res = res & " "
            res = res & partStr
            Dim uIdx As Long
            uIdx = nGroups - i
            If uIdx >= 1 And uIdx <= UBound(unitNames) Then
                res = res & " " & unitNames(uIdx)
            End If
            hasHigher = True
        End If
    Next i

    If res = "" Then res = "kh" & ChrW(244) & "ng"

    ' Phan thap phan (neu doc so thuan tuy)
    If decStr <> "" Then
        res = res & " ph" & ChrW(7849) & "y " & Read3DigitsVN(CLng(Val(Left(decStr, 3))), False)
    End If

    If isNeg Then
        res = ChrW(226) & "m " & res
    End If

    If isVND Then
        res = res & " " & ChrW(273) & ChrW(7891) & "ng"
    End If

    ' Viet hoa chu cai dau tien
    res = Trim(res)
    If Len(res) > 0 Then
        firstCh = Left(res, 1)
        If firstCh = ChrW(226) Then
            firstCh = ChrW(194)
        ElseIf firstCh = ChrW(273) Then
            firstCh = ChrW(272)
        Else
            firstCh = UCase(firstCh)
        End If
        res = firstCh & Mid(res, 2)
    End If

    NumberToVietnamese = res
End Function

' ==============================================================================
' 2. CHUAN HOA SO DIEN THOAI (SDT)
' ==============================================================================
Public Sub ChuanHoaSDT()
    Dim rng As Range, cell As Range
    Dim s As String, digits As String, i As Long, ch As String
    Dim withDots As Boolean, ans As VbMsgBoxResult, cnt As Long

    Set rng = GetSafeRngSL()
    If rng Is Nothing Then Exit Sub

    ans = MsgBox("Chon dinh dang So Dien Thoai sau khi chuan hoa:" & vbCrLf & _
                 "- Chon YES: Co dau cham cho de doc (VD: 0963.379.550)" & vbCrLf & _
                 "- Chon NO: Viet lien 10 so (VD: 0963379550)", vbYesNoCancel + vbQuestion, "Chuan Hoa SDT")
    If ans = vbCancel Then Exit Sub
    withDots = (ans = vbYes)

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    cnt = 0

    For Each cell In rng.Cells
        If Not cell.HasFormula And Not IsEmpty(cell.Value) Then
            s = Trim(CStr(cell.Value))
            If s <> "" Then
                digits = ""
                For i = 1 To Len(s)
                    ch = Mid(s, i, 1)
                    If ch >= "0" And ch <= "9" Then digits = digits & ch
                Next i

                If digits <> "" Then
                    ' Chuyen dau 84 -> 0 (neu 11 so bat dau bang 84)
                    If Left(digits, 2) = "84" And Len(digits) = 11 Then
                        digits = "0" & Mid(digits, 3)
                    ElseIf Len(digits) = 9 And Left(digits, 1) <> "0" Then
                        ' Excel mat so 0 o dau -> bu lai so 0
                        digits = "0" & digits
                    End If

                    cell.NumberFormat = "@"
                    If withDots And Len(digits) = 10 Then
                        cell.Value = Left(digits, 4) & "." & Mid(digits, 5, 3) & "." & Right(digits, 3)
                    Else
                        cell.Value = digits
                    End If
                    cnt = cnt + 1
                End If
            End If
        End If
    Next cell

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da chuan hoa xong " & cnt & " so dien thoai!", vbInformation, "Chuan Hoa SDT"
End Sub

' ==============================================================================
' 3. CHUAN HOA CAN CUOC CONG DAN (CCCD 12 SO)
' ==============================================================================
Public Sub ChuanHoaCCCD()
    Dim rng As Range, cell As Range
    Dim s As String, digits As String, i As Long, ch As String
    Dim validCnt As Long, invalidCnt As Long

    Set rng = GetSafeRngSL()
    If rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    validCnt = 0
    invalidCnt = 0

    For Each cell In rng.Cells
        If Not cell.HasFormula And Not IsEmpty(cell.Value) Then
            If IsNumeric(cell.Value) And VarType(cell.Value) <> vbString Then
                s = Format(CDbl(cell.Value), "0")
            Else
                s = Trim(CStr(cell.Value))
            End If

            If s <> "" Then
                digits = ""
                For i = 1 To Len(s)
                    ch = Mid(s, i, 1)
                    If ch >= "0" And ch <= "9" Then digits = digits & ch
                Next i

                If digits <> "" Then
                    ' Neu Excel lam mat so 0 o dau CCCD (con 11 so hoac 10 so) -> tu bu so 0 thanh 12 so
                    If Len(digits) = 11 Or Len(digits) = 10 Then
                        digits = String(12 - Len(digits), "0") & digits
                    End If

                    cell.NumberFormat = "@"
                    cell.Value = digits

                    If Len(digits) = 12 Then
                        validCnt = validCnt + 1
                    Else
                        cell.Interior.Color = RGB(255, 199, 206) ' Do nhat bao loi do dai
                        invalidCnt = invalidCnt + 1
                    End If
                End If
            End If
        End If
    Next cell

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Chuan hoa CCCD hoan tat!" & vbCrLf & _
           "- Hop le (du 12 so): " & validCnt & " o" & vbCrLf & _
           "- Khong du 12 so (da to do nhat de kiem tra): " & invalidCnt & " o", vbInformation, "Chuan Hoa CCCD"
End Sub

' ==============================================================================
' 4. XU LY NGAY THANG (CHUAN HOA dd/mm/yyyy, TACH 3 COT, DOC NGAY HANH CHINH)
' ==============================================================================
Private Function TryParseDateVN(ByVal v As Variant, ByRef outDate As Date) As Boolean
    Dim s As String, p() As String, d As Integer, m As Integer, y As Integer
    TryParseDateVN = False
    If IsEmpty(v) Or IsNull(v) Then Exit Function

    On Error Resume Next
    If VarType(v) = vbDate Then
        outDate = CDate(v)
        If Err.Number = 0 Then TryParseDateVN = True
        Exit Function
    End If

    If IsNumeric(v) And VarType(v) <> vbString Then
        If CDbl(v) >= 1 And CDbl(v) <= 100000 Then
            outDate = CDate(CDbl(v))
            If Err.Number = 0 Then TryParseDateVN = True
            Exit Function
        End If
    End If

    s = Trim(CStr(v))
    If s = "" Then Exit Function

    ' Truong hop 8 chu so lien ddmmyyyy (VD: 09122026)
    If Len(s) = 8 And IsNumeric(s) Then
        d = CInt(Left(s, 2)): m = CInt(Mid(s, 3, 2)): y = CInt(Right(s, 4))
        If d >= 1 And d <= 31 And m >= 1 And m <= 12 And y >= 1900 And y <= 2100 Then
            outDate = DateSerial(y, m, d)
            TryParseDateVN = True
            Exit Function
        End If
    End If

    s = Replace(s, ".", "/")
    s = Replace(s, "-", "/")
    p = Split(s, "/")
    If UBound(p) = 2 Then
        If Len(Trim(p(0))) = 4 Then
            ' yyyy/mm/dd
            y = CInt(Val(p(0))): m = CInt(Val(p(1))): d = CInt(Val(p(2)))
        Else
            ' dd/mm/yyyy (hoac dd/mm/yy)
            d = CInt(Val(p(0))): m = CInt(Val(p(1))): y = CInt(Val(p(2)))
            If y < 100 Then y = IIf(y >= 30, 1900 + y, 2000 + y)
        End If
        If d >= 1 And d <= 31 And m >= 1 And m <= 12 And y >= 1900 And y <= 2100 Then
            outDate = DateSerial(y, m, d)
            If Day(outDate) = d And Month(outDate) = m Then
                TryParseDateVN = True
            End If
        End If
    End If
    On Error GoTo 0
End Function

Public Sub ChuanHoaNgayThang()
    Dim rng As Range, cell As Range, dt As Date, cnt As Long
    Set rng = GetSafeRngSL()
    If rng Is Nothing Then Exit Sub

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    cnt = 0

    For Each cell In rng.Cells
        If Not cell.HasFormula And Not IsEmpty(cell.Value) Then
            If TryParseDateVN(cell.Value, dt) Then
                cell.Value = dt
                cell.NumberFormat = "dd/mm/yyyy"
                cnt = cnt + 1
            End If
        End If
    Next cell

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da chuan hoa " & cnt & " o ngay thang ve dinh dang dd/mm/yyyy!", vbInformation, "Chuan Hoa Ngay Thang"
End Sub

Public Sub TachNgayThangNam()
    Dim rng As Range, dstRng As Range, r As Long, dt As Date
    Dim ans As VbMsgBoxResult, cnt As Long

    Set rng = GetSafeRngSL()
    If rng Is Nothing Then Exit Sub
    If rng.Columns.Count > 1 Then
        MsgBox "Vui long chi boi den 1 cot ngay thang can tach!", vbExclamation, "Tach Ngay Thang Nam"
        Exit Sub
    End If

    Set dstRng = rng.Offset(0, 1).Resize(rng.Rows.Count, 3)
    If Application.WorksheetFunction.CountA(dstRng) > 0 Then
        ans = MsgBox("3 cot ben phai (" & dstRng.Address(False, False) & ") dang co du lieu." & vbCrLf & _
                     "Ban co muon GHI DE ket qua Ngay | Thang | Nam vao do khong?", vbYesNo + vbQuestion, "Xac nhan")
        If ans <> vbYes Then Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    cnt = 0

    For r = 1 To rng.Rows.Count
        If TryParseDateVN(rng.Cells(r, 1).Value, dt) Then
            dstRng.Cells(r, 1).Value = Day(dt): dstRng.Cells(r, 1).NumberFormat = "00"
            dstRng.Cells(r, 2).Value = Month(dt): dstRng.Cells(r, 2).NumberFormat = "00"
            dstRng.Cells(r, 3).Value = Year(dt): dstRng.Cells(r, 3).NumberFormat = "0000"
            cnt = cnt + 1
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da tach " & cnt & " dong thanh 3 cot Ngay | Thang | Nam tai " & dstRng.Address(False, False) & "!", vbInformation, "Tach Ngay Thang Nam"
End Sub

Public Sub DocNgayHanhChinh()
    Dim rng As Range, dstRng As Range, r As Long, dt As Date
    Dim ans As VbMsgBoxResult, cnt As Long

    Set rng = GetSafeRngSL()
    If rng Is Nothing Then Exit Sub
    If rng.Columns.Count > 1 Then
        MsgBox "Vui long chi boi den 1 cot ngay thang can doc!", vbExclamation, "Doc Ngay Hanh Chinh"
        Exit Sub
    End If

    Set dstRng = rng.Offset(0, 1)
    If Application.WorksheetFunction.CountA(dstRng) > 0 Then
        ans = MsgBox("Cot ben phai (" & dstRng.Address(False, False) & ") dang co du lieu." & vbCrLf & _
                     "Ban co muon GHI DE ket qua vao do khong?", vbYesNo + vbQuestion, "Xac nhan")
        If ans <> vbYes Then Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    cnt = 0

    For r = 1 To rng.Rows.Count
        If TryParseDateVN(rng.Cells(r, 1).Value, dt) Then
            ' ngay 09 thang 12 nam 2026
            dstRng.Cells(r, 1).Value = "ng" & ChrW(224) & "y " & Right("0" & Day(dt), 2) & _
                                       " th" & ChrW(225) & "ng " & Right("0" & Month(dt), 2) & _
                                       " n" & ChrW(259) & "m " & Year(dt)
            cnt = cnt + 1
        End If
    Next r

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    MsgBox "Da doc " & cnt & " ngay thanh chu hanh chinh vao cot " & dstRng.Address(False, False) & "!", vbInformation, "Doc Ngay Hanh Chinh"
End Sub
