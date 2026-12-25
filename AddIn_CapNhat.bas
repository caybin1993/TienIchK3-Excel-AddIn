Attribute VB_Name = "ModCapNhat"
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

Public Const K3_CURRENT_VERSION As String = "1.3.1"
Public Const K3_VERSION_DATE As String = "25/12/2026"

Private Const GITHUB_VERSION_URL As String = "https://raw.githubusercontent.com/caybin1993/TienIchK3-Excel-AddIn/main/version.json"
Private Const GITHUB_XLAM_URL As String = "https://raw.githubusercontent.com/caybin1993/TienIchK3-Excel-AddIn/main/TienIchK3.xlam"

Public gK3Ribbon As IRibbonUI
Public gHasNewVersion As Boolean
Public gLatestVersion As String

' ==============================================================================
' RIBBON ONLOAD & KIEM TRA CAP NHAT NGAM KHI MO EXCEL
' ==============================================================================
Public Sub Ribbon_OnLoad(ribbon As IRibbonUI)
    On Error Resume Next
    Set gK3Ribbon = ribbon
    gHasNewVersion = False
    gLatestVersion = ""
    ' Kiem tra ngam sau 3 giay de khong lam cham luc khoi dong Excel
    Application.OnTime Now + TimeValue("00:00:03"), "'" & ThisWorkbook.Name & "'!KiemTraCapNhatNgam"
End Sub

Public Sub KiemTraCapNhatNgam()
    On Error Resume Next
    Dim jsonText As String, remoteVer As String
    jsonText = HttpGetUtf8Text(GITHUB_VERSION_URL & "?t=" & Format(Now, "yyyymmddhhnnss"), 3500)
    If Len(Trim(jsonText)) = 0 Then Exit Sub

    remoteVer = ExtractJsonString(jsonText, "version")
    If Len(remoteVer) = 0 Then Exit Sub

    If CompareVersions(remoteVer, K3_CURRENT_VERSION) > 0 Then
        gHasNewVersion = True
        gLatestVersion = remoteVer
        If Not gK3Ribbon Is Nothing Then
            gK3Ribbon.InvalidateControl "btnCapNhat_K3"
            gK3Ribbon.InvalidateControl "btnCapNhatMoi_K3"
        End If
    End If
End Sub

Public Sub Ribbon_VisCapNhatThuong(control As IRibbonControl, ByRef returnedVal)
    returnedVal = Not gHasNewVersion
End Sub

Public Sub Ribbon_VisCapNhatMoi(control As IRibbonControl, ByRef returnedVal)
    returnedVal = gHasNewVersion
End Sub

Public Sub Ribbon_TipCapNhatMoi(control As IRibbonControl, ByRef returnedVal)
    If Len(gLatestVersion) > 0 Then
        returnedVal = "C" & ChrW(243) & " b" & ChrW(7843) & "n m" & ChrW(7899) & "i v" & gLatestVersion & "! B" & ChrW(7845) & "m " & ChrW(273) & ChrW(7875) & " c" & ChrW(7853) & "p nh" & ChrW(7853) & "t ngay."
    Else
        returnedVal = "C" & ChrW(243) & " phi" & ChrW(234) & "n b" & ChrW(7843) & "n m" & ChrW(7899) & "i! B" & ChrW(7845) & "m " & ChrW(273) & ChrW(7875) & " c" & ChrW(7853) & "p nh" & ChrW(7853) & "t."
    End If
End Sub

' ==============================================================================
' RIBBON CALLBACK: KIEM TRA VA CAP NHAT TU GITHUB
' ==============================================================================
Public Sub Ribbon_CapNhat(control As IRibbonControl)
    Call KiemTraVaCapNhat
End Sub

Private Sub ShowMsgCN(ByVal msg As String, Optional ByVal flags As Long = vbInformation)
    Dim ttl As String
    ttl = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3 - C" & ChrW(7853) & "p Nh" & ChrW(7853) & "t"
    MessageBoxW Application.hWnd, StrPtr(msg), StrPtr(ttl), flags
End Sub

Private Function ShowConfirmCN(ByVal msg As String, ByVal flags As Long) As Long
    Dim ttl As String
    ttl = "Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3 - C" & ChrW(7853) & "p Nh" & ChrW(7853) & "t"
    ShowConfirmCN = MessageBoxW(Application.hWnd, StrPtr(msg), StrPtr(ttl), flags)
End Function

Public Sub KiemTraVaCapNhat()
    On Error GoTo ErrHandler
    Dim jsonText As String
    Dim urlCheck As String
    urlCheck = GITHUB_VERSION_URL & "?t=" & Format(Now, "yyyymmddhhnnss")

    Application.StatusBar = "Dang kiem tra ban cap nhat Tien ich K3 tren GitHub..."
    jsonText = HttpGetUtf8Text(urlCheck)
    Application.StatusBar = False

    If Len(Trim(jsonText)) = 0 Then
        ShowMsgCN "Kh" & ChrW(244) & "ng k" & ChrW(7871) & "t n" & ChrW(7889) & "i " & ChrW(273) & ChrW(432) & ChrW(7907) & "c t" & ChrW(7899) & "i GitHub!" & vbCrLf & _
                  "Vui l" & ChrW(242) & "ng ki" & ChrW(7875) & "m tra k" & ChrW(7871) & "t n" & ChrW(7889) & "i Internet ho" & ChrW(7863) & "c th" & ChrW(7917) & " l" & ChrW(7841) & "i sau.", vbExclamation
        Exit Sub
    End If

    Dim remoteVer As String, remoteDate As String, remoteNotes As String, dlUrl As String
    remoteVer = ExtractJsonString(jsonText, "version")
    remoteDate = ExtractJsonString(jsonText, "date")
    remoteNotes = ExtractJsonString(jsonText, "notes")
    dlUrl = ExtractJsonString(jsonText, "download_url")
    If Len(dlUrl) = 0 Then dlUrl = GITHUB_XLAM_URL

    If Len(remoteVer) = 0 Then
        ShowMsgCN "D" & ChrW(7919) & " li" & ChrW(7879) & "u phi" & ChrW(234) & "n b" & ChrW(7843) & "n tr" & ChrW(234) & "n GitHub ch" & ChrW(432) & "a h" & ChrW(7907) & "p l" & ChrW(7879) & "!", vbExclamation
        Exit Sub
    End If

    ' So sanh phien ban
    If CompareVersions(remoteVer, K3_CURRENT_VERSION) <= 0 Then
        ShowMsgCN "B" & ChrW(7841) & "n " & ChrW(273) & "ang d" & ChrW(249) & "ng phi" & ChrW(234) & "n b" & ChrW(7843) & "n m" & ChrW(7899) & "i nh" & ChrW(7845) & "t c" & ChrW(7911) & "a Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3!" & vbCrLf & vbCrLf & _
                  "- Phi" & ChrW(234) & "n b" & ChrW(7843) & "n hi" & ChrW(7879) & "n t" & ChrW(7841) & "i: v" & K3_CURRENT_VERSION & " (" & K3_VERSION_DATE & ")", vbInformation
        Exit Sub
    End If

    ' Co ban moi -> hoi nguoi dung co muon tai va cap nhat khong
    Dim askMsg As String
    askMsg = ChrW(272) & ChrW(227) & " c" & ChrW(243) & " b" & ChrW(7843) & "n c" & ChrW(7853) & "p nh" & ChrW(7853) & "t m" & ChrW(7899) & "i cho Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3!" & vbCrLf & vbCrLf & _
             "- Phi" & ChrW(234) & "n b" & ChrW(7843) & "n hi" & ChrW(7879) & "n t" & ChrW(7841) & "i: v" & K3_CURRENT_VERSION & vbCrLf & _
             "- Phi" & ChrW(234) & "n b" & ChrW(7843) & "n m" & ChrW(7899) & "i nh" & ChrW(7845) & "t: v" & remoteVer & IIf(Len(remoteDate) > 0, " (" & remoteDate & ")", "") & vbCrLf
    If Len(remoteNotes) > 0 Then
        askMsg = askMsg & "- N" & ChrW(7897) & "i dung m" & ChrW(7899) & "i: " & remoteNotes & vbCrLf
    End If
    askMsg = askMsg & vbCrLf & "B" & ChrW(7841) & "n c" & ChrW(243) & " mu" & ChrW(7889) & "n t" & ChrW(7843) & "i v" & ChrW(224) & " t" & ChrW(7921) & " " & ChrW(273) & ChrW(7897) & "ng c" & ChrW(7853) & "p nh" & ChrW(7853) & "t ngay kh" & ChrW(244) & "ng?"

    If ShowConfirmCN(askMsg, vbYesNo + vbQuestion) <> vbYes Then Exit Sub

    ' Tai file .xlam moi ve %TEMP%
    Dim tempDir As String, tempXlam As String, batPath As String, targetXlam As String
    tempDir = Environ("TEMP")
    tempXlam = tempDir & "\TienIchK3_Update_" & remoteVer & ".xlam"
    batPath = tempDir & "\K3_ApplyUpdate.bat"
    targetXlam = ThisWorkbook.FullName

    Application.StatusBar = "Dang tai Tien ich K3 v" & remoteVer & " tu GitHub..."
    Dim okDl As Boolean
    okDl = HttpDownloadBinary(dlUrl & "?t=" & Format(Now, "yyyymmddhhnnss"), tempXlam)
    Application.StatusBar = False

    If Not okDl Then
        ShowMsgCN "T" & ChrW(7843) & "i b" & ChrW(7843) & "n c" & ChrW(7853) & "p nh" & ChrW(7853) & "t th" & ChrW(7845) & "t b" & ChrW(7841) & "i! Vui l" & ChrW(242) & "ng ki" & ChrW(7875) & "m tra m" & ChrW(7841) & "ng v" & ChrW(224) & " th" & ChrW(7917) & " l" & ChrW(7841) & "i.", vbCritical
        Exit Sub
    End If

    ' Tao script tu dong thay the file .xlam ngay khi Excel dong
    CreateUpdaterBat batPath, tempXlam, targetXlam, remoteVer
    Shell "cmd.exe /c start """" """ & batPath & """", vbNormalFocus

    ShowMsgCN ChrW(272) & ChrW(227) & " t" & ChrW(7843) & "i xong Ti" & ChrW(7879) & "n " & ChrW(237) & "ch K3 v" & remoteVer & "!" & vbCrLf & vbCrLf & _
              "Vui l" & ChrW(242) & "ng l" & ChrW(432) & "u c" & ChrW(244) & "ng vi" & ChrW(7879) & "c v" & ChrW(224) & " " & ChrW(272) & ChrW(211) & "NG H" & ChrW(7858) & "N EXCEL." & vbCrLf & _
              "C" & ChrW(7917) & "a s" & ChrW(7893) & " c" & ChrW(7853) & "p nh" & ChrW(7853) & "t s" & ChrW(7869) & " t" & ChrW(7921) & " " & ChrW(273) & ChrW(7897) & "ng thay th" & ChrW(7871) & " b" & ChrW(7843) & "n m" & ChrW(7899) & "i v" & ChrW(224) & " m" & ChrW(7903) & " l" & ChrW(7841) & "i Excel cho b" & ChrW(7841) & "n!", vbInformation
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    ShowMsgCN "L" & ChrW(7895) & "i ki" & ChrW(7875) & "m tra c" & ChrW(7853) & "p nh" & ChrW(7853) & "t: " & Err.Description, vbCritical
End Sub

' ==============================================================================
' HTTP HELPERS (HO TRO TLS 1.2 & UTF-8 TIENG VIET)
' ==============================================================================
Private Function HttpGetUtf8Text(ByVal url As String, Optional ByVal timeoutMs As Long = 8000) As String
    On Error GoTo ErrHttp
    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts timeoutMs, timeoutMs, timeoutMs, timeoutMs
    http.Open "GET", url, False
    http.setRequestHeader "Cache-Control", "no-cache"
    http.setRequestHeader "Pragma", "no-cache"
    http.send

    If http.Status <> 200 Then
        HttpGetUtf8Text = ""
        Exit Function
    End If

    Dim strm As Object
    Set strm = CreateObject("ADODB.Stream")
    strm.Type = 1 ' adTypeBinary
    strm.Open
    strm.Write http.responseBody
    strm.Position = 0
    strm.Type = 2 ' adTypeText
    strm.Charset = "utf-8"
    HttpGetUtf8Text = strm.ReadText
    strm.Close
    Exit Function
ErrHttp:
    HttpGetUtf8Text = ""
End Function

Private Function HttpDownloadBinary(ByVal url As String, ByVal savePath As String) As Boolean
    On Error GoTo ErrDl
    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 5000, 8000, 20000, 30000
    http.Open "GET", url, False
    http.setRequestHeader "Cache-Control", "no-cache"
    http.send

    If http.Status <> 200 Then
        HttpDownloadBinary = False
        Exit Function
    End If

    Dim bytes() As Byte
    bytes = http.responseBody
    ' Kiem tra dung la file .xlam (ZIP bat dau bang 'PK' va kich thuoc > 50KB)
    If UBound(bytes) < 50000 Then
        HttpDownloadBinary = False
        Exit Function
    End If
    If bytes(0) <> 80 Or bytes(1) <> 75 Then ' 'P', 'K'
        HttpDownloadBinary = False
        Exit Function
    End If

    Dim strm As Object
    Set strm = CreateObject("ADODB.Stream")
    strm.Type = 1 ' adTypeBinary
    strm.Open
    strm.Write bytes
    strm.SaveToFile savePath, 2 ' adSaveCreateOverWrite
    strm.Close
    HttpDownloadBinary = True
    Exit Function
ErrDl:
    HttpDownloadBinary = False
End Function

' ==============================================================================
' JSON & VERSION HELPERS
' ==============================================================================
Private Function ExtractJsonString(ByVal json As String, ByVal key As String) As String
    Dim pat As String, pos As Long, q1 As Long, q2 As Long, res As String
    pat = """" & key & """"
    pos = InStr(1, json, pat, vbTextCompare)
    If pos = 0 Then Exit Function
    pos = InStr(pos + Len(pat), json, ":")
    If pos = 0 Then Exit Function
    q1 = InStr(pos + 1, json, """")
    If q1 = 0 Then Exit Function
    q2 = q1 + 1
    Do While q2 <= Len(json)
        If Mid(json, q2, 1) = """" And Mid(json, q2 - 1, 1) <> "\" Then Exit Do
        q2 = q2 + 1
    Loop
    If q2 <= Len(json) Then
        res = Mid(json, q1 + 1, q2 - q1 - 1)
        res = Replace(res, "\n", vbCrLf)
        res = Replace(res, "\""", """")
        res = Replace(res, "\\", "\")
        ExtractJsonString = res
    End If
End Function

Private Function CompareVersions(ByVal v1 As String, ByVal v2 As String) As Long
    Dim a() As String, b() As String, i As Long, maxN As Long
    Dim n1 As Long, n2 As Long
    a = Split(Trim(v1), ".")
    b = Split(Trim(v2), ".")
    maxN = IIf(UBound(a) > UBound(b), UBound(a), UBound(b))
    For i = 0 To maxN
        n1 = IIf(i <= UBound(a), CLng(Val(a(i))), 0)
        n2 = IIf(i <= UBound(b), CLng(Val(b(i))), 0)
        If n1 > n2 Then CompareVersions = 1: Exit Function
        If n1 < n2 Then CompareVersions = -1: Exit Function
    Next i
    CompareVersions = 0
End Function

Private Sub CreateUpdaterBat(ByVal batPath As String, ByVal srcXlam As String, ByVal dstXlam As String, ByVal newVer As String)
    Dim fNum As Integer
    fNum = FreeFile
    Open batPath For Output As #fNum
    Print #fNum, "@echo off"
    Print #fNum, "title Cap nhat Tien ich K3 v" & newVer
    Print #fNum, "echo ============================================================"
    Print #fNum, "echo     DANG CAP NHAT TIEN ICH K3 LEN PHIEN BAN v" & newVer
    Print #fNum, "echo ============================================================"
    Print #fNum, "echo."
    Print #fNum, "echo Dang cho ban dong Excel de thay the file Add-in..."
    Print #fNum, ":WAIT_EXCEL"
    Print #fNum, "tasklist /FI ""IMAGENAME eq EXCEL.EXE"" 2>NUL | find /I ""EXCEL.EXE"" >NUL"
    Print #fNum, "if ""%ERRORLEVEL%""==""0"" ("
    Print #fNum, "    timeout /t 1 /nobreak >NUL"
    Print #fNum, "    goto WAIT_EXCEL"
    Print #fNum, ")"
    Print #fNum, "timeout /t 1 /nobreak >NUL"
    Print #fNum, "copy /Y """ & srcXlam & """ """ & dstXlam & """ >NUL"
    Print #fNum, "if errorlevel 1 ("
    Print #fNum, "    echo [LOI] Khong ghi de duoc file. Hay thu chay lai!"
    Print #fNum, "    pause"
    Print #fNum, "    exit /b 1"
    Print #fNum, ")"
    Print #fNum, "powershell -NoProfile -ExecutionPolicy Bypass -Command ""Unblock-File -Path '" & dstXlam & "' -ErrorAction SilentlyContinue"""
    Print #fNum, "del /F /Q """ & srcXlam & """ >NUL 2>&1"
    Print #fNum, "echo."
    Print #fNum, "echo [THANH CONG] Da cap nhat Tien ich K3 len phien ban v" & newVer & "!"
    Print #fNum, "echo Dang tu dong mo lai Excel..."
    Print #fNum, "start """" excel.exe"
    Print #fNum, "timeout /t 2 /nobreak >NUL"
    Print #fNum, "del /F /Q ""%~f0"" >NUL 2>&1"
    Close #fNum
End Sub
