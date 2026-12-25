param(
    [string]$ProjectDir = "C:\Users\caybi\.gemini\antigravity\scratch\TienIchK3_AddIn",
    [string]$OutXlam = "C:\Users\caybi\.gemini\antigravity\scratch\TienIchK3_AddIn\TienIchK3.xlam"
)

$ErrorActionPreference = "Stop"

$BasVanBanPath   = Join-Path $ProjectDir "AddIn_VanBanHoTen.bas"
$BasMoRongPath   = Join-Path $ProjectDir "AddIn_TienIchMoRong.bas"
$ClsSoiPath      = Join-Path $ProjectDir "ClsSoiDongCot.cls"
$BasSoiPath      = Join-Path $ProjectDir "AddIn_SoiDongCot.bas"
$BasSoLieuPath   = Join-Path $ProjectDir "AddIn_SoLieuNgayThang.bas"
$BasChuKyPath    = Join-Path $ProjectDir "AddIn_ChenChuKy.bas"
$FrmChuKyCode    = Join-Path $ProjectDir "FrmChenChuKy_Code.txt"
$BasTieuDePath   = Join-Path $ProjectDir "AddIn_ChenTieuDe.bas"
$FrmTieuDeCode   = Join-Path $ProjectDir "FrmChenTieuDe_Code.txt"
$BasInAnNCPath   = Join-Path $ProjectDir "AddIn_InAnNangCao.bas"
$FrmSoTrangCode  = Join-Path $ProjectDir "FrmDanhSoTrang_Code.txt"
$BasVanBanNDPath = Join-Path $ProjectDir "AddIn_ChenVanBan.bas"
$FrmVanBanCode   = Join-Path $ProjectDir "FrmChenVanBan_Code.txt"
$FrmIn2MatCode   = Join-Path $ProjectDir "FrmIn2Mat_Code.txt"
$BasCapNhatPath  = Join-Path $ProjectDir "AddIn_CapNhat.bas"
$XmlPath         = Join-Path $ProjectDir "customUI14.xml"

function Add-FormControl($designer, [string]$progId, [string]$name, [double]$left, [double]$top, [double]$width, [double]$height, [string]$caption = "", [double]$fontSize = 9, [bool]$bold = $false) {
    $ctrl = $designer.Controls.Add($progId, $name, $true)
    $ctrl.Left = $left
    $ctrl.Top = $top
    $ctrl.Width = $width
    $ctrl.Height = $height
    if ($caption -ne "") {
        try { $ctrl.Caption = $caption } catch {}
    }
    try {
        $ctrl.Font.Name = "Segoe UI"
        $ctrl.Font.Size = $fontSize
        $ctrl.Font.Bold = $bold
    } catch {}
    return $ctrl
}

# Step 1: Create .xlam via Excel COM, import VBA modules, and build FrmChenChuKy
$excel = $null
try {
    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3 # msoAutomationSecurityForceDisable

    $wb = $excel.Workbooks.Add()

    $wb.VBProject.Name = "TienIchK3"
    $wb.VBProject.VBComponents.Import($BasVanBanPath) | Out-Null
    $wb.VBProject.VBComponents.Import($BasMoRongPath) | Out-Null

    $clsComp = $wb.VBProject.VBComponents.Add(2) # 2 = vbext_ct_ClassModule
    $clsComp.Name = "ClsSoiDongCot"
    $clsCode = Get-Content $ClsSoiPath -Raw -Encoding UTF8
    $clsComp.CodeModule.AddFromString($clsCode)

    $wb.VBProject.VBComponents.Import($BasSoiPath) | Out-Null
    $wb.VBProject.VBComponents.Import($BasSoLieuPath) | Out-Null
    $wb.VBProject.VBComponents.Import($BasChuKyPath) | Out-Null
    $wb.VBProject.VBComponents.Import($BasTieuDePath) | Out-Null
    $wb.VBProject.VBComponents.Import($BasInAnNCPath) | Out-Null
    $wb.VBProject.VBComponents.Import($BasVanBanNDPath) | Out-Null
    $wb.VBProject.VBComponents.Import($BasCapNhatPath) | Out-Null

    # Build UserForm FrmChenChuKy
    $frmComp = $wb.VBProject.VBComponents.Add(3) # 3 = vbext_ct_MSForm
    $frmComp.Name = "FrmChenChuKy"
    $frmComp.Properties.Item("Caption").Value = "Tien ich K3 - Chen Khoi Chu Ky"
    $frmComp.Properties.Item("Width").Value = 472
    $frmComp.Properties.Item("Height").Value = 356

    $d = $frmComp.Designer

    # Top info label
    $lblVung = Add-FormControl $d "Forms.Label.1" "lblVungChon" 12 8 440 16 "" 9 $true
    $lblVung.ForeColor = 0x993300 # dark blue BGR

    # Row 1: So nguoi, Co chu, Check ngay
    Add-FormControl $d "Forms.Label.1"    "lblSoNguoi" 12  32  68 16 "" 9 $false | Out-Null
    $cboSN = Add-FormControl $d "Forms.ComboBox.1" "cboSoNguoi" 82 29 48 20 "" 9 $false
    $cboSN.Style = 2 # fmStyleDropDownList

    Add-FormControl $d "Forms.Label.1"    "lblCoChu"   148 32  46 16 "" 9 $false | Out-Null
    $cboCC = Add-FormControl $d "Forms.ComboBox.1" "cboCoChu"   196 29 52 20 "" 9 $false
    $cboCC.Style = 2 # fmStyleDropDownList

    Add-FormControl $d "Forms.CheckBox.1" "chkNgay"    268 30 184 18 "" 9 $false | Out-Null

    # Row 2: Dia danh & ngay
    Add-FormControl $d "Forms.Label.1"    "lblNgay"    12  58  92 16 "" 9 $false | Out-Null
    Add-FormControl $d "Forms.TextBox.1"  "txtNgay"    106 55 346 20 "" 9 $false | Out-Null

    # Row 3: Kieu chen
    Add-FormControl $d "Forms.Label.1"        "lblKieu"  12  84  58 16 "" 9 $false | Out-Null
    Add-FormControl $d "Forms.OptionButton.1" "optShape" 72  82 215 18 "" 9 $false | Out-Null
    Add-FormControl $d "Forms.OptionButton.1" "optCell"  290 82 165 18 "" 9 $false | Out-Null

    # Row 4: Table headers
    Add-FormControl $d "Forms.Label.1" "lblColSTT" 12  110  20 16 "#" 9 $true | Out-Null
    Add-FormControl $d "Forms.Label.1" "lblColCV"  34  110 205 16 ""  9 $true | Out-Null
    Add-FormControl $d "Forms.Label.1" "lblColHT"  246 110 206 16 ""  9 $true | Out-Null

    # Rows 5..9: 5 signer rows
    for ($i = 1; $i -le 5; $i++) {
        $y = 130 + (($i - 1) * 26)
        Add-FormControl $d "Forms.Label.1"   "lblRow$i" 12  ($y + 3)  20 16 "$i." 9 $true  | Out-Null
        Add-FormControl $d "Forms.TextBox.1" "txtCV$i"  34  $y       205 21 ""    9 $false | Out-Null
        Add-FormControl $d "Forms.TextBox.1" "txtHT$i"  246 $y       206 21 ""    9 $false | Out-Null
    }

    # Bottom action buttons
    $btnLuu  = Add-FormControl $d "Forms.CommandButton.1" "btnLuuMau" 12  274 115 28 "" 9 $false
    $btnChen = Add-FormControl $d "Forms.CommandButton.1" "btnChen"   232 274 130 28 "" 9 $true
    $btnChen.Default = $true
    $btnHuy  = Add-FormControl $d "Forms.CommandButton.1" "btnHuy"    370 274  82 28 "" 9 $false
    $btnHuy.Cancel = $true

    # Inject UserForm VBA code (FrmChenChuKy)
    $frmCode = Get-Content $FrmChuKyCode -Raw -Encoding UTF8
    $frmComp.CodeModule.AddFromString($frmCode)

    # Build UserForm FrmChenTieuDe
    $frmTD = $wb.VBProject.VBComponents.Add(3) # 3 = vbext_ct_MSForm
    $frmTD.Name = "FrmChenTieuDe"
    $frmTD.Properties.Item("Caption").Value = "Tien ich K3 - Chen Tieu De Hanh Chinh"
    $frmTD.Properties.Item("Width").Value = 472
    $frmTD.Properties.Item("Height").Value = 342

    $d2 = $frmTD.Designer

    $lblVung2 = Add-FormControl $d2 "Forms.Label.1" "lblVungChon" 12 8 440 16 "" 9 $true
    $lblVung2.ForeColor = 0x993300

    # Co quan cap tren & Don vi truc thuoc
    Add-FormControl $d2 "Forms.Label.1"   "lblCQ" 12  32 135 16 "" 9 $false | Out-Null
    Add-FormControl $d2 "Forms.TextBox.1" "txtCQ" 150 29 302 20 "" 9 $false | Out-Null

    Add-FormControl $d2 "Forms.Label.1"   "lblDV" 12  58 135 16 "" 9 $false | Out-Null
    Add-FormControl $d2 "Forms.TextBox.1" "txtDV" 150 55 302 20 "" 9 $false | Out-Null

    # Quoc hieu - Tieu ngu
    Add-FormControl $d2 "Forms.CheckBox.1" "chkQuocHieu" 12 84 260 18 "" 9 $true | Out-Null

    Add-FormControl $d2 "Forms.Label.1"   "lblQH" 12  108 135 16 "" 9 $false | Out-Null
    Add-FormControl $d2 "Forms.TextBox.1" "txtQH" 150 105 302 20 "" 9 $false | Out-Null

    Add-FormControl $d2 "Forms.Label.1"   "lblTN" 12  134 135 16 "" 9 $false | Out-Null
    Add-FormControl $d2 "Forms.TextBox.1" "txtTN" 150 131 302 20 "" 9 $false | Out-Null

    # Tieu de chinh & Dong phu
    Add-FormControl $d2 "Forms.Label.1"   "lblTD"  12  164 135 16 "" 9 $true  | Out-Null
    Add-FormControl $d2 "Forms.TextBox.1" "txtTD"  150 161 302 20 "" 9 $false | Out-Null

    Add-FormControl $d2 "Forms.Label.1"   "lblPhu" 12  190 135 16 "" 9 $false | Out-Null
    Add-FormControl $d2 "Forms.TextBox.1" "txtPhu" 150 187 302 20 "" 9 $false | Out-Null

    # Co chu
    Add-FormControl $d2 "Forms.Label.1"    "lblCoQH" 12  220  80 16 "" 9 $false | Out-Null
    $cboCQH = Add-FormControl $d2 "Forms.ComboBox.1" "cboCoQH" 94  217 52 20 "" 9 $false
    $cboCQH.Style = 2

    Add-FormControl $d2 "Forms.Label.1"    "lblCoTD" 175 220  80 16 "" 9 $false | Out-Null
    $cboCTD = Add-FormControl $d2 "Forms.ComboBox.1" "cboCoTD" 258 217 52 20 "" 9 $false
    $cboCTD.Style = 2

    # Kieu chen
    Add-FormControl $d2 "Forms.Label.1"        "lblKieu"  12  246  58 16 "" 9 $false | Out-Null
    Add-FormControl $d2 "Forms.OptionButton.1" "optShape" 72  244 215 18 "" 9 $false | Out-Null
    Add-FormControl $d2 "Forms.OptionButton.1" "optCell"  290 244 165 18 "" 9 $false | Out-Null

    # Buttons
    Add-FormControl $d2 "Forms.CommandButton.1" "btnLuuMau" 12  274 115 28 "" 9 $false | Out-Null
    $btnChenTD = Add-FormControl $d2 "Forms.CommandButton.1" "btnChen" 232 274 130 28 "" 9 $true
    $btnChenTD.Default = $true
    $btnHuyTD  = Add-FormControl $d2 "Forms.CommandButton.1" "btnHuy"  370 274  82 28 "" 9 $false
    $btnHuyTD.Cancel = $true

    $frmTDCode = Get-Content $FrmTieuDeCode -Raw -Encoding UTF8
    $frmTD.CodeModule.AddFromString($frmTDCode)

    # Build UserForm FrmDanhSoTrang
    $frmST = $wb.VBProject.VBComponents.Add(3) # 3 = vbext_ct_MSForm
    $frmST.Name = "FrmDanhSoTrang"
    $frmST.Properties.Item("Caption").Value = "Tien ich K3 - Danh So Trang"
    $frmST.Properties.Item("Width").Value = 410
    $frmST.Properties.Item("Height").Value = 290

    $d3 = $frmST.Designer

    # 1. Vi tri danh so trang (6 option buttons, 2 rows x 3 cols)
    Add-FormControl $d3 "Forms.Label.1" "lblViTri" 12 10 380 16 "" 9 $true | Out-Null
    $optVT0 = Add-FormControl $d3 "Forms.OptionButton.1" "optVT0" 16  30 120 18 "" 9 $false; $optVT0.GroupName = "grpViTri"
    $optVT1 = Add-FormControl $d3 "Forms.OptionButton.1" "optVT1" 142 30 120 18 "" 9 $false; $optVT1.GroupName = "grpViTri"
    $optVT2 = Add-FormControl $d3 "Forms.OptionButton.1" "optVT2" 268 30 124 18 "" 9 $false; $optVT2.GroupName = "grpViTri"
    $optVT3 = Add-FormControl $d3 "Forms.OptionButton.1" "optVT3" 16  52 120 18 "" 9 $false; $optVT3.GroupName = "grpViTri"
    $optVT4 = Add-FormControl $d3 "Forms.OptionButton.1" "optVT4" 142 52 120 18 "" 9 $false; $optVT4.GroupName = "grpViTri"
    $optVT5 = Add-FormControl $d3 "Forms.OptionButton.1" "optVT5" 268 52 124 18 "" 9 $false; $optVT5.GroupName = "grpViTri"

    # 2. Kieu hien thi, Co chu, Bat dau tu trang
    Add-FormControl $d3 "Forms.Label.1" "lblKieu" 12 82 105 16 "" 9 $true | Out-Null
    $cboK = Add-FormControl $d3 "Forms.ComboBox.1" "cboKieu" 120 79 270 20 "" 9 $false
    $cboK.Style = 2

    Add-FormControl $d3 "Forms.Label.1" "lblCoChu" 12 110 52 16 "" 9 $false | Out-Null
    $cboCCST = Add-FormControl $d3 "Forms.ComboBox.1" "cboCoChu" 66 107 52 20 "" 9 $false
    $cboCCST.Style = 2

    Add-FormControl $d3 "Forms.Label.1" "lblBatDau" 142 110 105 16 "" 9 $false | Out-Null
    Add-FormControl $d3 "Forms.TextBox.1" "txtBatDau" 250 107 50 20 "1" 9 $false | Out-Null

    Add-FormControl $d3 "Forms.CheckBox.1" "chkAnTrangDau" 16 138 370 18 "" 9 $true | Out-Null

    # 3. Pham vi ap dung
    Add-FormControl $d3 "Forms.Label.1" "lblPhamVi" 12 166 150 16 "" 9 $true | Out-Null
    $optSN = Add-FormControl $d3 "Forms.OptionButton.1" "optSheetNay" 16  186 155 18 "" 9 $false; $optSN.GroupName = "grpPhamVi"
    $optTB = Add-FormControl $d3 "Forms.OptionButton.1" "optToanBo"   180 186 210 18 "" 9 $false; $optTB.GroupName = "grpPhamVi"

    # Buttons
    Add-FormControl $d3 "Forms.CommandButton.1" "btnXoa"    12  222 108 28 "" 9 $false | Out-Null
    $btnAD = Add-FormControl $d3 "Forms.CommandButton.1" "btnApDung" 186 222 116 28 "" 9 $true
    $btnAD.Default = $true
    $btnHST = Add-FormControl $d3 "Forms.CommandButton.1" "btnHuy"   310 222  80 28 "" 9 $false
    $btnHST.Cancel = $true

    $frmSTCode = Get-Content $FrmSoTrangCode -Raw -Encoding UTF8
    $frmST.CodeModule.AddFromString($frmSTCode)

    # Build UserForm FrmChenVanBan
    $frmVB = $wb.VBProject.VBComponents.Add(3) # 3 = vbext_ct_MSForm
    $frmVB.Name = "FrmChenVanBan"
    $frmVB.Properties.Item("Caption").Value = "Tien ich K3 - Chen Noi Dung Van Ban"
    $frmVB.Properties.Item("Width").Value = 496
    $frmVB.Properties.Item("Height").Value = 376

    $d4 = $frmVB.Designer

    $lblVung4 = Add-FormControl $d4 "Forms.Label.1" "lblVungChon" 12 8 464 16 "" 9 $true
    $lblVung4.ForeColor = 0x993300

    # Row 1: Co chu + Can le
    Add-FormControl $d4 "Forms.Label.1" "lblCoChu" 12 32 48 16 "" 9 $false | Out-Null
    $cboCCVB = Add-FormControl $d4 "Forms.ComboBox.1" "cboCoChu" 62 29 50 20 "" 9 $false
    $cboCCVB.Style = 2

    Add-FormControl $d4 "Forms.Label.1" "lblCanLe" 126 32 44 16 "" 9 $false | Out-Null
    $cboCLVB = Add-FormControl $d4 "Forms.ComboBox.1" "cboCanLe" 172 29 148 20 "" 9 $false
    $cboCLVB.Style = 2

    # Style checkboxes (Dam, Nghieng, Gach chan)
    Add-FormControl $d4 "Forms.CheckBox.1" "chkDam"      330 30 56 18 "" 9 $true  | Out-Null
    Add-FormControl $d4 "Forms.CheckBox.1" "chkNghieng"  388 30 70 18 "" 9 $false | Out-Null

    # Row 2: Gach chan + Thut dau dong + Ke vien
    Add-FormControl $d4 "Forms.CheckBox.1" "chkGachChan"    12  56 96  18 "" 9 $false | Out-Null
    Add-FormControl $d4 "Forms.CheckBox.1" "chkThutDauDong" 116 56 175 18 "" 9 $false | Out-Null
    Add-FormControl $d4 "Forms.CheckBox.1" "chkCoVien"      300 56 175 18 "" 9 $false | Out-Null

    # Row 3: Multi-line TextBox
    Add-FormControl $d4 "Forms.Label.1" "lblNoiDung" 12 80 464 16 "" 9 $true | Out-Null
    $txtND = Add-FormControl $d4 "Forms.TextBox.1" "txtNoiDung" 12 98 464 170 "" 10 $false
    $txtND.MultiLine = $true
    $txtND.EnterKeyBehavior = $true
    $txtND.WordWrap = $true
    $txtND.ScrollBars = 2 # fmScrollBarsVertical

    # Row 4: Kieu chen
    Add-FormControl $d4 "Forms.Label.1"        "lblKieu"  12  276  58 16 "" 9 $false | Out-Null
    Add-FormControl $d4 "Forms.OptionButton.1" "optShape" 72  274 235 18 "" 9 $false | Out-Null
    Add-FormControl $d4 "Forms.OptionButton.1" "optCell"  312 274 165 18 "" 9 $false | Out-Null

    # Buttons (khong set Default=True de Enter xuong dong trong o nhap van ban)
    Add-FormControl $d4 "Forms.CommandButton.1" "btnXoaTrang" 12  304 115 28 "" 9 $false | Out-Null
    Add-FormControl $d4 "Forms.CommandButton.1" "btnChen"     256 304 130 28 "" 9 $true  | Out-Null
    $btnHuyVB = Add-FormControl $d4 "Forms.CommandButton.1" "btnHuy" 394 304 82 28 "" 9 $false
    $btnHuyVB.Cancel = $true

    $frmVBCode = Get-Content $FrmVanBanCode -Raw -Encoding UTF8
    $frmVB.CodeModule.AddFromString($frmVBCode)

    # Build UserForm FrmIn2Mat
    $frmIn = $wb.VBProject.VBComponents.Add(3) # 3 = vbext_ct_MSForm
    $frmIn.Name = "FrmIn2Mat"
    $frmIn.Properties.Item("Caption").Value = "Tien ich K3 - In 2 Mat & Chan / Le"
    $frmIn.Properties.Item("Width").Value = 456
    $frmIn.Properties.Item("Height").Value = 374

    $d5 = $frmIn.Designer

    # Top info: Sheet + Page count & Printer + Switch button
    $lblShIn = Add-FormControl $d5 "Forms.Label.1" "lblSheetInfo" 12 8 430 16 "" 9 $true
    $lblShIn.ForeColor = 0x993300

    Add-FormControl $d5 "Forms.Label.1" "lblMayIn" 12 30 330 16 "" 9 $false | Out-Null
    Add-FormControl $d5 "Forms.CommandButton.1" "btnDoiMayIn" 348 26 92 22 "" 8.5 $false | Out-Null

    # 1. Che do in
    Add-FormControl $d5 "Forms.Label.1" "lblCheDo" 12 56 200 16 "" 9 $true | Out-Null
    $optM0 = Add-FormControl $d5 "Forms.OptionButton.1" "opt2Mat" 18 75  420 18 "" 9 $false; $optM0.GroupName = "grpCheDo"
    $optM1 = Add-FormControl $d5 "Forms.OptionButton.1" "optLe"   18 96  220 18 "" 9 $false; $optM1.GroupName = "grpCheDo"
    $optM2 = Add-FormControl $d5 "Forms.OptionButton.1" "optChan" 244 96 196 18 "" 9 $false; $optM2.GroupName = "grpCheDo"

    # 2. Khoang trang & So ban
    Add-FormControl $d5 "Forms.Label.1" "lblPhamVi" 12 122 250 16 "" 9 $true | Out-Null
    Add-FormControl $d5 "Forms.Label.1"   "lblTuTrang"  18  144 54 16 "" 9 $false | Out-Null
    Add-FormControl $d5 "Forms.TextBox.1" "txtTuTrang"  74  141 52 20 "1" 9 $false | Out-Null
    Add-FormControl $d5 "Forms.Label.1"   "lblDenTrang" 144 144 60 16 "" 9 $false | Out-Null
    Add-FormControl $d5 "Forms.TextBox.1" "txtDenTrang" 206 141 52 20 "1" 9 $false | Out-Null
    Add-FormControl $d5 "Forms.Label.1"   "lblSoBan"    286 144 46 16 "" 9 $false | Out-Null
    Add-FormControl $d5 "Forms.TextBox.1" "txtSoBan"    336 141 48 20 "1" 9 $false | Out-Null

    # 3. Thu tu in mat chan
    Add-FormControl $d5 "Forms.Label.1" "lblThuTu" 12 170 250 16 "" 9 $true | Out-Null
    $optT0 = Add-FormControl $d5 "Forms.OptionButton.1" "optNguoc" 18 189 422 18 "" 9 $false; $optT0.GroupName = "grpThuTu"
    $optT1 = Add-FormControl $d5 "Forms.OptionButton.1" "optXuoi"  18 209 250 18 "" 9 $false; $optT1.GroupName = "grpThuTu"

    # Live Preview
    Add-FormControl $d5 "Forms.Label.1" "lblXemTruocTtl" 12 234 250 16 "" 9 $true | Out-Null
    $lblP1 = Add-FormControl $d5 "Forms.Label.1" "lblPreview1" 18 252 422 15 "" 8.5 $false
    $lblP1.ForeColor = 0x663300
    $lblP2 = Add-FormControl $d5 "Forms.Label.1" "lblPreview2" 18 268 422 15 "" 8.5 $false
    $lblP2.ForeColor = 0x663300
    $lblCB = Add-FormControl $d5 "Forms.Label.1" "lblCanhBao"  18 284 422 15 "" 8.5 $true
    $lblCB.ForeColor = 0x0000CC # red BGR

    # Buttons
    $btnIn = Add-FormControl $d5 "Forms.CommandButton.1" "btnInNgay" 214 304 134 28 "" 9 $true
    $btnIn.Default = $true
    $btnHIn = Add-FormControl $d5 "Forms.CommandButton.1" "btnHuy"   356 304  84 28 "" 9 $false
    $btnHIn.Cancel = $true

    $frmInCode = Get-Content $FrmIn2MatCode -Raw -Encoding UTF8
    $frmIn.CodeModule.AddFromString($frmInCode)

    if (Test-Path $OutXlam) { Remove-Item $OutXlam -Force }
    $wb.SaveAs($OutXlam, 55) # 55 = xlOpenXMLAddIn (.xlam)
    $wb.Close($false)
    Write-Output "STEP1_OK: Created $OutXlam (VBProject=TienIchK3, with 5 UserForms)"
} catch {
    Write-Output "STEP1_ERR (Line $($_.InvocationInfo.ScriptLineNumber)): $($_.Exception.Message)"
    if ($excel -ne $null) { try { $excel.Quit() } catch {} }
    exit 1
} finally {
    if ($excel -ne $null) {
        try { $excel.Quit() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($excel) | Out-Null
    }
}

# Step 2: Inject customUI/customUI14.xml and set dc:title in docProps/core.xml
Add-Type -AssemblyName System.IO.Compression.FileSystem
$tempDir = Join-Path $env:TEMP ("xlam_build_k3_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory -Path $tempDir | Out-Null

try {
    [System.IO.Compression.ZipFile]::ExtractToDirectory($OutXlam, $tempDir)

    $customUiDir = Join-Path $tempDir "customUI"
    if (-not (Test-Path $customUiDir)) { New-Item -ItemType Directory -Path $customUiDir | Out-Null }
    Copy-Item $XmlPath (Join-Path $customUiDir "customUI14.xml") -Force

    # Embed custom PNG icons (update_normal.png & update_badge.png) into customUI/images
    $iconsSrcDir = Join-Path $ProjectDir "icons"
    if (Test-Path $iconsSrcDir) {
        $imgDir = Join-Path $customUiDir "images"
        $uiRelsDir = Join-Path $customUiDir "_rels"
        New-Item -ItemType Directory -Force -Path $imgDir | Out-Null
        New-Item -ItemType Directory -Force -Path $uiRelsDir | Out-Null
        Copy-Item (Join-Path $iconsSrcDir "update_normal.png") (Join-Path $imgDir "update_normal.png") -Force
        Copy-Item (Join-Path $iconsSrcDir "update_badge.png")  (Join-Path $imgDir "update_badge.png")  -Force

        $uiRelsContent = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
            '<Relationship Id="iconUpdateNormal" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="images/update_normal.png"/>' +
            '<Relationship Id="iconUpdateBadge" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="images/update_badge.png"/>' +
            '</Relationships>'
        $utf8NoBomTmp = New-Object System.Text.UTF8Encoding($false)
        [System.IO.File]::WriteAllText((Join-Path $uiRelsDir "customUI14.xml.rels"), $uiRelsContent, $utf8NoBomTmp)

        # Ensure [Content_Types].xml declares png extension
        $ctPath = Join-Path $tempDir "[Content_Types].xml"
        [xml]$ctXml = [System.IO.File]::ReadAllText($ctPath, [System.Text.Encoding]::UTF8)
        $hasPng = $false
        foreach ($d in $ctXml.Types.Default) {
            if ($d.Extension -eq "png") { $hasPng = $true; break }
        }
        if (-not $hasPng) {
            $pngDef = $ctXml.CreateElement("Default", "http://schemas.openxmlformats.org/package/2006/content-types")
            $pngDef.SetAttribute("Extension", "png")
            $pngDef.SetAttribute("ContentType", "image/png")
            $ctXml.Types.AppendChild($pngDef) | Out-Null
            [System.IO.File]::WriteAllText($ctPath, $ctXml.OuterXml, $utf8NoBomTmp)
        }
    }

    $relsPath = Join-Path $tempDir "_rels\.rels"
    [xml]$relsXml = Get-Content $relsPath -Raw -Encoding UTF8
    $ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    $relType = "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility"

    $exists = $false
    foreach ($r in $relsXml.Relationships.Relationship) {
        if ($r.Type -eq $relType) { $exists = $true; break }
    }
    if (-not $exists) {
        $newRel = $relsXml.CreateElement("Relationship", $ns)
        $newRel.SetAttribute("Id", "rIdCustomUI14")
        $newRel.SetAttribute("Type", $relType)
        $newRel.SetAttribute("Target", "customUI/customUI14.xml")
        $relsXml.Relationships.AppendChild($newRel) | Out-Null
    }
    $utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($relsPath, $relsXml.OuterXml, $utf8NoBom)

    # Set Title = "Tiện ích K3" in docProps/core.xml so Excel Add-ins dialog shows "Tiện ích K3"
    $corePath = Join-Path $tempDir "docProps\core.xml"
    if (Test-Path $corePath) {
        [xml]$coreXml = Get-Content $corePath -Raw -Encoding UTF8
        $dcNs = "http://purl.org/dc/elements/1.1/"
        $titleNode = $coreXml.DocumentElement.SelectSingleNode("*[local-name()='title']")
        if ($null -eq $titleNode) {
            $titleNode = $coreXml.CreateElement("dc", "title", $dcNs)
            $coreXml.DocumentElement.AppendChild($titleNode) | Out-Null
        }
        $titleNode.InnerText = "Tiện ích K3"
        [System.IO.File]::WriteAllText($corePath, $coreXml.OuterXml, $utf8NoBom)
    }

    Remove-Item $OutXlam -Force
    [System.IO.Compression.ZipFile]::CreateFromDirectory($tempDir, $OutXlam)
    Write-Output "STEP2_OK: Injected Ribbon UI (Tiện ích K3) and Title into $OutXlam"
} finally {
    if (Test-Path $tempDir) { Remove-Item $tempDir -Recurse -Force }
}
