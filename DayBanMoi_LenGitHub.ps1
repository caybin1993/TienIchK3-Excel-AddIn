param(
    [Parameter(Mandatory=$true)]
    [string]$NewVersion,
    [string]$Notes = "Cập nhật cải tiến và sửa lỗi."
)

$ErrorActionPreference = "Stop"
$projDir = "C:\Users\caybi\.gemini\antigravity\scratch\TienIchK3_AddIn"
$today   = Get-Date -Format "dd/MM/yyyy"
$utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# 1. Cap nhat K3_CURRENT_VERSION & K3_VERSION_DATE trong AddIn_CapNhat.bas
$capNhatPath = Join-Path $projDir "AddIn_CapNhat.bas"
$basTxt = [System.IO.File]::ReadAllText($capNhatPath, [System.Text.Encoding]::UTF8)
$basTxt = [regex]::Replace($basTxt, 'Public Const K3_CURRENT_VERSION As String = "[^"]+"', "Public Const K3_CURRENT_VERSION As String = `"$NewVersion`"")
$basTxt = [regex]::Replace($basTxt, 'Public Const K3_VERSION_DATE As String = "[^"]+"', "Public Const K3_VERSION_DATE As String = `"$today`"")
[System.IO.File]::WriteAllText($capNhatPath, $basTxt, $utf8NoBom)

# 2. Dong goi lai TienIchK3.xlam va cai vao may nay
& (Join-Path $projDir "Build_TienIchK3_AddIn.ps1")
if ($LASTEXITCODE -ne 0) { throw "Build TienIchK3.xlam that bai!" }
Copy-Item (Join-Path $projDir "TienIchK3.xlam") "$env:APPDATA\Microsoft\AddIns\TienIchK3.xlam" -Force

# 3. Cap nhat version.json
$escapedNotes = $Notes.Replace("\", "\\").Replace('"', '\"')
$jsonObj = @"
{
  "version": "$NewVersion",
  "date": "$today",
  "notes": "$escapedNotes",
  "download_url": "https://raw.githubusercontent.com/caybin1993/TienIchK3-Excel-AddIn/main/TienIchK3.xlam"
}
"@
[System.IO.File]::WriteAllText((Join-Path $projDir "version.json"), $jsonObj, $utf8NoBom)

# 4. Commit & Push len GitHub
Push-Location $projDir
try {
    git add -A
    git commit -m "Release v$NewVersion - $Notes"
    git push -u origin main
    Write-Output "PUBLISHED_OK: Da day Tien ich K3 v$NewVersion len GitHub!"
} finally {
    Pop-Location
}
