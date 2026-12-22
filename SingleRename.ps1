<#
.SYNOPSIS
    Đổi tên 1 file đơn lẻ qua Submenu chuột phải.
    Thứ tự nhập:
      1. tenVB  (Trống -> lấy tên file hiện thời, đã bóc tiền tố cũ)
      2. soVB   (Bắt buộc - không được trống)
      3. ngayVB (Trống -> lấy ngày hiện tại ddMMyyyy)
      4. dvphVB (Bắt buộc - không được trống)
    Định dạng kết quả: <LoaiVB>_<dvphVB>_<soVB>_<ddMMyyyy>_<TenVBTiengVietKhongDau>.<ext>
#>

param (
    [Parameter(Mandatory = $true)]
    [string]$FilePath,

    [Parameter(Mandatory = $true)]
    [string]$DocType
)

try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

function ConvertTo-PascalCaseNoAccent {
    param ([string]$InputString)

    if ([string]::IsNullOrEmpty($InputString) -or $InputString.Trim() -eq "") { return "" }

    $Str = $InputString -replace 'đ', 'd' -replace 'Đ', 'D'

    $Normalized = $Str.Normalize([System.Text.NormalizationForm]::FormD)
    $Sb = New-Object System.Text.StringBuilder
    foreach ($Char in $Normalized.ToCharArray()) {
        $Category = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($Char)
        if ($Category -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$Sb.Append($Char)
        }
    }
    $NoAccent = $Sb.ToString().Normalize([System.Text.NormalizationForm]::FormC)
    $CleanStr = $NoAccent -replace '[^a-zA-Z0-9\s]', ' '

    $Words = $CleanStr -split '\s+' | Where-Object { $_ -ne "" }
    $PascalWords = @()
    foreach ($Word in $Words) {
        if ($Word.Length -gt 1) {
            $PascalWords += ($Word.Substring(0, 1).ToUpper() + $Word.Substring(1))
        }
        else {
            $PascalWords += $Word.ToUpper()
        }
    }

    return ($PascalWords -join "")
}

function Sanitize-DocNumber {
    param ([string]$RawNumber)

    if ([string]::IsNullOrEmpty($RawNumber) -or $RawNumber.Trim() -eq "") { return "" }

    $Str = $RawNumber.Trim() -replace 'đ', 'd' -replace 'Đ', 'D'
    $Normalized = $Str.Normalize([System.Text.NormalizationForm]::FormD)
    $Sb = New-Object System.Text.StringBuilder
    foreach ($Char in $Normalized.ToCharArray()) {
        $Category = [System.Globalization.CharUnicodeInfo]::GetUnicodeCategory($Char)
        if ($Category -ne [System.Globalization.UnicodeCategory]::NonSpacingMark) {
            [void]$Sb.Append($Char)
        }
    }
    $NoAccent = $Sb.ToString().Normalize([System.Text.NormalizationForm]::FormC)
    $CleanNum = $NoAccent -replace '[/\\:*?"<>|\s]+', ''
    return $CleanNum
}

# Bóc tách phần tiền tố loại VB cũ ở đầu tên file (nếu có) để tránh lặp khi lấy tên file hiện thời
function Strip-ExistingDocPrefix {
    param (
        [string]$BaseName,
        [string[]]$KnownDocTypes
    )

    if (-not $KnownDocTypes -or $KnownDocTypes.Count -eq 0) { return $BaseName }

    $EscapedTypes = @()
    foreach ($dt in ($KnownDocTypes | Sort-Object { $_.Length } -Descending)) {
        if (-not [string]::IsNullOrEmpty($dt)) {
            $EscapedTypes += [Regex]::Escape($dt.Trim())
        }
    }
    if ($EscapedTypes.Count -eq 0) { return $BaseName }

    $TypesPattern = $EscapedTypes -join "|"

    # Khớp chuẩn cũ có ngày 8 chữ số (VD: CV_CucA06_123_01122026_TenFile hoặc CV_01122026_TenFile)
    if ($BaseName -match "^(?:$TypesPattern)_(?:[^_]+_){0,2}\d{8}_(.+)$") {
        return $Matches[1]
    }

    # Khớp loại VB ở đầu (VD: CV_TenFile hoặc BC - TenFile)
    if ($BaseName -match "^(?:$TypesPattern)[_\-\s]+(.+)$") {
        return $Matches[1]
    }

    return $BaseName
}

if (-not (Test-Path $FilePath)) {
    Write-Host "[LOI] Khong tim thay file: $FilePath" -ForegroundColor Red
    Read-Host "Nhan Enter de thoat..."
    exit 1
}

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$MaxFileNameLength = 150
$Separator = "_"
$KnownDocTypes = @("CV", "KH", "BC", "CTr", "TB", "QD", "TTr")

$ConfigPath = Join-Path $ScriptDir "config.psd1"
if (Test-Path $ConfigPath) {
    try {
        $Cfg = Invoke-Expression ([System.IO.File]::ReadAllText($ConfigPath, [System.Text.Encoding]::UTF8))
        if ($Cfg.MaxFileNameLength) { $MaxFileNameLength = [int]$Cfg.MaxFileNameLength }
        if ($null -ne $Cfg.Separator) { $Separator = [string]$Cfg.Separator }
        if ($Cfg.DocTypes) { $KnownDocTypes = @($Cfg.DocTypes) }
    }
    catch {}
}

$FileItem = Get-Item $FilePath
$WorkDir  = $FileItem.DirectoryName
$Ext      = $FileItem.Extension
$TodayStr = Get-Date -Format "ddMMyyyy"

# Chuẩn bị sẵn tên mặc định (bóc tiền tố cũ nếu có)
$DefaultCoreName = Strip-ExistingDocPrefix -BaseName $FileItem.BaseName -KnownDocTypes $KnownDocTypes
$DefaultFormattedTitle = ConvertTo-PascalCaseNoAccent -InputString $DefaultCoreName
if ($DefaultFormattedTitle -eq "") { $DefaultFormattedTitle = "VanBan" }

Write-Host "==========================================================" -ForegroundColor DarkGray
$SafeDisplayName = ConvertTo-PascalCaseNoAccent -InputString $FileItem.BaseName
Write-Host "File hien tai : ${SafeDisplayName}$($FileItem.Extension)" -ForegroundColor Cyan
Write-Host "Loai van ban  : $DocType" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor DarkGray

# 1. Nhập Tên văn bản (tenVB - trống thì lấy tên file hiện thời)
$TitleInput = Read-Host "1. Ten van ban (Enter = giu ten hien thoi [$DefaultFormattedTitle])"
if ([string]::IsNullOrEmpty($TitleInput) -or $TitleInput.Trim() -eq "") {
    $FormattedTitle = $DefaultFormattedTitle
}
else {
    $FormattedTitle = ConvertTo-PascalCaseNoAccent -InputString $TitleInput
    if ($FormattedTitle -eq "") {
        Write-Host "[CANH BAO] Ten nhap vao khong co ky tu hop le, su dung ten hien thoi." -ForegroundColor Yellow
        $FormattedTitle = $DefaultFormattedTitle
    }
}

# 2. Nhập Số văn bản (soVB - KHÔNG ĐƯỢC TRỐNG)
$CleanDocNum = ""
while ($true) {
    $DocNumInput = Read-Host "2. So van ban (Bat buoc)"
    $CleanDocNum = Sanitize-DocNumber -RawNumber $DocNumInput
    if ($CleanDocNum -ne "") {
        break
    }
    Write-Host "   [!] So van ban khong duoc de trong. Vui long nhap lai!" -ForegroundColor Yellow
}

# 3. Nhập Ngày văn bản (ngayVB - trống lấy ngày hiện thời ddMMyyyy)
$DocDate = ""
while ($true) {
    $DateInput = Read-Host "3. Ngay van ban ddMMyyyy (Enter = hom nay [$TodayStr])"
    if ([string]::IsNullOrEmpty($DateInput) -or $DateInput.Trim() -eq "") {
        $DocDate = $TodayStr
        break
    }
    $DigitsOnly = $DateInput.Trim() -replace '[^0-9]', ''
    if ($DigitsOnly.Length -eq 8) {
        $DocDate = $DigitsOnly
        break
    }
    Write-Host "   [!] Dinh dang ngay khong hop le! Can du 8 chu so ddMMyyyy (VD: 01122026)." -ForegroundColor Yellow
}

# 4. Nhập Đơn vị phát hành văn bản (dvphVB - KHÔNG ĐƯỢC TRỐNG)
$CleanIssuer = ""
while ($true) {
    $IssuerInput = Read-Host "4. Don vi phat hanh (Bat buoc)"
    $CleanIssuer = ConvertTo-PascalCaseNoAccent -InputString $IssuerInput
    if ($CleanIssuer -ne "") {
        break
    }
    Write-Host "   [!] Don vi phat hanh khong duoc de trong. Vui long nhap lai!" -ForegroundColor Yellow
}

# Ghép theo đúng định dạng: <LoaiVB>_<dvphVB>_<soVB>_<ddMMyyyy>_<TenVBTiengVietKhongDau>
$NameParts = @($DocType, $CleanIssuer, $CleanDocNum, $DocDate, $FormattedTitle)
$BaseNewName = $NameParts -join $Separator

$PrefixParts = @($DocType, $CleanIssuer, $CleanDocNum, $DocDate)
$PrefixLength = ($PrefixParts -join $Separator).Length + $Separator.Length

$SafePathLimit = 250 - $WorkDir.Length - $Ext.Length
$EffectiveMaxLen = [Math]::Min($MaxFileNameLength, $SafePathLimit)

if ($BaseNewName.Length -gt $EffectiveMaxLen -and $EffectiveMaxLen -gt $PrefixLength) {
    $BaseNewName = $BaseNewName.Substring(0, $EffectiveMaxLen)
    if ($Separator -ne "") {
        $BaseNewName = $BaseNewName.TrimEnd($Separator.ToCharArray())
    }
}

# Luôn thực hiện đổi tên (thêm _1, _2 nếu tên đích đã tồn tại)
$CandidateName = "$BaseNewName$Ext"
$CandidatePath = Join-Path $WorkDir $CandidateName
$Counter = 1

while (Test-Path $CandidatePath) {
    $CandidateName = "${BaseNewName}_${Counter}${Ext}"
    $CandidatePath = Join-Path $WorkDir $CandidateName
    $Counter++
}

try {
    Rename-Item -Path $FileItem.FullName -NewName $CandidateName -ErrorAction Stop
    Write-Host "`n[OK] Da doi ten thanh cong:" -ForegroundColor Green
    Write-Host "     $CandidateName" -ForegroundColor White
    Start-Sleep -Seconds 2
}
catch {
    Write-Host "[LOI] Khong the doi ten file: $($_.Exception.Message)" -ForegroundColor Red
    Read-Host "Nhan Enter de thoat..."
}