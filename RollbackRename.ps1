param (
    [Parameter(Mandatory = $true)]
    [string]$CsvPath
)

if (-not (Test-Path $CsvPath)) {
    Write-Host "[LOI] Khong tim thay file log: $CsvPath" -ForegroundColor Red
    Read-Host "Nhan Enter de thoat..."
    exit 1
}

$WorkDir = Split-Path -Parent $CsvPath
$CsvFileName = Split-Path -Leaf $CsvPath

try {
    $RecordsToRestore = @(Import-Csv -Path $CsvPath)
}
catch {
    Write-Host "[LOI] Khong doc duoc file CSV: $_" -ForegroundColor Red
    Read-Host "Nhan Enter de thoat..."
    exit 1
}

if ($RecordsToRestore.Count -eq 0 -or -not ($RecordsToRestore[0].PSObject.Properties | Where-Object { $_.Name -eq "OldName" })) {
    Write-Host "[LOI] File '$CsvFileName' khong phai nhat ky doi ten hop le!" -ForegroundColor Red
    Read-Host "Nhan Enter de thoat..."
    exit 1
}

Write-Host "==========================================================" -ForegroundColor DarkGray
Write-Host "FILE LOG : $CsvFileName" -ForegroundColor Cyan
Write-Host "THU MUC  : $WorkDir" -ForegroundColor Cyan
Write-Host "SO LUONG : $($RecordsToRestore.Count) file se duoc tra ve ten goc" -ForegroundColor Cyan
Write-Host "==========================================================" -ForegroundColor DarkGray

$PreviewCount = [Math]::Min(5, $RecordsToRestore.Count)
for ($p = 0; $p -lt $PreviewCount; $p++) {
    Write-Host "  $($RecordsToRestore[$p].NewName)  -->  $($RecordsToRestore[$p].OldName)" -ForegroundColor Gray
}

$Confirm = Read-Host "`nXac nhan hoan tac $($RecordsToRestore.Count) file ve ten goc? (Y/N)"
if ($Confirm.Trim().ToUpper() -ne "Y") {
    Write-Host "Da huy thao tac khoi phuc." -ForegroundColor Yellow
    exit 0
}

[array]::Reverse($RecordsToRestore)

$RestoredCount = 0
$MissingCount = 0
$ErrorCount = 0

foreach ($Rec in $RecordsToRestore) {
    $CurrentPath = Join-Path $WorkDir $Rec.NewName
    $OriginalPath = Join-Path $WorkDir $Rec.OldName

    if (-not (Test-Path $CurrentPath)) {
        Write-Host "[BO QUA] Khong tim thay file: $($Rec.NewName)" -ForegroundColor DarkYellow
        $MissingCount++
        continue
    }

    if ((Test-Path $OriginalPath) -and ($CurrentPath -ne $OriginalPath)) {
        Write-Host "[CANH BAO] Ten goc da ton tai, bo qua: $($Rec.OldName)" -ForegroundColor Yellow
        $ErrorCount++
        continue
    }

    try {
        Rename-Item -Path $CurrentPath -NewName $Rec.OldName -ErrorAction Stop
        Write-Host "[OK] $($Rec.NewName)  -->  $($Rec.OldName)" -ForegroundColor Green
        $RestoredCount++
    }
    catch {
        Write-Host "[LOI] Khong the khoi phuc '$($Rec.NewName)': $($_.Exception.Message)" -ForegroundColor Red
        $ErrorCount++
    }
}

if ($RestoredCount -gt 0 -and $CsvFileName -notlike "*_RESTORED.csv") {
    $MarkedName = $CsvFileName -replace '\.csv$', '_RESTORED.csv'
    Rename-Item -Path $CsvPath -NewName $MarkedName -ErrorAction SilentlyContinue
}

Write-Host "==========================================================" -ForegroundColor DarkGray
Write-Host "Hoan tat! Thanh cong: $RestoredCount | Khong tim thay: $MissingCount | Loi: $ErrorCount" -ForegroundColor Cyan
Read-Host "Nhan Enter de dong cua so..."