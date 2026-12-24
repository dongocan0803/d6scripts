$ScriptDir        = Split-Path -Parent $MyInvocation.MyCommand.Path
$ConfigPath       = Join-Path $ScriptDir "config.psd1"
$BatchScriptPath  = (Join-Path $ScriptDir "BatchRename.ps1") -replace '\\', '\\'
$RollbackScript   = (Join-Path $ScriptDir "RollbackRename.ps1") -replace '\\', '\\'
$SingleScriptPath = (Join-Path $ScriptDir "SingleRename.ps1") -replace '\\', '\\'
$WordScriptPath   = (Join-Path $ScriptDir "WordToExcel.ps1") -replace '\\', '\\'
$TempRegPath      = Join-Path $ScriptDir "InstallAllMenus_Win7.reg"

# Dùng đường dẫn đầy đủ của PowerShell (thoát ký tự \ thành \\ cho chuẩn file .reg)
$PsExe = "$env:WINDIR\System32\WindowsPowerShell\v1.0\powershell.exe" -replace '\\', '\\'

if (-not (Test-Path $ConfigPath)) {
    Write-Host "[LOI] Khong tim thay config.psd1 tai: $ConfigPath" -ForegroundColor Red
    Read-Host "Nhan Enter de thoat..."
    exit 1
}

$Config = Invoke-Expression ([System.IO.File]::ReadAllText($ConfigPath, [System.Text.Encoding]::UTF8))
$DocTypes = $Config.DocTypes

$RegLines = @(
    "Windows Registry Editor Version 5.00",
    "",
    "; 1. MENU DOI TEN HANG LOAT CHO FILE EXCEL",
    "[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.xlsx\shell\BatchRenameExcel]",
    "@=`"Đổi tên hàng loạt`"",
    "`"Icon`"=`"$PsExe,0`"",
    "[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.xlsx\shell\BatchRenameExcel\command]",
    "@=`"\`"$PsExe\`" -NoExit -NoProfile -ExecutionPolicy Bypass -File \`"$BatchScriptPath\`" -ExcelPath \`"%1\`"`"",
    "",
    "[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.xls\shell\BatchRenameExcel]",
    "@=`"Đổi tên hàng loạt`"",
    "`"Icon`"=`"$PsExe,0`"",
    "[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.xls\shell\BatchRenameExcel\command]",
    "@=`"\`"$PsExe\`" -NoExit -NoProfile -ExecutionPolicy Bypass -File \`"$BatchScriptPath\`" -ExcelPath \`"%1\`"`"",
    "",
    "[HKEY_CURRENT_USER\Software\Classes\Excel.Sheet.12\shell\BatchRenameExcel]",
    "@=`"Đổi tên hàng loạt`"",
    "`"Icon`"=`"$PsExe,0`"",
    "[HKEY_CURRENT_USER\Software\Classes\Excel.Sheet.12\shell\BatchRenameExcel\command]",
    "@=`"\`"$PsExe\`" -NoExit -NoProfile -ExecutionPolicy Bypass -File \`"$BatchScriptPath\`" -ExcelPath \`"%1\`"`"",
    "",
    "[HKEY_CURRENT_USER\Software\Classes\Excel.Sheet.8\shell\BatchRenameExcel]",
    "@=`"Đổi tên hàng loạt`"",
    "`"Icon`"=`"$PsExe,0`"",
    "[HKEY_CURRENT_USER\Software\Classes\Excel.Sheet.8\shell\BatchRenameExcel\command]",
    "@=`"\`"$PsExe\`" -NoExit -NoProfile -ExecutionPolicy Bypass -File \`"$BatchScriptPath\`" -ExcelPath \`"%1\`"`"",
    "",
    "; 2. MENU ROLLBACK CHO FILE RENAME_LOG_*.CSV (ICON CHUAN WIN 7)",
    "[HKEY_CURRENT_USER\Software\Classes\*\shell\BatchRenameRollback]",
    "@=`"Hoàn tác đổi tên (Rollback)`"",
    "`"Icon`"=`"shell32.dll,-238`"",
    "`"AppliesTo`"=`"System.FileName:\`"rename_log_*.csv\`"`"",
    "[HKEY_CURRENT_USER\Software\Classes\*\shell\BatchRenameRollback\command]",
    "@=`"\`"$PsExe\`" -NoExit -NoProfile -ExecutionPolicy Bypass -File \`"$RollbackScript\`" -CsvPath \`"%1\`"`"",
    "",
    "; 3. MENU CHUYEN BANG WORD SANG EXCEL",
    "[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.docx\shell\WordTableToExcel]",
    "@=`"Chuyển bảng sang Excel`"",
    "`"Icon`"=`"$PsExe,0`"",
    "[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.docx\shell\WordTableToExcel\command]",
    "@=`"\`"$PsExe\`" -NoProfile -ExecutionPolicy Bypass -File \`"$WordScriptPath\`" -WordPath \`"%1\`"`"",
    "",
    "[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.docm\shell\WordTableToExcel]",
    "@=`"Chuyển bảng sang Excel`"",
    "`"Icon`"=`"$PsExe,0`"",
    "[HKEY_CURRENT_USER\Software\Classes\SystemFileAssociations\.docm\shell\WordTableToExcel\command]",
    "@=`"\`"$PsExe\`" -NoProfile -ExecutionPolicy Bypass -File \`"$WordScriptPath\`" -WordPath \`"%1\`"`"",
    "",
    "; 4. SUBMENU DOI TEN 1 FILE VAN BAN",
    "[-HKEY_CURRENT_USER\Software\Classes\*\shell\SingleDocRename]",
    "[HKEY_CURRENT_USER\Software\Classes\*\shell\SingleDocRename]",
    "`"MUIVerb`"=`"Đổi tên văn bản`"",
    "`"Icon`"=`"$PsExe,0`"",
    "`"SubCommands`"=`"`"",
    "[HKEY_CURRENT_USER\Software\Classes\*\shell\SingleDocRename\shell]"
)

for ($i = 0; $i -lt $DocTypes.Count; $i++) {
    $Type = $DocTypes[$i].Trim()
    if ([string]::IsNullOrEmpty($Type)) { continue }

    $KeyName = "{0:D2}_{1}" -f ($i + 1), $Type
    $RegLines += ""
    $RegLines += "[HKEY_CURRENT_USER\Software\Classes\*\shell\SingleDocRename\shell\$KeyName]"
    $RegLines += "@=`"$Type`""
    $RegLines += "`"Icon`"=`"shell32.dll,1`""
    $RegLines += "[HKEY_CURRENT_USER\Software\Classes\*\shell\SingleDocRename\shell\$KeyName\command]"
    $RegLines += "@=`"\`"$PsExe\`" -NoProfile -ExecutionPolicy Bypass -File \`"$SingleScriptPath\`" -FilePath \`"%1\`" -DocType \`"$Type\`"`""
}

$Sw = New-Object System.IO.StreamWriter($TempRegPath, $false, [System.Text.Encoding]::Unicode)
$Sw.Write(($RegLines -join "`r`n"))
$Sw.Close()

$Process = Start-Process -FilePath "reg.exe" -ArgumentList "import `"$TempRegPath`"" -Wait -NoNewWindow -PassThru
if ($Process.ExitCode -eq 0) {
    Write-Host "[OK] Da cai dat toan bo menu cho Windows 7 thanh cong!" -ForegroundColor Green
}
else {
    Write-Host "[CANH BAO] Hay nhap dup thu cong file: $TempRegPath" -ForegroundColor Yellow
}

Read-Host "Nhan Enter de dong cua so..."