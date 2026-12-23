<#
.SYNOPSIS
    Đổi tên file hàng loạt theo bảng mục lục Excel (pageNumber = STT).
    Tương thích đa nền tảng Windows 7 (PS 2.0 / .NET 3.5) đến Windows 10/11 (PS 5.1+ / .NET 4.5+) không cần cài Microsoft Office:
    - Tự động dùng OpenXML (System.IO.Compression) cho .xlsx/.xlsm nếu máy có .NET 4.5+.
    - Tự động chuyển sang Windows OLEDB (ACE / Jet 32-bit) cho file .xls đời cũ hoặc Win 7 gốc (.NET 3.5).
#>

param (
    [Parameter(Mandatory = $true)]
    [string]$ExcelPath
)

# Thiết lập UTF-8 cho Console (bọc try/catch để không lỗi trên một số môi trường PS 2.0)
# try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

# Xác định thư mục chứa script tương thích cả PowerShell 2.0 và 5.1+
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$LogDir = Join-Path $ScriptDir "Logs"
if (-not (Test-Path $LogDir)) {
    New-Item -ItemType Directory -Path $LogDir -Force | Out-Null
}

$Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$ExcelBaseName = if (Test-Path $ExcelPath) { [System.IO.Path]::GetFileNameWithoutExtension($ExcelPath) } else { "Unknown" }

$Script:LogFilePath = Join-Path $LogDir "BatchRename_${ExcelBaseName}_${Timestamp}.log"
$Script:EnableDebugLog = $true

function Write-Log {
    param (
        [string]$Message,
        [string]$Level = "INFO"
    )

    $TimeStr = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $LogLine = "[$TimeStr] [$Level] $Message"

    $Color = "Cyan"
    switch ($Level) {
        "OK"    { $Color = "Green" }
        "WARN"  { $Color = "Yellow" }
        "SKIP"  { $Color = "DarkYellow" }
        "ERROR" { $Color = "Red" }
    }
    Write-Host $LogLine -ForegroundColor $Color

    if ($Script:EnableDebugLog -and $Script:LogFilePath) {
        try {
            $Sw = New-Object System.IO.StreamWriter($Script:LogFilePath, $true, [System.Text.Encoding]::UTF8)
            $Sw.WriteLine($LogLine)
            $Sw.Close()
        }
        catch {}
    }
}

function Convert-ExcelColumnToNumber {
    param ([string]$ColumnLetter)

    if ([string]::IsNullOrEmpty($ColumnLetter)) { return 0 }
    $Col = $ColumnLetter.Trim().ToUpper()

    if ($Col -notmatch '^[A-Z]+$') {
        throw "Nhan cot '$ColumnLetter' khong hop le! Chi chap nhan chu cai A-Z (VD: A, B, AA)."
    }

    $Sum = 0
    foreach ($Char in $Col.ToCharArray()) {
        $Sum = ($Sum * 26) + ([int][char]$Char - [int][char]'A' + 1)
    }
    return $Sum
}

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

# Tách phần số trong số công văn (VD: "125/CV-A06" -> "125", "Số: 05/2026/QĐ-BCA" -> "05").
# Bỏ qua chữ số dính liền sau chữ cái (VD: "A06"). Trả về "" nếu không có phần số.
function Get-DocNumberDigits {
    param ([string]$InputString)

    if ([string]::IsNullOrEmpty($InputString)) { return "" }

    $Str = $InputString.Normalize([System.Text.NormalizationForm]::FormC) -replace '^\s*(số|so)', ''
    return [regex]::Match($Str, '(?<![\p{L}0-9])[0-9]+').Value
}

# ==============================================================================
# BỘ ĐỌC 1: OPENXML (.XLSX / .XLSM) - DÙNG TRÊN WIN 10/11 (.NET 4.5+) KHÔNG CẦN EXCEL
# ==============================================================================
function Read-XlsxOpenXml {
    param (
        [string]$FilePath,
        [int]$TargetSheetIndex
    )

    Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop

    $FileStream = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $Zip = New-Object System.IO.Compression.ZipArchive($FileStream, [System.IO.Compression.ZipArchiveMode]::Read)

    try {
        $SharedStrings = @()
        $SharedStringsEntry = $Zip.GetEntry("xl/sharedStrings.xml")
        if ($null -ne $SharedStringsEntry) {
            $Reader = New-Object System.IO.StreamReader($SharedStringsEntry.Open(), [System.Text.Encoding]::UTF8)
            [xml]$SsXml = $Reader.ReadToEnd()
            $Reader.Close()

            foreach ($si in $SsXml.sst.si) {
                if ($null -ne $si.t) {
                    if ($si.t -is [string]) {
                        $SharedStrings += $si.t
                    }
                    elseif ($null -ne $si.t.'#text') {
                        $SharedStrings += $si.t.'#text'
                    }
                    else {
                        $SharedStrings += ""
                    }
                }
                elseif ($null -ne $si.r) {
                    $RichParts = @()
                    foreach ($rItem in $si.r) {
                        if ($rItem.t -is [string]) { $RichParts += $rItem.t }
                        elseif ($null -ne $rItem.t.'#text') { $RichParts += $rItem.t.'#text' }
                    }
                    $SharedStrings += ($RichParts -join "")
                }
                else {
                    $SharedStrings += ""
                }
            }
        }

        $WbEntry = $Zip.GetEntry("xl/workbook.xml")
        if ($null -eq $WbEntry) { throw "Cau truc file .xlsx khong hop le (thieu xl/workbook.xml)." }
        $WbReader = New-Object System.IO.StreamReader($WbEntry.Open(), [System.Text.Encoding]::UTF8)
        [xml]$WbXml = $WbReader.ReadToEnd()
        $WbReader.Close()

        $SheetsList = @($WbXml.workbook.sheets.sheet)
        if ($TargetSheetIndex -lt 1 -or $TargetSheetIndex -gt $SheetsList.Count) {
            throw "SheetIndex ($TargetSheetIndex) nam ngoai pham vi (File chi co $($SheetsList.Count) sheet)."
        }

        $TargetSheetNode = $SheetsList[$TargetSheetIndex - 1]
        $SheetName = $TargetSheetNode.name
        $RelId = $TargetSheetNode.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")

        $RelsEntry = $Zip.GetEntry("xl/_rels/workbook.xml.rels")
        $RelsReader = New-Object System.IO.StreamReader($RelsEntry.Open(), [System.Text.Encoding]::UTF8)
        [xml]$RelsXml = $RelsReader.ReadToEnd()
        $RelsReader.Close()

        $RelNode = $RelsXml.Relationships.Relationship | Where-Object { $_.Id -eq $RelId } | Select-Object -First 1
        $TargetPath = $RelNode.Target.TrimStart('/')
        if (-not $TargetPath.StartsWith("xl/")) { $TargetPath = "xl/$TargetPath" }

        $SheetEntry = $Zip.GetEntry($TargetPath)
        if ($null -eq $SheetEntry) { throw "Khong tim thay du lieu sheet tai '$TargetPath'." }

        $SheetReader = New-Object System.IO.StreamReader($SheetEntry.Open(), [System.Text.Encoding]::UTF8)
        [xml]$SheetXml = $SheetReader.ReadToEnd()
        $SheetReader.Close()

        $RowsData = @{}
        $XmlRows = @($SheetXml.worksheet.sheetData.row)

        foreach ($rowNode in $XmlRows) {
            $RowNum = [int]$rowNode.r
            $CellMap = @{}

            foreach ($cNode in $rowNode.c) {
                if ($cNode.r -match '^([A-Z]+)\d+$') {
                    $ColIdx = Convert-ExcelColumnToNumber -ColumnLetter $Matches[1]
                    $CellType = $cNode.t
                    $Val = ""

                    if ($CellType -eq "s") {
                        $SsIdx = [int]$cNode.v
                        if ($SsIdx -ge 0 -and $SsIdx -lt $SharedStrings.Count) { $Val = $SharedStrings[$SsIdx] }
                    }
                    elseif ($CellType -eq "inlineStr") {
                        if ($null -ne $cNode.is.t) {
                            $Val = if ($cNode.is.t -is [string]) { $cNode.is.t } else { $cNode.is.t.'#text' }
                        }
                        elseif ($null -ne $cNode.is.r) {
                            $InlineParts = @()
                            foreach ($rItem in $cNode.is.r) {
                                if ($rItem.t -is [string]) { $InlineParts += $rItem.t }
                                elseif ($null -ne $rItem.t.'#text') { $InlineParts += $rItem.t.'#text' }
                            }
                            $Val = $InlineParts -join ""
                        }
                    }
                    else {
                        $Val = [string]$cNode.v
                    }

                    $CellMap[$ColIdx] = if ($null -ne $Val) { $Val.Trim() } else { "" }
                }
            }
            $RowsData[$RowNum] = $CellMap
        }

        return @{ SheetName = $SheetName; Rows = $RowsData }
    }
    finally {
        if ($Zip) { $Zip.Dispose() }
        if ($FileStream) { $FileStream.Dispose() }
    }
}

# ==============================================================================
# BỘ ĐỌC 2: WINDOWS OLEDB (.XLS ĐỜI CŨ & WIN 7 .NET 3.5) - TỰ CHUYỂN 32-BIT NẾU CẦN
# ==============================================================================
function Read-ExcelOleDb {
    param (
        [string]$FilePath,
        [int]$TargetSheetIndex,
        [string]$SelfScriptPath
    )

    $Ext = [System.IO.Path]::GetExtension($FilePath).ToLower()
    $ExtProp = if ($Ext -eq ".xls") { "Excel 8.0;HDR=NO;IMEX=1" } else { "Excel 12.0 Xml;HDR=NO;IMEX=1" }
    $Providers = @("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0", "Microsoft.Jet.OLEDB.4.0")

    $Conn = $null
    $UsedProvider = ""

    foreach ($Prov in $Providers) {
        if ($Prov -eq "Microsoft.Jet.OLEDB.4.0" -and $Ext -ne ".xls") { continue }
        try {
            $ConnStr = "Provider=$Prov;Data Source=`"$FilePath`";Extended Properties=`"$ExtProp`";"
            $TestConn = New-Object System.Data.OleDb.OleDbConnection($ConnStr)
            $TestConn.Open()
            $Conn = $TestConn
            $UsedProvider = $Prov
            break
        }
        catch {
            if ($TestConn) { $TestConn.Dispose() }
        }
    }

    # Nếu tiến trình 64-bit không thấy driver 64-bit, tự gọi lại qua PowerShell 32-bit (luôn có sẵn Jet 4.0)
    if ($null -eq $Conn -and [IntPtr]::Size -eq 8) {
        $Ps32 = "$env:WINDIR\SysWOW64\WindowsPowerShell\v1.0\powershell.exe"
        if (Test-Path $Ps32) {
            Write-Log -Level "INFO" -Message "Dang chuyen sang PowerShell 32-bit de su dung driver Windows OLEDB co san..."
            & $Ps32 -NoProfile -ExecutionPolicy Bypass -File $SelfScriptPath -ExcelPath $FilePath
            exit $LASTEXITCODE
        }
    }

    if ($null -eq $Conn) {
        throw "Khong doc duoc file '$Ext'. Vui long luu file muc luc sang .xls (Excel 97-2003) hoac cai 'Microsoft Access Database Engine Redistributable'."
    }

    try {
        Write-Log -Level "INFO" -Message "Ket noi Excel qua OLEDB Provider: $UsedProvider"
        $Schema = $Conn.GetOleDbSchemaTable([System.Data.OleDb.OleDbSchemaGuid]::Tables, $null)
        $Sheets = @()
        foreach ($Row in $Schema.Rows) {
            $TName = [string]$Row["TABLE_NAME"]
            if ($TName -match '\$$') { $Sheets += $TName }
        }

        if ($TargetSheetIndex -lt 1 -or $TargetSheetIndex -gt $Sheets.Count) {
            throw "SheetIndex ($TargetSheetIndex) vuot qua so sheet hien co ($($Sheets.Count))."
        }

        $TargetSheet = $Sheets[$TargetSheetIndex - 1]
        $Cmd = $Conn.CreateCommand()
        $Cmd.CommandText = "SELECT * FROM [$TargetSheet]"
        $Adapter = New-Object System.Data.OleDb.OleDbDataAdapter($Cmd)
        $Table = New-Object System.Data.DataTable
        [void]$Adapter.Fill($Table)

        $RowsData = @{}
        for ($r = 0; $r -lt $Table.Rows.Count; $r++) {
            $RowNum = $r + 1
            $CellMap = @{}
            for ($c = 0; $c -lt $Table.Columns.Count; $c++) {
                $ColIdx = $c + 1
                $ValObj = $Table.Rows[$r][$c]
                $Val = if ($null -ne $ValObj -and $ValObj -ne [DBNull]::Value) { [string]$ValObj } else { "" }
                $CellMap[$ColIdx] = $Val.Trim()
            }
            $RowsData[$RowNum] = $CellMap
        }

        return @{ SheetName = $TargetSheet.TrimEnd('$'); Rows = $RowsData }
    }
    finally {
        if ($Conn) { $Conn.Close(); $Conn.Dispose() }
    }
}

# ==============================================================================
# KHỐI XỬ LÝ CHÍNH (TỰ ĐỘNG CHỌN BỘ ĐỌC PHÙ HỢP VỚI HỆ ĐIỀU HÀNH & ĐUÔI FILE)
# ==============================================================================
try {
    Write-Log -Level "INFO" -Message "=== BAT DAU DOI TEN HANG LOAT (UNIVERSAL WIN 7 / WIN 10 / WIN 11) ==="
    Write-Log -Level "INFO" -Message "File muc luc: '$ExcelPath' | PS Version: $($PSVersionTable.PSVersion)"

    # 1. Đọc file cấu hình config.psd1
    $ConfigPath = Join-Path $ScriptDir "config.psd1"
    if (-not (Test-Path $ConfigPath)) {
        throw "Khong tim thay file cau hinh: $ConfigPath"
    }

    $ConfigText = [System.IO.File]::ReadAllText($ConfigPath, [System.Text.Encoding]::UTF8)
    $Config = Invoke-Expression $ConfigText

    $SheetIndex            = if ($Config.SheetIndex) { [int]$Config.SheetIndex } else { 1 }
    $HeaderRows            = if ($null -ne $Config.HeaderRows) { [int]$Config.HeaderRows } else { 2 }
    $SttColumn             = if ($Config.SttColumn) { $Config.SttColumn.Trim().ToUpper() } else { "A" }
    $ColumnsToMerge        = @()
    foreach ($col in $Config.ColumnsToMerge) { $ColumnsToMerge += $col.Trim().ToUpper() }
    $DocNumberColumn       = if ($null -ne $Config.DocNumberColumn) { $Config.DocNumberColumn.Trim().ToUpper() } else { "B" }
    $Separator             = if ($null -ne $Config.Separator) { [string]$Config.Separator } else { "_" }
    $MaxFileNameLength     = if ($Config.MaxFileNameLength) { [int]$Config.MaxFileNameLength } else { 150 }
    $SaveRenameLog         = if ($null -ne $Config.SaveRenameLog) { [bool]$Config.SaveRenameLog } else { $true }
    $Script:EnableDebugLog = if ($null -ne $Config.EnableDebugLog) { [bool]$Config.EnableDebugLog } else { $true }

    if ($ColumnsToMerge.Count -eq 0) {
        throw "Danh sach 'ColumnsToMerge' trong config.psd1 dang bi trong!"
    }

    $SttColIdx = Convert-ExcelColumnToNumber -ColumnLetter $SttColumn
    $DocNumberColIdx = Convert-ExcelColumnToNumber -ColumnLetter $DocNumberColumn
    $MergeColIndices = @()
    foreach ($colLetter in $ColumnsToMerge) {
        $MergeColIndices += (Convert-ExcelColumnToNumber -ColumnLetter $colLetter)
    }

    Write-Log -Level "INFO" -Message "Cau hinh: Sheet=$SheetIndex | BoTieuDe=$HeaderRows dong | STT=$SttColumn | Ghep=$($ColumnsToMerge -join '+') | SoVB=$DocNumberColumn | MaxLen=$MaxFileNameLength"

    if (-not (Test-Path $ExcelPath)) {
        throw "File Excel khong ton tai: $ExcelPath"
    }

    $WorkDir = Split-Path -Parent $ExcelPath
    $ExcelExt = [System.IO.Path]::GetExtension($ExcelPath).ToLower()
    $ParsedSheet = $null

    # Điều hướng thông minh giữa OpenXML và OLEDB
    if (@(".xlsx", ".xlsm") -contains $ExcelExt) {
        $UseOpenXml = $false
        try {
            Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
            $UseOpenXml = $true
        }
        catch {
            Write-Log -Level "WARN" -Message "May chua co .NET 4.5+ (System.IO.Compression), tu dong chuyen sang bo doc OLEDB..."
        }

        if ($UseOpenXml) {
            Write-Log -Level "INFO" -Message "Su dung bo doc OpenXML (.NET Compression) khong can Office..."
            $ParsedSheet = Read-XlsxOpenXml -FilePath $ExcelPath -TargetSheetIndex $SheetIndex
        }
        else {
            $ParsedSheet = Read-ExcelOleDb -FilePath $ExcelPath -TargetSheetIndex $SheetIndex -SelfScriptPath $MyInvocation.MyCommand.Path
        }
    }
    elseif ($ExcelExt -eq ".xls") {
        Write-Log -Level "INFO" -Message "Phat hien file .xls doi cu, su dung bo doc Windows OLEDB..."
        $ParsedSheet = Read-ExcelOleDb -FilePath $ExcelPath -TargetSheetIndex $SheetIndex -SelfScriptPath $MyInvocation.MyCommand.Path
    }
    else {
        throw "Dinh dang '$ExcelExt' khong duoc ho tro! Chi nhan .xlsx, .xlsm, .xls."
    }

    Write-Log -Level "INFO" -Message "Da doc Sheet '$($ParsedSheet.SheetName)' - Tong so dong: $($ParsedSheet.Rows.Count)"

    # 2. Nạp bảng tra cứu, bỏ qua các dòng tiêu đề ở đầu sheet
    $LookupTable = @{}
    $SortedRowNums = @($ParsedSheet.Rows.Keys | Where-Object { $_ -gt $HeaderRows } | Sort-Object)

    foreach ($r in $SortedRowNums) {
        $RowCells = $ParsedSheet.Rows[$r]
        $SttRaw = if ($RowCells.ContainsKey($SttColIdx)) { $RowCells[$SttColIdx] } else { "" }
        if ([string]::IsNullOrEmpty($SttRaw) -or $SttRaw.Trim() -eq "") { continue }

        $SttInt = 0
        if ([int]::TryParse($SttRaw, [ref]$SttInt)) {
            $Parts = @()
            foreach ($colIdx in $MergeColIndices) {
                $RawVal = if ($RowCells.ContainsKey($colIdx)) { $RowCells[$colIdx] } else { "" }
                $FormattedVal = ConvertTo-PascalCaseNoAccent -InputString $RawVal
                if ($colIdx -eq $DocNumberColIdx -and $FormattedVal -ne "") {
                    $DocNumber = Get-DocNumberDigits -InputString $RawVal
                    if ($DocNumber -ne "") {
                        $FormattedVal = $DocNumber
                    }
                    else {
                        Write-Log -Level "WARN" -Message "Dong ${r}: Cot $DocNumberColumn khong co phan so ('$RawVal') -> Giu '$FormattedVal'."
                    }
                }
                if ($FormattedVal -ne "") { $Parts += $FormattedVal }
            }

            if ($Parts.Count -gt 0) {
                $MergedName = $Parts -join $Separator
                if ($LookupTable.ContainsKey($SttInt)) {
                    Write-Log -Level "WARN" -Message "Dong ${r}: Trung STT = $SttInt (Ghi de '$($LookupTable[$SttInt])' bang '$MergedName')."
                }
                $LookupTable[$SttInt] = $MergedName
            }
            else {
                Write-Log -Level "WARN" -Message "Dong ${r}: STT = $SttInt nhung cac cot ghep deu rong."
            }
        }
        else {
            Write-Log -Level "WARN" -Message "Dong ${r}: Gia tri cot STT khong phai so nguyen ('$SttRaw') -> Bo qua."
        }
    }

    Write-Log -Level "INFO" -Message "Da nap $($LookupTable.Count) ban ghi hop le tu Excel."

    if ($LookupTable.Count -eq 0) {
        Write-Log -Level "WARN" -Message "Khong co du lieu hop le de doi ten. Ket thuc."
        Read-Host "Nhan Enter de thoat..."
        exit 0
    }

    # 3. Quét danh sách file và đổi tên
    # Bọc @() để kết quả rỗng vẫn là mảng: trên PS 2.0, foreach với $null vẫn chạy 1 vòng
    $AllFiles = @(Get-ChildItem -Path $WorkDir | Where-Object {
        -not $_.PSIsContainer -and
        $_.FullName -ne $ExcelPath -and
        $_.Name -notlike "rename_log_*.csv"
    })

    $MatchedFiles = @()
    foreach ($f in $AllFiles) {
        if ($f.BaseName -match '^.+_(\d{3})$') {
            $MatchedFiles += $f
        }
        else {
            Write-Log -Level "SKIP" -Message "File '$($f.Name)' khong khop dinh dang '<Ten>_<3 chu so>' -> Bo qua."
        }
    }

    $MatchedFiles = @($MatchedFiles | Sort-Object {
        if ($_.BaseName -match '^.+_(\d{3})$') { [int]$Matches[1] }
    })

    Write-Log -Level "INFO" -Message "Tim thay $($MatchedFiles.Count) file khop dinh dang pageNumber (001-999)."

    $SuccessCount = 0
    $SkipCount = 0
    $ErrorCount = 0
    $LogRecords = @()

    foreach ($File in $MatchedFiles) {
        $null = $File.BaseName -match '^.+_(\d{3})$'
        $PageNumInt = [int]$Matches[1]

        if (-not $LookupTable.ContainsKey($PageNumInt)) {
            Write-Log -Level "SKIP" -Message "'$($File.Name)' (pageNumber=$PageNumInt) -> Khong co STT trong Excel."
            $SkipCount++
            continue
        }

        $BaseNewName = $LookupTable[$PageNumInt]
        $Ext = $File.Extension

        $SafePathLimit = 250 - $WorkDir.Length - $Ext.Length
        if ($SafePathLimit -lt 10) {
            throw "Duong dan thu muc '$WorkDir' qua dai, khong du cho dat ten file!"
        }

        $EffectiveMaxLen = [Math]::Min($MaxFileNameLength, $SafePathLimit)
        if ($BaseNewName.Length -gt $EffectiveMaxLen) {
            $OriginalLen = $BaseNewName.Length
            $BaseNewName = $BaseNewName.Substring(0, $EffectiveMaxLen)
            if ($Separator -ne "") {
                $BaseNewName = $BaseNewName.TrimEnd($Separator.ToCharArray())
            }
            Write-Log -Level "WARN" -Message "STT=${PageNumInt}: Cat ten file tu $OriginalLen xuong $($BaseNewName.Length) ky tu ('$BaseNewName')."
        }

        $CandidateName = "$BaseNewName$Ext"
        $CandidatePath = Join-Path $WorkDir $CandidateName
        $Counter = 1

        while (Test-Path $CandidatePath) {
            if ($CandidatePath -eq $File.FullName) { break }
            $CandidateName = "${BaseNewName}_${Counter}${Ext}"
            $CandidatePath = Join-Path $WorkDir $CandidateName
            $Counter++
        }

        if ($CandidatePath -eq $File.FullName) {
            Write-Log -Level "SKIP" -Message "'$($File.Name)' da mang dung ten dich."
            $SkipCount++
            continue
        }

        try {
            $OldName = $File.Name
            Rename-Item -Path $File.FullName -NewName $CandidateName -ErrorAction Stop
            Write-Log -Level "OK" -Message "'$OldName'  -->  '$CandidateName'"
            $SuccessCount++

            if ($SaveRenameLog) {
                $LogObj = New-Object PSObject -Property @{
                    STT     = $PageNumInt
                    OldName = $OldName
                    NewName = $CandidateName
                    Time    = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
                }
                $LogRecords += $LogObj
            }
        }
        catch {
            $ErrorCount++
            Write-Log -Level "ERROR" -Message "Loi doi ten '$($File.Name)': $($_.Exception.Message)"
        }
    }

    if ($SaveRenameLog -and $LogRecords.Count -gt 0) {
        $CsvFileName = "rename_log_${Timestamp}.csv"
        $CsvFullPath = Join-Path $WorkDir $CsvFileName
        $LogRecords | Select-Object STT, OldName, NewName, Time | Export-Csv -Path $CsvFullPath -NoTypeInformation -Encoding UTF8
        Write-Log -Level "INFO" -Message "Da xuat file doi chieu tai thu muc du lieu: $CsvFullPath"
    }

    Write-Log -Level "INFO" -Message "=== KET THUC | Thanh cong: $SuccessCount | Bo qua: $SkipCount | Loi: $ErrorCount ==="
}
catch {
    Write-Log -Level "ERROR" -Message "LOI HE THONG: $($_.Exception.Message)"
}

Write-Host "`nDebug log luu tai: $Script:LogFilePath" -ForegroundColor Gray
Read-Host "Nhan Enter de dong cua so..."