<#
.SYNOPSIS
    Chuyển các bảng trong file Word (.docx / .docm) sang Excel (.xlsx), mỗi ô Word nằm gọn trong một ô Excel.
    - Dấu Enter, Shift+Enter và Tab trong ô được thay bằng một dấu cách.
    - Mỗi bảng Word thành một Sheet (Bang01, Bang02...), giữ nguyên các ô gộp.
    - Chèn thêm cột trống "Loại VB" ở cột C để người dùng tự điền.
    - Không cần cài Word/Excel, chạy từ Windows 7 (PS 2.0 / .NET 3.5) đến Windows 10/11.
#>

param (
    [Parameter(Mandatory = $true)]
    [string]$WordPath
)

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$LogDir = Join-Path $ScriptDir "Logs"
if (-not (Test-Path $LogDir)) {
    New-Item -ItemType Directory -Path $LogDir -Force | Out-Null
}

$Timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
$WordBaseName = [System.IO.Path]::GetFileNameWithoutExtension($WordPath)
$Script:LogFilePath = Join-Path $LogDir "WordToExcel_${WordBaseName}_${Timestamp}.log"
$Script:EnableDebugLog = $true

$WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
$RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$SheetNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

# Cột trống chèn thêm vào mỗi bảng (đếm từ 1: 3 = cột C)
$BlankColumn = 3
$BlankColumnTitle = "Loại VB"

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

function Convert-NumberToExcelColumn {
    param ([int]$Number)

    $Letters = ""
    while ($Number -gt 0) {
        $Rem = ($Number - 1) % 26
        $Letters = [string][char](65 + $Rem) + $Letters
        $Number = [int](($Number - 1 - $Rem) / 26)
    }
    return $Letters
}

# ==============================================================================
# ĐỌC FILE WORD
# ==============================================================================
function Read-PartXml {
    param ($Package, [string]$PartPath)

    $PartUri = New-Object System.Uri($PartPath, [System.UriKind]::Relative)
    if (-not $Package.PartExists($PartUri)) { return $null }

    $Doc = New-Object System.Xml.XmlDocument
    $Doc.PreserveWhitespace = $true
    $Stream = $Package.GetPart($PartUri).GetStream([System.IO.FileMode]::Open, [System.IO.FileAccess]::Read)
    try { $Doc.Load($Stream) } finally { $Stream.Close() }
    # Dấu phẩy giữ nguyên XmlDocument, không để PowerShell tách thành từng node
    return , $Doc
}

# Đọc thuộc tính w:val của node con, trả về $Default nếu không có
function Get-WVal {
    param ($Node, [string]$XPath, [string]$Default)

    if ($null -eq $Node) { return $Default }
    $Found = $Node.SelectSingleNode($XPath, $Script:Ns)
    if ($null -eq $Found -or -not $Found.HasAttribute("val", $WNs)) { return $Default }
    return $Found.GetAttribute("val", $WNs)
}

function Format-ListNumber {
    param ([int]$Value, [string]$Format)

    switch -regex ($Format) {
        '^decimalZero$' { return $Value.ToString("00") }
        '^none$'        { return "" }
        'Letter$' {
            if ($Value -lt 1) { return [string]$Value }
            $Char = [string][char](97 + (($Value - 1) % 26))
            $Text = $Char * ([int][Math]::Floor(($Value - 1) / 26) + 1)
            if ($Format -like "upper*") { return $Text.ToUpper() }
            return $Text
        }
        'Roman$' {
            $Text = ""
            $Values  = @(1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1)
            $Symbols = @("m", "cm", "d", "cd", "c", "xc", "l", "xl", "x", "ix", "v", "iv", "i")
            for ($i = 0; $i -lt $Values.Count; $i++) {
                while ($Value -ge $Values[$i]) {
                    $Text += $Symbols[$i]
                    $Value -= $Values[$i]
                }
            }
            if ($Format -like "upper*") { return $Text.ToUpper() }
            return $Text
        }
    }
    return [string]$Value
}

# Số thứ tự đánh tự động (Numbering) không nằm trong nội dung chữ của Word, nên phải tự đếm lại.
# Kết quả gắn vào thuộc tính "autoNum" của từng đoạn văn để Add-NodeText dùng.
function Set-AutoNumber {
    param ($DocXml, $NumberingXml, $StylesXml)

    if ($null -eq $NumberingXml) { return }

    $NumPrByStyle = @{}
    $BasedOn = @{}
    $DefaultStyle = ""
    if ($null -ne $StylesXml) {
        foreach ($Style in $StylesXml.SelectNodes("//w:style[@w:type='paragraph']", $Script:Ns)) {
            $StyleId = $Style.GetAttribute("styleId", $WNs)
            $NumPrByStyle[$StyleId] = $Style.SelectSingleNode("w:pPr/w:numPr", $Script:Ns)
            $BasedOn[$StyleId] = Get-WVal $Style "w:basedOn" ""
            if (@("1", "true", "on") -contains $Style.GetAttribute("default", $WNs)) { $DefaultStyle = $StyleId }
        }
    }

    $NumById = @{}
    foreach ($Num in $NumberingXml.SelectNodes("//w:num", $Script:Ns)) {
        $NumById[$Num.GetAttribute("numId", $WNs)] = $Num
    }
    $AbstractById = @{}
    foreach ($Abs in $NumberingXml.SelectNodes("//w:abstractNum", $Script:Ns)) {
        $AbstractById[$Abs.GetAttribute("abstractNumId", $WNs)] = $Abs
    }

    $Counters = @{}
    $SeenNum = @{}

    foreach ($P in $DocXml.SelectNodes("//w:p[not(ancestor::mc:Fallback)]", $Script:Ns)) {
        $DirectNumPr = $P.SelectSingleNode("w:pPr/w:numPr", $Script:Ns)
        $NumId = Get-WVal $DirectNumPr "w:numId" ""
        $Level = Get-WVal $DirectNumPr "w:ilvl" ""

        $StyleId = Get-WVal $P "w:pPr/w:pStyle" $DefaultStyle
        for ($Depth = 0; $Depth -lt 20 -and $StyleId -ne "" -and ($NumId -eq "" -or $Level -eq ""); $Depth++) {
            if ($NumId -eq "") { $NumId = Get-WVal $NumPrByStyle[$StyleId] "w:numId" "" }
            if ($Level -eq "") { $Level = Get-WVal $NumPrByStyle[$StyleId] "w:ilvl" "" }
            $StyleId = [string]$BasedOn[$StyleId]
        }
        if ($NumId -eq "" -or $NumId -eq "0" -or -not $NumById.ContainsKey($NumId)) { continue }

        # Phần dưới của ô gộp dọc bị ẩn trong Word nên không tính số
        $VMerge = $P.SelectSingleNode("ancestor::w:tc[1]/w:tcPr/w:vMerge", $Script:Ns)
        if ($null -ne $VMerge -and $VMerge.GetAttribute("val", $WNs) -ne "restart") { continue }

        $Lvl = if ($Level -eq "") { 0 } else { [int]$Level }
        $Num = $NumById[$NumId]
        $AbsId = Get-WVal $Num "w:abstractNumId" ""
        $Abs = $AbstractById[$AbsId]
        if ($null -eq $Abs) { continue }

        if (-not $Counters.ContainsKey($AbsId)) { $Counters[$AbsId] = @{} }
        $Count = $Counters[$AbsId]

        # Danh sách mới có "bắt đầu lại từ..." thì đặt lại bộ đếm ở lần gặp đầu tiên
        if (-not $SeenNum.ContainsKey($NumId)) {
            $SeenNum[$NumId] = $true
            foreach ($Override in $Num.SelectNodes("w:lvlOverride[w:startOverride]", $Script:Ns)) {
                $Count[[int]$Override.GetAttribute("ilvl", $WNs)] = [int](Get-WVal $Override "w:startOverride" "1") - 1
            }
        }

        $Defs = @{}
        for ($i = 0; $i -le $Lvl; $i++) {
            $Def = $Num.SelectSingleNode("w:lvlOverride[@w:ilvl='$i']/w:lvl", $Script:Ns)
            if ($null -eq $Def) { $Def = $Abs.SelectSingleNode("w:lvl[@w:ilvl='$i']", $Script:Ns) }
            $Defs[$i] = $Def
            if ($null -eq $Count[$i]) {
                $Count[$i] = [int](Get-WVal $Def "w:start" "1")
                if ($i -eq $Lvl) { $Count[$i] -= 1 }
            }
        }
        $Count[$Lvl] += 1
        foreach ($Key in @($Count.Keys)) {
            if ($Key -gt $Lvl) { $Count.Remove($Key) }
        }

        if ($null -eq $Defs[$Lvl]) { continue }
        if ((Get-WVal $Defs[$Lvl] "w:numFmt" "decimal") -eq "bullet") {
            $Label = "-"
        }
        else {
            $Label = Get-WVal $Defs[$Lvl] "w:lvlText" ""
            for ($i = 0; $i -le $Lvl; $i++) {
                $Text = Format-ListNumber -Value $Count[$i] -Format (Get-WVal $Defs[$i] "w:numFmt" "decimal")
                $Label = $Label.Replace("%$($i + 1)", $Text)
            }
        }
        if ($Label -ne "") { $P.SetAttribute("autoNum", $Label) }
    }
}

# Gom chữ của một node vào StringBuilder; mọi kiểu xuống dòng đều thành dấu cách
function Add-NodeText {
    param ($Node, $Sb, [bool]$WithAutoNum)

    foreach ($Child in $Node.ChildNodes) {
        if ($Child.NodeType -ne [System.Xml.XmlNodeType]::Element) { continue }

        # -CaseSensitive: tên thẻ XML phân biệt hoa thường
        switch -CaseSensitive ($Child.LocalName) {
            "t"             { [void]$Sb.Append($Child.InnerText); break }
            "tab"           { [void]$Sb.Append(" "); break }
            "br"            { [void]$Sb.Append(" "); break }
            "cr"            { [void]$Sb.Append(" "); break }
            "noBreakHyphen" { [void]$Sb.Append("-"); break }
            "p" {
                if ($WithAutoNum -and $Child.HasAttribute("autoNum")) {
                    [void]$Sb.Append($Child.GetAttribute("autoNum") + " ")
                }
                Add-NodeText $Child $Sb $WithAutoNum
                [void]$Sb.Append(" ")
                break
            }
            # Thuộc tính định dạng, nội dung đã xóa khi Track Changes, bản sao của textbox
            "pPr"      { break }
            "rPr"      { break }
            "tcPr"     { break }
            "del"      { break }
            "moveFrom" { break }
            "Fallback" { break }
            default    { Add-NodeText $Child $Sb $WithAutoNum }
        }
    }
}

function Get-CellText {
    param ($Cell)

    $Sb = New-Object System.Text.StringBuilder
    Add-NodeText $Cell $Sb $false
    $Text = ($Sb.ToString() -replace '\s+', ' ').Trim()

    if ($null -ne $Cell.SelectSingleNode(".//w:p[@autoNum]", $Script:Ns)) {
        $Sb = New-Object System.Text.StringBuilder
        Add-NodeText $Cell $Sb $true
        $FullText = ($Sb.ToString() -replace '\s+', ' ').Trim()
        # Ô chỉ có số tự động (cột STT): "1." -> "1" để Excel và BatchRename hiểu là số
        if ($Text -eq "") { return ($FullText -replace '[.)]+$', '') }
        return $FullText
    }
    return $Text
}

# Trả về @{ RowCount; ColCount; Widths; Cells = danh sách @{Row; Col; Text}; Merges = danh sách @{Row; Col; RowSpan; ColSpan} }
function Read-WordTable {
    param ($Table)

    # Bước 1: đọc các ô theo lưới cột của Word
    $Rows = New-Object System.Collections.ArrayList
    $RowPath = "w:tr | w:customXml/w:tr | w:sdt/w:sdtContent/w:tr | w:sdt/w:sdtContent/w:sdt/w:sdtContent/w:tr"
    $CellPath = "w:tc | w:customXml/w:tc | w:sdt/w:sdtContent/w:tc"
    foreach ($Tr in $Table.SelectNodes($RowPath, $Script:Ns)) {
        if ($null -ne $Tr.SelectSingleNode("w:trPr/w:del", $Script:Ns)) { continue }

        $GridCol = [int](Get-WVal $Tr "w:trPr/w:gridBefore" "0")
        $RowCells = New-Object System.Collections.ArrayList
        foreach ($Tc in $Tr.SelectNodes($CellPath, $Script:Ns)) {
            $Span = [Math]::Max(1, [int](Get-WVal $Tc "w:tcPr/w:gridSpan" "1"))
            $VMergeNode = $Tc.SelectSingleNode("w:tcPr/w:vMerge", $Script:Ns)
            $VMerge = ""
            if ($null -ne $VMergeNode) {
                $VMerge = if ($VMergeNode.GetAttribute("val", $WNs) -eq "restart") { "restart" } else { "continue" }
            }
            [void]$RowCells.Add(@{ Start = $GridCol; End = $GridCol + $Span; VMerge = $VMerge; Text = (Get-CellText $Tc) })
            $GridCol += $Span
        }
        if ($RowCells.Count -gt 0) { [void]$Rows.Add($RowCells) }
    }
    if ($Rows.Count -eq 0) { return $null }

    # Bước 2: quy lưới cột Word về cột Excel.
    # Kéo lệch viền ô trong Word tạo thêm cột lưới rất hẹp, nên không dùng thẳng số cột lưới.
    $SameCount = $true
    foreach ($RowCells in $Rows) {
        if ($RowCells.Count -ne $Rows[0].Count -or $RowCells[0].Start -ne 0) { $SameCount = $false }
    }

    $GridWidths = @()
    foreach ($Col in $Table.SelectNodes("w:tblGrid/w:gridCol", $Script:Ns)) {
        $W = 0
        [void][int]::TryParse($Col.GetAttribute("w", $WNs), [ref]$W)
        $GridWidths += $W
    }

    $MaxGrid = 0
    $IsEdge = @{}
    foreach ($RowCells in $Rows) {
        foreach ($C in $RowCells) {
            $IsEdge[$C.Start] = $true
            $IsEdge[$C.End] = $true
            if ($C.End -gt $MaxGrid) { $MaxGrid = $C.End }
        }
    }

    $MinWidth = 120   # twips, khoảng 2 mm
    $Position = 0
    $LastPosition = 0
    $ColOfEdge = @{}
    $Widths = @()
    $ColIdx = -1
    for ($g = 0; $g -le $MaxGrid; $g++) {
        if ($IsEdge.ContainsKey($g)) {
            if ($ColIdx -lt 0) {
                $ColIdx = 0
                $LastPosition = $Position
            }
            elseif (($Position - $LastPosition) -ge $MinWidth) {
                $Widths += ($Position - $LastPosition)
                $ColIdx++
                $LastPosition = $Position
            }
            $ColOfEdge[$g] = $ColIdx
        }
        $Position += if ($g -lt $GridWidths.Count -and $GridWidths[$g] -gt 0) { $GridWidths[$g] } else { 1000 }
    }

    if ($SameCount) {
        $Widths = @()
        foreach ($C in $Rows[0]) {
            $W = 0
            for ($g = $C.Start; $g -lt $C.End; $g++) {
                $W += if ($g -lt $GridWidths.Count -and $GridWidths[$g] -gt 0) { $GridWidths[$g] } else { 1000 }
            }
            $Widths += $W
        }
    }

    # Bước 3: đặt từng ô vào vị trí Excel và gom ô gộp
    $Cells = New-Object System.Collections.ArrayList
    $Merges = New-Object System.Collections.ArrayList
    $OpenMerge = @{}
    $ColCount = 0
    for ($r = 0; $r -lt $Rows.Count; $r++) {
        $NextCol = 0
        $StillOpen = @{}
        for ($i = 0; $i -lt $Rows[$r].Count; $i++) {
            $C = $Rows[$r][$i]
            if ($SameCount) {
                $Col = $i
                $ColSpan = 1
            }
            else {
                $Col = [Math]::Max($NextCol, $ColOfEdge[$C.Start])
                $ColSpan = [Math]::Max(1, $ColOfEdge[$C.End] - $Col)
            }
            $NextCol = $Col + $ColSpan
            if ($NextCol -gt $ColCount) { $ColCount = $NextCol }

            if ($C.VMerge -eq "continue" -and $OpenMerge.ContainsKey($Col) -and $OpenMerge[$Col].ColSpan -eq $ColSpan) {
                $OpenMerge[$Col].RowSpan += 1
                $StillOpen[$Col] = $OpenMerge[$Col]
                continue
            }

            [void]$Cells.Add(@{ Row = $r; Col = $Col; Text = $C.Text })
            $Merge = @{ Row = $r; Col = $Col; RowSpan = 1; ColSpan = $ColSpan }
            [void]$Merges.Add($Merge)
            if ($C.VMerge -ne "") { $StillOpen[$Col] = $Merge }
        }
        $OpenMerge = $StillOpen
    }

    return @{ RowCount = $Rows.Count; ColCount = $ColCount; Widths = $Widths; Cells = $Cells; Merges = $Merges }
}

# Chèn cột trống vào bảng đã đọc; các cột từ vị trí đó trở đi dời sang phải.
# Trả về $true nếu có chèn.
function Add-BlankColumn {
    param ($Table, [int]$Position, [string]$Title)

    # Bảng ít cột hơn vị trí chèn thường là bảng trình bày (quốc hiệu, chữ ký), không phải mục lục
    if ($Table.ColCount -lt $Position) { return $false }

    $Index = $Position - 1
    foreach ($C in $Table.Cells) {
        if ($C.Row -eq 0 -and $C.Col -eq $Index -and $C.Text -eq $Title) { return $false }
    }

    foreach ($C in $Table.Cells) {
        if ($C.Col -ge $Index) { $C.Col += 1 }
    }

    # Ô gộp ngang vắt qua vị trí chèn thì nới rộng thêm một cột
    $Covered = @{}
    foreach ($M in $Table.Merges) {
        if ($M.Col -ge $Index) {
            $M.Col += 1
        }
        elseif (($M.Col + $M.ColSpan) -gt $Index) {
            $M.ColSpan += 1
            for ($r = $M.Row; $r -lt ($M.Row + $M.RowSpan); $r++) { $Covered[$r] = $true }
        }
    }

    $NewWidths = @()
    for ($i = 0; $i -lt $Table.Widths.Count; $i++) {
        if ($i -eq $Index) { $NewWidths += 1100 }
        $NewWidths += $Table.Widths[$i]
    }
    $Table.Widths = $NewWidths
    $Table.ColCount += 1

    # Tiêu đề nằm ở dòng 1; nếu dòng 1 là tên bảng gộp ngang thì xuống dòng kế tiếp
    $TitleRow = 0
    while ($Covered.ContainsKey($TitleRow)) { $TitleRow++ }
    if ($TitleRow -lt $Table.RowCount) {
        [void]$Table.Cells.Add(@{ Row = $TitleRow; Col = $Index; Text = $Title })
    }
    return $true
}

function Read-WordTables {
    param ([string]$FilePath)

    $Stream = [System.IO.File]::Open($FilePath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $Package = $null
    try {
        # File có mật khẩu (hoặc .doc đổi đuôi) không phải định dạng ZIP "PK"
        if ($Stream.ReadByte() -ne 0x50 -or $Stream.ReadByte() -ne 0x4B) {
            throw "File khong phai .docx hop le (co the dang dat mat khau, hoac la file .doc doi duoi)."
        }
        [void]$Stream.Seek(0, [System.IO.SeekOrigin]::Begin)
        $Package = [System.IO.Packaging.Package]::Open($Stream, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read)

        $MainPath = $null
        foreach ($Rel in $Package.GetRelationshipsByType("$RelNs/officeDocument")) {
            $MainPath = "/" + $Rel.TargetUri.ToString().TrimStart('/')
        }
        if ($null -eq $MainPath) { throw "Cau truc file Word khong hop le (khong tim thay noi dung chinh)." }
        $PartDir = $MainPath.Substring(0, $MainPath.LastIndexOf('/'))

        $DocXml = Read-PartXml $Package $MainPath
        if ($null -eq $DocXml) { throw "Cau truc file Word khong hop le (thieu $MainPath)." }

        $Script:Ns = New-Object System.Xml.XmlNamespaceManager($DocXml.NameTable)
        $Script:Ns.AddNamespace("w", $WNs)
        $Script:Ns.AddNamespace("mc", "http://schemas.openxmlformats.org/markup-compatibility/2006")

        Set-AutoNumber $DocXml (Read-PartXml $Package "$PartDir/numbering.xml") (Read-PartXml $Package "$PartDir/styles.xml")

        # Bảng lồng trong ô của bảng khác được gộp chữ vào ô đó, không tách riêng
        $Tables = New-Object System.Collections.ArrayList
        foreach ($Tbl in $DocXml.SelectNodes("//w:tbl[not(ancestor::w:tc) and not(ancestor::mc:Fallback)]", $Script:Ns)) {
            $Parsed = Read-WordTable $Tbl
            if ($null -ne $Parsed) { [void]$Tables.Add($Parsed) }
        }
        return , $Tables
    }
    finally {
        if ($Package) { $Package.Close() }
        $Stream.Close()
    }
}

# ==============================================================================
# GHI FILE EXCEL
# ==============================================================================
function Add-XmlPart {
    param ($Package, [string]$PartPath, [string]$ContentType, [string]$Xml)

    $PartUri = New-Object System.Uri($PartPath, [System.UriKind]::Relative)
    $Part = $Package.CreatePart($PartUri, $ContentType, [System.IO.Packaging.CompressionOption]::Normal)
    $Writer = New-Object System.IO.StreamWriter($Part.GetStream(), (New-Object System.Text.UTF8Encoding($false)))
    $Writer.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + $Xml)
    $Writer.Close()
    return $Part
}

function Add-Relationship {
    param ($Source, [string]$Target, [string]$Type, [string]$Id)

    $TargetUri = New-Object System.Uri($Target, [System.UriKind]::Relative)
    [void]$Source.CreateRelationship($TargetUri, [System.IO.Packaging.TargetMode]::Internal, "$RelNs/$Type", $Id)
}

function Get-SheetXml {
    param ($Table, $StringIndex, $StringList)

    $TextByPos = @{}
    foreach ($C in $Table.Cells) { $TextByPos["$($C.Row),$($C.Col)"] = $C.Text }

    $Sb = New-Object System.Text.StringBuilder
    [void]$Sb.Append("<worksheet xmlns=`"$SheetNs`"><cols>")
    for ($c = 0; $c -lt $Table.ColCount; $c++) {
        # 105 twips tương đương bề rộng một ký tự trong Excel
        $Twips = if ($c -lt $Table.Widths.Count) { $Table.Widths[$c] } else { 1000 }
        $Width = [int][Math]::Max(6, [Math]::Min(80, $Twips / 105))
        [void]$Sb.Append("<col min=`"$($c + 1)`" max=`"$($c + 1)`" width=`"$Width`" style=`"3`" customWidth=`"1`"/>")
    }
    # Các cột còn lại của Sheet (tới XFD) cũng để Text, gõ thêm ngày tháng không bị đổi thành số
    if ($Table.ColCount -lt 16384) {
        [void]$Sb.Append("<col min=`"$($Table.ColCount + 1)`" max=`"16384`" width=`"9`" style=`"3`"/>")
    }
    [void]$Sb.Append("</cols><sheetData>")

    for ($r = 0; $r -lt $Table.RowCount; $r++) {
        [void]$Sb.Append("<row r=`"$($r + 1)`">")
        for ($c = 0; $c -lt $Table.ColCount; $c++) {
            $Ref = (Convert-NumberToExcelColumn ($c + 1)) + ($r + 1)
            $Text = [string]$TextByPos["$r,$c"]

            if ($Text -eq "") {
                [void]$Sb.Append("<c r=`"$Ref`" s=`"1`"/>")
            }
            else {
                if ($Text.Length -gt 32767) {
                    Write-Log -Level "WARN" -Message "O ${Ref}: noi dung dai $($Text.Length) ky tu, cat con 32767 (gioi han cua Excel)."
                    $Text = $Text.Substring(0, 32767)
                }
                if (-not $StringIndex.ContainsKey($Text)) {
                    $StringIndex.Add($Text, $StringList.Count)
                    [void]$StringList.Add($Text)
                }
                # Mọi ô đều ghi dạng chữ; số nguyên (STT) chỉ khác ở chỗ căn giữa
                $Style = if ($Text -match '^[0-9]+$') { 2 } else { 1 }
                [void]$Sb.Append("<c r=`"$Ref`" s=`"$Style`" t=`"s`"><v>$($StringIndex[$Text])</v></c>")
            }
        }
        [void]$Sb.Append("</row>")
    }
    [void]$Sb.Append("</sheetData>")

    $MergeRefs = @()
    foreach ($M in $Table.Merges) {
        if ($M.RowSpan -gt 1 -or $M.ColSpan -gt 1) {
            $From = (Convert-NumberToExcelColumn ($M.Col + 1)) + ($M.Row + 1)
            $To = (Convert-NumberToExcelColumn ($M.Col + $M.ColSpan)) + ($M.Row + $M.RowSpan)
            $MergeRefs += "<mergeCell ref=`"${From}:${To}`"/>"
        }
    }
    if ($MergeRefs.Count -gt 0) {
        [void]$Sb.Append("<mergeCells count=`"$($MergeRefs.Count)`">$($MergeRefs -join '')</mergeCells>")
    }
    # Tắt tam giác xanh "Number Stored as Text" vì đây là chủ ý
    $LastRef = (Convert-NumberToExcelColumn $Table.ColCount) + $Table.RowCount
    [void]$Sb.Append("<ignoredErrors><ignoredError sqref=`"A1:$LastRef`" numberStoredAsText=`"1`"/></ignoredErrors>")
    [void]$Sb.Append("</worksheet>")
    return $Sb.ToString()
}

function Write-Xlsx {
    param ([string]$FilePath, $Tables)

    # Dictionary phân biệt hoa thường; hashtable @{} của PowerShell thì không
    $StringIndex = New-Object 'System.Collections.Generic.Dictionary[string,int]' ([System.StringComparer]::Ordinal)
    $StringList = New-Object System.Collections.ArrayList
    $MainType = "application/vnd.openxmlformats-officedocument.spreadsheetml"

    $Package = [System.IO.Packaging.Package]::Open($FilePath, [System.IO.FileMode]::CreateNew)
    try {
        $SheetTags = ""
        for ($i = 1; $i -le $Tables.Count; $i++) {
            # Đánh số 2 chữ số vì bộ đọc OLEDB xếp Sheet theo thứ tự tên
            $SheetTags += "<sheet name=`"Bang$($i.ToString('00'))`" sheetId=`"$i`" r:id=`"rId$i`"/>"
        }
        $Workbook = Add-XmlPart $Package "/xl/workbook.xml" "$MainType.sheet.main+xml" "<workbook xmlns=`"$SheetNs`" xmlns:r=`"$RelNs`"><sheets>$SheetTags</sheets></workbook>"
        Add-Relationship $Package "xl/workbook.xml" "officeDocument" "rId1"

        for ($i = 1; $i -le $Tables.Count; $i++) {
            $SheetXml = Get-SheetXml $Tables[$i - 1] $StringIndex $StringList
            [void](Add-XmlPart $Package "/xl/worksheets/sheet$i.xml" "$MainType.worksheet+xml" $SheetXml)
            Add-Relationship $Workbook "worksheets/sheet$i.xml" "worksheet" "rId$i"
        }

        $Sst = New-Object System.Text.StringBuilder
        [void]$Sst.Append("<sst xmlns=`"$SheetNs`" uniqueCount=`"$($StringList.Count)`">")
        foreach ($Item in $StringList) {
            [void]$Sst.Append("<si><t>" + [System.Security.SecurityElement]::Escape($Item) + "</t></si>")
        }
        [void]$Sst.Append("</sst>")
        [void](Add-XmlPart $Package "/xl/sharedStrings.xml" "$MainType.sharedStrings+xml" $Sst.ToString())
        Add-Relationship $Workbook "sharedStrings.xml" "sharedStrings" "rId$($Tables.Count + 1)"

        # Cả 3 kiểu đều là Text (numFmtId 49). Kiểu 1: ô bảng, kiểu 2: ô bảng chỉ có số (căn giữa), kiểu 3: ô ngoài bảng (không viền)
        $Side = "style=`"thin`"><color auto=`"1`"/>"
        $Styles = "<styleSheet xmlns=`"$SheetNs`">" +
            "<fonts count=`"1`"><font><sz val=`"12`"/><name val=`"Times New Roman`"/><family val=`"1`"/></font></fonts>" +
            "<fills count=`"2`"><fill><patternFill patternType=`"none`"/></fill><fill><patternFill patternType=`"gray125`"/></fill></fills>" +
            "<borders count=`"2`"><border><left/><right/><top/><bottom/><diagonal/></border>" +
            "<border><left $Side</left><right $Side</right><top $Side</top><bottom $Side</bottom><diagonal/></border></borders>" +
            "<cellStyleXfs count=`"1`"><xf numFmtId=`"0`" fontId=`"0`" fillId=`"0`" borderId=`"0`"/></cellStyleXfs>" +
            "<cellXfs count=`"4`"><xf numFmtId=`"0`" fontId=`"0`" fillId=`"0`" borderId=`"0`" xfId=`"0`"/>" +
            "<xf numFmtId=`"49`" fontId=`"0`" fillId=`"0`" borderId=`"1`" xfId=`"0`" applyNumberFormat=`"1`" applyBorder=`"1`" applyAlignment=`"1`"><alignment vertical=`"center`" wrapText=`"1`"/></xf>" +
            "<xf numFmtId=`"49`" fontId=`"0`" fillId=`"0`" borderId=`"1`" xfId=`"0`" applyNumberFormat=`"1`" applyBorder=`"1`" applyAlignment=`"1`"><alignment horizontal=`"center`" vertical=`"center`"/></xf>" +
            "<xf numFmtId=`"49`" fontId=`"0`" fillId=`"0`" borderId=`"0`" xfId=`"0`" applyNumberFormat=`"1`"/></cellXfs>" +
            "<cellStyles count=`"1`"><cellStyle name=`"Normal`" xfId=`"0`" builtinId=`"0`"/></cellStyles>" +
            "</styleSheet>"
        [void](Add-XmlPart $Package "/xl/styles.xml" "$MainType.styles+xml" $Styles)
        Add-Relationship $Workbook "styles.xml" "styles" "rId$($Tables.Count + 2)"
    }
    finally {
        $Package.Close()
    }
}

# ==============================================================================
# KHỐI XỬ LÝ CHÍNH
# ==============================================================================
$ExitCode = 0
try {
    $ConfigPath = Join-Path $ScriptDir "config.psd1"
    if (Test-Path $ConfigPath) {
        $Config = Invoke-Expression ([System.IO.File]::ReadAllText($ConfigPath, [System.Text.Encoding]::UTF8))
        if ($null -ne $Config.EnableDebugLog) { $Script:EnableDebugLog = [bool]$Config.EnableDebugLog }
    }

    Write-Log -Level "INFO" -Message "=== BAT DAU CHUYEN BANG WORD SANG EXCEL ==="
    Write-Log -Level "INFO" -Message "File Word: '$WordPath' | PS Version: $($PSVersionTable.PSVersion)"

    # Dùng lớp System.IO thay cho Test-Path vì tên file có thể chứa dấu [ ]
    $WordPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($WordPath)
    if (-not [System.IO.File]::Exists($WordPath)) { throw "File Word khong ton tai: $WordPath" }

    $WordExt = [System.IO.Path]::GetExtension($WordPath).ToLower()
    if ($WordExt -eq ".doc") {
        throw "Chua ho tro file .doc doi cu. Hay mo bang Word, chon Save As -> Word Document (*.docx) roi chay lai."
    }
    if (@(".docx", ".docm") -notcontains $WordExt) {
        throw "Dinh dang '$WordExt' khong duoc ho tro! Chi nhan .docx, .docm."
    }

    # WindowsBase (.NET 3.0+) có sẵn trên Windows 7, đọc/ghi được cả .docx lẫn .xlsx
    Add-Type -AssemblyName WindowsBase -ErrorAction Stop

    $Tables = Read-WordTables -FilePath $WordPath
    if ($Tables.Count -eq 0) { throw "File Word khong co bang nao." }

    for ($i = 0; $i -lt $Tables.Count; $i++) {
        $Note = if (Add-BlankColumn -Table $Tables[$i] -Position $BlankColumn -Title $BlankColumnTitle) { " (da them cot trong 'Loai VB')" } else { "" }
        Write-Log -Level "INFO" -Message "Bang $($i + 1) -> Sheet 'Bang$(($i + 1).ToString('00'))': $($Tables[$i].RowCount) dong x $($Tables[$i].ColCount) cot$Note"
    }

    # Không ghi đè file Excel đã có
    $WorkDir = [System.IO.Path]::GetDirectoryName($WordPath)
    $OutPath = [System.IO.Path]::Combine($WorkDir, "$WordBaseName.xlsx")
    $Counter = 1
    while ([System.IO.File]::Exists($OutPath)) {
        $OutPath = [System.IO.Path]::Combine($WorkDir, "${WordBaseName}_$Counter.xlsx")
        $Counter++
    }

    try {
        Write-Xlsx -FilePath $OutPath -Tables $Tables
    }
    catch {
        # Không để lại file Excel dở dang
        $WriteError = $_
        try { [System.IO.File]::Delete($OutPath) } catch {}
        throw $WriteError
    }

    Write-Log -Level "OK" -Message "Da tao file Excel: $OutPath"
}
catch {
    $ExitCode = 1
    Write-Log -Level "ERROR" -Message "LOI: $($_.Exception.Message)"
}

Read-Host "Nhan Enter de dong cua so..."
exit $ExitCode
