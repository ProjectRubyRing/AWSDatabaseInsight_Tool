#requires -Version 5.1
# Excel を起動せず、画像または編集可能な表とグラフを .xlsx に格納する。
Add-Type -AssemblyName System.Drawing, System.IO.Compression
. (Join-Path $PSScriptRoot 'EditableReport.ps1')

function New-InsightReport {
    $sections = foreach ($name in '共通グラフ', '上位の SQL', '上位の待機', '上位のホスト', '上位のユーザー', '上位のデータベース') {
        [pscustomobject]@{
            Name     = $name
            Pictures = [Collections.Generic.List[object]]::new()
            Table    = $null
            Graph    = $null
        }
    }
    [pscustomobject]@{ Instance = ''; Period = ''; Sections = $sections; Mode = 'Picture' }
}

function ConvertTo-ColumnName {
    param([int]$ColumnIndex)
    if ($ColumnIndex -lt 1) { throw "列番号が不正です: $ColumnIndex" }
    $name = ''
    $n = $ColumnIndex
    while ($n -gt 0) {
        $n--
        $name = [char](65 + ($n % 26)) + $name
        $n = [int][Math]::Floor($n / 26)
    }
    return $name
}

function Initialize-SheetUtil {
    if ('DatabaseInsights.SheetUtil' -as [type]) { return }
    Add-Type -TypeDefinition @'
using System;
using System.Text;
using System.Text.RegularExpressions;

namespace DatabaseInsights {
    public static class SheetUtil {
        static readonly Regex EscPattern = new Regex("_(?=[xX][0-9A-Fa-f]{4}_)", RegexOptions.Compiled);

        public static int DisplayWidth(string text) {
            if (string.IsNullOrEmpty(text)) return 0;
            int max = 0, cur = 0;
            for (int i = 0; i < text.Length; i++) {
                char c = text[i];
                if (c == '\r' || c == '\n') {
                    if (cur > max) max = cur;
                    cur = 0;
                } else {
                    cur += (c > 0x7f) ? 2 : 1;
                }
            }
            return cur > max ? cur : max;
        }

        public static double WrappedRowHeight(string[] row, int[] widths, double baseHeight) {
            int maxLines = 1;
            for (int i = 0; i < row.Length; i++) {
                string text = row[i];
                if (string.IsNullOrEmpty(text)) continue;
                int usable = widths[i] - 4;
                if (usable < 8) usable = 8;
                int lines = 0, cur = 0;
                for (int k = 0; k < text.Length; k++) {
                    char c = text[k];
                    if (c == '\r') {
                        lines += Math.Max(1, (cur + usable - 1) / usable);
                        cur = 0;
                        if (k + 1 < text.Length && text[k + 1] == '\n') k++;
                    } else if (c == '\n') {
                        lines += Math.Max(1, (cur + usable - 1) / usable);
                        cur = 0;
                    } else {
                        cur += (c > 0x7f) ? 2 : 1;
                    }
                }
                lines += Math.Max(1, (cur + usable - 1) / usable);
                if (lines > maxLines) maxLines = lines;
            }
            if (maxLines <= 1) return baseHeight;
            return Math.Min(160.0, Math.Round(baseHeight + (maxLines - 1) * 15.0, 1));
        }

        public static string EscapeCellText(string text) {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            if (text.IndexOf('_') >= 0) text = EscPattern.Replace(text, "_x005F_");
            var sb = new StringBuilder(text.Length + 8);
            for (int i = 0; i < text.Length; i++) {
                char c = text[i];
                switch (c) {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    case '\'': sb.Append("&apos;"); break;
                    default: sb.Append(c); break;
                }
            }
            return sb.ToString();
        }
    }
}
'@
}

function Get-DisplayTextWidth {
    param([string]$Text)
    Initialize-SheetUtil
    [DatabaseInsights.SheetUtil]::DisplayWidth($Text)
}

function Get-WrappedRowHeight {
    param([string[]]$Row, [int[]]$Widths, [double]$BaseHeight = 21.0)
    Initialize-SheetUtil
    [DatabaseInsights.SheetUtil]::WrappedRowHeight($Row, $Widths, $BaseHeight)
}

function New-InsightPicture {
    param([Parameter(Mandatory)][Drawing.Image]$Image)

    if ($Image.Width -lt 16 -or $Image.Height -lt 16 -or [long]$Image.Width * $Image.Height -gt 40000000) {
        throw '画像は縦横ともに16ピクセル以上、合計4,000万画素以内にしてください。'
    }
    $stream = [IO.MemoryStream]::new()
    try {
        # ファイル由来の位置情報などのメタデータを引き継がない。
        $bitmap = [Drawing.Bitmap]::new($Image)
        try { $bitmap.Save($stream, [Drawing.Imaging.ImageFormat]::Png) }
        finally { $bitmap.Dispose() }
        $bytes = $stream.ToArray()
        $sha = [Security.Cryptography.SHA256]::Create()
        try { $hash = [BitConverter]::ToString($sha.ComputeHash($bytes)) }
        finally { $sha.Dispose() }
        [pscustomobject]@{ Width = $Image.Width; Height = $Image.Height; Bytes = $bytes; Hash = $hash }
    }
    finally { $stream.Dispose() }
}

function ConvertFrom-InsightTable {
    param([string]$Text, [switch]$FromImage)

    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $lines = $Text.TrimStart("`r", "`n").TrimEnd("`r", "`n") -split '\r\n?|\n'
    if ($lines.Count -lt 2 -or $lines.Count -gt 10001) {
        throw '先頭の見出しとデータ行（1～10,000行）をまとめて貼り付けてください。'
    }
    $rows = [Collections.Generic.List[object]]::new()
    foreach ($line in $lines) {
        $cells = $line.Split([char]9)
        if (!$rows.Count -and ($cells.Count -lt 2 -or $cells.Count -gt 26)) {
            throw 'タブ区切りの2～26列に対応しています。区切りがない場合は画像だけで保存できます。'
        }
        if ($rows.Count -and $cells.Count -ne $rows[0].Count) {
            throw "$($rows.Count + 1) 行目の列数が見出しと異なります。SQL内の改行やタブを確認してください。"
        }
        foreach ($cell in $cells) {
            if ($cell.Length -gt 32767 -or $cell -match '[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]') {
                throw "$($rows.Count + 1) 行目にExcelで扱えない文字または32,767文字を超える値があります。"
            }
        }
        $rows.Add($cells)
    }
    [pscustomobject]@{ Rows = $rows; Text = $Text; FromImage = [bool]$FromImage }
}

function Remove-DuplicateTableRows {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return [pscustomobject]@{ Text = $Text; Removed = 0 } }
    $lines = $Text.TrimStart("`r", "`n").TrimEnd("`r", "`n") -split '\r\n?|\n'
    if ($lines.Count -lt 2) { return [pscustomobject]@{ Text = $Text; Removed = 0 } }
    $kept = [Collections.Generic.List[string]]::new()
    $kept.Add($lines[0])
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::Ordinal)
    $removed = 0
    for ($i = 1; $i -lt $lines.Count; $i++) {
        if ($seen.Add($lines[$i])) { $kept.Add($lines[$i]) }
        else { $removed++ }
    }
    [pscustomobject]@{ Text = ($kept -join "`r`n"); Removed = $removed }
}

function Get-MissingInsightData {
    param($Report)
    $tabs = $Report.Sections[1..5]
    if ($Report.Mode -eq 'Picture') {
        $missing = @($tabs | Where-Object { !$_.Pictures.Count })
        if ($missing.Count -eq 5) { throw '分析タブの画像を1枚以上追加してください。' }
        foreach ($section in $missing) { $section.Name }
        return
    }
    if ($Report.Mode -eq 'Editable') {
        if (!($tabs | Where-Object { $_.Table -or $_.Graph })) {
            throw '分析タブで表またはグラフを1つ以上反映してください。画像だけでは再現できません。'
        }
        foreach ($section in $tabs) {
            if ($section.Table) { Assert-InsightHeaders $section.Table $section.Name }
            elseif (!$section.Graph) { $section.Name; continue }
            else { "$($section.Name)（表）" }
            if (!$section.Graph -and !$Report.Sections[0].Graph) { "$($section.Name)（グラフ）" }
        }
        return
    }
    if ($Report.Mode -eq 'Both') {
        if (!($tabs | Where-Object { $_.Table -or $_.Graph -or $_.Pictures.Count })) {
            throw '分析タブに表・グラフ・画像のいずれかを1つ以上追加してください。'
        }
        foreach ($section in $tabs) {
            if ($section.Table) { Assert-InsightHeaders $section.Table $section.Name }
            $hasEdit = ($null -ne $section.Table) -or ($null -ne $section.Graph)
            $hasPic = $section.Pictures.Count -gt 0
            if (!$hasEdit -and !$hasPic) { $section.Name; continue }
            if (!$section.Table) { "$($section.Name)（表）" }
            if (!$section.Graph -and !$Report.Sections[0].Graph) { "$($section.Name)（グラフ）" }
            if (!$hasPic) { "$($section.Name)（画像）" }
        }
        return
    }
    throw '出力モードを確認してください。'
}

function ConvertTo-CellText {
    param([string]$Text)
    # Excel が _xHHHH_ を制御文字に展開しないようにする。
    if (!('DatabaseInsights.SheetUtil' -as [type])) { Initialize-SheetUtil }
    [DatabaseInsights.SheetUtil]::EscapeCellText($Text)
}

function New-TextCell {
    param([string]$Ref, [string]$Text, [int]$Style)
    # SQL や識別子は必ずリテラル。外部の文字列を数式として挿入しない。
    if (!('DatabaseInsights.SheetUtil' -as [type])) { Initialize-SheetUtil }
    '<c r="{0}" s="{1}" t="inlineStr"><is><t xml:space="preserve">{2}</t></is></c>' -f $Ref, $Style, [DatabaseInsights.SheetUtil]::EscapeCellText($Text)
}

function Write-BookEntry {
    param($Archive, [string]$Path, $Content)
    $entry = $Archive.CreateEntry($Path)
    $stream = $entry.Open()
    try {
        if ($Content -is [byte[]]) { $bytes = $Content }
        else { $bytes = [Text.Encoding]::UTF8.GetBytes([string]$Content) }
        $stream.Write($bytes, 0, $bytes.Length)
    }
    finally { $stream.Dispose() }
}

function Get-PicturePages {
    param($Report, [string]$Suffix = '')
    # A4縦の印刷範囲を超えるときは次のシートに送る。画像の途中で改ページしない。
    $common = $Report.Sections[0].Pictures
    foreach ($section in $Report.Sections[1..5]) {
        $pictures = $section.Pictures.ToArray()
        if ($pictures.Count -and $common.Count) { $pictures = @($common[0]) + $pictures }
        $page = 1
        $blocks = [Collections.Generic.List[object]]::new()
        $top = 0
        $baseName = if ($Suffix) { "$($section.Name) $Suffix" } else { $section.Name }
        $name = $baseName
        foreach ($picture in $pictures) {
            $scale = [Math]::Min(1160.0 / $picture.Width, 1400.0 / $picture.Height)
            $height = [int][Math]::Round($picture.Height * $scale)
            if ($top + $height -gt 1420) {
                [pscustomobject]@{ Kind = 'Picture'; Name = $name; Blocks = $blocks; Height = $top; Table = $null; Graph = $null; IsSource = $false }
                $page++
                $name = if ($Suffix) { "$($section.Name) ($Suffix$page)" } else { "$($section.Name) ($page)" }
                $blocks = [Collections.Generic.List[object]]::new()
                $top = 0
            }
            $blocks.Add([pscustomobject]@{
                Image  = $picture; Top = $top
                Width  = [int][Math]::Round($picture.Width * $scale)
                Height = $height
            })
            $top += $height + 12
        }
        [pscustomobject]@{ Kind = 'Picture'; Name = $name; Blocks = $blocks; Height = $top; Table = $null; Graph = $null; IsSource = $false }
    }
}

function Get-InsightPages {
    param($Report)

    if ($Report.Mode -eq 'Editable') {
        Get-EditablePages $Report
        return
    }
    if ($Report.Mode -eq 'Both') {
        Get-EditablePages $Report
        Get-PicturePages $Report -Suffix '画像'
        return
    }

    Get-PicturePages $Report
    foreach ($section in $Report.Sections[1..5]) {
        if ($null -ne $section.Table) {
            [pscustomobject]@{ Kind = 'Detail'; Name = "$($section.Name) 明細"; Table = $section.Table; Graph = $null; IsSource = $false }
        }
    }
}

function Write-PictureSheet {
    param($Archive, $Report, $Page, $Index, $Media)
    $name = $Page.Name
    $last = 5 + [int][Math]::Ceiling($Page.Height / 20.0)
    $orientation = if ($Page.Height -le 730) { 'landscape' } else { 'portrait' }
    $drawing = ''
    $notice = ''
    if (!$Page.Blocks.Count) {
        $notice = '<row r="5" ht="26" customHeight="1">' + (New-TextCell B5 '未取得' 4) + '</row>'
    }
    else {
        $drawing = '<drawing r:id="rId1"/>'
        $anchors = [Text.StringBuilder]::new()
        $links = [Text.StringBuilder]::new()
        $id = 0
        foreach ($block in $Page.Blocks) {
            $id++
            $mediaKey = if ($block.Image.PSObject.Properties['Hash'] -and $block.Image.Hash) {
                $block.Image.Hash
            } else {
                $sha = [Security.Cryptography.SHA256]::Create()
                try { [BitConverter]::ToString($sha.ComputeHash($block.Image.Bytes)) }
                finally { $sha.Dispose() }
            }
            if (!$Media.ContainsKey($mediaKey)) {
                $mediaId = $Media.Count + 1
                $Media[$mediaKey] = $mediaId
                Write-BookEntry $Archive "xl/media/image$mediaId.png" $block.Image.Bytes
            }
            $mediaId = $Media[$mediaKey]
            [void]$links.Append("<Relationship Id='rId$id' Type='$officeRel/image' Target='../media/image$mediaId.png'/>")
            # 1px = 9525 EMU (96dpi)。行の途中から配置し、スクロールした続きの余白を揃える。
            $row = 4 + [int][Math]::Floor($block.Top / 20.0)
            $offset = ($block.Top % 20) * 9525
            $cx = $block.Width * 9525
            $cy = $block.Height * 9525
            $safeName = [Security.SecurityElement]::Escape("$name $id")
            [void]$anchors.Append(@"
<xdr:oneCellAnchor>
 <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>$row</xdr:row><xdr:rowOff>$offset</xdr:rowOff></xdr:from>
 <xdr:ext cx="$cx" cy="$cy"/>
 <xdr:pic>
  <xdr:nvPicPr><xdr:cNvPr id="$id" name="$safeName"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>
  <xdr:blipFill><a:blip r:embed="rId$id"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>
  <xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="$cx" cy="$cy"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>
 </xdr:pic><xdr:clientData/>
</xdr:oneCellAnchor>
"@)
        }
        Write-BookEntry $Archive "xl/drawings/drawing$Index.xml" @"
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="$officeRel">$anchors</xdr:wsDr>
"@
        Write-BookEntry $Archive "xl/drawings/_rels/drawing$Index.xml.rels" "<Relationships xmlns='$packageRel'>$links</Relationships>"
        Write-BookEntry $Archive "xl/worksheets/_rels/sheet$Index.xml.rels" @"
<Relationships xmlns="$packageRel"><Relationship Id="rId1" Type="$officeRel/drawing" Target="../drawings/drawing$Index.xml"/></Relationships>
"@
    }
    Write-BookEntry $Archive "xl/worksheets/sheet$Index.xml" @"
<worksheet xmlns="$ss" xmlns:r="$officeRel">
 <sheetPr><tabColor rgb="FF164572"/><pageSetUpPr fitToPage="1"/></sheetPr>
 <dimension ref="A1:V$last"/>
 <sheetViews><sheetView workbookViewId="0" showGridLines="0" zoomScale="85"/></sheetViews>
 <sheetFormatPr defaultRowHeight="15" customHeight="1"/>
 <cols><col min="1" max="1" width="2.5" customWidth="1"/><col min="2" max="21" width="8.6" customWidth="1"/><col min="22" max="22" width="2.5" customWidth="1"/></cols>
 <sheetData>
  <row r="1" ht="6" customHeight="1"/>
  <row r="2" ht="28" customHeight="1">$(New-TextCell B2 "DB 負荷分析　 $name" 1)$(New-TextCell M2 'CloudWatch Database Insights' 2)</row>
  <row r="3" ht="3" customHeight="1"><c r="B3" s="3"/></row>
  <row r="4" ht="25" customHeight="1">$(New-TextCell B4 "DB　$($Report.Instance)" 4)$(New-TextCell J4 "対象期間　$($Report.Period)" 5)</row>
  $notice
 </sheetData>
 <mergeCells count="5"><mergeCell ref="B2:L2"/><mergeCell ref="M2:U2"/><mergeCell ref="B3:U3"/><mergeCell ref="B4:I4"/><mergeCell ref="J4:U4"/></mergeCells>
 <printOptions horizontalCentered="1"/>
 $margins
 <pageSetup paperSize="9" orientation="$orientation" fitToWidth="1" fitToHeight="1"/>
 $drawing
</worksheet>
"@
    "`$A`$1:`$V`$$last"
}

function Write-DetailSheet {
    param($Archive, $Page, $Index)
    Initialize-SheetUtil
    $rows = $Page.Table.Rows
    $count = $rows[0].Count
    $colNames = @(for ($i = 0; $i -lt $count; $i++) { ConvertTo-ColumnName ($i + 1) })
    $end = $colNames[$count - 1]
    $widths = [int[]]::new($count)
    # 画面上の表記（桁、先頭のゼロ、< 0.01 など）を明細にも残す。
    foreach ($row in $rows) {
        for ($i = 0; $i -lt $count; $i++) {
            $length = [DatabaseInsights.SheetUtil]::DisplayWidth($row[$i])
            $widths[$i] = [Math]::Max($widths[$i], [Math]::Min(84, [Math]::Max(18, $length + 6)))
        }
    }
    $columns = for ($i = 0; $i -lt $count; $i++) {
        '<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($i + 1), $widths[$i]
    }
    $data = [Text.StringBuilder]::new($rows.Count * $count * 48)
    $n = 0
    foreach ($row in $rows) {
        $n++
        $style = if ($n -eq 1) { 6 } else { 7 + $n % 2 }
        $ht = if ($n -eq 1) { 25.0 } else { [DatabaseInsights.SheetUtil]::WrappedRowHeight($row, $widths, 21.0) }
        $rowAttr = if ($ht -ne 21.0) { " ht='$ht' customHeight='1'" } else { '' }
        [void]$data.Append("<row r='$n'$rowAttr>")
        for ($i = 0; $i -lt $count; $i++) {
            [void]$data.Append('<c r="').Append($colNames[$i]).Append($n).Append('" s="').Append($style).Append('" t="inlineStr"><is><t xml:space="preserve">').Append([DatabaseInsights.SheetUtil]::EscapeCellText($row[$i])).Append('</t></is></c>')
        }
        [void]$data.Append('</row>')
    }
    Write-BookEntry $Archive "xl/worksheets/sheet$Index.xml" @"
<worksheet xmlns="$ss">
 <sheetPr><tabColor rgb="FF7296AF"/><pageSetUpPr fitToPage="1"/></sheetPr>
 <dimension ref="A1:$end$n"/>
 <sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
 <sheetFormatPr defaultRowHeight="21" customHeight="1"/>
 <cols>$columns</cols><sheetData>$data</sheetData>
 <autoFilter ref="A1:$end$n"/>
 $margins
 <pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>
</worksheet>
"@
    "`$A`$1:`$$end`$$n"
}

function Write-InsightPackage {
    param($Archive, $Report)
    Initialize-SheetUtil
    $ss = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $officeRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $packageRel = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $margins = '<pageMargins left="0.25" right="0.25" top="0.3" bottom="0.3" header="0.1" footer="0.1"/>'
    $typePrefix = 'application/vnd.openxmlformats-officedocument'
    $media = @{}
    $sheets = [Text.StringBuilder]::new()
    $links = [Text.StringBuilder]::new()
    $areas = [Text.StringBuilder]::new()
    $types = [Text.StringBuilder]::new()
    $index = 0
    $hasEditable = ($Report.Mode -eq 'Editable' -or $Report.Mode -eq 'Both')
    foreach ($page in Get-InsightPages $Report) {
        $index++
        $name = $page.Name
        $safeSheet = [Security.SecurityElement]::Escape($name)
        $quotedSheet = "'" + $safeSheet.Replace("'", "''") + "'"
        $repeatTitle = $false
        if ($page.Kind -eq 'Editable') {
            $area = Write-EditableSheet $Archive $Report $page $index
            if ($page.Table -and !$page.IsSource) {
                [void]$types.Append("<Override PartName='/xl/tables/table$index.xml' ContentType='$typePrefix.spreadsheetml.table+xml'/>")
            }
            if ($page.Graph) {
                [void]$types.Append("<Override PartName='/xl/drawings/drawing$index.xml' ContentType='$typePrefix.drawing+xml'/>")
                [void]$types.Append("<Override PartName='/xl/charts/chart$index.xml' ContentType='$typePrefix.drawingml.chart+xml'/>")
            }
            if ($page.IsSource) { $repeatTitle = $true }
        }
        elseif ($page.Kind -eq 'Picture') {
            $area = Write-PictureSheet $Archive $Report $page $index $media
            if ($page.Blocks.Count) {
                [void]$types.Append("<Override PartName='/xl/drawings/drawing$index.xml' ContentType='$typePrefix.drawing+xml'/>")
            }
        }
        else {
            $area = Write-DetailSheet $Archive $page $index
            $repeatTitle = $true
        }
        [void]$sheets.Append("<sheet name='$safeSheet' sheetId='$index' r:id='rId$index'/>")
        [void]$links.Append("<Relationship Id='rId$index' Type='$officeRel/worksheet' Target='worksheets/sheet$index.xml'/>")
        [void]$areas.Append("<definedName name='_xlnm.Print_Area' localSheetId='$($index - 1)'>$quotedSheet!$area</definedName>")
        if ($repeatTitle) {
            [void]$areas.Append("<definedName name='_xlnm.Print_Titles' localSheetId='$($index - 1)'>$quotedSheet!`$1:`$1</definedName>")
        }
        [void]$types.Append("<Override PartName='/xl/worksheets/sheet$index.xml' ContentType='$typePrefix.spreadsheetml.worksheet+xml'/>")
    }
    Write-BookEntry $Archive '[Content_Types].xml' @"
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
 <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
 <Default Extension="xml" ContentType="application/xml"/>
 <Default Extension="png" ContentType="image/png"/>
 <Override PartName="/xl/workbook.xml" ContentType="$typePrefix.spreadsheetml.sheet.main+xml"/>
 <Override PartName="/xl/styles.xml" ContentType="$typePrefix.spreadsheetml.styles+xml"/>
 $($types.ToString())
</Types>
"@
    Write-BookEntry $Archive '_rels/.rels' "<Relationships xmlns='$packageRel'><Relationship Id='rId1' Type='$officeRel/officeDocument' Target='xl/workbook.xml'/></Relationships>"
    Write-BookEntry $Archive 'xl/workbook.xml' @"
<workbook xmlns="$ss" xmlns:r="$officeRel">
 <workbookPr autoCompressPictures="0"/><bookViews><workbookView activeTab="0"/></bookViews>
 <sheets>$($sheets.ToString())</sheets><definedNames>$($areas.ToString())</definedNames>
</workbook>
"@
    Write-BookEntry $Archive 'xl/_rels/workbook.xml.rels' "<Relationships xmlns='$packageRel'>$($links.ToString())<Relationship Id='styles' Type='$officeRel/styles' Target='styles.xml'/></Relationships>"
    $numFmts = [Text.StringBuilder]::new()
    $numberStyles = [Text.StringBuilder]::new()
    $numFmtsXml = ''
    $styleCount = 9
    if ($hasEditable) {
        # 検証済みの桁数からのみ表示形式を生成し、入力中の書式文字を解釈させない。
        for ($digits = 0; $digits -le 14; $digits++) {
            $code = if ($digits) { '0.' + '0' * $digits } else { '0' }
            $format = 164 + $digits
            [void]$numFmts.Append("<numFmt numFmtId='$format' formatCode='$code'/>")
            foreach ($fill in 0, 4) {
                [void]$numberStyles.Append("<xf xfId='0' fontId='3' fillId='$fill' borderId='1' numFmtId='$format' applyNumberFormat='1' applyFont='1' applyFill='1' applyBorder='1' applyAlignment='1'><alignment horizontal='right' indent='1' vertical='center'/></xf>")
                $styleCount++
            }
        }
        $numFmtsXml = "<numFmts count='15'>$($numFmts.ToString())</numFmts>"
    }
    Write-BookEntry $Archive 'xl/styles.xml' @"
<styleSheet xmlns="$ss">
 $numFmtsXml
 <fonts count="5">
  <font><sz val="11"/><name val="Calibri"/></font>
  <font><b/><sz val="16"/><color rgb="FF142E49"/><name val="Yu Gothic UI"/></font>
  <font><sz val="11"/><color rgb="FF355D7E"/><name val="Yu Gothic UI"/></font>
  <font><sz val="11"/><color rgb="FF1A3146"/><name val="Yu Gothic UI"/></font>
  <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Yu Gothic UI"/></font>
 </fonts>
 <fills count="5">
  <fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
  <fill><patternFill patternType="solid"><fgColor rgb="FF1373AB"/></patternFill></fill>
  <fill><patternFill patternType="solid"><fgColor rgb="FF164572"/></patternFill></fill>
  <fill><patternFill patternType="solid"><fgColor rgb="FFF1F6FA"/></patternFill></fill>
 </fills>
 <borders count="3">
  <border/>
  <border><bottom style="thin"><color rgb="FFDCE4EC"/></bottom></border>
  <border><bottom style="medium"><color rgb="FF0F3558"/></bottom></border>
 </borders>
 <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
 <cellXfs count="$styleCount">
  <xf xfId="0" fontId="0" fillId="0" borderId="0" numFmtId="0"/>
  <xf xfId="0" fontId="1" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>
  <xf xfId="0" fontId="2" applyFont="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
  <xf xfId="0" fillId="2" applyFill="1"/>
  <xf xfId="0" fontId="3" applyFont="1" applyAlignment="1"><alignment vertical="center" shrinkToFit="1"/></xf>
  <xf xfId="0" fontId="3" applyFont="1" applyAlignment="1"><alignment vertical="center" horizontal="right" shrinkToFit="1"/></xf>
  <xf xfId="0" fontId="4" fillId="3" borderId="2" applyFill="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" horizontal="center" wrapText="1"/></xf>
  <xf xfId="0" fontId="3" borderId="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" indent="1" wrapText="1"/></xf>
  <xf xfId="0" fontId="3" fillId="4" borderId="1" applyFill="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" indent="1" wrapText="1"/></xf>
  $($numberStyles.ToString())
 </cellXfs>
 <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>
"@
}

function Export-InsightReport {
    param(
        [Parameter(Mandatory)]$Report,
        [Parameter(Mandatory)][string]$Path,
        [switch]$AllowIncomplete
    )
    foreach ($field in $Report.Instance, $Report.Period) {
        if ([string]::IsNullOrWhiteSpace($field) -or $field.Length -gt 128 -or $field -match '[\p{Cc}\ufffe\uffff]') {
            throw 'DBインスタンスと対象期間をそれぞれ128文字以内の1行で指定してください。'
        }
    }
    $missing = @(Get-MissingInsightData $Report)
    if ($missing.Count -and !$AllowIncomplete) { throw "未取得の項目があります。$($missing -join '、')" }
    $target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
    if ([IO.Path]::GetExtension($target) -ine '.xlsx') { throw '保存先の拡張子は .xlsx にしてください。' }
    if ([IO.File]::Exists($target)) { throw '同名のファイルがあります。別の名前を指定してください。' }

    # 同一ディレクトリで生成し、書き込み完了後に上書きなしで発行する。
    $temp = Join-Path ([IO.Path]::GetDirectoryName($target)) ([IO.Path]::GetRandomFileName())
    $file = [IO.File]::Open($temp, 'CreateNew', 'Write', 'None')
    try {
        try {
            $zip = [IO.Compression.ZipArchive]::new($file, 'Create', $true)
            try { Write-InsightPackage $zip $Report }
            finally { $zip.Dispose() }
        }
        finally { $file.Dispose() }
        [IO.File]::Move($temp, $target)
    }
    finally { if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) } }
}
