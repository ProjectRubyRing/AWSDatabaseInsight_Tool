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
        [pscustomobject]@{ Width = $Image.Width; Height = $Image.Height; Bytes = $stream.ToArray() }
    }
    finally { $stream.Dispose() }
}

function ConvertFrom-InsightTable {
    param([string]$Text, [switch]$FromImage)

    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    $lines = $Text.TrimEnd("`r", "`n") -split '\r\n?|\n'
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

function Get-MissingInsightData {
    param($Report)
    $tabs = $Report.Sections[1..5]
    if ($Report.Mode -eq 'Picture') {
        $missing = @($tabs | Where-Object { !$_.Pictures.Count })
        if ($missing.Count -eq 5) { throw '分析タブの画像を1枚以上追加してください。' }
        foreach ($section in $missing) { $section.Name }
        return
    }
    if ($Report.Mode -ne 'Editable') { throw '出力モードを確認してください。' }
    if (!($tabs | Where-Object { $_.Table -or $_.Graph })) {
        throw '分析タブで表またはグラフを1つ以上反映してください。画像だけでは再現できません。'
    }
    foreach ($section in $tabs) {
        if ($section.Table) { Assert-InsightHeaders $section.Table $section.Name }
        elseif (!$section.Graph) { $section.Name; continue }
        else { "$($section.Name)（表）" }
        if (!$section.Graph -and !$Report.Sections[0].Graph) { "$($section.Name)（グラフ）" }
    }
}

function ConvertTo-CellText {
    param([string]$Text)
    # Excel が _xHHHH_ を制御文字に展開しないようにする。
    [Security.SecurityElement]::Escape(($Text -creplace '_(?=[xX][0-9A-Fa-f]{4}_)', '_x005F_'))
}

function New-TextCell {
    param([string]$Ref, [string]$Text, [int]$Style)
    # SQL や識別子は必ずリテラル。外部の文字列を数式として挿入しない。
    '<c r="{0}" s="{1}" t="inlineStr"><is><t xml:space="preserve">{2}</t></is></c>' -f $Ref, $Style, (ConvertTo-CellText $Text)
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

function Get-InsightPages {
    param($Report)

    if ($Report.Mode -eq 'Editable') {
        Get-EditablePages $Report
        return
    }

    # A4縦の印刷範囲を超えるときは次のシートに送る。画像の途中で改ページしない。
    $common = $Report.Sections[0].Pictures
    foreach ($section in $Report.Sections[1..5]) {
        $pictures = $section.Pictures.ToArray()
        if ($pictures.Count -and $common.Count) { $pictures = @($common[0]) + $pictures }
        $page = 1
        $blocks = [Collections.Generic.List[object]]::new()
        $top = 0
        $name = $section.Name
        foreach ($picture in $pictures) {
            $scale = [Math]::Min(1160.0 / $picture.Width, 1400.0 / $picture.Height)
            $height = [int][Math]::Round($picture.Height * $scale)
            if ($top + $height -gt 1420) {
                [pscustomobject]@{ Name = $name; Blocks = $blocks; Height = $top; Table = $null }
                $page++
                $name = "$($section.Name) ($page)"
                $blocks = [Collections.Generic.List[object]]::new()
                $top = 0
            }
            $blocks.Add([pscustomobject]@{
                Image = $picture; Top = $top
                Width = [int][Math]::Round($picture.Width * $scale)
                Height = $height
            })
            $top += $height + 12
        }
        [pscustomobject]@{ Name = $name; Blocks = $blocks; Height = $top; Table = $null }
    }
    foreach ($section in $Report.Sections[1..5]) {
        if ($null -ne $section.Table) {
            [pscustomobject]@{ Name = "$($section.Name) 明細"; Table = $section.Table }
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
            if (!$Media.ContainsKey($block.Image)) {
                $mediaId = $Media.Count + 1
                $Media[$block.Image] = $mediaId
                Write-BookEntry $Archive "xl/media/image$mediaId.png" $block.Image.Bytes
            }
            $mediaId = $Media[$block.Image]
            [void]$links.Append("<Relationship Id='rId$id' Type='$officeRel/image' Target='../media/image$mediaId.png'/>")
            # 1px = 9525 EMU (96dpi)。行の途中から配置し、スクロールした続きの余白を揃える。
            $row = 4 + [int][Math]::Floor($block.Top / 20.0)
            $offset = ($block.Top % 20) * 9525
            $cx = $block.Width * 9525
            $cy = $block.Height * 9525
            [void]$anchors.Append(@"
<xdr:oneCellAnchor>
 <xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>$row</xdr:row><xdr:rowOff>$offset</xdr:rowOff></xdr:from>
 <xdr:ext cx="$cx" cy="$cy"/>
 <xdr:pic>
  <xdr:nvPicPr><xdr:cNvPr id="$id" name="$name $id"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>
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
    $rows = $Page.Table.Rows
    $count = $rows[0].Count
    $end = [char](64 + $count)
    $widths = [int[]]::new($count)
    # 画面上の表記（桁、先頭のゼロ、< 0.01 など）を明細にも残す。
    foreach ($row in $rows) {
        for ($i = 0; $i -lt $count; $i++) {
            $length = ($row[$i] -replace '[^\x00-\x7f]', 'xx').Length
            $widths[$i] = [Math]::Max($widths[$i], [Math]::Min(84, [Math]::Max(18, $length + 6)))
        }
    }
    $columns = for ($i = 0; $i -lt $count; $i++) {
        '<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($i + 1), $widths[$i]
    }
    $data = [Text.StringBuilder]::new()
    $n = 0
    foreach ($row in $rows) {
        $n++
        $style = if ($n -eq 1) { 6 } else { 7 + $n % 2 }
        [void]$data.Append("<row r='$n'>")
        for ($i = 0; $i -lt $count; $i++) {
            $ref = [string][char](65 + $i) + $n
            [void]$data.Append((New-TextCell $ref $row[$i] $style))
        }
        [void]$data.Append('</row>')
    }
    Write-BookEntry $Archive "xl/worksheets/sheet$Index.xml" @"
<worksheet xmlns="$ss">
 <sheetPr><tabColor rgb="FF7296AF"/><pageSetUpPr fitToPage="1"/></sheetPr>
 <dimension ref="A1:$end$n"/>
 <sheetViews><sheetView workbookViewId="0" showGridLines="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>
 <sheetFormatPr defaultRowHeight="21"/>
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
    $ss = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $officeRel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $packageRel = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $margins = '<pageMargins left="0.25" right="0.25" top="0.3" bottom="0.3" header="0.1" footer="0.1"/>'
    $typePrefix = 'application/vnd.openxmlformats-officedocument'
    $media = @{}
    $sheets = $links = $areas = $types = ''
    $index = 0
    foreach ($page in Get-InsightPages $Report) {
        $index++
        $name = $page.Name
        if ($Report.Mode -eq 'Editable') {
            $area = Write-EditableSheet $Archive $Report $page $index
            if ($page.Table -and !$page.IsSource) {
                $types += "<Override PartName='/xl/tables/table$index.xml' ContentType='$typePrefix.spreadsheetml.table+xml'/>"
            }
            if ($page.Graph) {
                $types += "<Override PartName='/xl/drawings/drawing$index.xml' ContentType='$typePrefix.drawing+xml'/>"
                $types += "<Override PartName='/xl/charts/chart$index.xml' ContentType='$typePrefix.drawingml.chart+xml'/>"
            }
        }
        elseif ($null -eq $page.Table) {
            $area = Write-PictureSheet $Archive $Report $page $index $media
            if ($page.Blocks.Count) {
                $types += "<Override PartName='/xl/drawings/drawing$index.xml' ContentType='$typePrefix.drawing+xml'/>"
            }
        }
        else {
            $area = Write-DetailSheet $Archive $page $index
        }
        $sheets += "<sheet name='$name' sheetId='$index' r:id='rId$index'/>"
        $links += "<Relationship Id='rId$index' Type='$officeRel/worksheet' Target='worksheets/sheet$index.xml'/>"
        $areas += "<definedName name='_xlnm.Print_Area' localSheetId='$($index - 1)'>'$name'!$area</definedName>"
        $types += "<Override PartName='/xl/worksheets/sheet$index.xml' ContentType='$typePrefix.spreadsheetml.worksheet+xml'/>"
    }
    Write-BookEntry $Archive '[Content_Types].xml' @"
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
 <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
 <Default Extension="xml" ContentType="application/xml"/>
 <Default Extension="png" ContentType="image/png"/>
 <Override PartName="/xl/workbook.xml" ContentType="$typePrefix.spreadsheetml.sheet.main+xml"/>
 <Override PartName="/xl/styles.xml" ContentType="$typePrefix.spreadsheetml.styles+xml"/>
 $types
</Types>
"@
    Write-BookEntry $Archive '_rels/.rels' "<Relationships xmlns='$packageRel'><Relationship Id='rId1' Type='$officeRel/officeDocument' Target='xl/workbook.xml'/></Relationships>"
    Write-BookEntry $Archive 'xl/workbook.xml' @"
<workbook xmlns="$ss" xmlns:r="$officeRel">
 <workbookPr autoCompressPictures="0"/><bookViews><workbookView activeTab="0"/></bookViews>
 <sheets>$sheets</sheets><definedNames>$areas</definedNames>
</workbook>
"@
    Write-BookEntry $Archive 'xl/_rels/workbook.xml.rels' "<Relationships xmlns='$packageRel'>$links<Relationship Id='styles' Type='$officeRel/styles' Target='styles.xml'/></Relationships>"
    $numFmts = $numberStyles = ''
    $styleCount = 9
    if ($Report.Mode -eq 'Editable') {
        # 検証済みの桁数からのみ表示形式を生成し、入力中の書式文字を解釈させない。
        for ($digits = 0; $digits -le 14; $digits++) {
            $code = if ($digits) { '0.' + '0' * $digits } else { '0' }
            $format = 164 + $digits
            $numFmts += "<numFmt numFmtId='$format' formatCode='$code'/>"
            foreach ($fill in 0, 4) {
                $numberStyles += "<xf xfId='0' fontId='3' fillId='$fill' numFmtId='$format' applyNumberFormat='1' applyFont='1' applyFill='1' applyAlignment='1'><alignment horizontal='right' indent='1' vertical='center'/></xf>"
                $styleCount++
            }
        }
        $numFmts = "<numFmts count='15'>$numFmts</numFmts>"
    }
    Write-BookEntry $Archive 'xl/styles.xml' @"
<styleSheet xmlns="$ss">
 $numFmts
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
 <borders count="1"><border/></borders>
 <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
 <cellXfs count="$styleCount">
  <xf xfId="0" fontId="0" fillId="0" borderId="0" numFmtId="0"/>
  <xf xfId="0" fontId="1" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>
  <xf xfId="0" fontId="2" applyFont="1" applyAlignment="1"><alignment vertical="center" horizontal="right"/></xf>
  <xf xfId="0" fillId="2" applyFill="1"/>
  <xf xfId="0" fontId="3" applyFont="1" applyAlignment="1"><alignment vertical="center" shrinkToFit="1"/></xf>
  <xf xfId="0" fontId="3" applyFont="1" applyAlignment="1"><alignment vertical="center" horizontal="right" shrinkToFit="1"/></xf>
  <xf xfId="0" fontId="4" fillId="3" applyFill="1" applyFont="1" applyAlignment="1"><alignment vertical="center" horizontal="center" wrapText="1"/></xf>
  <xf xfId="0" fontId="3" applyFont="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
  <xf xfId="0" fontId="3" fillId="4" applyFill="1" applyFont="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
  $numberStyles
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
