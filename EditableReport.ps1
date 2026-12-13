#requires -Version 5.1
# Report.ps1 のパッケージ処理とセルのエスケープを共用する。

function Assert-InsightHeaders {
    param($Table, $Name)
    $seen = @{}
    foreach ($header in $Table.Rows[0]) {
        $key = $header.Trim()
        if (!$key -or $header.Length -gt 255 -or $seen.ContainsKey($key)) {
            throw "$Name の見出しは空欄・重複を避け、各列255文字以内にしてください。"
        }
        $seen[$key] = $true
    }
}

function ConvertFrom-InsightGraph {
    param([string]$Text, [switch]$FromImage, [string[]]$Colors = @())
    $data = ConvertFrom-InsightTable $Text -FromImage:$FromImage
    if (!$data) { return }
    Assert-InsightHeaders $data 'グラフ'
    $rows = $data.Rows
    $line = -1
    for ($column = 1; $column -lt $rows[0].Count; $column++) {
        if ($rows[0][$column].Trim() -match '^(最大\s*|Max\s*)?vCPUs?$') {
            if ($line -ge 0) { throw '最大 vCPU の列は1つだけ指定してください。' }
            $line = $column
        }
        $hasValue = $false
        for ($i = 1; $i -lt $rows.Count; $i++) {
            if ([string]::IsNullOrWhiteSpace($rows[$i][0])) { throw "$($i + 1) 行目の時刻が空です。" }
            $value = $rows[$i][$column].Trim()
            if ($value -eq '') { continue }
            if ($value -notmatch '^[0-9]+(?:\.[0-9]+)?$' -or $value.Replace('.', '').Length -gt 15) {
                throw "$($i + 1) 行目の $($column + 1) 列目は0以上の半角数値（15桁以内）か空欄にしてください。"
            }
            $hasValue = $true
        }
        if (!$hasValue) { throw "$($column + 1) 列目に数値がありません。" }
    }
    if ($line -gt 0 -and $rows[0].Count -eq 2) { throw '最大 vCPU 以外の負荷の系列を指定してください。' }
    [pscustomobject]@{ Data = $data; Line = $line; Colors = $Colors }
}

function Get-EditablePages {
    param($Report)
    # 同じグラフの参照先を一つにし、共通の時系列を編集すると全タブが更新されるようにする。
    $sources = [ordered]@{}
    foreach ($section in $Report.Sections[1..5]) {
        $owner = if ($section.Graph) { $section } else { $Report.Sections[0] }
        $graph = if ($section.Table -or $section.Graph) { $owner.Graph }
        $source = "$($owner.Name) 時系列"
        if ($graph) { $sources[$source] = $graph.Data }
        [pscustomobject]@{
            Name = $section.Name; Table = $section.Table; Graph = $graph
            IsSource = $false; Source = $source
        }
    }
    foreach ($source in $sources.Keys) {
        [pscustomobject]@{
            Name = $source; Table = $sources[$source]; Graph = $null; IsSource = $true
        }
    }
}

function Write-InsightChart {
    param($Archive, $Page, $Index, $Width)
    $graph = $Page.Graph
    $rows = $graph.Data.Rows
    $last = $rows.Count
    $count = $last - 1
    # シート名は定義済みのタブ名だけから組み立て、入力文字列を式に連結しない。
    $sheet = "'$($Page.Source)'!"
    $categories = [Text.StringBuilder]::new()
    for ($r = 1; $r -lt $last; $r++) {
        [void]$categories.Append(('<c:pt idx="{0}"><c:v>{1}</c:v></c:pt>' -f ($r-1), (ConvertTo-CellText $rows[$r][0])))
    }
    $palette = '25966B','1976BE','9554CC','E47C30','D74060','00A1B5','B19625','546B91'
    $bars = [Text.StringBuilder]::new()
    $line = ''
    $axes = '<c:axId val="1"/><c:axId val="2"/>'
    for ($i = 1; $i -lt $rows[0].Count; $i++) {
        $col = [char](65 + $i)
        $id = $i - 1
        $header = ConvertTo-CellText $rows[0][$i]
        $points = [Text.StringBuilder]::new()
        for ($r = 1; $r -lt $last; $r++) {
            $value = $rows[$r][$i].Trim()
            if ($value) { [void]$points.Append(('<c:pt idx="{0}"><c:v>{1}</c:v></c:pt>' -f ($r-1), $value)) }
        }
        $color = $palette[$id % $palette.Count]
        if ($id -lt $graph.Colors.Count -and $graph.Colors[$id] -match '^[0-9a-f]{6}$') { $color = $graph.Colors[$id] }
        $style = "<c:spPr><a:solidFill><a:srgbClr val='$color'/></a:solidFill></c:spPr>"
        if ($i -eq $graph.Line) {
            $style = '<c:spPr><a:ln w="25400"><a:solidFill><a:srgbClr val="25364A"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
        }
        $series = @"
<c:ser><c:idx val="$id"/><c:order val="$id"/>
 <c:tx><c:strRef><c:f>$sheet`$$col`$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>$header</c:v></c:pt></c:strCache></c:strRef></c:tx>
 $style
 <c:cat><c:strRef><c:f>$sheet`$A`$2:`$A`$$last</c:f><c:strCache><c:ptCount val="$count"/>$categories</c:strCache></c:strRef></c:cat>
 <c:val><c:numRef><c:f>$sheet`$$col`$2:`$$col`$$last</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="$count"/>$points</c:numCache></c:numRef></c:val>
</c:ser>
"@
        if ($i -eq $graph.Line) {
            $line = "<c:lineChart><c:grouping val='standard'/>$series$axes</c:lineChart>"
        }
        else { [void]$bars.Append($series) }
    }
    $chartNs = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
    $drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    $skip = [Math]::Max(1, [int][Math]::Ceiling($count / 10.0))
    Write-BookEntry $Archive "xl/charts/chart$Index.xml" @"
<c:chartSpace xmlns:c="$chartNs" xmlns:a="$drawingNs">
 <c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1200"/><a:t>データベース負荷（AAS）</a:t></a:r></a:p></c:rich></c:tx></c:title>
 <c:plotArea><c:layout/>
  <c:barChart><c:barDir val="col"/><c:grouping val="stacked"/>$bars<c:gapWidth val="30"/><c:overlap val="100"/>$axes</c:barChart>
  $line
  <c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/><c:crossAx val="2"/><c:tickLblSkip val="$skip"/></c:catAx>
  <c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/><c:crossBetween val="between"/></c:valAx>
 </c:plotArea><c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend><c:dispBlanksAs val="gap"/></c:chart>
</c:chartSpace>
"@
    Write-BookEntry $Archive "xl/drawings/drawing$Index.xml" @"
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="$drawingNs" xmlns:r="$officeRel">
 <xdr:twoCellAnchor editAs="oneCell">
  <xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
  <xdr:to><xdr:col>$Width</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>16</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>
  <xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="DB 負荷"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>
   <xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>
   <a:graphic><a:graphicData uri="$chartNs"><c:chart xmlns:c="$chartNs" r:id="rId1"/></a:graphicData></a:graphic>
  </xdr:graphicFrame><xdr:clientData/>
 </xdr:twoCellAnchor>
</xdr:wsDr>
"@
    Write-BookEntry $Archive "xl/drawings/_rels/drawing$Index.xml.rels" "<Relationships xmlns='$packageRel'><Relationship Id='rId1' Type='$officeRel/chart' Target='../charts/chart$Index.xml'/></Relationships>"
}

function Write-EditableSheet {
    param($Archive, $Report, $Page, $Index)
    $first = if ($Page.IsSource) { 1 } elseif ($Page.Graph) { 18 } else { 5 }
    $last = $first
    $count = 2
    $data = [Text.StringBuilder]::new()
    $links = $drawing = $tableParts = $filter = $bars = $merges = $pane = ''
    if ($Page.Table) {
        $rows = $Page.Table.Rows
        $count = $rows[0].Count
        $last = $first + $rows.Count - 1
    }
    $end = [char](64 + $count)
    $widths = [int[]]::new($count)
    $widths[0] = 32
    if ($Page.Table) {
        foreach ($row in $rows) {
            for ($i = 0; $i -lt $count; $i++) {
                $length = ($row[$i] -replace '[^\x00-\x7f]', 'xx').Length
                $widths[$i] = [Math]::Max($widths[$i], [Math]::Min(86, [Math]::Max(18, $length + 7)))
            }
        }
    }
    if (!$Page.IsSource) {
        $width = 0
        $span = 0
        while ($span -lt $count -and $width -lt 140) {
            $width += $widths[$span]
            $span++
        }
        if ($width -lt 140) { $widths[1] += 140 - $width }
        $right = [char](64 + $span)
        $note = 'グラフ未取得'
        if ($Page.Graph) {
            Write-InsightChart $Archive $Page $Index $span
            $links = "<Relationship Id='graph' Type='$officeRel/drawing' Target='../drawings/drawing$Index.xml'/>"
            $drawing = '<drawing r:id="graph"/>'
            $note = "グラフの参照先　$($Page.Source)"
            if ($Page.Graph.Data.FromImage) { $note += '　（画像からの推定値）' }
        }
        if ($Page.Table -and $Page.Table.FromImage) { $note += '　表は画像から読み取り' }
        [void]$data.Append(@"
<row r="1" ht="28" customHeight="1">$(New-TextCell A1 "DB 負荷分析　 $($Page.Name)" 1)</row>
<row r="2" ht="3" customHeight="1"><c r="A2" s="3"/></row>
<row r="3">$(New-TextCell A3 "DB　$($Report.Instance)　　対象期間　$($Report.Period)" 4)</row>
<row r="4">$(New-TextCell A4 $note 4)</row>
"@)
        $merges = "<mergeCells>" + ((1..4 | ForEach-Object { "<mergeCell ref='A$_`:$right$_'/>" }) -join '') + "</mergeCells>"
    }
    if (!$Page.Table) {
        [void]$data.Append("<row r='$first'>$(New-TextCell "A$first" '表未取得' 4)</row>")
    }
    else {
        $range = "A$first`:$end$last"
        $columns = for ($i = 0; $i -lt $count; $i++) {
            '<tableColumn id="{0}" name="{1}"/>' -f ($i+1), (ConvertTo-CellText $rows[0][$i])
        }
        if ($Page.IsSource) {
            $pane = '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            $filter = "<autoFilter ref='$range'/>"
        }
        else {
            $links += "<Relationship Id='table' Type='$officeRel/table' Target='../tables/table$Index.xml'/>"
            $tableParts = '<tableParts count="1"><tablePart r:id="table"/></tableParts>'
            Write-BookEntry $Archive "xl/tables/table$Index.xml" @"
<table xmlns="$ss" id="$Index" name="DBLoad_$Index" displayName="DBLoad_$Index" ref="$range" totalsRowShown="0">
 <autoFilter ref="$range"/><tableColumns count="$count">$columns</tableColumns>
 <tableStyleInfo name="TableStyleLight1" showFirstColumn="0" showLastColumn="0" showRowStripes="0" showColumnStripes="0"/>
</table>
"@
        }
        $numeric = [bool[]]::new($count)
        for ($i = 0; $i -lt $count; $i++) {
            $header = $rows[0][$i]
            $col = [char](65 + $i)
            $numeric[$i] = if ($Page.IsSource) { $i -gt 0 } else {
                $header -notmatch '識別子|(^|[^a-z])id($|[^a-z])|^SQL$|ステートメント|statement|ホスト|ユーザー|データベース|^(host|user|database)$'
            }
            if (!$Page.IsSource -and $numeric[$i] -and $header -match 'AAS|負荷|load') {
                $bars += @"
<conditionalFormatting sqref="$col$($first+1):$col$last"><cfRule type="dataBar" priority="$($i+1)">
 <dataBar minLength="0" maxLength="90"><cfvo type="num" val="0"/><cfvo type="max"/><color rgb="FF63B6DF"/></dataBar>
</cfRule></conditionalFormatting>
"@
            }
        }
        for ($n = $first; $n -le $last; $n++) {
            $row = $rows[$n - $first]
            $style = if ($n -eq $first) { 6 } else { 7 + ($n - $first - 1) % 2 }
            [void]$data.Append("<row r='$n'>")
            for ($i = 0; $i -lt $count; $i++) {
                $ref = [string][char](65 + $i) + $n
                $value = $row[$i].Trim()
                # 欠測は空セル。先頭ゼロ、長い番号、比較表記、式に見える文字は変換しない。
                if ($Page.IsSource -and $n -gt 1 -and $i -gt 0 -and !$value) { continue }
                if ($n -gt $first -and $numeric[$i] -and ($Page.IsSource -or
                    ($value -match '^-?(0|[1-9][0-9]*)(\.[0-9]+)?$' -and ($value -replace '[-.]','').Length -le 15))) {
                    $dot = $value.IndexOf('.')
                    $digits = if ($dot -lt 0) { 0 } else { $value.Length - $dot - 1 }
                    # styles.xml の数値書式は小数桁ごとに白・淡色の2行分。
                    $numberStyle = 9 + 2 * $digits + ($style - 7)
                    [void]$data.Append("<c r='$ref' s='$numberStyle' t='n'><v>$value</v></c>")
                }
                else { [void]$data.Append((New-TextCell $ref $row[$i] $style)) }
            }
            [void]$data.Append('</row>')
        }
    }
    if ($links) {
        Write-BookEntry $Archive "xl/worksheets/_rels/sheet$Index.xml.rels" "<Relationships xmlns='$packageRel'>$links</Relationships>"
    }
    $cols = for ($i = 0; $i -lt $count; $i++) {
        '<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($i+1), $widths[$i]
    }
    Write-BookEntry $Archive "xl/worksheets/sheet$Index.xml" @"
<worksheet xmlns="$ss" xmlns:r="$officeRel">
 <sheetPr><tabColor rgb="FF164572"/><pageSetUpPr fitToPage="1"/></sheetPr>
 <dimension ref="A1:$end$last"/>
 <sheetViews><sheetView workbookViewId="0" showGridLines="0" zoomScale="85">$pane</sheetView></sheetViews>
 <sheetFormatPr defaultRowHeight="21"/>
 <cols>$cols</cols><sheetData>$data</sheetData>
 $filter$merges$bars
 $margins
 <pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>
 $drawing$tableParts
</worksheet>
"@
    "`$A`$1:`$$end`$$last"
}
