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
        if ($rows[0][$column].Trim() -match '^(最大\s*|Max\s*)?vCPUs?(?:\s*[\(（][0-9]+(?:\.[0-9]+)?[\)）])?$') {
            if ($line -ge 0) { throw '最大 vCPU の列は1つだけ指定してください。' }
            $line = $column
        }
        $hasValue = $false
        for ($i = 1; $i -lt $rows.Count; $i++) {
            if ([string]::IsNullOrWhiteSpace($rows[$i][0])) { throw "$($i + 1) 行目の時刻が空です。" }
            $value = $rows[$i][$column].Trim()
            if ($value -eq '') { continue }
            if ($value -notmatch '^(?:0|[1-9][0-9]*)(?:\.[0-9]+)?$' -or $value.Replace('.', '').Length -gt 15) {
                throw "$($i + 1) 行目の $($column + 1) 列目は0以上の半角数値（15桁以内）か空欄にしてください。"
            }
            $hasValue = $true
        }
        if (!$hasValue) { throw "$($column + 1) 列目に数値がありません。" }
    }
    if ($line -gt 0 -and $rows[0].Count -eq 2) { throw '最大 vCPU 以外の負荷の系列を指定してください。' }
    $cleanColors = @(foreach ($c in $Colors) {
        if ($c -and $c -match '^[0-9a-fA-F]{6}$') { $c.ToUpperInvariant() }
    })
    [pscustomobject]@{ Data = $data; Line = $line; Colors = $cleanColors }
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
            Kind = 'Editable'; Name = $section.Name; Table = $section.Table; Graph = $graph
            IsSource = $false; Source = $source
        }
    }
    foreach ($source in $sources.Keys) {
        [pscustomobject]@{
            Kind = 'Editable'; Name = $source; Table = $sources[$source]; Graph = $null; IsSource = $true
        }
    }
}

function Get-NiceTickSkip {
    param([int]$Count)
    if ($Count -le 10) { return 1 }
    $target = [Math]::Ceiling($Count / 8.0)
    foreach ($step in 2, 3, 5, 6, 10, 12, 15, 20, 30, 60, 120, 180, 300, 600, 1000) {
        if ($step -ge $target) { return $step }
    }
    return [int]$target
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
        [void]$categories.Append(('<c:pt idx="{0}"><c:v>{1}</c:v></c:pt>' -f ($r - 1), (ConvertTo-CellText $rows[$r][0])))
    }
    $palette = '25966B','1976BE','9554CC','E47C30','D74060','00A1B5','B19625','546B91'
    $bars = [Text.StringBuilder]::new()
    $line = ''
    $axes = '<c:axId val="1"/><c:axId val="2"/>'
    $barColorIndex = 0
    for ($i = 1; $i -lt $rows[0].Count; $i++) {
        $col = ConvertTo-ColumnName ($i + 1)
        $id = $i - 1
        $header = ConvertTo-CellText $rows[0][$i].Trim()
        $points = [Text.StringBuilder]::new()
        for ($r = 1; $r -lt $last; $r++) {
            $value = $rows[$r][$i].Trim()
            if ($value) { [void]$points.Append(('<c:pt idx="{0}"><c:v>{1}</c:v></c:pt>' -f ($r - 1), $value)) }
        }
        if ($i -eq $graph.Line) {
            $style = '<c:spPr><a:ln w="22225"><a:solidFill><a:srgbClr val="232F3E"/></a:solidFill><a:prstDash val="dash"/></a:ln></c:spPr><c:marker><c:symbol val="none"/></c:marker>'
        }
        else {
            $color = $palette[$barColorIndex % $palette.Count]
            if ($barColorIndex -lt $graph.Colors.Count -and $graph.Colors[$barColorIndex] -match '^[0-9A-Fa-f]{6}$') {
                $color = $graph.Colors[$barColorIndex].ToUpperInvariant()
            }
            $barColorIndex++
            $style = "<c:spPr><a:solidFill><a:srgbClr val='$color'/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>"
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
            $line = "<c:lineChart><c:grouping val='standard'/><c:varyColors val='0'/>$series$axes</c:lineChart>"
        }
        else { [void]$bars.Append($series) }
    }
    $chartNs = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
    $drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    $skip = Get-NiceTickSkip $count
    $axisTextPr = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"><a:solidFill><a:srgbClr val="475569"/></a:solidFill><a:latin typeface="Yu Gothic UI"/><a:ea typeface="Yu Gothic UI"/></a:defRPr></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr>'
    $legendTextPr = '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="950"><a:solidFill><a:srgbClr val="1A3146"/></a:solidFill><a:latin typeface="Yu Gothic UI"/><a:ea typeface="Yu Gothic UI"/></a:defRPr></a:pPr><a:endParaRPr lang="ja-JP"/></a:p></c:txPr>'
    Write-BookEntry $Archive "xl/charts/chart$Index.xml" @"
<c:chartSpace xmlns:c="$chartNs" xmlns:a="$drawingNs">
 <c:roundedCorners val="0"/>
 <c:chart>
  <c:title>
   <c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="ja-JP" sz="1150" b="1"><a:solidFill><a:srgbClr val="142E49"/></a:solidFill><a:latin typeface="Yu Gothic UI"/><a:ea typeface="Yu Gothic UI"/></a:rPr><a:t>データベース負荷（平均アクティブセッション / AAS）</a:t></a:r></a:p></c:rich></c:tx>
   <c:layout/>
   <c:overlay val="0"/>
  </c:title>
  <c:autoTitleDeleted val="0"/>
  <c:plotArea>
   <c:layout/>
   <c:barChart><c:barDir val="col"/><c:grouping val="stacked"/><c:varyColors val="0"/>$bars<c:gapWidth val="30"/><c:overlap val="100"/>$axes</c:barChart>
   $line
   <c:catAx>
    <c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>
    <c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>
    <c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln></c:spPr>
    $axisTextPr
    <c:crossAx val="2"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:tickLblSkip val="$skip"/>
   </c:catAx>
   <c:valAx>
    <c:axId val="2"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>
    <c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="E2E8F0"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>
    <c:numFmt formatCode="General" sourceLinked="0"/>
    <c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>
    <c:spPr><a:ln><a:noFill/></a:ln></c:spPr>
    $axisTextPr
    <c:crossAx val="1"/><c:crosses val="autoZero"/><c:crossBetween val="between"/>
   </c:valAx>
   <c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>
  </c:plotArea>
  <c:legend><c:legendPos val="b"/><c:overlay val="0"/>$legendTextPr</c:legend>
  <c:plotVisOnly val="1"/>
  <c:dispBlanksAs val="gap"/>
 </c:chart>
 <c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D5DFE8"/></a:solidFill></a:ln></c:spPr>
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
    $end = ConvertTo-ColumnName $count
    $colNames = @(for ($i = 0; $i -lt $count; $i++) { ConvertTo-ColumnName ($i + 1) })
    $widths = [Collections.Generic.List[int]]::new()
    for ($i = 0; $i -lt $count; $i++) { $widths.Add(18) }
    $widths[0] = if ($Page.IsSource) { 16 } else { 28 }
    if ($Page.Table) {
        foreach ($row in $rows) {
            for ($i = 0; $i -lt $count; $i++) {
                $length = [DatabaseInsights.SheetUtil]::DisplayWidth($row[$i])
                $minW = if ($Page.IsSource -and $i -eq 0) { 14 } else { 18 }
                $widths[$i] = [Math]::Max($widths[$i], [Math]::Min(86, [Math]::Max($minW, $length + 6)))
            }
        }
    }
    $sheetColCount = $count
    if (!$Page.IsSource) {
        $width = 0
        $span = 0
        while ($span -lt $count -and $width -lt 144) {
            $width += $widths[$span]
            $span++
        }
        # 2列の表などで列幅が不自然に広がらないよう、表の右側に補助列を追加してグラフ幅を統一する。
        while ($width -lt 144) {
            $extra = [Math]::Min(24, [Math]::Max(16, 144 - $width))
            $widths.Add($extra)
            $width += $extra
            $span++
            $sheetColCount++
        }
        $right = ConvertTo-ColumnName $span
        $note = 'グラフ未取得'
        if ($Page.Graph) {
            Write-InsightChart $Archive $Page $Index $span
            $links = "<Relationship Id='graph' Type='$officeRel/drawing' Target='../drawings/drawing$Index.xml'/>"
            $drawing = '<drawing r:id="graph"/>'
            $note = "グラフの参照先　$($Page.Source)"
            if ($Page.Graph.Data.FromImage) { $note += '　（画像からの推定値）' }
        }
        if ($Page.Table -and $Page.Table.FromImage) { $note += '　表は画像から読み取り' }
        $brandCells = ''
        $mergeList = [Collections.Generic.List[string]]::new()
        if ($span -ge 2) {
            $splitCol = [Math]::Max(1, [int][Math]::Floor($span * 0.65))
            if ($splitCol -ge $span) { $splitCol = $span - 1 }
            $splitLeft = ConvertTo-ColumnName $splitCol
            $splitRightStart = ConvertTo-ColumnName ($splitCol + 1)
            $brandCells = New-TextCell "${splitRightStart}1" 'CloudWatch Database Insights' 2
            if ($splitCol -gt 1) { $mergeList.Add("A1:${splitLeft}1") }
            if (($splitCol + 1) -lt $span) { $mergeList.Add("${splitRightStart}1:${right}1") }
            $mergeList.Add("A2:${right}2")
            $mergeList.Add("A3:${right}3")
            $mergeList.Add("A4:${right}4")
        }
        else {
            foreach ($r in 1..4) { $mergeList.Add("A${r}:${right}${r}") }
        }
        [void]$data.Append(@"
<row r="1" ht="28" customHeight="1">$(New-TextCell A1 "DB 負荷分析　 $($Page.Name)" 1)$brandCells</row>
<row r="2" ht="3" customHeight="1"><c r="A2" s="3"/></row>
<row r="3" ht="22" customHeight="1">$(New-TextCell A3 "DB　$($Report.Instance)　　対象期間　$($Report.Period)" 4)</row>
<row r="4" ht="20" customHeight="1">$(New-TextCell A4 $note 4)</row>
"@)
        if ($mergeList.Count) {
            $merges = "<mergeCells count='$($mergeList.Count)'>" + (($mergeList | ForEach-Object { "<mergeCell ref='$_'/>" }) -join '') + '</mergeCells>'
        }
    }
    if (!$Page.Table) {
        [void]$data.Append("<row r='$first'>$(New-TextCell "A$first" '表未取得' 4)</row>")
    }
    else {
        $range = "A$first`:$end$last"
        $trimmedHeaders = for ($i = 0; $i -lt $count; $i++) { $rows[0][$i].Trim() }
        $columns = for ($i = 0; $i -lt $count; $i++) {
            '<tableColumn id="{0}" name="{1}"/>' -f ($i + 1), (ConvertTo-CellText $trimmedHeaders[$i])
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
            $header = $trimmedHeaders[$i]
            $col = ConvertTo-ColumnName ($i + 1)
            $numeric[$i] = if ($Page.IsSource) { $i -gt 0 } else {
                $header -notmatch '識別子|(^|[^a-z])id($|[^a-z])|^SQL$|ステートメント|statement|待機イベント|wait\s*event|ホスト|ユーザー|データベース|アプリケーション|セッション|^(host|user|database|application|client)$'
            }
            if (!$Page.IsSource -and $numeric[$i] -and $header -match 'AAS|負荷|load') {
                $bars += @"
<conditionalFormatting sqref="$col$($first+1):$col$last"><cfRule type="dataBar" priority="$($i+1)">
 <dataBar minLength="0" maxLength="85"><cfvo type="num" val="0"/><cfvo type="max"/><color rgb="FF4FA8E0"/></dataBar>
</cfRule></conditionalFormatting>
"@
            }
        }
        $tableWidths = $widths.GetRange(0, $count).ToArray()
        $numRegex = [regex]'^-?(0|[1-9][0-9]*)(\.[0-9]+)?$'
        for ($n = $first; $n -le $last; $n++) {
            $row = $rows[$n - $first]
            $style = if ($n -eq $first) { 6 } else { 7 + ($n - $first - 1) % 2 }
            $ht = if ($n -eq $first) { 25.0 } else { [DatabaseInsights.SheetUtil]::WrappedRowHeight($row, $tableWidths, 21.0) }
            $rowAttr = if ($ht -ne 21.0) { " ht='$ht' customHeight='1'" } else { '' }
            [void]$data.Append("<row r='$n'$rowAttr>")
            for ($i = 0; $i -lt $count; $i++) {
                $colName = $colNames[$i]
                if ($n -eq $first) {
                    [void]$data.Append('<c r="').Append($colName).Append($n).Append('" s="').Append($style).Append('" t="inlineStr"><is><t xml:space="preserve">').Append([DatabaseInsights.SheetUtil]::EscapeCellText($trimmedHeaders[$i])).Append('</t></is></c>')
                    continue
                }
                $value = $row[$i].Trim()
                # 欠測は空セル。先頭ゼロ、長い番号、比較表記、式に見える文字は変換しない。
                if ($Page.IsSource -and $n -gt 1 -and $i -gt 0 -and !$value) { continue }
                if ($numeric[$i] -and ($Page.IsSource -or
                    ($numRegex.IsMatch($value) -and ($value.Length - $(if ($value.IndexOf('-') -ge 0) { 1 } else { 0 }) - $(if ($value.IndexOf('.') -ge 0) { 1 } else { 0 })) -le 15))) {
                    $dot = $value.IndexOf('.')
                    $digits = if ($dot -lt 0) { 0 } else { [Math]::Min(14, $value.Length - $dot - 1) }
                    # styles.xml の数値書式は小数桁ごとに白・淡色の2行分。
                    $numberStyle = 9 + 2 * $digits + ($style - 7)
                    [void]$data.Append("<c r='$colName$n' s='$numberStyle' t='n'><v>$value</v></c>")
                }
                else {
                    [void]$data.Append('<c r="').Append($colName).Append($n).Append('" s="').Append($style).Append('" t="inlineStr"><is><t xml:space="preserve">').Append([DatabaseInsights.SheetUtil]::EscapeCellText($row[$i])).Append('</t></is></c>')
                }
            }
            [void]$data.Append('</row>')
        }
    }
    if ($links) {
        Write-BookEntry $Archive "xl/worksheets/_rels/sheet$Index.xml.rels" "<Relationships xmlns='$packageRel'>$links</Relationships>"
    }
    $cols = for ($i = 0; $i -lt $sheetColCount; $i++) {
        '<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($i + 1), $widths[$i]
    }
    $sheetEnd = ConvertTo-ColumnName $sheetColCount
    Write-BookEntry $Archive "xl/worksheets/sheet$Index.xml" @"
<worksheet xmlns="$ss" xmlns:r="$officeRel">
 <sheetPr><tabColor rgb="FF164572"/><pageSetUpPr fitToPage="1"/></sheetPr>
 <dimension ref="A1:$sheetEnd$last"/>
 <sheetViews><sheetView workbookViewId="0" showGridLines="0" zoomScale="85">$pane</sheetView></sheetViews>
 <sheetFormatPr defaultRowHeight="21" customHeight="1"/>
 <cols>$cols</cols><sheetData>$data</sheetData>
 $filter$merges$bars
 $margins
 <pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>
 $drawing$tableParts
</worksheet>
"@
    "`$A`$1:`$$sheetEnd`$$last"
}
