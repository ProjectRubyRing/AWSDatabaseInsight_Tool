#requires -Version 5.1
param([string]$OpenXmlAssembly)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path $PSScriptRoot -Parent) 'DatabaseInsights.ps1')
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Assert-Result ($Ok, $Message) {
    if (!$Ok) { throw $Message }
}

function Assert-Rejected ($Action, $Expected) {
    try { & $Action }
    catch {
        if ($_.Exception.Message -like "*$Expected*") { return }
        throw
    }
    throw "拒否されませんでした。$Expected"
}

function Read-Part ($Zip, $Name) {
    $reader = [IO.StreamReader]::new($Zip.GetEntry($Name).Open())
    try { [xml]$reader.ReadToEnd() }
    finally { $reader.Dispose() }
}

function Test-Schema ($Path) {
    if (!$OpenXmlAssembly) { return }
    Add-Type -AssemblyName WindowsBase
    [void][Reflection.Assembly]::LoadFrom((Resolve-Path -LiteralPath $OpenXmlAssembly).Path)
    $document = [DocumentFormat.OpenXml.Packaging.SpreadsheetDocument]::Open($Path, $false)
    try {
        $validator = [DocumentFormat.OpenXml.Validation.OpenXmlValidator]::new()
        foreach ($failure in $validator.Validate($document)) {
            throw "$($failure.Description) $($failure.Path.XPath)"
        }
    }
    finally { $document.Dispose() }
}

# 外部通信、Excel起動、画面の読み取り、クリップボード操作を行わない。
$tempDir = [IO.Directory]::CreateDirectory((Join-Path ([IO.Path]::GetTempPath()) ([Guid]::NewGuid().ToString('N'))))
$full = Join-Path $tempDir.FullName '日本語 [1].xlsx'
$partial = Join-Path $tempDir.FullName '一部.xlsx'
$editable = Join-Path $tempDir.FullName '再現.xlsx'
$incomplete = Join-Path $tempDir.FullName '再現（一部）.xlsx'
$png = Join-Path $tempDir.FullName 'test.png'
try {
    $report = New-InsightReport
    $report.Instance = '検証 <A> & "B"'
    $report.Period = '2026/01/01 10:00 ～ 11:00 JST'
    Assert-Rejected { Export-InsightReport $report $full } '画像を1枚以上'
    Assert-Rejected { ConvertFrom-InsightTable "A`tB`r`n1" } '列数'
    Assert-Rejected { ConvertFrom-InsightTable "見出し`n1" } 'タブ区切り'
    Assert-Rejected { ConvertFrom-InsightTable ("A`tB`n1`t" + 'x' * 32768) } '32,767'
    Assert-Result ($null -eq (ConvertFrom-InsightTable '  ')) '明細の削除'
    $sample = "識別子`tSQL`t補足`r`n0001`t=1+2`t`r`n0002`tSELECT '<>&'`t_x0041_"
    $report.Sections[1].Table = ConvertFrom-InsightTable $sample

    foreach ($i in 0..5) {
        $bitmap = [Drawing.Bitmap]::new(1160, (220 + $i * 20))
        try {
            $graphics = [Drawing.Graphics]::FromImage($bitmap)
            try { $graphics.Clear([Drawing.Color]::FromArgb(0, $i * 20, 140)) }
            finally { $graphics.Dispose() }
            $bitmap.Save($png, [Drawing.Imaging.ImageFormat]::Png)
        }
        finally { $bitmap.Dispose() }
        $report.Sections[$i].Pictures.Add((Read-PngPicture $png))
    }
    Export-InsightReport $report $full
    Test-Schema $full
    $hash = (Get-FileHash -LiteralPath $full).Hash
    Assert-Rejected { Export-InsightReport $report $full } '同名'
    Assert-Result ((Get-FileHash -LiteralPath $full).Hash -eq $hash) '既存の出力が変更されました'
    Assert-Rejected { Export-InsightReport $report $png } '拡張子'
    Assert-Rejected { Read-PngPicture $full } 'PNG画像'
    $zip = [IO.Compression.ZipFile]::OpenRead($full)
    try {
        foreach ($entry in $zip.Entries) {
            if ($entry.Name -match '\.(xml|rels)$') {
                $xml = Read-Part $zip $entry.FullName
                Assert-Result (!$xml.SelectSingleNode('//*[local-name()="f" or @TargetMode="External"]')) '数式・外部参照'
            }
        }
        $workbook = (Read-Part $zip 'xl/workbook.xml').workbook
        Assert-Result (($workbook.sheets.sheet.name -join ',') -eq '上位の SQL,上位の待機,上位のホスト,上位のユーザー,上位のデータベース,上位の SQL 明細') 'シート順'
        Assert-Result ($workbook.definedNames.definedName.Count -eq 6) '印刷範囲'
        Assert-Result (@($zip.Entries | Where-Object FullName -like 'xl/media/*').Count -eq 6) '共通画像の再利用'
        foreach ($i in 1..5) {
            $sheet = (Read-Part $zip "xl/worksheets/sheet$i.xml").worksheet
            Assert-Result ($sheet.sheetData.InnerText.Contains($report.Instance)) 'DB名の保持'
            Assert-Result ($sheet.pageSetup.orientation -eq 'landscape') '横向き印刷'
            $anchors = (Read-Part $zip "xl/drawings/drawing$i.xml").wsDr.oneCellAnchor
            $links = (Read-Part $zip "xl/drawings/_rels/drawing$i.xml.rels").Relationships.Relationship
            Assert-Result ($anchors.Count -eq 2 -and $links[0].Target -eq '../media/image1.png') '共通グラフ'
            Assert-Result ($links[1].Target -eq "../media/image$($i + 1).png") 'タブとの対応'
            $top = ([int]$anchors[1].from.row - 4) * 20 + ([int]$anchors[1].from.rowOff / 9525)
            Assert-Result ($top -eq 232) '画像間の余白'
            Assert-Result ($anchors[1].ext.cy -eq (220 + $i * 20) * 9525) '画像の縦横比'
        }
        $table = (Read-Part $zip 'xl/worksheets/sheet6.xml').worksheet
        Assert-Result ($table.autoFilter.ref -eq 'A1:C3') '明細フィルター'
        Assert-Result ($table.sheetData.row[1].c[0].InnerText -eq '0001') '先頭ゼロ'
        Assert-Result ($table.sheetData.row[1].c[1].InnerText -eq '=1+2') '式の文字列保存'
        Assert-Result ($table.sheetData.row[2].c[2].InnerText -eq '_x005F_x0041_') 'Excelの特殊文字'
    }
    finally { $zip.Dispose() }

    $report.Sections[0].Pictures.Clear()
    $report.Sections[5].Pictures.Clear()
    Assert-Rejected { Export-InsightReport $report $partial } '上位のデータベース'
    foreach ($i in 1..6) { $report.Sections[1].Pictures.Add($report.Sections[1].Pictures[0]) }
    Export-InsightReport $report $partial -AllowIncomplete
    Test-Schema $partial
    $zip = [IO.Compression.ZipFile]::OpenRead($partial)
    try {
        $book = (Read-Part $zip 'xl/workbook.xml').workbook
        Assert-Result ($book.sheets.sheet[1].name -eq '上位の SQL (2)') '長い表の分割'
        Assert-Result ((Read-Part $zip 'xl/worksheets/sheet1.xml').worksheet.pageSetup.orientation -eq 'portrait') '縦向き印刷'
        Assert-Result ((Read-Part $zip 'xl/worksheets/sheet6.xml').worksheet.sheetData.InnerText.Contains('未取得')) '欠落の明示'
        Assert-Result ($null -eq $zip.GetEntry('xl/drawings/drawing6.xml')) '未取得タブへの誤った画像配置'
    }
    finally { $zip.Dispose() }
    'PASS  ブック、明細、分割、未取得、入力検証、上書き防止'

    $report.Mode = 'Editable'
    $report.Sections[1].Table = $null
    Assert-Rejected { Export-InsightReport $report $editable -AllowIncomplete } '反映'
    Assert-Rejected { ConvertFrom-InsightGraph "時刻`tCPU`n09:00`t=1+1" } '半角数値'
    Assert-Rejected { ConvertFrom-InsightGraph "時刻`tCPU`n`t1" } '時刻'
    Assert-Rejected { ConvertFrom-InsightGraph "時刻`tCPU`n09:00`t" } '数値'
    Assert-Rejected { ConvertFrom-InsightGraph "時刻`tCPU`tCpu`n09:00`t1`t2" } '重複'
    Assert-Rejected { ConvertFrom-InsightGraph "時刻`t最大 vCPU`n09:00`t4" } '負荷'
    Assert-Rejected { ConvertFrom-InsightGraph "時刻`tCPU`n09:00`t-0.2" } '半角数値'
    Assert-Result ($null -eq (ConvertFrom-InsightGraph '')) 'グラフの削除'
    $report.Sections[1].Table = ConvertFrom-InsightTable "AAS`tSQL`tID`t値`n1.30`t=1+2`t0001`t< 0.01`n0`tSELECT '<&>'`t123`t1234567890123456" -FromImage
    $report.Sections[2].Graph = ConvertFrom-InsightGraph "時刻`t待機`n10:00`t1.1"
    Assert-Rejected { Export-InsightReport $report $incomplete } 'グラフ'
    Export-InsightReport $report $incomplete -AllowIncomplete
    Test-Schema $incomplete
    $zip = [IO.Compression.ZipFile]::OpenRead($incomplete)
    try {
        $sheet = (Read-Part $zip 'xl/worksheets/sheet1.xml').worksheet
        Assert-Result ($sheet.sheetData.InnerText.Contains('グラフ未取得') -and $null -eq $zip.GetEntry('xl/charts/chart1.xml')) '表のみ'
        Assert-Result ((Read-Part $zip 'xl/tables/table1.xml').table.ref -eq 'A5:D7') 'グラフなしの表位置'
        Assert-Result ((Read-Part $zip 'xl/worksheets/sheet2.xml').worksheet.sheetData.InnerText.Contains('表未取得')) 'グラフのみ'
        Assert-Result ($null -eq $zip.GetEntry('xl/tables/table2.xml') -and $null -eq $zip.GetEntry('xl/charts/chart3.xml')) '未取得項目'
    }
    finally { $zip.Dispose() }

    $report.Sections[0].Graph = ConvertFrom-InsightGraph "時刻`tCPU`tIO<&>`t最大 vCPU`n09:00`t0`t1.25`t4`n09:01`t2.5`t`t4" -FromImage -Colors @('24875F','117ACA')
    foreach ($i in 2..5) {
        $report.Sections[$i].Table = ConvertFrom-InsightTable "負荷 (AAS)`t項目`n1.25`tテスト"
        $report.Sections[$i].Pictures.Clear()
    }
    Export-InsightReport $report $editable
    Test-Schema $editable
    $zip = [IO.Compression.ZipFile]::OpenRead($editable)
    try {
        Assert-Result (@($zip.Entries | Where-Object FullName -like 'xl/media/*').Count -eq 0) '再現モードに撮影画像が混入'
        $book = (Read-Part $zip 'xl/workbook.xml').workbook
        Assert-Result ($book.sheets.sheet.Count -eq 7 -and $book.definedNames.definedName.Count -eq 7) '共通と個別の時系列シート'
        $sheet = Read-Part $zip 'xl/worksheets/sheet1.xml'
        Assert-Result (!$sheet.SelectSingleNode('//*[local-name()="f"]') -and $sheet.worksheet.sheetData.InnerText.Contains('推定値')) 'リテラル保存・推定の明示'
        Assert-Result ($sheet.worksheet.conditionalFormatting.sqref -eq 'A19:A20') 'AASの負荷バー'
        $cells = $sheet.worksheet.sheetData.row[-2].c
        Assert-Result ($cells[0].t -eq 'n' -and $cells[0].v -eq '1.30' -and $cells[1].InnerText -eq '=1+2') '数値とSQL'
        Assert-Result ($cells[2].InnerText -eq '0001' -and $cells[3].InnerText -eq '< 0.01') '先頭ゼロと比較表記'
        Assert-Result ($sheet.worksheet.sheetData.row[-1].c[2].t -eq 'inlineStr' -and $sheet.worksheet.sheetData.row[-1].c[3].t -eq 'inlineStr') 'IDと16桁の保護'
        Assert-Result ((Read-Part $zip 'xl/tables/table1.xml').table.autoFilter.ref -eq 'A18:D20') 'Excelテーブル'
        foreach ($i in 1..5) {
            $chart = (Read-Part $zip "xl/charts/chart$i.xml").chartSpace.chart.plotArea
            Assert-Result ($chart.barChart.grouping.val -eq 'stacked') '積み上げ縦棒'
            if ($i -eq 2) {
                Assert-Result ($chart.barChart.ser.val.numRef.f -eq "'上位の待機 時系列'!`$B`$2:`$B`$2") '個別グラフを優先'
                continue
            }
            $series = $chart.barChart.ser
            Assert-Result ($series[0].val.numRef.f -eq "'共通グラフ 時系列'!`$B`$2:`$B`$3") '共通データ参照'
            Assert-Result ($series[0].spPr.solidFill.srgbClr.val -eq '24875F') '元画像の色'
            Assert-Result ($series[1].tx.strRef.strCache.pt.v -eq 'IO<&>' -and $series[1].val.numRef.numCache.pt.v -eq '1.25') '系列と欠測'
            Assert-Result ($chart.lineChart.ser.spPr.ln.prstDash.val -eq 'dash') '最大vCPU線'
        }
        $source = Read-Part $zip 'xl/worksheets/sheet6.xml'
        Assert-Result ($source.worksheet.sheetData.row[1].c[1].v -eq '0' -and !$source.SelectSingleNode('//*[@r="C3"]')) '0と空欄を区別'
    }
    finally { $zip.Dispose() }
    'PASS  編集可能な表、共通・個別のグラフ、時系列参照、欠測、再現モードの検証'
    if ($OpenXmlAssembly) { 'PASS  Open XML スキーマ検証' }
}
finally {
    foreach ($file in $full, $partial, $editable, $incomplete, $png) {
        if ([IO.File]::Exists($file)) { [IO.File]::Delete($file) }
    }
    $tempDir.Delete()
}
