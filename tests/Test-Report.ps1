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
    if ($OpenXmlAssembly) { 'PASS  Open XML スキーマ検証' }
}
finally {
    foreach ($file in $full, $partial, $png) {
        if ([IO.File]::Exists($file)) { [IO.File]::Delete($file) }
    }
    $tempDir.Delete()
}
