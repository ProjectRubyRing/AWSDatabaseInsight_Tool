#requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path $PSScriptRoot -Parent) 'DatabaseInsights.ps1')

# OCR の言語パックや認識精度に依存しないよう、文字と位置は固定する。
function New-Word ($Text, $X, $Y, $Width) {
    [pscustomobject]@{ Text = $Text; Left = $X; Right = $X + $Width; Y = $Y; Height = 10 }
}

$words = @(
    New-Word '上位の SQL' 10 10 50
    New-Word '上位の待機' 110 10 60
    New-Word 'SQL' 110 31 25
    New-Word 'AAS' 10 30 24
    New-Word '1.20' 10 50 24
    New-Word '1' 154 51 6
    New-Word 'SELECT' 110 49 39
    New-Word '0' 10 70 6
)
$text = ConvertTo-InsightTableText @(Group-InsightWords $words)
if ($text -cne "AAS`tSQL`r`n1.20`tSELECT 1`r`n0`t") { throw '表の行列の復元、タブ行の除外、欠測' }

Initialize-InsightPixels
$image = [Drawing.Bitmap]::new(200, 150)
try {
    $g = [Drawing.Graphics]::FromImage($image)
    try {
        $g.Clear([Drawing.Color]::White)
        $g.FillRectangle([Drawing.Brushes]::Green, 30, 70, 30, 30)
        $g.FillRectangle([Drawing.Brushes]::Blue, 30, 60, 30, 10)
        $g.FillRectangle([Drawing.Brushes]::Green, 80, 60, 30, 40)
        $g.FillRectangle([Drawing.Brushes]::Green, 130, 90, 30, 10)
        $g.FillRectangle([Drawing.Brushes]::Blue, 130, 60, 30, 30)
        $g.FillRectangle([Drawing.Brushes]::Green, 10, 125, 10, 10)
        $g.FillRectangle([Drawing.Brushes]::Blue, 70, 125, 10, 10)
    }
    finally { $g.Dispose() }
    $axes = @(
        New-Word '8' 5 20 6
        New-Word '0' 5 100 6
        New-Word '23:59' 5 112 30
        New-Word '00:02' 155 112 30
        New-Word 'CPU' 25 130 20
        New-Word 'IO' 85 130 15
        New-Word '最大 vCPU (4)' 120 130 70
    )
    $lines = @(Group-InsightWords $axes)
    $draft = ConvertTo-InsightGraphText $image $lines
    $graph = ConvertFrom-InsightGraph $draft.Text -FromImage -Colors $draft.Colors
    $rows = $graph.Data.Rows
    if ($rows.Count -ne 4 -or ($rows[0] -join ',') -ne '時刻,CPU,IO,最大 vCPU') { throw '凡例の検出' }
    if (($rows[1] -join ',') -ne '23:59:00,3.00,1.00,4' -or ($rows[2] -join ',') -ne '00:00:00,4.00,0.00,4' -or
        ($rows[3] -join ',') -ne '00:01:00,1.00,3.00,4') { throw '日付をまたぐ時刻、色ごとの高さ、ゼロの推定' }
    try {
        $badAxis = @(Group-InsightWords ($axes + (New-Word '40' 1 60 10)))
        ConvertTo-InsightGraphText $image $badAxis
        throw '不整合な縦目盛りを受理しました。'
    }
    catch { if ($_.Exception.Message -notlike '*縦軸の数字*') { throw } }
    try {
        $badTime = @(Group-InsightWords ($axes + (New-Word '01:00' 55 112 30)))
        ConvertTo-InsightGraphText $image $badTime
        throw '不整合な時刻を受理しました。'
    }
    catch { if ($_.Exception.Message -notlike '*横軸の時刻と目盛り*') { throw } }
    [DatabaseInsights.Pixels]::ClearBars($image)
    try {
        ConvertTo-InsightGraphText $image $lines
        throw '棒のない画像を受理しました。'
    }
    catch { if ($_.Exception.Message -notlike '*縦棒*') { throw } }
    try {
        ConvertTo-InsightGraphText $image @()
        throw '軸のない画像を受理しました。'
    }
    catch { if ($_.Exception.Message -notlike '*縦軸*') { throw } }
    'PASS  文字の位置から表を復元、棒の測定、時刻と凡例、読み取り失敗時の検証'
}
finally { $image.Dispose() }
