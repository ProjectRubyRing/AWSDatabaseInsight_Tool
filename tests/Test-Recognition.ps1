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

    # 1. アンチエイリアス拡大縮小(125% / 75%)、破線全幅重なり、欠測(0 AAS)区間、全角括弧小数vCPU、色チップ誤認(0 CPU)の回帰テスト
    $g2 = [Drawing.Bitmap]::new(260, 150)
    try {
        $gr = [Drawing.Graphics]::FromImage($g2)
        try {
            $gr.Clear([Drawing.Color]::White)
            # スロット0 (x=30..50): 緑30px + 青10px
            $gr.FillRectangle([Drawing.Brushes]::Green, 30, 70, 20, 30)
            $gr.FillRectangle([Drawing.Brushes]::Blue, 30, 60, 20, 10)
            # スロット1 (x=70..90): 欠測（負荷 0、棒なし）
            # スロット2 (x=110..130): 緑40px、途中のy=80..82に破線（無彩色）が全幅を覆う
            $gr.FillRectangle([Drawing.Brushes]::Green, 110, 60, 20, 40)
            $gr.FillRectangle([Drawing.Brushes]::DarkSlateGray, 105, 80, 35, 3)
            # スロット3 (x=150..170): 緑10px + 青30px
            $gr.FillRectangle([Drawing.Brushes]::Green, 150, 90, 20, 10)
            $gr.FillRectangle([Drawing.Brushes]::Blue, 150, 60, 20, 30)
            # 凡例色見本（緑は文字左端に重なって「0 CPU」と誤認されたケースを模擬）
            $gr.FillRectangle([Drawing.Brushes]::Green, 20, 125, 10, 10)
            $gr.FillRectangle([Drawing.Brushes]::Blue, 90, 125, 10, 10)
        }
        finally { $gr.Dispose() }

        $axes2 = @(
            New-Word '8' 5 20 6
            New-Word '0' 5 100 6
            New-Word '09:00' 25 112 30
            New-Word '09:04' 185 112 30
            New-Word '0 CPU' 20 130 35
            New-Word 'IO' 105 130 15
            New-Word '最大 vCPU（4.5）' 140 130 90
        )
        $draft2 = ConvertTo-InsightGraphText $g2 @(Group-InsightWords $axes2)
        $rows2 = (ConvertFrom-InsightGraph $draft2.Text -FromImage -Colors $draft2.Colors).Data.Rows
        if (($rows2[0] -join ',') -ne '時刻,CPU,IO,最大 vCPU') { throw "凡例チップ誤認除去または全角小数vCPU失敗: $($rows2[0] -join ',')" }
        if ($rows2.Count -ne 5) { throw "欠測スロット補完の行数不正: $($rows2.Count)" }
        if (($rows2[2] -join ',') -ne '09:01:00,0.00,0.00,4.5') { throw "欠測0区間の補完失敗: $($rows2[2] -join ',')" }
        if (($rows2[3] -join ',') -ne '09:02:00,4.00,0.00,4.5') { throw "破線全幅重なりの上下補間失敗: $($rows2[3] -join ',')" }

        # 125% HighQualityBicubic 拡大（アンチエイリアス混入）でも色数が増えず正確に復元されること
        $scaled = [Drawing.Bitmap]::new([int]($g2.Width * 1.25), [int]($g2.Height * 1.25))
        try {
            $sg = [Drawing.Graphics]::FromImage($scaled)
            try {
                $sg.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                $sg.DrawImage($g2, 0, 0, $scaled.Width, $scaled.Height)
            }
            finally { $sg.Dispose() }
            $scaledAxes = foreach ($w in $axes2) {
                [pscustomobject]@{ Text = $w.Text; Left = $w.Left * 1.25; Right = $w.Right * 1.25; Y = $w.Y * 1.25; Height = $w.Height * 1.25 }
            }
            $draftScaled = ConvertTo-InsightGraphText $scaled @(Group-InsightWords $scaledAxes)
            if ($draftScaled.Colors.Count -ne 2) { throw "125%拡大で色数爆発: $($draftScaled.Colors -join ',')" }
            $rowsS = (ConvertFrom-InsightGraph $draftScaled.Text -FromImage -Colors $draftScaled.Colors).Data.Rows
            if ($rowsS.Count -ne 5) { throw "125%拡大でスロット数不一致: $($rowsS.Count)" }
        }
        finally { $scaled.Dispose() }
    }
    finally { $g2.Dispose() }

    # 2. 右揃えの数値列が見出し左端より少し左にはみ出すケースの列割り当て検証
    $rightAlignedWords = @(
        New-Word '負荷 (AAS)' 10 30 60
        New-Word 'SQL' 120 30 25
        New-Word '回数' 340 30 24
        New-Word '1.20' 10 50 24
        New-Word 'SELECT 1' 120 50 55
        New-Word '12345.6' 320 50 44
    )
    $tblRight = ConvertTo-InsightTableText @(Group-InsightWords $rightAlignedWords)
    if ($tblRight -cne "負荷 (AAS)`tSQL`t回数`r`n1.20`tSELECT 1`t12345.6") { throw "右揃え数値列の割り当て失敗: $tblRight" }
    'PASS  拡大縮小アンチエイリアス、破線補間、欠測0補完、全角小数vCPU、右揃え列の検証'
}
finally { $image.Dispose() }
