#requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
. (Join-Path (Split-Path $PSScriptRoot -Parent) 'DatabaseInsights.ps1')

# 実際のデスクトップを撮影せず、選択した矩形と同じサイズのテスト画像を返す。
function Get-ScreenPicture {
    param($Owner, $Area)
    if ($Area.IsEmpty) {
        $Area = if ($ui.Index -eq 0) {
            [Drawing.Rectangle]::new(20, 30, 800, 230)
        } else {
            [Drawing.Rectangle]::new(20, 300, 800, 320)
        }
    }
    $image = [Drawing.Bitmap]::new($Area.Width, $Area.Height)
    try { [pscustomobject]@{ Area = $Area; Picture = New-InsightPicture $image } }
    finally { $image.Dispose() }
}

[Windows.Forms.Application]::EnableVisualStyles()
Initialize-AreaPicker
$ui = New-InsightWindow
try {
    $ui.Form.Opacity = 0
    $ui.Form.TopMost = $false
    $ui.Form.ShowInTaskbar = $false
    $ui.Form.Show()
    [Windows.Forms.Application]::DoEvents()
    if ($ui.Table.Enabled -or $ui.Repeat.Enabled) { throw '初期状態のボタン' }
    $ui.Capture.PerformClick()
    if (!$ui.Repeat.Enabled -or !$ui.Dirty -or $ui.Preview.Image.Height -ne 230) { throw 'グラフの撮影' }
    $ui.Next.PerformClick()
    if ($ui.Repeat.Enabled -or !$ui.Table.Enabled) { throw 'グラフと表の範囲を混同' }
    $ui.Capture.PerformClick()
    $ui.Repeat.PerformClick()
    if ($ui.PictureIndex -ne 1 -or $ui.Preview.Image.Height -ne 320) { throw '表の追加' }
    $ui.PrevImage.PerformClick()
    if ($ui.PictureIndex -ne 0) { throw '前の画像' }
    $ui.NextImage.PerformClick()
    if ($ui.PictureIndex -ne 1) { throw '次の画像' }
    foreach ($i in 2..5) {
        $ui.Next.PerformClick()
        if ($ui.Index -ne $i -or !$ui.Repeat.Enabled -or $ui.Preview.Image) { throw "タブの切り替え $i" }
        $ui.Repeat.PerformClick()
        if ($ui.Report.Sections[$i].Pictures[0].Height -ne 320) { throw "範囲の再利用 $i" }
    }
    if ($ui.Next.Enabled) { throw '最後の項目' }
    $ui.List.Items[0].Selected = $true
    if ($ui.Preview.Image.Height -ne 230 -or $ui.Areas[$ui.AreaKey].Height -ne 230) { throw '共通グラフの再選択' }
    'PASS  画面の初期化、撮影範囲の分離、プレビュー、タブの切り替え'
}
finally {
    if ($ui.Preview.Image) { $ui.Preview.Image.Dispose() }
    $ui.Form.Dispose()
}
