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

    if ($ui.Report.Mode -ne 'Picture' -or $ui.Graph.Visible) { throw '既定の画像モード' }
    $ui.Mode.SelectedIndex = 1
    if (!$ui.Graph.Visible -or $ui.Table.Enabled -or $ui.Report.Mode -ne 'Editable') { throw '共通グラフの編集' }

    # OCR の代わりに固定の候補を返し、実際の編集画面を非表示で操作する。
    function Read-InsightData {
        param($Image, [switch]$Graph)
        $text = if ($Graph) { "時刻`tCPU`r`n09:00`t1.2" } else { "負荷`tSQL`r`n0.8`tSELECT 1" }
        [pscustomobject]@{ Text = $text; Colors = @() }
    }
    $createWindow = (Get-Command New-UiWindow).ScriptBlock
    function New-UiWindow {
        param($Title, $Width, $Height)
        $window = & $createWindow $Title $Width $Height
        $window.Opacity = 0
        $window.ShowInTaskbar = $false
        $window.Add_Shown({
            $buttons = $this.Controls | Where-Object { $_ -is [Windows.Forms.Button] }
            ($buttons | Where-Object Text -eq 'この画像から読み取る').PerformClick()
            $inputBox = $this.Controls | Where-Object { $_ -is [Windows.Forms.TextBox] }
            $inputBox.Text = $inputBox.Text.Replace('1.2', '1.3')
            ($buttons | Where-Object Text -eq '反映').PerformClick()
        })
        return $window
    }
    $ui.Graph.PerformClick()
    if ($ui.Report.Sections[0].Graph.Data.Rows[1][1] -ne '1.3' -or $ui.List.Items[1].SubItems[3].Text -ne '共通') { throw '時系列の修正・反映' }
    $ui.Next.PerformClick()
    $ui.Table.PerformClick()
    if (!$ui.Report.Sections[1].Table.FromImage -or $ui.List.Items[1].SubItems[2].Text -ne '1行') { throw '表の読み取り' }
    $ui.Mode.SelectedIndex = 0
    if ($ui.Graph.Visible -or !$ui.Report.Sections[0].Graph -or $ui.Report.Sections[1].Pictures.Count -ne 2) { throw '切り替え時にデータが消失' }
    'PASS  出力モード切り替え、画像からの候補の編集・反映'

    # Both モード、画像順序入れ替え、一括読み取り、表形式グリッド変換の検証
    $ui.Mode.SelectedIndex = 2
    if ($ui.Report.Mode -ne 'Both' -or !$ui.Graph.Visible -or !$ui.AutoRead.Visible -or !$ui.AutoRead.Enabled) { throw '再現＋元画像モードの初期化' }

    # 画像順序入れ替え（上位の SQL に異なるサイズの画像を2枚並べて入れ替え）
    $ui.List.Items[1].Selected = $true
    $ui.Report.Sections[1].Pictures.Clear()
    $b1 = [Drawing.Bitmap]::new(200, 100); $b2 = [Drawing.Bitmap]::new(200, 160)
    try {
        $ui.Report.Sections[1].Pictures.Add((New-InsightPicture $b1))
        $ui.Report.Sections[1].Pictures.Add((New-InsightPicture $b2))
    }
    finally { $b1.Dispose(); $b2.Dispose() }
    $ui.PictureIndex = 1
    Update-InsightPreview $ui
    $ui.MoveLeft.PerformClick()
    if ($ui.PictureIndex -ne 0 -or $ui.Report.Sections[1].Pictures[0].Height -ne 160) { throw '画像の左移動' }
    $ui.MoveRight.PerformClick()
    if ($ui.PictureIndex -ne 1 -or $ui.Report.Sections[1].Pictures[1].Height -ne 160) { throw '画像の右移動' }

    # 一括読み取り（未反映スキップ・複数画像結合・上書き再読み取り）
    $ui.Report.Sections[0].Graph = $null
    $ui.Report.Sections[2].Table = $null
    $summary1 = Import-AllInsightImages $ui.Report
    if (!$ui.Report.Sections[0].Graph -or !$ui.Report.Sections[2].Table -or !($summary1.Skipped -contains '上位の SQL')) { throw '一括読み取りの未反映対象とスキップ' }
    $summary2 = Import-AllInsightImages $ui.Report -Overwrite
    if ($ui.Report.Sections[1].Table.Rows.Count -ne 3 -or !($summary2.Succeeded | Where-Object { $_ -like '上位の SQL*' })) { throw '一括読み取りの複数画像追記と上書き' }

    # 表形式グリッドの双方向変換
    $grid = [Windows.Forms.DataGridView]::new()
    try {
        if (!(Sync-TextToGrid $grid "負荷`tSQL`r`n1.20`tSELECT 1")) { throw 'グリッド読み込み失敗' }
        $grid.Rows[0].Cells[1].Value = 'SELECT 2'
        $roundTrip = ConvertFrom-GridToText $grid
        if ($roundTrip -cne "負荷`tSQL`r`n1.20`tSELECT 2") { throw "グリッド書き戻し失敗: $roundTrip" }
    }
    finally { $grid.Dispose() }
    'PASS  Bothモード、画像並び替え、一括読み取り、表形式グリッド変換の検証'
}
finally {
    if ($ui.Preview.Image) { $ui.Preview.Image.Dispose() }
    $ui.Form.Dispose()
}
