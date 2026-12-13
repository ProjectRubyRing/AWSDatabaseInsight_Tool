#requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
. (Join-Path $PSScriptRoot 'Report.ps1')
. (Join-Path $PSScriptRoot 'Recognition.ps1')

function Initialize-AreaPicker {
    if ('DatabaseInsights.AreaPicker' -as [type]) { return }
    # 高DPI環境でも選択時と撮影時に同じ物理ピクセル座標を使う。
    Add-Type -ReferencedAssemblies System.Windows.Forms, System.Drawing -TypeDefinition @'
using System;
using System.Drawing;
using System.Windows.Forms;
using System.Runtime.InteropServices;

namespace DatabaseInsights {
    public sealed class AreaPicker : Form {
        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);

        private Point start;
        private bool dragging;
        private Rectangle selection;
        public Rectangle Area { get; private set; }

        public AreaPicker() {
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            AutoScaleMode = AutoScaleMode.None;
            BackColor = Color.FromArgb(3, 21, 46);
            Opacity = 0.35;
            DoubleBuffered = true;
            Cursor = Cursors.Cross;
            Bounds = SystemInformation.VirtualScreen;
        }
        protected override void OnShown(EventArgs e) {
            base.OnShown(e);
            Bounds = SystemInformation.VirtualScreen;
            Activate();
        }
        protected override void OnKeyDown(KeyEventArgs e) {
            if (e.KeyCode == Keys.Escape) DialogResult = DialogResult.Cancel;
        }
        protected override void OnMouseDown(MouseEventArgs e) {
            if (e.Button == MouseButtons.Right) { DialogResult = DialogResult.Cancel; return; }
            if (e.Button != MouseButtons.Left) return;
            start = e.Location;
            dragging = true;
            Capture = true;
        }
        protected override void OnMouseMove(MouseEventArgs e) {
            if (!dragging) return;
            selection = Rectangle.FromLTRB(Math.Min(start.X, e.X), Math.Min(start.Y, e.Y),
                                            Math.Max(start.X, e.X), Math.Max(start.Y, e.Y));
            Invalidate();
        }
        protected override void OnMouseUp(MouseEventArgs e) {
            if (!dragging || e.Button != MouseButtons.Left) return;
            OnMouseMove(e);
            dragging = Capture = false;
            if (selection.Width >= 16 && selection.Height >= 16) {
                Area = RectangleToScreen(selection);
                DialogResult = DialogResult.OK;
            }
        }
        protected override void OnPaint(PaintEventArgs e) {
            if (selection.IsEmpty) return;
            using (var pen = new Pen(Color.White, 4)) e.Graphics.DrawRectangle(pen, selection);
        }
    }
}
'@
}

function Get-ScreenPicture {
    param($Owner, [Drawing.Rectangle]$Area = [Drawing.Rectangle]::Empty)
    Initialize-AreaPicker
    $before = [DatabaseInsights.AreaPicker]::SetThreadDpiAwarenessContext([IntPtr](-4))
    if ($before -eq [IntPtr]::Zero) { throw '画面の倍率を確認できません。PNGを使用してください。' }
    try {
        $Owner.Opacity = 0
        if ($Area.IsEmpty) {
            $picker = [DatabaseInsights.AreaPicker]::new()
            try {
                if ($picker.ShowDialog() -ne 'OK') { return }
                $Area = $picker.Area
            }
            finally { $picker.Dispose() }
        }
        if (![Windows.Forms.Screen]::FromRectangle($Area).Bounds.Contains($Area)) {
            throw '1台のモニター内で範囲を選び直してください。'
        }
        # 選択枠やツールが消えてから、指定領域だけをコピーする。
        Start-Sleep -Milliseconds 350
        $image = [Drawing.Bitmap]::new($Area.Width, $Area.Height, [Drawing.Imaging.PixelFormat]::Format24bppRgb)
        try {
            $graphics = [Drawing.Graphics]::FromImage($image)
            try { $graphics.CopyFromScreen($Area.Location, [Drawing.Point]::Empty, $Area.Size) }
            finally { $graphics.Dispose() }
            [pscustomobject]@{ Area = $Area; Picture = New-InsightPicture $image }
        }
        finally { $image.Dispose() }
    }
    finally {
        [void][DatabaseInsights.AreaPicker]::SetThreadDpiAwarenessContext($before)
        $Owner.Opacity = 1
        $Owner.Activate()
    }
}

function Read-PngPicture {
    param([string]$Path)
    $stream = [IO.File]::OpenRead($Path)
    try {
        $header = [byte[]]::new(24)
        if ($stream.Read($header, 0, 24) -ne 24 -or [BitConverter]::ToString($header, 0, 8) -ne '89-50-4E-47-0D-0A-1A-0A') {
            throw 'PNG画像を選択してください。'
        }
        $width = [Net.IPAddress]::NetworkToHostOrder([BitConverter]::ToInt32($header, 16))
        $height = [Net.IPAddress]::NetworkToHostOrder([BitConverter]::ToInt32($header, 20))
        if ($width -lt 16 -or $height -lt 16 -or [long]$width * $height -gt 40000000) {
            throw '画像は縦横ともに16ピクセル以上、合計4,000万画素以内にしてください。'
        }
        $stream.Position = 0
        $image = [Drawing.Image]::FromStream($stream, $false, $true)
        try { New-InsightPicture $image }
        finally { $image.Dispose() }
    }
    finally { $stream.Dispose() }
}

function New-UiControl {
    param($Parent, $Type, $Text, $X, $Y, $Width, $Height)
    $control = New-Object "System.Windows.Forms.$Type"
    $control.Text = $Text
    $control.SetBounds($X, $Y, $Width, $Height)
    if ($Type -eq 'Label') {
        $control.TextAlign = 'MiddleLeft'
        $control.UseMnemonic = $false
    }
    if ($Type -eq 'Button') {
        $control.FlatStyle = 'Flat'
        $control.FlatAppearance.BorderColor = [Drawing.Color]::FromArgb(177, 195, 211)
        $control.BackColor = [Drawing.Color]::White
        $control.Cursor = 'Hand'
    }
    $Parent.Controls.Add($control)
    return $control
}

function Set-PrimaryButton {
    param($Button)
    $Button.BackColor = [Drawing.Color]::FromArgb(0, 94, 170)
    $Button.ForeColor = [Drawing.Color]::White
    $Button.FlatAppearance.BorderSize = 0
}

function New-UiWindow {
    param($Title, $Width, $Height)
    $window = [Windows.Forms.Form]::new()
    $window.Text = $Title
    $window.StartPosition = 'CenterScreen'
    $window.FormBorderStyle = 'FixedDialog'
    $window.MaximizeBox = $false
    $window.Font = [Drawing.Font]::new('Yu Gothic UI', 10)
    $window.BackColor = [Drawing.Color]::FromArgb(245, 248, 251)
    $window.ForeColor = [Drawing.Color]::FromArgb(22, 48, 75)
    $window.ClientSize = [Drawing.Size]::new($Width, $Height)
    $window.AutoScroll = $true
    return $window
}

function Set-UiScale {
    param($Window)
    $Window.AutoScaleDimensions = [Drawing.SizeF]::new(96, 96)
    $Window.AutoScaleMode = 'Dpi'
    $Window.PerformAutoScale()
    $bounds = [Windows.Forms.Screen]::FromControl($Window).WorkingArea
    $Window.Height = [Math]::Min($Window.Height, $bounds.Height)
    $Window.Width = [Math]::Min($Window.Width, $bounds.Width)
}

function Edit-InsightData {
    param($Owner, $Section, [switch]$Editable, [switch]$Graph, $Image)
    $kind = if ($Graph) { 'グラフ' } elseif ($Editable) { '表' } else { '明細' }
    $dialog = New-UiWindow "$($Section.Name)　$kind の編集" 850 410
    try {
        $dialog.StartPosition = 'CenterParent'
        $help = if ($Graph) {
            "1列目は時刻、2列目以降は系列ごとの負荷（AAS）です。「最大 vCPU」列は破線になります。`r`n画像の棒の高さから求めた数値は推定値です。時刻、系列名、数値を確認してください。"
        } elseif ($Editable) {
            "列見出しとデータ行を読み取ります。画像をクリックすると原寸で確認できます。`r`n小数点、記号、SQL、列のずれを確認し、必要に応じて修正してください。"
        } else {
            "見出しを含めてコピーした表を貼り付けてください。`r`n明細シートにはすべて文字列として保存します。"
        }
        [void](New-UiControl $dialog Label $help 16 8 818 52)
        $y = 64
        $data = $Section.Table
        if ($Graph) { $data = if ($Section.Graph) { $Section.Graph.Data } }
        $dialog.Tag = @{ FromImage = ($null -ne $data -and $data.FromImage); Colors = @() }
        if ($Graph -and $Section.Graph) { $dialog.Tag.Colors = $Section.Graph.Colors }
        if ($Editable -and $Image) {
            $preview = New-UiControl $dialog PictureBox '' 16 $y 818 198
            $preview.Image = $Image
            $preview.SizeMode = 'Zoom'
            $preview.Cursor = 'Hand'
            $preview.Add_Click({ Show-LargePicture $dialog $this.Image })
            $y += 206
            $read = New-UiControl $dialog Button 'この画像から読み取る' 16 $y 196 34
            $read.Add_Click({
                try {
                    $dialog.UseWaitCursor = $true
                    try { $draft = Read-InsightData $preview.Image -Graph:$Graph }
                    finally { $dialog.UseWaitCursor = $false }
                    $text = $draft.Text
                    if ($editor.Text.Trim()) {
                        if ($Graph) {
                            if ([Windows.Forms.MessageBox]::Show($dialog, '入力欄を読み取り結果で置き換えますか？', 'グラフの読み取り', 'YesNo', 'Question', 'Button2') -ne 'Yes') { return }
                        }
                        else {
                            $choice = [Windows.Forms.MessageBox]::Show($dialog, "表の末尾に追記しますか？`r`n「いいえ」で入力欄全体を置き換えます。", '表の読み取り', 'YesNoCancel', 'Question')
                            if ($choice -eq 'Cancel') { return }
                            if ($choice -eq 'Yes') {
                                $parts = $text -split '\r\n', 2
                                if (($editor.Text -split '\r\n?|\n', 2)[0] -cne $parts[0]) {
                                    throw '列見出しが一致しません。見出しの表記や列数を確認してください。'
                                }
                                $text = $editor.Text.TrimEnd("`r","`n") + "`r`n" + $parts[1]
                            }
                        }
                    }
                    $editor.Text = $text
                    $dialog.Tag.FromImage = $true
                    $dialog.Tag.Colors = $draft.Colors
                }
                catch { [void][Windows.Forms.MessageBox]::Show($dialog, $_.Exception.Message, '読み取れません。直接入力や貼り付けもできます') }
            })
            [void](New-UiControl $dialog Label '下の入力欄に候補を表示します。内容を確認してから「反映」を押してください。' 224 $y 610 34)
            $y += 38
        }
        [void](New-UiControl $dialog Label '見出し付き、列はタブ区切りで入力または貼り付けます。空にして反映すると削除します。' 16 $y 818 30)
        $y += 32
        $editor = New-UiControl $dialog TextBox '' 16 $y 818 234
        $editor.Multiline = $true
        $editor.WordWrap = $false
        $editor.ScrollBars = 'Both'
        $editor.AcceptsTab = $true
        $editor.MaxLength = 0
        $editor.Height = 234
        if ($data) { $editor.Text = $data.Text }
        $y += 246
        $dialog.ClientSize = [Drawing.Size]::new(850, $y + 50)
        $cancel = New-UiControl $dialog Button 'キャンセル' 566 $y 128 34
        $dialog.CancelButton = $cancel
        $apply = New-UiControl $dialog Button '反映' 706 $y 128 34
        Set-PrimaryButton $apply
        $apply.Add_Click({
            try {
                if ($Graph) {
                    $Section.Graph = ConvertFrom-InsightGraph $editor.Text -FromImage:$dialog.Tag.FromImage -Colors $dialog.Tag.Colors
                }
                else {
                    $table = ConvertFrom-InsightTable $editor.Text -FromImage:$dialog.Tag.FromImage
                    if ($Editable -and $table) { Assert-InsightHeaders $table $Section.Name }
                    $Section.Table = $table
                }
                $dialog.DialogResult = 'OK'
            }
            catch { [void][Windows.Forms.MessageBox]::Show($dialog, $_.Exception.Message, '入力形式を確認してください') }
        })
        Set-UiScale $dialog
        return ($dialog.ShowDialog($Owner) -eq 'OK')
    }
    finally { $dialog.Dispose() }
}

function Show-LargePicture {
    param($Owner, $Image)
    $dialog = [Windows.Forms.Form]::new()
    try {
        $dialog.Text = '原寸プレビュー　（Esc で閉じる）'
        $dialog.StartPosition = 'CenterParent'
        $dialog.AutoScroll = $true
        $view = New-UiControl $dialog PictureBox '' 0 0 $Image.Width $Image.Height
        $view.Image = $Image
        $bounds = [Windows.Forms.Screen]::FromControl($Owner).WorkingArea
        $dialog.ClientSize = [Drawing.Size]::new([Math]::Min($Image.Width, $bounds.Width - 70), [Math]::Min($Image.Height, $bounds.Height - 110))
        $dialog.Add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $dialog.Close() } })
        [void]$dialog.ShowDialog($Owner)
    }
    finally { $dialog.Dispose() }
}

function Update-InsightPreview {
    param($Ui)
    $editable = $Ui.Report.Mode -eq 'Editable'
    $section = $Ui.Report.Sections[$Ui.Index]
    $item = $Ui.List.Items[$Ui.Index]
    $item.SubItems[1].Text = [string]$section.Pictures.Count
    $item.SubItems[2].Text = if ($section.Table) { "$($section.Table.Rows.Count - 1)行" } else { '―' }
    $Ui.Table.Enabled = $Ui.Index -gt 0
    $Ui.Table.Text = if ($editable) { '表を編集…' } else { '明細を貼付…' }
    $Ui.Graph.Visible = $editable
    $Ui.List.Columns[2].Text = if ($editable) { '表' } else { '明細' }
    $Ui.List.Columns[3].Width = if ($editable) { [Math]::Max(52, [int]($Ui.List.ClientSize.Width * 0.19)) } else { 0 }
    $Ui.List.Columns[0].Width = $Ui.List.ClientSize.Width - $Ui.List.Columns[1].Width - $Ui.List.Columns[2].Width - $Ui.List.Columns[3].Width - 5
    foreach ($i in 0..5) {
        $tab = $Ui.Report.Sections[$i]
        $Ui.List.Items[$i].SubItems[3].Text = if ($tab.Graph) { "$($tab.Graph.Data.Rows.Count - 1)点" }
            elseif ($i -gt 0 -and $Ui.Report.Sections[0].Graph) { '共通' } else { '―' }
    }
    $Ui.Next.Enabled = $Ui.Index -lt 5
    $Ui.AreaKey = if ($Ui.Index -eq 0) { 'Graph' } else { 'Tabs' }
    $Ui.Repeat.Enabled = !$Ui.Areas[$Ui.AreaKey].IsEmpty
    $Ui.PrevImage.Enabled = $Ui.PictureIndex -gt 0
    $Ui.NextImage.Enabled = $Ui.PictureIndex -lt ($section.Pictures.Count - 1)
    $Ui.Remove.Enabled = $section.Pictures.Count -gt 0
    $Ui.Caption.Text = $section.Name
    if ($Ui.Preview.Image) {
        $Ui.Preview.Image.Dispose()
        $Ui.Preview.Image = $null
    }
    if ($section.Pictures.Count) {
        $pic = $section.Pictures[$Ui.PictureIndex]
        $stream = [IO.MemoryStream]::new($pic.Bytes, $false)
        try {
            $image = [Drawing.Image]::FromStream($stream)
            try { $Ui.Preview.Image = [Drawing.Bitmap]::new($image) }
            finally { $image.Dispose() }
        }
        finally { $stream.Dispose() }
        $Ui.Caption.Text += "　$($Ui.PictureIndex + 1) / $($section.Pictures.Count)　　$($pic.Width) × $($pic.Height) px"
    }
    $Ui.Hint.Text = if ($editable -and $Ui.Index -eq 0) {
        '軸と凡例を含む積み上げ縦棒を撮影し、「グラフを編集」で画像から読み取るか時系列を貼り付けます。反映したグラフを各タブで共用します。'
    } elseif ($editable) {
        '見出しと表を撮影後、「表を編集」で読み取って反映します。個別のグラフも別に撮影して反映できます。画像の追加・削除だけでは表やグラフは変わりません。'
    } elseif ($Ui.Index -eq 0 -and $section.Pictures.Count) {
        '共通グラフを登録しました。「次の項目へ」を押し、AWSで「上位の SQL」の表を表示してください。'
    } elseif ($Ui.Index -eq 0) {
        '上段のグラフと凡例を1枚撮影します。各タブにグラフも含めて撮る場合は「次の項目へ」で省略します。'
    } else {
        "AWSで「$($section.Name)」を開き、描画後に撮影します。続きの画像は同じ項目に追加できます。"
    }
}

function Add-SectionImage {
    param($Ui, $Picture)
    $pictures = $Ui.Report.Sections[$Ui.Index].Pictures
    if ($Ui.Index -eq 0 -and $pictures.Count) {
        if ([Windows.Forms.MessageBox]::Show($Ui.Form, '共通グラフを新しい画像に置き換えますか？', '共通グラフ', 'YesNo', 'Question') -ne 'Yes') { return }
        $pictures.Clear()
    }
    $pictures.Add($Picture)
    $Ui.PicturesChanged = $true
    $Ui.Dirty = $true
    $Ui.PictureIndex = $pictures.Count - 1
    Update-InsightPreview $Ui
}

function Save-InsightBook {
    param($Ui)
    $report = $Ui.Report
    $report.Instance = $Ui.Instance.Text.Trim()
    $report.Period = $Ui.Period.Text.Trim()
    if (!$report.Instance -or !$report.Period) { throw 'DBインスタンスと対象期間（タイムゾーンを含む）を入力してください。' }
    $missing = @(Get-MissingInsightData $report)
    if ($missing.Count) {
        $message = "次の項目を取得していません。`r`n$($missing -join '、')`r`n`r`n該当シートに「未取得」と明記して保存しますか？"
        if ([Windows.Forms.MessageBox]::Show($Ui.Form, $message, '未取得のタブがあります', 'YesNo', 'Warning', 'Button2') -ne 'Yes') { return }
    }
    $saveAs = [Windows.Forms.SaveFileDialog]::new()
    try {
        $saveAs.Filter = 'Excel ブック (*.xlsx)|*.xlsx'
        $saveAs.FileName = 'DBLoad_' + (Get-Date -Format 'yyyyMMdd_HHmmss') + '.xlsx'
        $saveAs.Title = 'Excelブックを新しい名前で保存'
        $saveAs.OverwritePrompt = $false
        if ($saveAs.ShowDialog($Ui.Form) -ne 'OK') { return }
        $Ui.Form.UseWaitCursor = $true
        try { Export-InsightReport $report $saveAs.FileName -AllowIncomplete:($missing.Count -gt 0) }
        finally { $Ui.Form.UseWaitCursor = $false }
        # 一方のモードで保存しても、もう一方にしか含まれない未保存の入力は残る。
        if ($report.Mode -eq 'Picture') { $Ui.PicturesChanged = $false }
        else { $Ui.GraphsChanged = $false }
        $Ui.Dirty = $Ui.PicturesChanged -or $Ui.GraphsChanged
        if ([Windows.Forms.MessageBox]::Show($Ui.Form, "保存しました。`r`n$($saveAs.FileName)`r`n`r`nブックを開きますか？", '保存完了', 'YesNo', 'Information') -eq 'Yes') {
            try { Invoke-Item -LiteralPath $saveAs.FileName }
            catch { [void][Windows.Forms.MessageBox]::Show($Ui.Form, $_.Exception.Message, '保存済みですが、ブックを開けませんでした') }
        }
    }
    finally { $saveAs.Dispose() }
}

function New-InsightWindow {
    $form = New-UiWindow 'Database Insights    /    DB 負荷分析' 752 566
    $ui = @{
        Form = $form; Report = New-InsightReport
        Index = 0; PictureIndex = 0; Dirty = $false
        PicturesChanged = $false; GraphsChanged = $false
        Areas = @{ Graph = [Drawing.Rectangle]::Empty; Tabs = [Drawing.Rectangle]::Empty }
    }
    $heading = New-UiControl $form Label 'DB 負荷分析を Excel に保存' 18 10 480 36
    $heading.Font = [Drawing.Font]::new('Yu Gothic UI', 15, [Drawing.FontStyle]::Bold)
    $pin = New-UiControl $form CheckBox '常に手前に表示' 588 15 146 26
    $pin.Checked = $true
    $form.TopMost = $true
    $pin.Add_CheckedChanged({ $ui.Form.TopMost = $this.Checked })
    [void](New-UiControl $form Label 'DB インスタンス' 18 53 250 23)
    [void](New-UiControl $form Label '対象期間　（例　2026/12/01 09:00 ～ 10:00 JST）' 284 53 450 23)
    $ui.Instance = New-UiControl $form TextBox '' 18 80 252 28
    $ui.Period = New-UiControl $form TextBox '' 284 80 450 28
    $ui.Instance.MaxLength = $ui.Period.MaxLength = 128
    $ui.Instance.Add_TextChanged({ $ui.Dirty = $true })
    $ui.Period.Add_TextChanged({ $ui.Dirty = $true })
    [void](New-UiControl $form Label '出力モード' 18 118 86 30)
    $ui.Mode = New-UiControl $form ComboBox '' 106 119 210 30
    $ui.Mode.DropDownStyle = 'DropDownList'
    $ui.Mode.Items.AddRange(@('画像を貼り付ける', '表・グラフを再現'))
    $ui.Mode.SelectedIndex = 0
    $ui.ModeNote = New-UiControl $form Label '画像と、貼り付けた明細を保存します。' 330 116 404 34
    $ui.Hint = New-UiControl $form Label '' 18 152 716 43
    $ui.List = New-UiControl $form ListView '' 18 200 352 204
    $ui.List.View = 'Details'
    $ui.List.HeaderStyle = 'Nonclickable'
    $ui.List.FullRowSelect = $true
    $ui.List.HideSelection = $false
    $ui.List.MultiSelect = $false
    $ui.List.BorderStyle = 'FixedSingle'
    [void]$ui.List.Columns.Add('出力項目', 155)
    [void]$ui.List.Columns.Add('画像', 45)
    [void]$ui.List.Columns.Add('明細', 66)
    [void]$ui.List.Columns.Add('時系列', 0)
    foreach ($section in $ui.Report.Sections) {
        $entry = $ui.List.Items.Add($section.Name)
        [void]$entry.SubItems.Add('0')
        [void]$entry.SubItems.Add('―')
        [void]$entry.SubItems.Add('―')
    }
    $ui.Next = New-UiControl $form Button '次の項目へ' 18 412 106 33
    $ui.Table = New-UiControl $form Button '明細を貼付…' 130 412 112 33
    $ui.Graph = New-UiControl $form Button 'グラフを編集…' 248 412 122 33
    $ui.Caption = New-UiControl $form Label '' 384 195 350 26
    $ui.Preview = New-UiControl $form PictureBox '' 384 224 350 180
    $ui.Preview.SizeMode = 'Zoom'
    $ui.Preview.BackColor = [Drawing.Color]::FromArgb(223, 232, 240)
    $ui.Preview.Cursor = 'Hand'
    $ui.PrevImage = New-UiControl $form Button '前の画像' 384 412 88 33
    $ui.NextImage = New-UiControl $form Button '次の画像' 478 412 88 33
    $ui.Remove = New-UiControl $form Button 'この画像を削除' 604 412 130 33
    [void](New-UiControl $form Label 'ドラッグで範囲を指定します。Esc で中止、プレビューをクリックすると原寸で確認できます。' 18 453 716 33)
    $ui.Capture = New-UiControl $form Button '範囲を選んで撮影' 18 496 178 46
    $ui.Repeat = New-UiControl $form Button '同じ範囲で撮影' 206 496 166 46
    $import = New-UiControl $form Button 'PNG を追加…' 382 496 134 46
    $save = New-UiControl $form Button 'Excel に保存…' 556 496 178 46
    Set-PrimaryButton $ui.Capture
    Set-PrimaryButton $save

    $ui.Mode.Add_SelectedIndexChanged({
        if ($this.SelectedIndex -eq 1) {
            $ui.Report.Mode = 'Editable'
            $ui.ModeNote.Text = '反映した表・グラフを保存します。画像は含みません。'
        }
        else {
            $ui.Report.Mode = 'Picture'
            $ui.ModeNote.Text = '画像と明細を保存します。時系列は含みません。'
        }
        Update-InsightPreview $ui
    })
    $ui.List.Add_SelectedIndexChanged({
        if ($this.SelectedIndices.Count) {
            $ui.Index = $this.SelectedIndices[0]
            $ui.PictureIndex = 0
            Update-InsightPreview $ui
        }
    })
    $ui.Next.Add_Click({
        $next = $ui.List.Items[$ui.Index + 1]
        $next.Selected = $true
        $next.EnsureVisible()
    })
    $ui.PrevImage.Add_Click({ $ui.PictureIndex--; Update-InsightPreview $ui })
    $ui.NextImage.Add_Click({ $ui.PictureIndex++; Update-InsightPreview $ui })
    $ui.Preview.Add_Click({ if ($this.Image) { Show-LargePicture $ui.Form $this.Image } })
    $ui.Remove.Add_Click({
        if ([Windows.Forms.MessageBox]::Show($ui.Form, '表示中の画像を削除しますか？', '画像の削除', 'YesNo', 'Question', 'Button2') -eq 'Yes') {
            $ui.Report.Sections[$ui.Index].Pictures.RemoveAt($ui.PictureIndex)
            $ui.PicturesChanged = [bool]($ui.Report.Sections | Where-Object { $_.Pictures.Count })
            $ui.PictureIndex = [Math]::Max(0, $ui.PictureIndex - 1)
            $ui.Dirty = $true
            Update-InsightPreview $ui
        }
    })
    $edit = {
        if (Edit-InsightData $ui.Form $ui.Report.Sections[$ui.Index] -Editable:($ui.Report.Mode -eq 'Editable') -Graph:($this -eq $ui.Graph) -Image $ui.Preview.Image) {
            if ($this -eq $ui.Graph) {
                $ui.GraphsChanged = [bool]($ui.Report.Sections | Where-Object { $_.Graph })
            }
            $ui.Dirty = $true
            Update-InsightPreview $ui
        }
    }
    $ui.Table.Add_Click($edit)
    $ui.Graph.Add_Click($edit)
    $shoot = {
        try {
            $area = if ($this -eq $ui.Repeat) { $ui.Areas[$ui.AreaKey] } else { [Drawing.Rectangle]::Empty }
            $shot = Get-ScreenPicture $ui.Form $area
            if ($shot) {
                $ui.Areas[$ui.AreaKey] = $shot.Area
                Add-SectionImage $ui $shot.Picture
            }
        }
        catch { [void][Windows.Forms.MessageBox]::Show($ui.Form, $_.Exception.Message, '撮影できませんでした。PNGの追加も可能です') }
    }
    $ui.Capture.Add_Click($shoot)
    $ui.Repeat.Add_Click($shoot)
    $import.Add_Click({
        $dialog = [Windows.Forms.OpenFileDialog]::new()
        try {
            $dialog.Filter = 'PNG 画像 (*.png)|*.png'
            if ($dialog.ShowDialog($ui.Form) -eq 'OK') { Add-SectionImage $ui (Read-PngPicture $dialog.FileName) }
        }
        catch { [void][Windows.Forms.MessageBox]::Show($ui.Form, $_.Exception.Message, '画像を追加できませんでした') }
        finally { $dialog.Dispose() }
    })
    $save.Add_Click({
        try { Save-InsightBook $ui }
        catch { [void][Windows.Forms.MessageBox]::Show($ui.Form, $_.Exception.Message, '保存できませんでした') }
    })
    $form.Add_Shown({
        $size = $ui.List.ClientSize.Width - 4
        $ui.List.Columns[1].Width = [int]($size * 0.13)
        $ui.List.Columns[2].Width = [int]($size * 0.19)
        $ui.List.Items[0].Selected = $true
    })
    $form.Add_FormClosing({
        $warning = '保存していない内容が失われます。終了しますか？'
        if ($ui.PicturesChanged -and $ui.Report.Mode -eq 'Editable') {
            $warning = "再現モードのブックには元画像が含まれません。`r`n$warning"
        } elseif ($ui.GraphsChanged -and $ui.Report.Mode -eq 'Picture') {
            $warning = "画像モードのブックには時系列が含まれません。`r`n$warning"
        }
        if ($ui.Dirty -and [Windows.Forms.MessageBox]::Show($ui.Form, $warning, '終了の確認', 'YesNo', 'Warning', 'Button2') -ne 'Yes') {
            $_.Cancel = $true
        }
    })
    Set-UiScale $form
    Update-InsightPreview $ui
    return $ui
}

if ($MyInvocation.InvocationName -ne '.') {
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { throw 'Start.cmd から起動してください。' }
    [Windows.Forms.Application]::EnableVisualStyles()
    $ui = New-InsightWindow
    try { [void]$ui.Form.ShowDialog() }
    finally {
        if ($ui.Preview.Image) { $ui.Preview.Image.Dispose() }
        $ui.Form.Dispose()
    }
}
