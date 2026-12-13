#requires -Version 5.1
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
. (Join-Path $PSScriptRoot 'Report.ps1')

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

function Edit-InsightTable {
    param($Owner, $Section)
    $dialog = New-UiWindow "$($Section.Name)　明細の追加" 660 390
    try {
        $dialog.StartPosition = 'CenterParent'
        [void](New-UiControl $dialog Label "見出しを含めて表をコピーし、下に貼り付けます。1行1件、列はタブ区切りです。`r`n明細シートには文字列として保存します。空にして反映すると明細を削除します。" 16 10 628 52)
        $editor = New-UiControl $dialog TextBox '' 16 72 628 254
        $editor.Multiline = $true
        $editor.WordWrap = $false
        $editor.ScrollBars = 'Both'
        $editor.AcceptsTab = $true
        $editor.MaxLength = 0
        $editor.Height = 254
        if ($Section.Table) { $editor.Text = $Section.Table.Text }
        $cancel = New-UiControl $dialog Button 'キャンセル' 376 340 128 34
        $dialog.CancelButton = $cancel
        $apply = New-UiControl $dialog Button '反映' 516 340 128 34
        Set-PrimaryButton $apply
        $apply.Add_Click({
            try {
                $Section.Table = ConvertFrom-InsightTable $editor.Text
                $dialog.DialogResult = 'OK'
            }
            catch { [void][Windows.Forms.MessageBox]::Show($dialog, $_.Exception.Message, '表の形式を確認してください') }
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
    $section = $Ui.Report.Sections[$Ui.Index]
    $item = $Ui.List.Items[$Ui.Index]
    $item.SubItems[1].Text = [string]$section.Pictures.Count
    $item.SubItems[2].Text = if ($section.Table) { "$($section.Table.Rows.Count - 1)行" } else { '―' }
    $Ui.Table.Enabled = $Ui.Index -gt 0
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
    $Ui.Hint.Text = if ($Ui.Index -eq 0 -and $section.Pictures.Count) {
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
    $missing = @($report.Sections[1..5] | Where-Object { !$_.Pictures.Count })
    if ($missing.Count -eq 5) { throw '先に分析タブの画像を追加してください。' }
    if ($missing.Count) {
        $message = "次のタブには画像がありません。`r`n$($missing.Name -join '、')`r`n`r`n該当シートに「未取得」と明記して保存しますか？"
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
        $Ui.Dirty = $false
        if ([Windows.Forms.MessageBox]::Show($Ui.Form, "保存しました。`r`n$($saveAs.FileName)`r`n`r`nブックを開きますか？", '保存完了', 'YesNo', 'Information') -eq 'Yes') {
            try { Invoke-Item -LiteralPath $saveAs.FileName }
            catch { [void][Windows.Forms.MessageBox]::Show($Ui.Form, $_.Exception.Message, '保存済みですが、ブックを開けませんでした') }
        }
    }
    finally { $saveAs.Dispose() }
}

function New-InsightWindow {
    $form = New-UiWindow 'Database Insights    /    DB 負荷分析' 752 526
    $ui = @{
        Form = $form; Report = New-InsightReport
        Index = 0; PictureIndex = 0; Dirty = $false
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
    $ui.Hint = New-UiControl $form Label '' 18 112 716 43
    $ui.List = New-UiControl $form ListView '' 18 160 264 204
    $ui.List.View = 'Details'
    $ui.List.HeaderStyle = 'Nonclickable'
    $ui.List.FullRowSelect = $true
    $ui.List.HideSelection = $false
    $ui.List.MultiSelect = $false
    $ui.List.BorderStyle = 'FixedSingle'
    [void]$ui.List.Columns.Add('出力項目', 155)
    [void]$ui.List.Columns.Add('画像', 45)
    [void]$ui.List.Columns.Add('明細', 60)
    foreach ($section in $ui.Report.Sections) {
        $entry = $ui.List.Items.Add($section.Name)
        [void]$entry.SubItems.Add('0')
        [void]$entry.SubItems.Add('―')
    }
    $ui.Next = New-UiControl $form Button '次の項目へ' 18 372 128 33
    $ui.Table = New-UiControl $form Button '明細を貼付…' 154 372 128 33
    $ui.Caption = New-UiControl $form Label '' 300 155 434 26
    $ui.Preview = New-UiControl $form PictureBox '' 300 184 434 180
    $ui.Preview.SizeMode = 'Zoom'
    $ui.Preview.BackColor = [Drawing.Color]::FromArgb(223, 232, 240)
    $ui.Preview.Cursor = 'Hand'
    $ui.PrevImage = New-UiControl $form Button '前の画像' 300 372 88 33
    $ui.NextImage = New-UiControl $form Button '次の画像' 394 372 88 33
    $ui.Remove = New-UiControl $form Button 'この画像を削除' 604 372 130 33
    [void](New-UiControl $form Label 'ドラッグで範囲を指定します。Esc で中止、プレビューをクリックすると原寸で確認できます。' 18 413 716 33)
    $ui.Capture = New-UiControl $form Button '範囲を選んで撮影' 18 456 178 46
    $ui.Repeat = New-UiControl $form Button '同じ範囲で撮影' 206 456 166 46
    $import = New-UiControl $form Button 'PNG を追加…' 382 456 134 46
    $save = New-UiControl $form Button 'Excel に保存…' 556 456 178 46
    Set-PrimaryButton $ui.Capture
    Set-PrimaryButton $save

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
            $ui.PictureIndex = [Math]::Max(0, $ui.PictureIndex - 1)
            $ui.Dirty = $true
            Update-InsightPreview $ui
        }
    })
    $ui.Table.Add_Click({
        if (Edit-InsightTable $ui.Form $ui.Report.Sections[$ui.Index]) {
            $ui.Dirty = $true
            Update-InsightPreview $ui
        }
    })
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
        $ui.List.Columns[0].Width = [int]($size * 0.58)
        $ui.List.Columns[1].Width = [int]($size * 0.17)
        $ui.List.Columns[2].Width = [int]($size * 0.25)
        $ui.List.Items[0].Selected = $true
    })
    $form.Add_FormClosing({
        if ($ui.Dirty -and [Windows.Forms.MessageBox]::Show($ui.Form, '保存していない内容が失われます。終了しますか？', '終了の確認', 'YesNo', 'Warning', 'Button2') -ne 'Yes') {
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
