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
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using System.Runtime.InteropServices;

namespace DatabaseInsights {
    public sealed class AreaPicker : Form {
        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);

        private Point start;
        private bool dragging;
        private Rectangle selection;
        private Rectangle guideLocal;
        private readonly Rectangle guideScreen;
        public Rectangle Area { get; private set; }

        public AreaPicker() : this(Rectangle.Empty) { }

        public AreaPicker(Rectangle guide) {
            guideScreen = guide;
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
            if (!guideScreen.IsEmpty) {
                guideLocal = RectangleToClient(guideScreen);
            }
            Activate();
        }
        protected override void OnKeyDown(KeyEventArgs e) {
            if (e.KeyCode == Keys.Escape) DialogResult = DialogResult.Cancel;
        }
        protected override void OnMouseDown(MouseEventArgs e) {
            if (e.Button == MouseButtons.Right) { DialogResult = DialogResult.Cancel; return; }
            if (e.Button != MouseButtons.Left) return;
            start = e.Location;
            selection = Rectangle.Empty;
            dragging = true;
            Capture = true;
            Invalidate();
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
            } else {
                selection = Rectangle.Empty;
                Invalidate();
            }
        }
        protected override void OnPaint(PaintEventArgs e) {
            var g = e.Graphics;
            // 前回の範囲を淡い破線でガイド表示する。
            if (!guideLocal.IsEmpty) {
                using (var guidePen = new Pen(Color.FromArgb(200, 125, 211, 252), 2) { DashStyle = DashStyle.Dash }) {
                    g.DrawRectangle(guidePen, guideLocal);
                }
            }
            // 操作ヒントをプライマリモニター上部に表示する。
            var primary = RectangleToClient(Screen.PrimaryScreen.WorkingArea);
            using (var font = new Font("Yu Gothic UI", 11f, FontStyle.Bold))
            using (var bg = new SolidBrush(Color.FromArgb(230, 15, 23, 42)))
            using (var fg = new SolidBrush(Color.White)) {
                string hint = "ドラッグで撮影範囲を選択　／　Esc・右クリックで中止";
                var sz = g.MeasureString(hint, font);
                var box = new RectangleF(primary.Left + (primary.Width - sz.Width - 28) / 2f, primary.Top + 16, sz.Width + 28, sz.Height + 14);
                g.FillRectangle(bg, box);
                g.DrawString(hint, font, fg, box.Left + 14, box.Top + 7);
            }
            if (selection.IsEmpty) return;
            using (var outerPen = new Pen(Color.FromArgb(220, 15, 23, 42), 5))
            using (var innerPen = new Pen(Color.White, 2)) {
                g.DrawRectangle(outerPen, selection);
                g.DrawRectangle(innerPen, selection);
            }
            using (var font = new Font("Yu Gothic UI", 10f, FontStyle.Bold))
            using (var bg = new SolidBrush(Color.FromArgb(235, 15, 23, 42)))
            using (var fg = new SolidBrush(Color.White)) {
                string dim = string.Format("{0} × {1} px", selection.Width, selection.Height);
                var sz = g.MeasureString(dim, font);
                float bx = selection.Left;
                float by = selection.Top - sz.Height - 12;
                if (by < 4) by = selection.Bottom + 6;
                g.FillRectangle(bg, bx, by, sz.Width + 14, sz.Height + 8);
                g.DrawString(dim, font, fg, bx + 7, by + 4);
            }
        }
    }
}
'@
}

function Get-ScreenPicture {
    param($Owner, [Drawing.Rectangle]$Area = [Drawing.Rectangle]::Empty, [Drawing.Rectangle]$GuideArea = [Drawing.Rectangle]::Empty)
    Initialize-AreaPicker
    $before = [DatabaseInsights.AreaPicker]::SetThreadDpiAwarenessContext([IntPtr](-4))
    if ($before -eq [IntPtr]::Zero) { throw '画面の倍率を確認できません。PNGを使用してください。' }
    try {
        $Owner.Opacity = 0
        $Owner.Refresh()
        [Windows.Forms.Application]::DoEvents()
        if ($Area.IsEmpty) {
            $picker = [DatabaseInsights.AreaPicker]::new($GuideArea)
            try {
                if ($picker.ShowDialog() -ne 'OK') { return }
                $Area = $picker.Area
            }
            finally { $picker.Dispose() }
        }
        if (![Windows.Forms.Screen]::FromRectangle($Area).Bounds.Contains($Area)) {
            throw '1台のモニター内で範囲を選び直してください。'
        }
        # 選択枠やツールが画面から完全に消えてから指定領域をコピーする。
        [Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 260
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

function ConvertFrom-PictureBytes {
    param([byte[]]$Bytes)
    $stream = [IO.MemoryStream]::new($Bytes, $false)
    try {
        $image = [Drawing.Image]::FromStream($stream)
        try { [Drawing.Bitmap]::new($image) }
        finally { $image.Dispose() }
    }
    finally { $stream.Dispose() }
}

function Import-AllInsightImages {
    param($Report, [switch]$Overwrite)
    $succeeded = [Collections.Generic.List[string]]::new()
    $skipped = [Collections.Generic.List[string]]::new()
    $failed = [Collections.Generic.List[string]]::new()

    # 共通グラフ
    $common = $Report.Sections[0]
    if ($common.Pictures.Count) {
        if ($common.Graph -and !$Overwrite) {
            $skipped.Add($common.Name)
        }
        else {
            $bmp = ConvertFrom-PictureBytes $common.Pictures[0].Bytes
            try {
                $draft = Read-InsightData $bmp -Graph
                $common.Graph = ConvertFrom-InsightGraph $draft.Text -FromImage -Colors $draft.Colors
                $succeeded.Add("$($common.Name)（$($common.Graph.Data.Rows.Count - 1)点）")
            }
            catch { $failed.Add("$($common.Name): $($_.Exception.Message)") }
            finally { $bmp.Dispose() }
        }
    }

    # 各分析タブ（複数枚の画像は見出し一致時に自動追記）
    foreach ($section in $Report.Sections[1..5]) {
        if (!$section.Pictures.Count) { continue }
        if ($section.Table -and !$Overwrite) {
            $skipped.Add($section.Name)
            continue
        }
        $mergedText = ''
        $headerKey = ''
        $errorMsg = ''
        for ($pi = 0; $pi -lt $section.Pictures.Count; $pi++) {
            $bmp = ConvertFrom-PictureBytes $section.Pictures[$pi].Bytes
            try {
                $draft = Read-InsightData $bmp
                if (!$mergedText) {
                    $mergedText = $draft.Text
                    $headerKey = (($draft.Text -split '\r\n?|\n', 2)[0] -replace '\s+', ' ').Trim()
                }
                else {
                    $parts = $draft.Text -split '\r\n?|\n', 2
                    $nextKey = ($parts[0] -replace '\s+', ' ').Trim()
                    $baseCols = ($headerKey.Split([char]9)).Count
                    $nextCols = ($parts[0].Split([char]9)).Count
                    if (($nextKey -ceq $headerKey -or $nextCols -eq $baseCols) -and $parts.Count -ge 2) {
                        $mergedText = $mergedText.TrimEnd("`r", "`n") + "`r`n" + $parts[1]
                    }
                    else {
                        $errorMsg = "$($pi + 1)枚目の列数が一致しないため省略"
                        break
                    }
                }
            }
            catch {
                if (!$mergedText) { $errorMsg = $_.Exception.Message; break }
                else { $errorMsg = "$($pi + 1)枚目で読み取り失敗: $($_.Exception.Message)"; break }
            }
            finally { $bmp.Dispose() }
        }
        if ($mergedText) {
            try {
                $table = ConvertFrom-InsightTable $mergedText -FromImage
                Assert-InsightHeaders $table $section.Name
                $section.Table = $table
                $note = "$($section.Name)（$($table.Rows.Count - 1)行" + $(if ($errorMsg) { "・$errorMsg" } else { '' }) + '）'
                $succeeded.Add($note)
            }
            catch { $failed.Add("$($section.Name): $($_.Exception.Message)") }
        }
        elseif ($errorMsg) {
            $failed.Add("$($section.Name): $errorMsg")
        }
    }

    [pscustomobject]@{
        Succeeded = $succeeded.ToArray()
        Skipped   = $skipped.ToArray()
        Failed    = $failed.ToArray()
    }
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

$script:UiBodyFont = $null
$script:UiHeadingFont = $null

function Get-UiFont {
    param([switch]$Heading)
    if ($Heading) {
        if (!$script:UiHeadingFont) { $script:UiHeadingFont = [Drawing.Font]::new('Yu Gothic UI', 15, [Drawing.FontStyle]::Bold) }
        return $script:UiHeadingFont
    }
    if (!$script:UiBodyFont) { $script:UiBodyFont = [Drawing.Font]::new('Yu Gothic UI', 10) }
    return $script:UiBodyFont
}

function New-UiWindow {
    param($Title, $Width, $Height)
    $window = [Windows.Forms.Form]::new()
    $window.Text = $Title
    $window.StartPosition = 'CenterScreen'
    $window.FormBorderStyle = 'FixedDialog'
    $window.MaximizeBox = $false
    $window.Font = Get-UiFont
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

function Sync-TextToGrid {
    param($Grid, [string]$Text)
    $Grid.Columns.Clear()
    $Grid.Rows.Clear()
    if ([string]::IsNullOrWhiteSpace($Text)) { return $false }
    $lines = $Text.TrimStart("`r", "`n").TrimEnd("`r", "`n") -split '\r\n?|\n'
    if ($lines.Count -lt 1) { return $false }
    $headers = $lines[0].Split([char]9)
    if ($headers.Count -lt 2 -or $headers.Count -gt 26) { return $false }
    for ($c = 0; $c -lt $headers.Count; $c++) {
        $col = [Windows.Forms.DataGridViewTextBoxColumn]::new()
        $col.Name = "C$c"
        $col.HeaderText = $headers[$c]
        $col.SortMode = 'NotSortable'
        $col.MinimumWidth = 70
        [void]$Grid.Columns.Add($col)
    }
    for ($r = 1; $r -lt $lines.Count; $r++) {
        $cells = $lines[$r].Split([char]9)
        $rowArr = [object[]]::new($headers.Count)
        for ($c = 0; $c -lt $headers.Count; $c++) {
            $rowArr[$c] = if ($c -lt $cells.Count) { $cells[$c] } else { '' }
        }
        [void]$Grid.Rows.Add($rowArr)
    }
    $Grid.AutoResizeColumns([Windows.Forms.DataGridViewAutoSizeColumnsMode]::DisplayedCells)
    return $true
}

function ConvertFrom-GridToText {
    param($Grid)
    if ($Grid.Columns.Count -eq 0) { return '' }
    $sb = [Text.StringBuilder]::new()
    $headers = for ($c = 0; $c -lt $Grid.Columns.Count; $c++) { [string]$Grid.Columns[$c].HeaderText }
    [void]$sb.Append(($headers -join "`t"))
    foreach ($row in $Grid.Rows) {
        if ($row.IsNewRow) { continue }
        $vals = for ($c = 0; $c -lt $Grid.Columns.Count; $c++) {
            $v = $row.Cells[$c].Value
            if ($null -eq $v) { '' } else { ([string]$v) -replace '[\r\n\t]+', ' ' }
        }
        if (($vals -join '').Trim() -eq '') { continue }
        [void]$sb.Append("`r`n").Append(($vals -join "`t"))
    }
    return $sb.ToString()
}

function Edit-InsightData {
    param($Owner, $Section, [switch]$Editable, [switch]$Graph, $Image)
    $kind = if ($Graph) { 'グラフ' } elseif ($Editable) { '表' } else { '明細' }
    $dialog = New-UiWindow "$($Section.Name)　$kind の編集" 880 440
    try {
        $dialog.StartPosition = 'CenterParent'
        $dialog.FormBorderStyle = 'Sizable'
        $dialog.MaximizeBox = $true
        $help = if ($Graph) {
            "1列目は時刻、2列目以降は系列ごとの負荷（AAS）です。「最大 vCPU」列は破線になります。`r`n画像の棒の高さから求めた数値は推定値です。時刻、系列名、数値を確認してください。"
        } elseif ($Editable) {
            "列見出しとデータ行を読み取ります。画像をクリックすると原寸で確認できます。`r`nコンソールからコピーした表の貼り付けや、表形式グリッドでのセル修正も可能です。"
        } else {
            "見出しを含めてコピーした表を貼り付けてください。`r`n明細シートにはすべて文字列として保存します。"
        }
        $helpLabel = New-UiControl $dialog Label $help 16 8 848 48
        $helpLabel.Anchor = 'Top, Left, Right'
        $y = 60
        $data = $Section.Table
        if ($Graph) { $data = if ($Section.Graph) { $Section.Graph.Data } }
        $dialog.Tag = @{ FromImage = ($null -ne $data -and $data.FromImage); Colors = @(); Syncing = $false }
        if ($Graph -and $Section.Graph) { $dialog.Tag.Colors = $Section.Graph.Colors }

        if ($Editable -and $Image) {
            $preview = New-UiControl $dialog PictureBox '' 16 $y 848 190
            $preview.Image = $Image
            $preview.SizeMode = 'Zoom'
            $preview.Cursor = 'Hand'
            $preview.Anchor = 'Top, Left, Right'
            $preview.Add_Click({ Show-LargePicture $dialog $this.Image })
            $y += 198
        }

        # 編集ツールバー（読み取り / クリップボード貼付 / 表形式切替 / 重複行除去）
        $tx = 16
        if ($Editable -and $Image) {
            $read = New-UiControl $dialog Button 'この画像から読み取る' $tx $y 186 34
            Set-PrimaryButton $read
            $tx += 194
        }
        $pasteBtn = New-UiControl $dialog Button 'クリップボードから貼付' $tx $y 176 34
        $tx += 184
        $toggleGrid = New-UiControl $dialog Button '表形式で編集' $tx $y 132 34
        $tx += 140
        $dedupBtn = New-UiControl $dialog Button '重複行を除去' $tx $y 124 34
        $y += 42

        $subLabel = New-UiControl $dialog Label '見出し付き、列はタブ区切りで入力または貼り付けます。空にして反映すると削除します。' 16 $y 848 26
        $subLabel.Anchor = 'Top, Left, Right'
        $y += 28

        $editor = New-UiControl $dialog TextBox '' 16 $y 848 240
        $editor.Multiline = $true
        $editor.WordWrap = $false
        $editor.ScrollBars = 'Both'
        $editor.AcceptsTab = $true
        $editor.MaxLength = 0
        $editor.Height = 240
        $editor.Anchor = 'Top, Bottom, Left, Right'
        if ($data) { $editor.Text = $data.Text }

        $grid = New-UiControl $dialog DataGridView '' 16 $y 848 240
        $grid.Visible = $false
        $grid.Anchor = 'Top, Bottom, Left, Right'
        $grid.BackgroundColor = [Drawing.Color]::White
        $grid.BorderStyle = 'FixedSingle'
        $grid.RowHeadersWidth = 36
        $grid.AllowUserToResizeRows = $false
        $grid.ClipboardCopyMode = 'EnableWithoutHeaderText'
        $grid.AlternatingRowsDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(241, 246, 250)

        $gridSync = {
            if ($dialog.Tag.Syncing) { return }
            $dialog.Tag.Syncing = $true
            try { $editor.Text = ConvertFrom-GridToText $grid }
            finally { $dialog.Tag.Syncing = $false }
        }
        $grid.Add_CellValueChanged($gridSync)
        $grid.Add_UserDeletedRow($gridSync)
        $grid.Add_RowsRemoved($gridSync)

        if ($Editable -and $Image) {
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
                                $parts = $text -split '\r\n?|\n', 2
                                $curHead = ($editor.Text.TrimStart("`r", "`n") -split '\r\n?|\n', 2)[0]
                                $newHead = $parts[0]
                                $sameNorm = (($curHead -replace '\s+', ' ').Trim() -ceq ($newHead -replace '\s+', ' ').Trim())
                                if (!$sameNorm) {
                                    if ($curHead.Split([char]9).Count -ne $newHead.Split([char]9).Count) {
                                        throw '列見出しの列数が一致しません。見出しの表記や列数を確認してください。'
                                    }
                                    $msg = "列数は同じですが見出し文字に差異があります。現在の見出しのまま行を追記しますか？`r`n現在: $curHead`r`n今回: $newHead"
                                    if ([Windows.Forms.MessageBox]::Show($dialog, $msg, '見出しの差異を確認', 'YesNo', 'Question') -ne 'Yes') { return }
                                }
                                if ($parts.Count -ge 2) {
                                    $text = $editor.Text.TrimEnd("`r", "`n") + "`r`n" + $parts[1]
                                }
                            }
                        }
                    }
                    $dialog.Tag.Syncing = $true
                    try {
                        $editor.Text = $text
                        if ($grid.Visible) { [void](Sync-TextToGrid $grid $editor.Text) }
                    }
                    finally { $dialog.Tag.Syncing = $false }
                    $dialog.Tag.FromImage = $true
                    $dialog.Tag.Colors = $draft.Colors
                }
                catch { [void][Windows.Forms.MessageBox]::Show($dialog, $_.Exception.Message, '読み取れません。直接入力や貼り付けもできます') }
            })
        }

        $pasteBtn.Add_Click({
            try {
                if (![Windows.Forms.Clipboard]::ContainsText()) {
                    [void][Windows.Forms.MessageBox]::Show($dialog, 'クリップボードにテキストがありません。AWSコンソール等から表をコピーしてください。', '貼り付け', 'OK', 'Information')
                    return
                }
                $clip = [Windows.Forms.Clipboard]::GetText()
                if ($editor.Text.Trim()) {
                    if ([Windows.Forms.MessageBox]::Show($dialog, '現在の入力欄をクリップボードの内容で置き換えますか？', 'クリップボードから貼付', 'YesNo', 'Question') -ne 'Yes') { return }
                }
                $dialog.Tag.Syncing = $true
                try {
                    $editor.Text = $clip
                    if ($grid.Visible -and !(Sync-TextToGrid $grid $editor.Text)) {
                        $grid.Visible = $false
                        $editor.Visible = $true
                        $toggleGrid.Text = '表形式で編集'
                    }
                }
                finally { $dialog.Tag.Syncing = $false }
                $dialog.Tag.FromImage = $false
                $dialog.Tag.Colors = @()
            }
            catch { [void][Windows.Forms.MessageBox]::Show($dialog, $_.Exception.Message, '貼り付けできませんでした') }
        })

        $toggleGrid.Add_Click({
            if ($grid.Visible) {
                $grid.EndEdit()
                $dialog.Tag.Syncing = $true
                try { $editor.Text = ConvertFrom-GridToText $grid }
                finally { $dialog.Tag.Syncing = $false }
                $grid.Visible = $false
                $editor.Visible = $true
                $toggleGrid.Text = '表形式で編集'
            }
            else {
                $dialog.Tag.Syncing = $true
                try {
                    if (!(Sync-TextToGrid $grid $editor.Text)) {
                        [void][Windows.Forms.MessageBox]::Show($dialog, '表形式で表示するには、先頭行に見出し（タブ区切り2～26列）が必要です。', '表形式に切り替えできません', 'OK', 'Information')
                        return
                    }
                }
                finally { $dialog.Tag.Syncing = $false }
                $editor.Visible = $false
                $grid.Visible = $true
                $toggleGrid.Text = 'テキストで編集'
            }
        })

        $dedupBtn.Add_Click({
            if ($grid.Visible) {
                $grid.EndEdit()
                $dialog.Tag.Syncing = $true
                try { $editor.Text = ConvertFrom-GridToText $grid }
                finally { $dialog.Tag.Syncing = $false }
            }
            $res = Remove-DuplicateTableRows $editor.Text
            if ($res.Removed -eq 0) {
                [void][Windows.Forms.MessageBox]::Show($dialog, '重複するデータ行はありませんでした。', '重複行の除去', 'OK', 'Information')
                return
            }
            $dialog.Tag.Syncing = $true
            try {
                $editor.Text = $res.Text
                if ($grid.Visible) { [void](Sync-TextToGrid $grid $editor.Text) }
            }
            finally { $dialog.Tag.Syncing = $false }
            [void][Windows.Forms.MessageBox]::Show($dialog, "$($res.Removed) 件の重複行を除去しました。", '重複行の除去', 'OK', 'Information')
        })

        $y += 252
        $dialog.ClientSize = [Drawing.Size]::new(880, $y + 50)
        $dialog.MinimumSize = [Drawing.Size]::new(760, 480)
        $cancel = New-UiControl $dialog Button 'キャンセル' 596 $y 128 34
        $cancel.Anchor = 'Bottom, Right'
        $dialog.CancelButton = $cancel
        $apply = New-UiControl $dialog Button '反映' 736 $y 128 34
        $apply.Anchor = 'Bottom, Right'
        Set-PrimaryButton $apply
        $apply.Add_Click({
            try {
                if ($grid.Visible) {
                    $grid.EndEdit()
                    $dialog.Tag.Syncing = $true
                    try { $editor.Text = ConvertFrom-GridToText $grid }
                    finally { $dialog.Tag.Syncing = $false }
                }
                if ($Graph) {
                    $colors = $dialog.Tag.Colors
                    $parsed = ConvertFrom-InsightGraph $editor.Text -FromImage:$dialog.Tag.FromImage -Colors $colors
                    if ($parsed) {
                        $barSeriesCount = $parsed.Data.Rows[0].Count - 1 - $(if ($parsed.Line -gt 0) { 1 } else { 0 })
                        if ($colors.Count -gt 0 -and $colors.Count -ne $barSeriesCount) {
                            $parsed = ConvertFrom-InsightGraph $editor.Text -FromImage:$dialog.Tag.FromImage -Colors @()
                        }
                    }
                    $Section.Graph = $parsed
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
        $dialog.Text = "原寸プレビュー　$($Image.Width) × $($Image.Height) px　（Esc で閉じる）"
        $dialog.StartPosition = 'CenterParent'
        $dialog.AutoScroll = $true
        $dialog.KeyPreview = $true
        $view = New-UiControl $dialog PictureBox '' 0 0 $Image.Width $Image.Height
        $view.Image = $Image
        $bounds = [Windows.Forms.Screen]::FromControl($Owner).WorkingArea
        $w = [Math]::Max(420, [Math]::Min($Image.Width + 24, $bounds.Width - 70))
        $h = [Math]::Max(280, [Math]::Min($Image.Height + 24, $bounds.Height - 110))
        $dialog.ClientSize = [Drawing.Size]::new($w, $h)
        $dialog.Add_KeyDown({ if ($_.KeyCode -eq 'Escape') { $dialog.Close() } })
        [void]$dialog.ShowDialog($Owner)
    }
    finally { $dialog.Dispose() }
}

function Update-InsightPreview {
    param($Ui)
    $editable = $Ui.Report.Mode -eq 'Editable' -or $Ui.Report.Mode -eq 'Both'
    $section = $Ui.Report.Sections[$Ui.Index]
    $item = $Ui.List.Items[$Ui.Index]
    $item.SubItems[1].Text = [string]$section.Pictures.Count
    $item.SubItems[2].Text = if ($section.Table) { "$($section.Table.Rows.Count - 1)行" } else { '―' }
    $Ui.Table.Enabled = $Ui.Index -gt 0
    $Ui.Table.Text = if ($editable) { '表を編集…' } else { '明細を貼付…' }
    $Ui.Graph.Visible = $editable
    $Ui.AutoRead.Visible = $editable
    $hasAnyPicture = [bool]($Ui.Report.Sections | Where-Object { $_.Pictures.Count -gt 0 })
    $Ui.AutoRead.Enabled = $hasAnyPicture
    $Ui.List.Columns[2].Text = if ($editable) { '表' } else { '明細' }
    $Ui.List.Columns[3].Width = if ($editable) { [Math]::Max(52, [int]($Ui.List.ClientSize.Width * 0.19)) } else { 0 }
    $Ui.List.Columns[0].Width = $Ui.List.ClientSize.Width - $Ui.List.Columns[1].Width - $Ui.List.Columns[2].Width - $Ui.List.Columns[3].Width - 5
    foreach ($i in 0..5) {
        $tab = $Ui.Report.Sections[$i]
        $Ui.List.Items[$i].SubItems[1].Text = [string]$tab.Pictures.Count
        $Ui.List.Items[$i].SubItems[2].Text = if ($tab.Table) { "$($tab.Table.Rows.Count - 1)行" } else { '―' }
        $Ui.List.Items[$i].SubItems[3].Text = if ($tab.Graph) { "$($tab.Graph.Data.Rows.Count - 1)点" }
            elseif ($i -gt 0 -and $Ui.Report.Sections[0].Graph) { '共通' } else { '―' }
    }
    $Ui.Next.Enabled = $Ui.Index -lt 5
    $Ui.AreaKey = if ($Ui.Index -eq 0) { 'Graph' } else { 'Tabs' }
    $Ui.Repeat.Enabled = !$Ui.Areas[$Ui.AreaKey].IsEmpty
    $Ui.PrevImage.Enabled = $Ui.PictureIndex -gt 0
    $Ui.NextImage.Enabled = $Ui.PictureIndex -lt ($section.Pictures.Count - 1)
    $Ui.MoveLeft.Enabled = $Ui.PictureIndex -gt 0
    $Ui.MoveRight.Enabled = $Ui.PictureIndex -lt ($section.Pictures.Count - 1)
    $Ui.Remove.Enabled = $section.Pictures.Count -gt 0
    $Ui.Caption.Text = $section.Name
    if ($Ui.Preview.Image) {
        $Ui.Preview.Image.Dispose()
        $Ui.Preview.Image = $null
    }
    if ($section.Pictures.Count) {
        $pic = $section.Pictures[$Ui.PictureIndex]
        $Ui.Preview.Image = ConvertFrom-PictureBytes $pic.Bytes
        $Ui.Caption.Text += "　$($Ui.PictureIndex + 1) / $($section.Pictures.Count)　　$($pic.Width) × $($pic.Height) px"
    }
    $Ui.Hint.Text = if ($editable -and $Ui.Index -eq 0) {
        '共通グラフを撮影後、「画像から一括読み取り」または「グラフを編集」で時系列を取り込みます。反映したグラフを各タブで共用します。'
    } elseif ($editable) {
        '表を撮影後、「画像から一括読み取り」または「表を編集」（コンソールからのコピー貼付も可）で取り込みます。個別グラフも反映できます。'
    } elseif ($Ui.Index -eq 0 -and $section.Pictures.Count) {
        '共通グラフを登録しました。「次の項目へ」を押し、AWSで「上位の SQL」の表を表示してください。'
    } elseif ($Ui.Index -eq 0) {
        '上段のグラフと凡例を1枚撮影します。各タブにグラフも含めて撮る場合は「次の項目へ」で省略します。'
    } else {
        "AWSで「$($section.Name)」を開き、描画後に撮影します。続きの画像は同じ項目に追加できます（Ctrl+V でクリップボード画像も追加可）。"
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
    $Ui.PictureDirty = $true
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
        while ($true) {
            if ($saveAs.ShowDialog($Ui.Form) -ne 'OK') { return }
            if ([IO.File]::Exists($saveAs.FileName)) {
                [void][Windows.Forms.MessageBox]::Show($Ui.Form, '同名のファイルがあります。既存ファイルを上書きしないため、別の名前を指定してください。', '保存先を変更してください', 'OK', 'Warning')
                continue
            }
            break
        }
        $Ui.Form.UseWaitCursor = $true
        try { Export-InsightReport $report $saveAs.FileName -AllowIncomplete:($missing.Count -gt 0) }
        finally { $Ui.Form.UseWaitCursor = $false }
        # 保存したモードに含まれる未保存フラグだけをクリアする。
        $Ui.MetaDirty = $false
        if ($report.Mode -eq 'Picture') { $Ui.PictureDirty = $false }
        elseif ($report.Mode -eq 'Editable') { $Ui.EditableDirty = $false }
        else { $Ui.PictureDirty = $false; $Ui.EditableDirty = $false }
        $Ui.Dirty = $Ui.PictureDirty -or $Ui.EditableDirty -or $Ui.MetaDirty
        if ([Windows.Forms.MessageBox]::Show($Ui.Form, "保存しました。`r`n$($saveAs.FileName)`r`n`r`nブックを開きますか？", '保存完了', 'YesNo', 'Information') -eq 'Yes') {
            try { Invoke-Item -LiteralPath $saveAs.FileName }
            catch { [void][Windows.Forms.MessageBox]::Show($Ui.Form, $_.Exception.Message, '保存済みですが、ブックを開けませんでした') }
        }
    }
    finally { $saveAs.Dispose() }
}

function New-InsightWindow {
    $form = New-UiWindow 'Database Insights    /    DB 負荷分析' 780 606
    $form.KeyPreview = $true
    $ui = @{
        Form = $form; Report = New-InsightReport
        Index = 0; PictureIndex = 0; Dirty = $false
        PictureDirty = $false; EditableDirty = $false; MetaDirty = $false
        Areas = @{ Graph = [Drawing.Rectangle]::Empty; Tabs = [Drawing.Rectangle]::Empty }
    }
    $heading = New-UiControl $form Label 'DB 負荷分析を Excel に保存' 18 10 480 36
    $heading.Font = Get-UiFont -Heading
    $pin = New-UiControl $form CheckBox '常に手前に表示' 616 15 146 26
    $pin.Checked = $true
    $form.TopMost = $true
    $pin.Add_CheckedChanged({ $ui.Form.TopMost = $this.Checked })
    [void](New-UiControl $form Label 'DB インスタンス' 18 53 250 23)
    [void](New-UiControl $form Label '対象期間　（例　2026/12/01 09:00 ～ 10:00 JST）' 284 53 478 23)
    $ui.Instance = New-UiControl $form TextBox '' 18 80 252 28
    $ui.Period = New-UiControl $form TextBox '' 284 80 478 28
    $ui.Instance.MaxLength = $ui.Period.MaxLength = 128
    $ui.Instance.Add_TextChanged({ $ui.MetaDirty = $true; $ui.Dirty = $true })
    $ui.Period.Add_TextChanged({ $ui.MetaDirty = $true; $ui.Dirty = $true })
    [void](New-UiControl $form Label '出力モード' 18 118 86 30)
    $ui.Mode = New-UiControl $form ComboBox '' 106 119 216 30
    $ui.Mode.DropDownStyle = 'DropDownList'
    $ui.Mode.Items.AddRange(@('画像を貼り付ける', '表・グラフを再現', '再現＋元画像'))
    $ui.Mode.SelectedIndex = 0
    $ui.ModeNote = New-UiControl $form Label '画像と、貼り付けた明細を保存します。' 334 116 428 34
    $ui.Hint = New-UiControl $form Label '' 18 152 744 43
    $ui.List = New-UiControl $form ListView '' 18 200 364 204
    $ui.List.View = 'Details'
    $ui.List.HeaderStyle = 'Nonclickable'
    $ui.List.FullRowSelect = $true
    $ui.List.HideSelection = $false
    $ui.List.MultiSelect = $false
    $ui.List.BorderStyle = 'FixedSingle'
    [void]$ui.List.Columns.Add('出力項目', 160)
    [void]$ui.List.Columns.Add('画像', 45)
    [void]$ui.List.Columns.Add('明細', 66)
    [void]$ui.List.Columns.Add('時系列', 0)
    foreach ($section in $ui.Report.Sections) {
        $entry = $ui.List.Items.Add($section.Name)
        [void]$entry.SubItems.Add('0')
        [void]$entry.SubItems.Add('―')
        [void]$entry.SubItems.Add('―')
    }
    $ui.Next = New-UiControl $form Button '次の項目へ' 18 412 108 33
    $ui.Table = New-UiControl $form Button '明細を貼付…' 132 412 116 33
    $ui.Graph = New-UiControl $form Button 'グラフを編集…' 254 412 128 33
    $ui.AutoRead = New-UiControl $form Button '画像から一括読み取り' 18 451 364 33
    $ui.AutoRead.Visible = $false

    $ui.Caption = New-UiControl $form Label '' 396 195 366 26
    $ui.Preview = New-UiControl $form PictureBox '' 396 224 366 180
    $ui.Preview.SizeMode = 'Zoom'
    $ui.Preview.BackColor = [Drawing.Color]::FromArgb(223, 232, 240)
    $ui.Preview.Cursor = 'Hand'
    $ui.PrevImage = New-UiControl $form Button '前の画像' 396 412 80 33
    $ui.NextImage = New-UiControl $form Button '次の画像' 482 412 80 33
    $ui.MoveLeft = New-UiControl $form Button '← 順' 568 412 52 33
    $ui.MoveRight = New-UiControl $form Button '順 →' 624 412 52 33
    $ui.Remove = New-UiControl $form Button '削除' 682 412 80 33
    $ui.PasteImage = New-UiControl $form Button 'クリップボード画像を追加 (Ctrl+V)' 396 451 366 33

    [void](New-UiControl $form Label 'ドラッグで範囲を指定します。Esc で中止、プレビューをクリックすると原寸で確認できます。' 18 494 744 30)
    $ui.Capture = New-UiControl $form Button '範囲を選んで撮影' 18 534 182 48
    $ui.Repeat = New-UiControl $form Button '同じ範囲で撮影' 210 534 172 48
    $import = New-UiControl $form Button 'PNG を追加…' 392 534 150 48
    $save = New-UiControl $form Button 'Excel に保存…' 576 534 186 48
    Set-PrimaryButton $ui.Capture
    Set-PrimaryButton $save

    $ui.Mode.Add_SelectedIndexChanged({
        if ($this.SelectedIndex -eq 1) {
            $ui.Report.Mode = 'Editable'
            $ui.ModeNote.Text = '反映した表・グラフを保存します。元画像は含みません。'
        }
        elseif ($this.SelectedIndex -eq 2) {
            $ui.Report.Mode = 'Both'
            $ui.ModeNote.Text = '再現した表・グラフと、元画面の画像シートを両方1冊に保存します。'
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
        if ($ui.Index -lt 5) {
            $next = $ui.List.Items[$ui.Index + 1]
            $next.Selected = $true
            $next.EnsureVisible()
        }
    })
    $ui.PrevImage.Add_Click({
        if ($ui.PictureIndex -gt 0) { $ui.PictureIndex--; Update-InsightPreview $ui }
    })
    $ui.NextImage.Add_Click({
        if ($ui.PictureIndex -lt $ui.Report.Sections[$ui.Index].Pictures.Count - 1) { $ui.PictureIndex++; Update-InsightPreview $ui }
    })
    $ui.MoveLeft.Add_Click({
        $pics = $ui.Report.Sections[$ui.Index].Pictures
        if ($ui.PictureIndex -gt 0 -and $ui.PictureIndex -lt $pics.Count) {
            $tmp = $pics[$ui.PictureIndex]
            $pics[$ui.PictureIndex] = $pics[$ui.PictureIndex - 1]
            $pics[$ui.PictureIndex - 1] = $tmp
            $ui.PictureIndex--
            $ui.PictureDirty = $true
            $ui.Dirty = $true
            Update-InsightPreview $ui
        }
    })
    $ui.MoveRight.Add_Click({
        $pics = $ui.Report.Sections[$ui.Index].Pictures
        if ($ui.PictureIndex -ge 0 -and $ui.PictureIndex -lt $pics.Count - 1) {
            $tmp = $pics[$ui.PictureIndex]
            $pics[$ui.PictureIndex] = $pics[$ui.PictureIndex + 1]
            $pics[$ui.PictureIndex + 1] = $tmp
            $ui.PictureIndex++
            $ui.PictureDirty = $true
            $ui.Dirty = $true
            Update-InsightPreview $ui
        }
    })
    $ui.Preview.Add_Click({ if ($this.Image) { Show-LargePicture $ui.Form $this.Image } })
    $ui.Remove.Add_Click({
        $pics = $ui.Report.Sections[$ui.Index].Pictures
        if (!$pics.Count) { return }
        if ([Windows.Forms.MessageBox]::Show($ui.Form, '表示中の画像を削除しますか？', '画像の削除', 'YesNo', 'Question', 'Button2') -eq 'Yes') {
            $pics.RemoveAt($ui.PictureIndex)
            $ui.PictureDirty = $true
            $ui.PictureIndex = [Math]::Max(0, [Math]::Min($ui.PictureIndex, $pics.Count - 1))
            $ui.Dirty = $true
            Update-InsightPreview $ui
        }
    })
    $pasteImgAction = {
        try {
            if (![Windows.Forms.Clipboard]::ContainsImage()) {
                [void][Windows.Forms.MessageBox]::Show($ui.Form, 'クリップボードに画像がありません。Win+Shift+S 等でコピーしてから実行してください。', 'クリップボードから画像を追加', 'OK', 'Information')
                return
            }
            $clipImg = [Windows.Forms.Clipboard]::GetImage()
            if ($clipImg) {
                try { Add-SectionImage $ui (New-InsightPicture $clipImg) }
                finally { $clipImg.Dispose() }
            }
        }
        catch { [void][Windows.Forms.MessageBox]::Show($ui.Form, $_.Exception.Message, 'クリップボードの画像を追加できませんでした') }
    }
    $ui.PasteImage.Add_Click($pasteImgAction)
    $form.Add_KeyDown({
        if ($_.Control -and $_.KeyCode -eq 'V' -and !($ui.Instance.Focused -or $ui.Period.Focused)) {
            if ([Windows.Forms.Clipboard]::ContainsImage()) {
                $_.SuppressKeyPress = $true
                & $pasteImgAction
            }
        }
    })
    $ui.AutoRead.Add_Click({
        try {
            $hasExisting = [bool]($ui.Report.Sections[0].Graph -or ($ui.Report.Sections[1..5] | Where-Object { $_.Table }))
            $overwrite = $false
            if ($hasExisting) {
                $ans = [Windows.Forms.MessageBox]::Show($ui.Form, "未反映の項目だけを読み取りますか？`r`n「いいえ」を選ぶと反映済みの項目も画像から再読み取りします。", '画像から一括読み取り', 'YesNoCancel', 'Question')
                if ($ans -eq 'Cancel') { return }
                $overwrite = ($ans -eq 'No')
            }
            $ui.Form.UseWaitCursor = $true
            try { $summary = Import-AllInsightImages $ui.Report -Overwrite:$overwrite }
            finally { $ui.Form.UseWaitCursor = $false }
            if ($summary.Succeeded.Count) {
                $ui.EditableDirty = $true
                $ui.Dirty = $true
            }
            Update-InsightPreview $ui
            $lines = [Collections.Generic.List[string]]::new()
            if ($summary.Succeeded.Count) { $lines.Add("読み取り完了:`r`n  " + ($summary.Succeeded -join "`r`n  ")) }
            if ($summary.Skipped.Count) { $lines.Add("反映済みのためスキップ:`r`n  " + ($summary.Skipped -join '、')) }
            if ($summary.Failed.Count) { $lines.Add("読み取り失敗（手動編集・コピー貼付で入力できます）:`r`n  " + ($summary.Failed -join "`r`n  ")) }
            if (!$lines.Count) { $lines.Add('読み取り対象の画像がありませんでした。') }
            $lines.Add('※OCR・棒グラフの読み取り結果は、必ず「グラフを編集…」「表を編集…」で元画像と照合してください。')
            [void][Windows.Forms.MessageBox]::Show($ui.Form, ($lines -join "`r`n`r`n"), '一括読み取りの結果', 'OK', $(if ($summary.Failed.Count) { 'Warning' } else { 'Information' }))
        }
        catch { [void][Windows.Forms.MessageBox]::Show($ui.Form, $_.Exception.Message, '一括読み取りに失敗しました') }
    })
    $edit = {
        $isEditable = ($ui.Report.Mode -eq 'Editable' -or $ui.Report.Mode -eq 'Both')
        if (Edit-InsightData $ui.Form $ui.Report.Sections[$ui.Index] -Editable:$isEditable -Graph:($this -eq $ui.Graph) -Image $ui.Preview.Image) {
            if ($this -eq $ui.Graph -or $isEditable) { $ui.EditableDirty = $true }
            else { $ui.PictureDirty = $true }
            $ui.Dirty = $true
            Update-InsightPreview $ui
        }
    }
    $ui.Table.Add_Click($edit)
    $ui.Graph.Add_Click($edit)
    $shoot = {
        try {
            $area = if ($this -eq $ui.Repeat) { $ui.Areas[$ui.AreaKey] } else { [Drawing.Rectangle]::Empty }
            $guide = if ($this -eq $ui.Capture) { $ui.Areas[$ui.AreaKey] } else { [Drawing.Rectangle]::Empty }
            $shot = Get-ScreenPicture $ui.Form $area $guide
            if ($shot) {
                $ui.Areas[$ui.AreaKey] = $shot.Area
                Add-SectionImage $ui $shot.Picture
            }
        }
        catch { [void][Windows.Forms.MessageBox]::Show($ui.Form, $_.Exception.Message, '撮影できませんでした。PNGの追加やクリップボード貼付も可能です') }
    }
    $ui.Capture.Add_Click($shoot)
    $ui.Repeat.Add_Click($shoot)
    $import.Add_Click({
        $dialog = [Windows.Forms.OpenFileDialog]::new()
        try {
            $dialog.Filter = 'PNG 画像 (*.png)|*.png'
            $dialog.Multiselect = ($ui.Index -gt 0)
            if ($dialog.ShowDialog($ui.Form) -eq 'OK') {
                foreach ($fileName in $dialog.FileNames) {
                    Add-SectionImage $ui (Read-PngPicture $fileName)
                }
            }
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
        if ($ui.PictureDirty -and $ui.Report.Mode -eq 'Editable') {
            $warning = "再現モードのブックには元画像が含まれません。`r`n$warning"
        } elseif ($ui.EditableDirty -and $ui.Report.Mode -eq 'Picture') {
            $warning = "画像モードのブックには時系列や再現用の表が含まれません。`r`n$warning"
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
