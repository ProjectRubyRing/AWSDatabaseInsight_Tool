#requires -Version 5.1
# Windows の OCR と画素の読み取りは、利用者がプレビューの読み取りを選んだときだけ実行する。

function Initialize-InsightPixels {
    if ('DatabaseInsights.Pixels' -as [type]) { return }
    # PowerShell から画素ごとに GDI+ を呼ばないよう、走査部分をまとめて実行する。
    Add-Type -ReferencedAssemblies System.Drawing -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace DatabaseInsights {
    public class LoadBar {
        public int Left, Width;
        public Dictionary<string, int> Heights = new Dictionary<string, int>();
    }

    public static class Pixels {
        static bool HasColor(int pixel) {
            int r = (pixel >> 16) & 255, g = (pixel >> 8) & 255, b = pixel & 255;
            return Math.Max(r, Math.Max(g, b)) - Math.Min(r, Math.Min(g, b)) >= 55;
        }

        static int[] CopyPixels(Bitmap image) {
            var rect = new Rectangle(0, 0, image.Width, image.Height);
            var data = image.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try {
                var pixels = new int[rect.Width * rect.Height];
                for (int y = 0; y < rect.Height; y++)
                    Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), pixels, y * rect.Width, rect.Width);
                return pixels;
            } finally { image.UnlockBits(data); }
        }

        // 数値の隣の横棒が文字と連結して誤認されるため、OCR 用の複製だけから取り除く。
        public static void ClearBars(Bitmap image) {
            int w = image.Width, h = image.Height;
            int[] pixels = CopyPixels(image);
            using (var g = Graphics.FromImage(image)) {
                for (int y = 0; y < h; y++) {
                    int offset = y * w;
                    for (int x = 0; x < w; ) {
                        int start = x;
                        while (x < w && HasColor(pixels[offset + x])) x++;
                        if (x - start >= 12) {
                            int i = offset + (start + x) / 2;
                            if ((y >= 4 && pixels[i - 4*w - 3] == pixels[i] && pixels[i - 4*w + 3] == pixels[i]) ||
                                (y + 4 < h && pixels[i + 4*w - 3] == pixels[i] && pixels[i + 4*w + 3] == pixels[i]))
                                g.FillRectangle(Brushes.White, start, y, x - start, 1);
                        }
                        x++;
                    }
                }
            }
        }

        // 棒の間に背景色の隙間がある積み上げ縦棒を対象とする。基準線は無彩色として除外する。
        public static List<LoadBar> Measure(Bitmap image, int left, int top, int bottom) {
            int w = image.Width;
            var bars = new List<LoadBar>();
            int[] pixels = CopyPixels(image);
            int start = -1;
            for (int x = left; x <= w; x++) {
                int height = 0;
                if (x < w) {
                    for (int y = bottom - 1; y >= top; y--)
                        if (HasColor(pixels[y * w + x])) height++;
                }
                if (height >= 2) {
                    if (start < 0) start = x;
                    continue;
                }
                if (start < 0) continue;
                var bar = new LoadBar {Left = start, Width = x - start};
                start = -1;
                if (bar.Width < 2) continue;
                for (int y = bottom - 1; y >= top; y--) {
                    int offset = y * w + bar.Left;
                    int rgb = pixels[offset + bar.Width / 2];
                    // 破線の隙間も使い、線が重なった部分の欠落を抑える。
                    if (!HasColor(rgb)) rgb = pixels[offset + bar.Width / 4];
                    if (!HasColor(rgb)) rgb = pixels[offset + 3 * bar.Width / 4];
                    if (!HasColor(rgb)) continue;
                    string color = (rgb & 0xffffff).ToString("X6");
                    if (!bar.Heights.ContainsKey(color)) {
                        if (bar.Heights.Count >= 25)
                            throw new InvalidOperationException("色数が多すぎます。単色で塗られた積み上げ棒グラフを使用してください。");
                        bar.Heights[color] = 0;
                    }
                    bar.Heights[color]++;
                }
                if (bar.Heights.Count != 0) bars.Add(bar);
            }
            return bars;
        }
    }
}
'@
}

function Wait-InsightOperation {
    param($Operation, [type]$ResultType)
    $method = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
        $_.Name -eq 'AsTask' -and $_.IsGenericMethodDefinition -and
        $_.GetParameters().Count -eq 1 -and $_.GetGenericArguments().Count -eq 1
    } | Select-Object -First 1
    $task = $method.MakeGenericMethod($ResultType).Invoke($null, @($Operation))
    if (!$task.Wait(30000)) { throw '画像の読み取りがタイムアウトしました。範囲を小さくしてください。' }
    $task.GetAwaiter().GetResult()
}

function Get-InsightWords {
    param([Drawing.Bitmap]$Image, [switch]$Graph)
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $engine = [Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]::TryCreateFromUserProfileLanguages()
    if (!$engine) { throw 'Windows の OCR を利用できません。タブ区切りのデータを貼り付けてください。' }
    $limit = [Windows.Media.Ocr.OcrEngine]::MaxImageDimension
    if ($Image.Width -gt $limit -or $Image.Height -gt $limit) { throw "OCR 用の画像は縦横ともに $limit ピクセル以内にしてください。" }
    $scale = 1
    if ((!$Graph -or $Image.Width -lt 1700) -and [Math]::Max($Image.Width, $Image.Height) * 2 -le $limit -and
        [long]$Image.Width * $Image.Height -le 4000000) { $scale = 2 }
    $stream = [IO.MemoryStream]::new()
    try {
        $copy = [Drawing.Bitmap]::new($Image)
        try {
            if (!$Graph) { [DatabaseInsights.Pixels]::ClearBars($copy) }
            $bitmap = [Drawing.Bitmap]::new($copy, $Image.Width * $scale, $Image.Height * $scale)
            try { $bitmap.Save($stream, [Drawing.Imaging.ImageFormat]::Png) }
            finally { $bitmap.Dispose() }
        }
        finally { $copy.Dispose() }
        $stream.Position = 0
        $inputStream = [IO.WindowsRuntimeStreamExtensions]::AsRandomAccessStream($stream)
        try {
            $decoderType = [Windows.Graphics.Imaging.BitmapDecoder,Windows.Foundation,ContentType=WindowsRuntime]
            $decoder = Wait-InsightOperation ($decoderType::CreateAsync($inputStream)) $decoderType
            $software = Wait-InsightOperation ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap,Windows.Foundation,ContentType=WindowsRuntime])
            try {
                $result = Wait-InsightOperation ($engine.RecognizeAsync($software)) ([Windows.Media.Ocr.OcrResult,Windows.Foundation,ContentType=WindowsRuntime])
                foreach ($line in $result.Lines) {
                    foreach ($word in $line.Words) {
                        $box = $word.BoundingRect
                        [pscustomobject]@{
                            Text = $word.Text; Left = $box.X / $scale; Right = ($box.X + $box.Width) / $scale
                            Y = ($box.Y + $box.Height / 2) / $scale; Height = $box.Height / $scale
                        }
                    }
                }
            }
            finally { $software.Dispose() }
        }
        finally { $inputStream.Dispose() }
    }
    finally { $stream.Dispose() }
}

function Group-InsightWords {
    param($Words)
    # OCR が列ごとに返す文字を行の中央座標で並べ直し、文字の高さに比べて広い空白を列の境界にする。
    if (!$Words.Count) { throw '文字を検出できません。画像の範囲と倍率を確認してください。' }
    $height = @($Words.Height | Sort-Object)[[int][Math]::Floor($Words.Count / 2)]
    $lines = [Collections.Generic.List[object]]::new()
    foreach ($word in ($Words | Sort-Object Y)) {
        if (!$lines.Count -or $word.Y - $lines[-1].Y -gt $height * 0.65) {
            $lines.Add([pscustomobject]@{ Y = $word.Y; Words = [Collections.Generic.List[object]]::new() })
        }
        $lines[-1].Words.Add($word)
    }
    foreach ($line in $lines) {
        $cells = [Collections.Generic.List[object]]::new()
        foreach ($word in ($line.Words | Sort-Object Left)) {
            if (!$cells.Count -or $word.Left - $cells[-1].Right -gt $height * 1.25) {
                $cells.Add([pscustomobject]@{ Text = $word.Text; Left = $word.Left; Right = $word.Right; Y = $word.Y; Height = $height })
            }
            else {
                $cell = $cells[-1]
                if ($word.Left - $cell.Right -gt $height * 0.28) { $cell.Text += ' ' }
                $cell.Text += $word.Text
                $cell.Right = $word.Right
            }
        }
        [pscustomobject]@{ Cells = $cells; Y = $line.Y }
    }
}

function ConvertTo-InsightTableText {
    param($Lines)
    $header = $Lines | Where-Object { $_.Cells.Count -ge 2 -and $_.Cells.Text -match 'AAS|負荷|load\b' } | Select-Object -First 1
    if (!$header) { $header = $Lines | Where-Object { $_.Cells.Count -ge 2 } | Select-Object -First 1 }
    if (!$header) { throw '列見出しを含む表を撮影してください。' }
    $result = @($header.Cells.Text -join "`t")
    foreach ($line in $Lines) {
        if ($line.Y -le $header.Y) { continue }
        $fields = [string[]]::new($header.Cells.Count)
        foreach ($cell in $line.Cells) {
            $column = 0
            while ($column + 1 -lt $fields.Count -and $cell.Left + $cell.Height -ge $header.Cells[$column+1].Left) { $column++ }
            if ($fields[$column]) { $fields[$column] += ' ' }
            $fields[$column] += $cell.Text
        }
        $result += $fields -join "`t"
    }
    if ($result.Count -lt 2) { throw '表のデータ行が見つかりません。' }
    $result -join "`r`n"
}

function ConvertTo-InsightGraphText {
    param([Drawing.Bitmap]$Image, $Lines)
    $cells = @($Lines | ForEach-Object { $_.Cells })
    $ticks = @($cells | Where-Object { $_.Right -lt $Image.Width * 0.25 -and $_.Text -match '^[0-9]+(\.[0-9]+)?$' })
    $zero = $ticks | Where-Object { [double]$_.Text -eq 0 } | Select-Object -Last 1
    if (!$zero) { throw '縦軸の 0 を読み取れません。軸と時刻を含めて撮影してください。' }
    $scale = @($ticks | Where-Object {
        [Math]::Abs($_.Right - $zero.Right) -lt $zero.Height -and $_.Y -lt $zero.Y -and [double]$_.Text -gt 0
    })
    if (!$scale.Count) { throw '縦軸の上の目盛りを読み取れません。' }
    $top = $scale[0]
    $unit = [double]$top.Text / ($zero.Y - $top.Y)
    foreach ($tick in $scale) {
        if ([Math]::Abs(($zero.Y - $tick.Y) - [double]$tick.Text / $unit) -gt $tick.Height * 0.5) {
            throw '縦軸の数字と目盛りの間隔が一致しません。時系列を直接貼り付けてください。'
        }
    }
    $times = @($cells | Where-Object {
        $_.Y -gt $zero.Y -and ($_.Text -replace ' ','') -match '^([01]?[0-9]|2[0-3]):[0-5][0-9](:[0-5][0-9])?$'
    })
    if ($times.Count -lt 2) { throw '横軸の時刻を2つ以上読み取れません。時刻（09:00 など）を含めて撮影してください。' }
    $first = $times[0]
    $last = $times[-1]
    $start = [TimeSpan]::Parse(($first.Text -replace ' ',''), [Globalization.CultureInfo]::InvariantCulture)
    $finish = [TimeSpan]::Parse(($last.Text -replace ' ',''), [Globalization.CultureInfo]::InvariantCulture)
    $seconds = ($finish - $start).TotalSeconds
    if ($seconds -lt 0) { $seconds += 86400 }
    $distance = ($last.Left + $last.Right - $first.Left - $first.Right) / 2
    if ($seconds -le 0 -or $distance -le 0) { throw '横軸の時間範囲を特定できません。' }
    foreach ($tick in $times) {
        $time = [TimeSpan]::Parse(($tick.Text -replace ' ',''), [Globalization.CultureInfo]::InvariantCulture)
        $elapsed = (($time - $start).TotalSeconds + 86400) % 86400
        $pixels = ($tick.Left + $tick.Right - $first.Left - $first.Right) / 2
        if ([Math]::Abs($pixels - $elapsed * $distance / $seconds) -gt $tick.Height) {
            throw '横軸の時刻と目盛りの間隔が一致しません。時系列を直接貼り付けてください。'
        }
    }

    $bars = [DatabaseInsights.Pixels]::Measure($Image, [int]$zero.Right, [int]$top.Y, [int]$zero.Y)
    if ($bars.Count -lt 2) { throw '色の付いた縦棒を2本以上検出できません。時系列を直接貼り付けることもできます。' }
    $pitch = ($bars[-1].Left - $bars[0].Left) / ($bars.Count - 1)
    $colors = [Collections.Generic.List[string]]::new()
    for ($i = 0; $i -lt $bars.Count; $i++) {
        $bar = $bars[$i]
        if ([Math]::Abs($bar.Left - $bars[0].Left - $pitch * $i) -gt [Math]::Max(2, $pitch * 0.25)) {
            throw '棒の間隔が不均一です。欠測や別の図がある場合は時系列を直接貼り付けてください。'
        }
        foreach ($color in $bar.Heights.Keys) {
            if (!$colors.Contains($color)) { $colors.Add($color) }
        }
        if ($colors.Count -gt 25) { throw '色数が多すぎます。単色で塗られた積み上げ棒グラフを使用してください。' }
    }

    # 凡例の色見本と棒の色が一致した系列だけに名称を割り当てる。
    $labels = @{}
    $vcpu = $null
    foreach ($cell in $cells) {
        if ($cell.Y -le $last.Y) { continue }
        if (($cell.Text -replace ' ','') -match '(最大|Max)vCP\w*\(([0-9]+)\)') {
            $vcpu = $Matches[2]
            continue
        }
        $y = [int]$cell.Y
        for ($x = [Math]::Max(0, [int]($cell.Left - 2 * $cell.Height)); $x -lt $cell.Right; $x++) {
            $color = ($Image.GetPixel($x, $y).ToArgb() -band 0xffffff).ToString('X6')
            if ($colors.Contains($color)) {
                $label = ($cell.Text -replace '^[・●■◆]\s*','').Trim()
                if ($label) { $labels[$color] = $label }
                break
            }
        }
    }
    $names = foreach ($color in $colors) {
        if ($labels[$color]) { $labels[$color] } else { "系列 #$color" }
    }
    $headers = @('時刻') + @($names)
    if ($vcpu) { $headers += '最大 vCPU' }
    $text = [Text.StringBuilder]::new(($headers -join "`t"))
    # 棒の区間の開始を時刻とする。ピクセルの丸めで数秒ずれないよう、目盛り間の区間数を先に求める。
    $intervals = [Math]::Round($distance / $pitch)
    if ($intervals -lt 1 -or $intervals -gt $seconds) { throw '時刻の間隔を特定できません。' }
    $offset = [Math]::Round(($bars[0].Left + $bars[0].Width / 2 - ($first.Left + $first.Right) / 2) / $pitch - 0.5)
    for ($i = 0; $i -lt $bars.Count; $i++) {
        $t = ($start.TotalSeconds + [Math]::Round(($offset + $i) * $seconds / $intervals) + 86400) % 86400
        [void]$text.Append("`r`n" + [TimeSpan]::FromSeconds($t).ToString('hh\:mm\:ss'))
        foreach ($color in $colors) {
            $height = $bars[$i].Heights[$color]
            [void]$text.Append("`t" + ($unit * $height).ToString('0.00', [Globalization.CultureInfo]::InvariantCulture))
        }
        if ($vcpu) { [void]$text.Append("`t$vcpu") }
    }
    [pscustomobject]@{ Text = $text.ToString(); Colors = $colors.ToArray() }
}

function Read-InsightData {
    param([Drawing.Bitmap]$Image, [switch]$Graph)
    Initialize-InsightPixels
    $words = @(Get-InsightWords $Image -Graph:$Graph)
    $lines = @(Group-InsightWords $words)
    if ($Graph) { ConvertTo-InsightGraphText $Image $lines }
    else { [pscustomobject]@{ Text = ConvertTo-InsightTableText $lines; Colors = @() } }
}
