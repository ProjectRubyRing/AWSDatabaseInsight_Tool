#requires -Version 5.1
# Windows の OCR と画素の読み取りは、利用者がプレビューの読み取りを選んだときだけ実行する。

function Initialize-InsightPixels {
    if ('DatabaseInsights.Pixels' -as [type]) { return }
    # PowerShell から画素ごとに GDI+ を呼ばないよう、走査・色統合・凡例検出をまとめて実行する。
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
            return Math.Max(r, Math.Max(g, b)) - Math.Min(r, Math.Min(g, b)) >= 52;
        }

        static int ColorDistSq(int c1, int c2) {
            int dr = ((c1 >> 16) & 255) - ((c2 >> 16) & 255);
            int dg = ((c1 >> 8) & 255) - ((c2 >> 8) & 255);
            int db = (c1 & 255) - (c2 & 255);
            return dr * dr + dg * dg + db * db;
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

        // 数値の隣の横棒が文字と連結して誤認されるため、OCR 用の複製だけから高速かつ安全に取り除く。
        public static void ClearBars(Bitmap image) {
            int w = image.Width, h = image.Height;
            var rect = new Rectangle(0, 0, w, h);
            var data = image.LockBits(rect, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try {
                var pixels = new int[w * h];
                for (int y = 0; y < h; y++)
                    Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), pixels, y * w, w);

                var clear = new bool[w * h];
                const int nearDistSq = 25 * 25;
                for (int y = 0; y < h; y++) {
                    int offset = y * w;
                    for (int x = 0; x < w; ) {
                        int start = x;
                        while (x < w && HasColor(pixels[offset + x])) x++;
                        if (x - start >= 12) {
                            int mid = offset + (start + x) / 2;
                            int c = pixels[mid];
                            bool upOk = y >= 4 &&
                                ColorDistSq(pixels[mid - 4 * w - 3], c) <= nearDistSq &&
                                ColorDistSq(pixels[mid - 4 * w + 3], c) <= nearDistSq;
                            bool downOk = y + 4 < h &&
                                ColorDistSq(pixels[mid + 4 * w - 3], c) <= nearDistSq &&
                                ColorDistSq(pixels[mid + 4 * w + 3], c) <= nearDistSq;
                            if (upOk || downOk) {
                                for (int k = start; k < x; k++) clear[offset + k] = true;
                            }
                        }
                        x++;
                    }
                }

                // 消去対象の境界 1px に残るアンチエイリアス有彩色エッジも除去する。
                var clearEdge = (bool[])clear.Clone();
                for (int y = 1; y < h - 1; y++) {
                    int offset = y * w;
                    for (int x = 1; x < w - 1; x++) {
                        int idx = offset + x;
                        if (clear[idx] || !HasColor(pixels[idx])) continue;
                        if (clear[idx - 1] || clear[idx + 1] || clear[idx - w] || clear[idx + w])
                            clearEdge[idx] = true;
                    }
                }

                bool modified = false;
                const int white = unchecked((int)0xFFFFFFFF);
                for (int i = 0; i < pixels.Length; i++) {
                    if (clearEdge[i]) { pixels[i] = white; modified = true; }
                }
                if (modified) {
                    for (int y = 0; y < h; y++)
                        Marshal.Copy(pixels, y * w, IntPtr.Add(data.Scan0, y * data.Stride), w);
                }
            } finally { image.UnlockBits(data); }
        }

        // 凡例テキスト周辺の矩形から最も近い系列色を検出する。
        public static string FindLegendColor(Bitmap image, int x1, int y1, int x2, int y2, string[] paletteHex) {
            if (paletteHex == null || paletteHex.Length == 0) return null;
            int w = image.Width, h = image.Height;
            int left = Math.Max(0, x1), right = Math.Min(w, x2);
            int top = Math.Max(0, y1), bottom = Math.Min(h, y2);
            if (left >= right || top >= bottom) return null;

            int[] palette = new int[paletteHex.Length];
            for (int i = 0; i < paletteHex.Length; i++)
                palette[i] = Convert.ToInt32(paletteHex[i], 16);

            var rect = new Rectangle(left, top, right - left, bottom - top);
            var data = image.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try {
                int rw = rect.Width, rh = rect.Height;
                var pixels = new int[rw * rh];
                for (int y = 0; y < rh; y++)
                    Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), pixels, y * rw, rw);

                int[] votes = new int[palette.Length];
                const int maxDistSq = 48 * 48;
                for (int i = 0; i < pixels.Length; i++) {
                    int p = pixels[i];
                    if (!HasColor(p)) continue;
                    int best = -1, bestDist = maxDistSq + 1;
                    for (int k = 0; k < palette.Length; k++) {
                        int d = ColorDistSq(p, palette[k]);
                        if (d < bestDist) { bestDist = d; best = k; }
                    }
                    if (best >= 0) votes[best]++;
                }

                int winner = -1, maxVotes = 0;
                for (int k = 0; k < votes.Length; k++) {
                    if (votes[k] > maxVotes) { maxVotes = votes[k]; winner = k; }
                }
                return winner >= 0 ? paletteHex[winner] : null;
            } finally { image.UnlockBits(data); }
        }

        // 棒の間に背景色の隙間がある積み上げ縦棒を対象とする。アンチエイリアス・破線重なり・拡大縮小に対応する。
        public static List<LoadBar> Measure(Bitmap image, int left, int top, int bottom) {
            int w = image.Width, h = image.Height;
            left = Math.Max(0, left);
            top = Math.Max(0, top);
            bottom = Math.Min(h, bottom);
            var bars = new List<LoadBar>();
            if (left >= w || top >= bottom) return bars;

            int[] pixels = CopyPixels(image);
            var rawBounds = new List<int[]>();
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
                int bw = x - start;
                if (bw >= 2) rawBounds.Add(new[] { start, bw });
                start = -1;
            }
            if (rawBounds.Count == 0) return bars;

            int rowCount = bottom - top;
            var barRows = new List<int[]>(rawBounds.Count);
            var coreFreq = new Dictionary<int, int>();
            var allFreq = new Dictionary<int, int>();

            // 各棒の内側ピクセルから行ごとの代表色を抽出し、破線による中抜けを上下から補間する。
            foreach (var b in rawBounds) {
                int bx = b[0], bw = b[1];
                int sx1 = bw >= 4 ? bx + 1 : bx;
                int sx2 = bw >= 4 ? bx + bw - 2 : bx + bw - 1;
                int[] rows = new int[rowCount];
                int topColored = rowCount;

                for (int r = 0; r < rowCount; r++) {
                    int y = bottom - 1 - r;
                    int offset = y * w;
                    int mid = offset + bx + bw / 2;
                    int chosen = -1;
                    // 中央付近に安定した有彩色があれば採用。なければ横幅全体から最頻有彩色を選ぶ。
                    if (HasColor(pixels[mid])) {
                        chosen = pixels[mid] & 0xffffff;
                    } else {
                        var rowVotes = new Dictionary<int, int>();
                        int bestC = -1, bestV = 0;
                        for (int x = sx1; x <= sx2; x++) {
                            int p = pixels[offset + x];
                            if (!HasColor(p)) continue;
                            int c = p & 0xffffff;
                            int v;
                            rowVotes.TryGetValue(c, out v);
                            v++;
                            rowVotes[c] = v;
                            if (v > bestV) { bestV = v; bestC = c; }
                        }
                        chosen = bestC;
                    }
                    rows[r] = chosen;
                    if (chosen >= 0) topColored = r;
                }

                // 棒の途中で破線やグリッド線が全幅を覆う区間（最大8px）を上下の有効色から補間する。
                if (topColored < rowCount) {
                    int r = 0;
                    while (r <= topColored) {
                        if (rows[r] >= 0) { r++; continue; }
                        int gStart = r;
                        while (r <= topColored && rows[r] < 0) r++;
                        int gEnd = r - 1;
                        int gLen = gEnd - gStart + 1;
                        if (gLen <= 8 && gStart > 0 && r <= topColored) {
                            // 破線直下の1pxはアンチエイリアスで暗く滲むことがあるため、もう1px内側の純色を優先する。
                            int below = (gStart >= 2 && rows[gStart - 2] >= 0) ? rows[gStart - 2] : rows[gStart - 1];
                            int above = (r + 1 <= topColored && rows[r + 1] >= 0) ? rows[r + 1] : rows[r];
                            if (gStart >= 2 && rows[gStart - 2] >= 0 && ColorDistSq(rows[gStart - 1], below) > 25 * 25)
                                rows[gStart - 1] = below;
                            if (r + 1 <= topColored && rows[r + 1] >= 0 && ColorDistSq(rows[r], above) > 25 * 25)
                                rows[r] = above;
                            if (ColorDistSq(below, above) <= 45 * 45) {
                                for (int k = gStart; k <= gEnd; k++) rows[k] = below;
                            } else {
                                int split = gStart + gLen / 2;
                                for (int k = gStart; k < split; k++) rows[k] = below;
                                for (int k = split; k <= gEnd; k++) rows[k] = above;
                            }
                        }
                    }
                }

                // 縦に連続して安定しているピクセル（境界エッジでないコア色）を優先カウントする。
                for (int r = 0; r < rowCount; r++) {
                    int c = rows[r];
                    if (c < 0) continue;
                    int av; allFreq.TryGetValue(c, out av); allFreq[c] = av + 1;
                    bool sameBelow = (r > 0 && rows[r - 1] >= 0 && ColorDistSq(c, rows[r - 1]) <= 18 * 18);
                    bool sameAbove = (r + 1 < rowCount && rows[r + 1] >= 0 && ColorDistSq(c, rows[r + 1]) <= 18 * 18);
                    if (sameBelow && sameAbove) {
                        int cv; coreFreq.TryGetValue(c, out cv); coreFreq[c] = cv + 1;
                    }
                }
                barRows.Add(rows);
            }

            if (allFreq.Count == 0) return bars;

            // 出現頻度の高い純色から代表色クラスタを構築し、アンチエイリアスの近似色を統合する。
            var sourceFreq = coreFreq.Count > 0 ? coreFreq : allFreq;
            var sorted = new List<KeyValuePair<int, int>>(sourceFreq);
            sorted.Sort((a, b) => b.Value.CompareTo(a.Value));

            var centers = new List<int>();
            var centerHex = new List<string>();
            const int clusterDistSq = 42 * 42;
            foreach (var kv in sorted) {
                int c = kv.Key;
                bool merged = false;
                for (int i = 0; i < centers.Count; i++) {
                    if (ColorDistSq(c, centers[i]) <= clusterDistSq) { merged = true; break; }
                }
                if (!merged) {
                    if (centers.Count >= 25)
                        throw new InvalidOperationException("色数が多すぎます。単色で塗られた積み上げ棒グラフを使用してください。");
                    centers.Add(c);
                    centerHex.Add(c.ToString("X6"));
                }
            }

            // 極小の単色バー（高さ1〜2px）がコア色から漏れた場合、境界遷移色でなければ代表色に追加する。
            if (coreFreq.Count > 0) {
                var maxRun = new Dictionary<int, int>();
                foreach (var rows in barRows) {
                    int r = 0;
                    while (r < rowCount) {
                        int c = rows[r];
                        if (c < 0) { r++; continue; }
                        int rs = r;
                        while (r < rowCount && rows[r] >= 0 && ColorDistSq(rows[r], c) <= 18 * 18) r++;
                        int len = r - rs;
                        int cur; maxRun.TryGetValue(c, out cur);
                        if (len > cur) maxRun[c] = len;
                    }
                }
                var allSorted = new List<KeyValuePair<int, int>>(allFreq);
                allSorted.Sort((a, b) => b.Value.CompareTo(a.Value));
                int totalPx = 0;
                foreach (var kv in allSorted) totalPx += kv.Value;
                foreach (var kv in allSorted) {
                    int c = kv.Key;
                    int runLen; maxRun.TryGetValue(c, out runLen);
                    if (runLen < 3 && kv.Value < Math.Max(4, totalPx / 40)) continue;
                    bool near = false;
                    for (int i = 0; i < centers.Count; i++) {
                        if (ColorDistSq(c, centers[i]) <= clusterDistSq) { near = true; break; }
                    }
                    if (!near) {
                        // 既存2色・任意グレー（白・灰・暗破線・黒）との線形補間上にあるエッジ遷移色なら新クラスタにしない。
                        bool isBlend = false;
                        for (int i = 0; i < centers.Count && !isBlend; i++) {
                            if (IsBetweenColorAndGray(c, centers[i])) isBlend = true;
                            for (int j = i + 1; j < centers.Count && !isBlend; j++) {
                                if (IsBetweenColors(c, centers[i], centers[j])) isBlend = true;
                            }
                        }
                        if (!isBlend) {
                            if (centers.Count >= 25)
                                throw new InvalidOperationException("色数が多すぎます。単色で塗られた積み上げ棒グラフを使用してください。");
                            centers.Add(c);
                            centerHex.Add(c.ToString("X6"));
                        }
                    }
                }
            }

            // 各棒の各有彩色行を最も近い代表色クラスタへ割り当てて高さを集計する。
            const int assignDistSq = 65 * 65;
            for (int bi = 0; bi < rawBounds.Count; bi++) {
                var bar = new LoadBar { Left = rawBounds[bi][0], Width = rawBounds[bi][1] };
                int[] rows = barRows[bi];
                for (int r = 0; r < rowCount; r++) {
                    int c = rows[r];
                    if (c < 0) continue;
                    int best = -1, bestDist = int.MaxValue;
                    for (int k = 0; k < centers.Count; k++) {
                        int d = ColorDistSq(c, centers[k]);
                        if (d < bestDist) { bestDist = d; best = k; }
                    }
                    if (best >= 0 && bestDist <= assignDistSq) {
                        string hex = centerHex[best];
                        int hVal;
                        bar.Heights.TryGetValue(hex, out hVal);
                        bar.Heights[hex] = hVal + 1;
                    } else if (best >= 0) {
                        // 2色の境界エッジで距離が大きい場合は直下の採用色に寄せる。
                        if (r > 0 && rows[r - 1] >= 0) {
                            int prevBest = -1, prevDist = int.MaxValue;
                            for (int k = 0; k < centers.Count; k++) {
                                int d = ColorDistSq(rows[r - 1], centers[k]);
                                if (d < prevDist) { prevDist = d; prevBest = k; }
                            }
                            if (prevBest >= 0 && prevDist <= assignDistSq) {
                                string hex = centerHex[prevBest];
                                int hVal;
                                bar.Heights.TryGetValue(hex, out hVal);
                                bar.Heights[hex] = hVal + 1;
                            }
                        }
                    }
                }
                if (bar.Heights.Count != 0) bars.Add(bar);
            }
            return bars;
        }

        static bool IsBetweenColorAndGray(int c, int a) {
            for (int v = 0; v <= 255; v += 32) {
                int gray = (v << 16) | (v << 8) | v;
                if (IsBetweenColors(c, a, gray)) return true;
            }
            return IsBetweenColors(c, a, 0xFFFFFF);
        }

        static bool IsBetweenColors(int c, int a, int b) {
            int cr = (c >> 16) & 255, cg = (c >> 8) & 255, cb = c & 255;
            int ar = (a >> 16) & 255, ag = (a >> 8) & 255, ab = a & 255;
            int br = (b >> 16) & 255, bg = (b >> 8) & 255, bb = b & 255;
            double dr = br - ar, dg = bg - ag, db = bb - ab;
            double lenSq = dr * dr + dg * dg + db * db;
            if (lenSq < 1) return false;
            double t = ((cr - ar) * dr + (cg - ag) * dg + (cb - ab) * db) / lenSq;
            if (t < 0.0 || t > 1.0) return false;
            double pr = ar + t * dr - cr, pg = ag + t * dg - cg, pb = ab + t * db - cb;
            return (pr * pr + pg * pg + pb * pb) <= 28.0 * 28.0;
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
    $ocrType = [Windows.Media.Ocr.OcrEngine,Windows.Foundation,ContentType=WindowsRuntime]
    $engine = $ocrType::TryCreateFromUserProfileLanguages()
    if (!$engine) {
        $langs = $ocrType::AvailableRecognizerLanguages
        if ($langs -and $langs.Count -gt 0) {
            $engine = $ocrType::TryCreateFromLanguage($langs[0])
        }
    }
    if (!$engine) { throw 'Windows の OCR を利用できません。タブ区切りのデータを貼り付けてください。' }
    $limit = [double]$ocrType::MaxImageDimension
    $maxDim = [double][Math]::Max($Image.Width, $Image.Height)
    $scale = 1.0
    if ($maxDim -gt $limit) {
        # 4K 等の高解像度画像も OCR 上限内に自動縮小して処理する。
        $scale = $limit / $maxDim
    }
    elseif ((!$Graph -or $Image.Width -lt 1700) -and $maxDim * 2.0 -le $limit -and
        [long]$Image.Width * $Image.Height -le 4000000) {
        $scale = 2.0
    }
    $targetW = [Math]::Max(1, [int][Math]::Round($Image.Width * $scale))
    $targetH = [Math]::Max(1, [int][Math]::Round($Image.Height * $scale))
    $actualScaleX = $targetW / [double]$Image.Width
    $actualScaleY = $targetH / [double]$Image.Height
    $stream = [IO.MemoryStream]::new()
    try {
        $copy = [Drawing.Bitmap]::new($Image)
        try {
            if (!$Graph) { [DatabaseInsights.Pixels]::ClearBars($copy) }
            $bitmap = [Drawing.Bitmap]::new($targetW, $targetH, [Drawing.Imaging.PixelFormat]::Format32bppArgb)
            try {
                $g = [Drawing.Graphics]::FromImage($bitmap)
                try {
                    $g.InterpolationMode = [Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                    $g.PixelOffsetMode = [Drawing.Drawing2D.PixelOffsetMode]::HighQuality
                    $g.DrawImage($copy, 0, 0, $targetW, $targetH)
                }
                finally { $g.Dispose() }
                $bitmap.Save($stream, [Drawing.Imaging.ImageFormat]::Png)
            }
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
                            Text   = $word.Text
                            Left   = $box.X / $actualScaleX
                            Right  = ($box.X + $box.Width) / $actualScaleX
                            Y      = ($box.Y + $box.Height / 2) / $actualScaleY
                            Height = $box.Height / $actualScaleY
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
    $colCount = $header.Cells.Count
    $result = [Collections.Generic.List[string]]::new()
    $result.Add(($header.Cells.Text -join "`t"))
    foreach ($line in $Lines) {
        if ($line.Y -le $header.Y) { continue }
        $fields = [string[]]::new($colCount)
        foreach ($cell in $line.Cells) {
            $column = 0
            # 右揃え数値列が見出し左端より少し左にはみ出す場合にも対応する。
            $bestOverlap = -1.0
            $overlapCol = -1
            for ($c = 0; $c -lt $colCount; $c++) {
                $hCell = $header.Cells[$c]
                $ov = [Math]::Min($cell.Right, $hCell.Right + $cell.Height) - [Math]::Max($cell.Left, $hCell.Left - $cell.Height)
                if ($ov -gt $bestOverlap) { $bestOverlap = $ov; $overlapCol = $c }
            }
            if ($overlapCol -ge 0 -and $bestOverlap -gt 0) {
                $column = $overlapCol
            }
            else {
                while ($column + 1 -lt $colCount -and $cell.Left + $cell.Height -ge $header.Cells[$column + 1].Left) { $column++ }
                if ($column + 1 -lt $colCount) {
                    $distCur = $cell.Left - $header.Cells[$column].Right
                    $distNext = $header.Cells[$column + 1].Left - $cell.Right
                    if ($distCur -gt 0 -and $distNext -ge 0 -and $distNext -lt $distCur * 0.5 -and $cell.Text -match '^[<>=~\-\s0-9.,%]+$') {
                        $column++
                    }
                }
            }
            if ($fields[$column]) { $fields[$column] += ' ' }
            $fields[$column] += $cell.Text
        }
        $result.Add(($fields -join "`t"))
    }
    if ($result.Count -lt 2) { throw '表のデータ行が見つかりません。' }
    $result -join "`r`n"
}

function ConvertTo-InsightGraphText {
    param([Drawing.Bitmap]$Image, $Lines)
    $cells = @($Lines | ForEach-Object { $_.Cells })
    $ticks = @($cells | Where-Object { $_.Right -lt $Image.Width * 0.25 -and $_.Text -match '^[0-9]+(\.[0-9]+)?$' })
    # 上に正の縦軸目盛りが並ぶ 0 を優先して選択し、凡例などの 0 の誤認を防ぐ。
    $zeroCandidates = @($ticks | Where-Object { [double]$_.Text -eq 0 })
    $zero = $null
    $scale = @()
    for ($zi = $zeroCandidates.Count - 1; $zi -ge 0; $zi--) {
        $cand = $zeroCandidates[$zi]
        $tol = [Math]::Max($cand.Height * 1.1, 12.0)
        $matched = @($ticks | Where-Object {
            [Math]::Abs($_.Right - $cand.Right) -lt $tol -and $_.Y -lt $cand.Y -and [double]$_.Text -gt 0
        })
        if ($matched.Count) { $zero = $cand; $scale = $matched; break }
    }
    if (!$zero -and $zeroCandidates.Count) { $zero = $zeroCandidates[-1] }
    if (!$zero) { throw '縦軸の 0 を読み取れません。軸と時刻を含めて撮影してください。' }
    if (!$scale.Count) { throw '縦軸の上の目盛りを読み取れません。' }
    $top = $scale[0]
    $unit = [double]$top.Text / ($zero.Y - $top.Y)
    foreach ($tick in $scale) {
        if ([Math]::Abs(($zero.Y - $tick.Y) - [double]$tick.Text / $unit) -gt $tick.Height * 0.5) {
            throw '縦軸の数字と目盛りの間隔が一致しません。時系列を直接貼り付けてください。'
        }
    }
    $timeCandidates = @($cells | Where-Object {
        $_.Y -gt $zero.Y -and ($_.Text -replace ' ','') -match '^([01]?[0-9]|2[0-3]):[0-5][0-9](:[0-5][0-9])?$'
    })
    # 横軸時刻は 0 の直下の同一水平帯にあるラベルに絞る。
    if ($timeCandidates.Count -ge 2) {
        $axisY = ($timeCandidates | Sort-Object Y | Select-Object -First 1).Y
        $axisTol = [Math]::Max($timeCandidates[0].Height * 1.6, 16.0)
        $times = @($timeCandidates | Where-Object { [Math]::Abs($_.Y - $axisY) -le $axisTol } | Sort-Object Left)
    }
    else { $times = $timeCandidates }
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

    # 最上部目盛りより上に棒がわずかに突き出る場合も計測しつつ、上部ヘッダーの文字（青いリンク等）は避ける。
    $measureTop = [Math]::Max(0, [int]($top.Y - ($zero.Y - $top.Y) * 0.25))
    $aboveHeader = @($cells | Where-Object { $_.Y -lt $top.Y - $top.Height * 0.6 })
    if ($aboveHeader.Count) {
        $headerBottom = ($aboveHeader | ForEach-Object { $_.Y + $_.Height * 0.6 } | Measure-Object -Maximum).Maximum
        $measureTop = [Math]::Max($measureTop, [int][Math]::Ceiling($headerBottom))
    }
    $measureTop = [Math]::Min($measureTop, [int]$top.Y)
    $bars = [DatabaseInsights.Pixels]::Measure($Image, [int]$zero.Right, $measureTop, [int]$zero.Y)
    if ($bars.Count -lt 2) { throw '色の付いた縦棒を2本以上検出できません。時系列を直接貼り付けることもできます。' }

    # 欠測（負荷 0 で棒がない区間）を許容するため、隣接棒間距離の最小クラスタの平均から基本ピッチを推定する。
    $centers = for ($i = 0; $i -lt $bars.Count; $i++) { $bars[$i].Left + $bars[$i].Width / 2.0 }
    $gaps = for ($i = 1; $i -lt $centers.Count; $i++) { $centers[$i] - $centers[$i - 1] }
    $sortedGaps = @($gaps | Sort-Object)
    $minGap = [double]$sortedGaps[0]
    $denseGaps = @($sortedGaps | Where-Object { $_ -le $minGap * 1.35 })
    $basePitch = [double](($denseGaps | Measure-Object -Average).Average)
    if ($basePitch -le 0) { throw '棒の間隔を特定できません。' }

    # 累積丸め誤差を防ぐため、隣接差分ごとにスロット増分を積み上げる。
    $slots = [int[]]::new($bars.Count)
    $slots[0] = 0
    for ($i = 1; $i -lt $bars.Count; $i++) {
        $step = [int][Math]::Round(($centers[$i] - $centers[$i - 1]) / $basePitch)
        if ($step -lt 1) { throw '棒の間隔が不均一です。欠測や別の図がある場合は時系列を直接貼り付けてください。' }
        $slots[$i] = $slots[$i - 1] + $step
    }
    $lastSlot = $slots[-1]
    if ($lastSlot -lt 1 -or $lastSlot -gt 10000) { throw '棒の間隔が不均一です。欠測や別の図がある場合は時系列を直接貼り付けてください。' }
    $pitch = ($centers[-1] - $centers[0]) / $lastSlot

    $slotMap = @{}
    $colors = [Collections.Generic.List[string]]::new()
    for ($i = 0; $i -lt $bars.Count; $i++) {
        $bar = $bars[$i]
        $s = $slots[$i]
        if ([Math]::Abs($centers[$i] - ($centers[0] + $pitch * $s)) -gt [Math]::Max(2.5, $pitch * 0.28) -or $slotMap.ContainsKey($s)) {
            throw '棒の間隔が不均一です。欠測や別の図がある場合は時系列を直接貼り付けてください。'
        }
        $slotMap[$s] = $bar
        foreach ($color in $bar.Heights.Keys) {
            if (!$colors.Contains($color)) { $colors.Add($color) }
        }
        if ($colors.Count -gt 25) { throw '色数が多すぎます。単色で塗られた積み上げ棒グラフを使用してください。' }
    }

    # 凡例の色見本と棒の色を近似色マッチングで対応付ける。下部優先、見つからなければ右側も探索する。
    $labels = @{}
    $vcpu = $null
    $paletteArr = $colors.ToArray()
    $legendZones = @(
        @($cells | Where-Object { $_.Y -gt $last.Y }),
        @($cells | Where-Object { $_.Left -gt ($bars[-1].Left + $bars[-1].Width) -and $_.Y -ge $measureTop -and $_.Y -le $last.Y })
    )
    foreach ($zone in $legendZones) {
        for ($ci = 0; $ci -lt $zone.Count; $ci++) {
            $cell = $zone[$ci]
            $compact = $cell.Text -replace '\s',''
            if ($compact -match '(?:最大|Max)v?CP\w*[\(（:]?([0-9]+(?:\.[0-9]+)?)[\)）]?') {
                $vcpu = $Matches[1]
                continue
            }
            if (!$vcpu -and $compact -match '^(?:最大|Max)v?CP\w*$' -and ($ci + 1) -lt $zone.Count -and
                [Math]::Abs($zone[$ci + 1].Y - $cell.Y) -le $cell.Height -and
                ($zone[$ci + 1].Text -replace '\s','') -match '^[\(（]?([0-9]+(?:\.[0-9]+)?)[\)）]?$') {
                $vcpu = $Matches[1]
                $ci++
                continue
            }
            $x1 = [int]($cell.Left - 2.6 * $cell.Height)
            $x2 = [int][Math]::Min($cell.Right, $cell.Left + 1.5 * $cell.Height)
            $y1 = [int]($cell.Y - 0.65 * $cell.Height)
            $y2 = [int]($cell.Y + 0.65 * $cell.Height)
            $matchedColor = [DatabaseInsights.Pixels]::FindLegendColor($Image, $x1, $y1, $x2, $y2, $paletteArr)
            if ($matchedColor -and !$labels.ContainsKey($matchedColor)) {
                $label = ($cell.Text -replace '^[・●■◆▪▫□\-\*]\s*','').Trim()
                # 色見本の四角形アイコンが「0」「o」「O」等として先頭に誤認識された場合のみ取り除く。
                if ($label -match '^[0oO]\s+(.+)$') {
                    $chipInside = [DatabaseInsights.Pixels]::FindLegendColor($Image, [int]$cell.Left, $y1, [int]($cell.Left + 1.2 * $cell.Height), $y2, @($matchedColor))
                    if ($chipInside) { $label = $Matches[1].Trim() }
                }
                if ($label) { $labels[$matchedColor] = $label }
            }
        }
        if ($labels.Count -gt 0) { break }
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
    $offset = [Math]::Round(($centers[0] - ($first.Left + $first.Right) / 2) / $pitch - 0.5)
    for ($s = 0; $s -le $lastSlot; $s++) {
        $t = ($start.TotalSeconds + [Math]::Round(($offset + $s) * $seconds / $intervals) + 86400) % 86400
        [void]$text.Append("`r`n" + [TimeSpan]::FromSeconds($t).ToString('hh\:mm\:ss'))
        $bar = $slotMap[$s]
        foreach ($color in $colors) {
            $height = if ($bar -and $bar.Heights.ContainsKey($color)) { $bar.Heights[$color] } else { 0 }
            [void]$text.Append("`t" + ($unit * $height).ToString('0.00', [Globalization.CultureInfo]::InvariantCulture))
        }
        if ($vcpu) { [void]$text.Append("`t$vcpu") }
    }
    [pscustomobject]@{ Text = $text.ToString(); Colors = $paletteArr }
}

function Read-InsightData {
    param([Drawing.Bitmap]$Image, [switch]$Graph)
    Initialize-InsightPixels
    $words = @(Get-InsightWords $Image -Graph:$Graph)
    $lines = @(Group-InsightWords $words)
    if ($Graph) { ConvertTo-InsightGraphText $Image $lines }
    else { [pscustomobject]@{ Text = ConvertTo-InsightTableText $lines; Colors = @() } }
}
