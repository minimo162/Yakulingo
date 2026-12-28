# OcrLines.ps1 — 画像の中の文字の位置（行ごとの矩形）と、訳文を重ねる位置。Windows 標準の文字認識だけを使う。
. "$PSScriptRoot\WinRtPdfRenderer.ps1"

function Get-YakuOcrReader {
    Add-YakuWinRtType 'YakuV0.OcrReader' @"
using System; using System.Collections.Generic; using System.Text; using System.Text.RegularExpressions; using System.Threading;
using Windows.Foundation; using Windows.Globalization; using Windows.Graphics.Imaging; using Windows.Media.Ocr; using Windows.Storage.Streams;
namespace YakuV0 {
    public sealed class OcrRow { public int X, Y, W, H; public string Text, Translation; }
    public static class OcrReader {
        static void Wait(IAsyncInfo work) {
            var limit = DateTime.UtcNow.AddSeconds(15);
            while (work.Status == AsyncStatus.Started) { if (DateTime.UtcNow > limit) { work.Cancel(); throw new TimeoutException("ocr"); } Thread.Sleep(5); }
            if (work.Status != AsyncStatus.Completed) throw work.ErrorCode ?? new OperationCanceledException();
        }
        static T Get<T>(IAsyncOperation<T> work) { Wait(work); return work.GetResults(); }
        static OcrEngine Engine(string language) {
            Language spare = null;
            foreach (var found in OcrEngine.AvailableRecognizerLanguages) {
                if (found.LanguageTag.StartsWith(language, StringComparison.OrdinalIgnoreCase)) return OcrEngine.TryCreateFromLanguage(found);
                if (spare == null || found.LanguageTag.StartsWith("ja", StringComparison.OrdinalIgnoreCase)) spare = found;
            }
            return spare == null ? null : OcrEngine.TryCreateFromLanguage(spare);
        }
        public static OcrRow[] Read(byte[] image, string language) {
            var engine = Engine(language); if (engine == null) return new OcrRow[0];
            var memory = new InMemoryRandomAccessStream();
            using (var writer = new DataWriter(memory.GetOutputStreamAt(0))) { writer.WriteBytes(image); Get<uint>(writer.StoreAsync()); Get<bool>(writer.FlushAsync()); writer.DetachStream(); }
            var decoder = Get(BitmapDecoder.CreateAsync(memory));
            // 画面の小さな文字は 2 倍にすると読み取りやすい。大きすぎる画像は上限まで縮める。
            double side = Math.Max(decoder.PixelWidth, decoder.PixelHeight), scale = Math.Min(side <= 2600 ? 2 : 1, OcrEngine.MaxImageDimension / side);
            var change = new BitmapTransform(); change.InterpolationMode = BitmapInterpolationMode.Fant;
            change.ScaledWidth = (uint)Math.Max(1, Math.Round(decoder.PixelWidth * scale)); change.ScaledHeight = (uint)Math.Max(1, Math.Round(decoder.PixelHeight * scale));
            using (var bitmap = Get(decoder.GetSoftwareBitmapAsync(BitmapPixelFormat.Bgra8, BitmapAlphaMode.Premultiplied, change, ExifOrientationMode.IgnoreExifOrientation, ColorManagementMode.DoNotColorManage))) {
                var rows = new List<OcrRow>();
                foreach (var line in Get(engine.RecognizeAsync(bitmap)).Lines) {
                    double left = 1e9, top = 1e9, right = 0, bottom = 0, height = 0, edge = 0; var text = new StringBuilder();
                    foreach (var word in line.Words) height = Math.Max(height, word.BoundingRect.Height);
                    foreach (var word in line.Words) {
                        var box = word.BoundingRect;
                        // 日本語は 1 字ずつに分かれて返る。字の間が空いている所だけを空白とみなす。
                        if (text.Length > 0 && box.X - edge > height * (Wide(text[text.Length - 1]) || Wide(word.Text[0]) ? 0.32 : 0.16)) text.Append(' ');
                        text.Append(word.Text); edge = box.X + box.Width;
                        left = Math.Min(left, box.X); top = Math.Min(top, box.Y); right = Math.Max(right, edge); bottom = Math.Max(bottom, box.Y + box.Height);
                    }
                    int x = (int)Math.Floor(left / scale), y = (int)Math.Floor(top / scale), w = (int)Math.Ceiling(right / scale) - x, h = (int)Math.Ceiling(bottom / scale) - y;
                    x = Math.Max(0, x); y = Math.Max(0, y); w = Math.Min(w, (int)decoder.PixelWidth - x); h = Math.Min(h, (int)decoder.PixelHeight - y);
                    if (text.Length > 0 && w >= 3 && h >= 5) rows.Add(new OcrRow { X = x, Y = y, W = w, H = h, Text = text.ToString() });
                }
                return rows.ToArray();
            }
        }
        static bool Wide(char c) { return c >= '\u2E80'; }

        // ---- 訳文を重ねる位置
        static string Plain(string text) { return Regex.Replace(text.Normalize(NormalizationForm.FormKC).ToLowerInvariant(), "[\\s\\u30FC\\u2010-\\u2015\\u2212|_-]", ""); }
        // part の 2 文字の並びのうち、whole にもあるものの割合。
        static double Overlap(string part, string whole) {
            if (part.Length < 2) return part.Length == 1 && whole.IndexOf(part[0]) >= 0 ? 0.6 : 0;
            var left = new Dictionary<string, int>(StringComparer.Ordinal); int hit = 0, n;
            for (int i = 0; i + 1 < whole.Length; i++) { var pair = whole.Substring(i, 2); left.TryGetValue(pair, out n); left[pair] = n + 1; }
            for (int i = 0; i + 1 < part.Length; i++) { var pair = part.Substring(i, 2); if (left.TryGetValue(pair, out n) && n > 0) { left[pair] = n - 1; hit++; } }
            return (double)hit / (part.Length - 1);
        }
        static List<string> Lines(string text, List<bool> heads) {
            var list = new List<string>(); bool gap = true;
            foreach (var raw in text.Replace("\r\n", "\n").Split('\n')) { var line = raw.Trim(); if (line.Length == 0) { gap = true; continue; } list.Add(line); heads.Add(gap); gap = false; }
            return list;
        }
        static List<string> Digits(string text) { var list = new List<string>(); foreach (Match m in Regex.Matches(text.Normalize(NormalizationForm.FormKC), "[0-9][0-9,.]*")) list.Add(m.Value.TrimEnd(',', '.')); return list; }
        static string Join(List<string> lines, int from, int count) { return string.Join("\n", lines.GetRange(from, count).ToArray()); }
        // 原文 count1 行と訳文 count2 行を 1 組と見なす無理の大きさ。長さの比、数字の食い違い、段落や文の切れ目をまたぐことを数える。
        static double Cost(List<string> s, List<bool> sh, int i, int a, List<string> t, List<bool> th, int j, int b, double ratio) {
            string left = Join(s, i, a), right = Join(t, j, b); double l = left.Length * ratio, r = right.Length, cost = Math.Abs(l - r) / (l + r) + (a + b - 2) * 0.02;
            var x = Digits(left); var y = Digits(right); int most = Math.Max(x.Count, y.Count), same = 0;
            foreach (var number in x) if (y.Remove(number)) same++;
            if (most > 0) cost += 0.4 * (most - same) / most;
            for (int k = 1; k < a; k++) cost += (sh[i + k] ? 0.5 : 0) + (Regex.IsMatch(s[i + k - 1], "[\u3002.!?\uFF01\uFF1F:\uFF1A]`$") ? 0.15 : 0);
            for (int k = 1; k < b; k++) if (th[j + k]) cost += 0.5;
            return cost;
        }
        static List<int[]> Align(List<string> s, List<bool> sh, List<string> t, List<bool> th) {
            int n = s.Count, m = t.Count; var steps = new List<int[]>();
            if (n == m) { for (int i = 0; i < n; i++) steps.Add(new[] { i, 1, i, 1 }); return steps; }
            if (n > 200 || m > 200) return new List<int[]> { new[] { 0, n, 0, m } };
            double total = 0, goal = 0; foreach (var line in s) total += line.Length; foreach (var line in t) goal += line.Length;
            var best = new double[n + 1, m + 1]; var back = new int[n + 1, m + 1, 2];
            for (int i = 0; i <= n; i++) for (int j = 0; j <= m; j++) {
                if (i == 0 && j == 0) continue;
                best[i, j] = 1e9;
                for (int k = 1; k <= 12; k++) for (int side = 0; side < (k == 1 ? 1 : 2); side++) {
                    int a = side == 0 ? k : 1, b = side == 0 ? 1 : k;
                    if (i < a || j < b || best[i - a, j - b] >= 1e9) continue;
                    double cost = best[i - a, j - b] + Cost(s, sh, i - a, a, t, th, j - b, b, goal / total);
                    if (cost < best[i, j]) { best[i, j] = cost; back[i, j, 0] = a; back[i, j, 1] = b; }
                }
            }
            if (best[n, m] >= 1e9) return new List<int[]> { new[] { 0, n, 0, m } };
            for (int i = n, j = m; i > 0; ) { int a = back[i, j, 0], b = back[i, j, 1]; steps.Insert(0, new[] { i - a, a, j - b, b }); i -= a; j -= b; }
            return steps;
        }
        static bool Level(OcrRow a, OcrRow b) { return b != null && Math.Min(a.Y + a.H, b.Y + b.H) - Math.Max(a.Y, b.Y) >= 0.5 * Math.Min(a.H, b.H); }
        static OcrRow Union(OcrRow a, OcrRow b) {
            if (a == null) return new OcrRow { X = b.X, Y = b.Y, W = b.W, H = b.H };
            int right = Math.Max(a.X + a.W, b.X + b.W), bottom = Math.Max(a.Y + a.H, b.Y + b.H);
            a.X = Math.Min(a.X, b.X); a.Y = Math.Min(a.Y, b.Y); a.W = right - a.X; a.H = bottom - a.Y; return a;
        }
        // 画像の行を原文の行に、原文の行を訳文の行に対応づけ、訳文を重ねる矩形を返す。対応が取れないときは、文字のある範囲全体を 1 つにする。
        public static OcrRow[] Place(OcrRow[] rows, string source, string translation) {
            var sh = new List<bool>(); var th = new List<bool>(); var s = Lines(source, sh); var t = Lines(translation, th); var result = new List<OcrRow>();
            if (rows.Length == 0 || s.Count == 0 || t.Count == 0) return result.ToArray();
            var plain = s.ConvertAll(Plain); var used = new int[s.Count]; var home = new int[rows.Length]; int next = 0; double hit = 0, all = 0;
            for (int r = 0; r < rows.Length; r++) {
                var text = Plain(rows[r].Text); double top = 0.45; home[r] = -1; all += text.Length;
                for (int j = 0; j < s.Count; j++) {
                    // 同じ言葉が何度も出る表では、長さが近く、読む順に近く、まだ埋まっていない行を選ぶ。
                    double score = Overlap(text, plain[j]); if (score < 0.45) continue;
                    score += 0.1 * Math.Min(text.Length, plain[j].Length) / Math.Max(text.Length, plain[j].Length) - Math.Min(0.1, Math.Abs(j - next) * 0.004) - (used[j] + text.Length > plain[j].Length * 1.3 + 2 ? 0.3 : 0);
                    if (score > top || home[r] < 0) { top = score; home[r] = j; }
                }
                if (home[r] >= 0) { used[home[r]] += text.Length; next = home[r]; hit += text.Length; }
            }
            // 読み違えた短い語は、同じ高さの行か、前後の行の間にある、まだ埋まっていない原文の行に入れる。
            var spot = new OcrRow[s.Count];
            for (int r = 0; r < rows.Length; r++) if (home[r] >= 0) spot[home[r]] = Union(spot[home[r]], rows[r]);
            for (int r = 0; r < rows.Length; r++) for (int j = 0; j < s.Count && home[r] < 0; j++) {
                if (used[j] >= plain[j].Length) continue;
                OcrRow before = j > 0 ? spot[j - 1] : null, after = j + 1 < s.Count ? spot[j + 1] : null; int middle = rows[r].Y + rows[r].H / 2;
                if (spot[j] != null ? !Level(rows[r], spot[j]) : !Level(rows[r], before) && !Level(rows[r], after) && !(before != null && after != null && before.Y + before.H <= middle && middle <= after.Y)) continue;
                home[r] = j; used[j] += rows[r].Text.Length; spot[j] = Union(spot[j], rows[r]);
            }
            OcrRow whole = null; foreach (var row in rows) whole = Union(whole, row);
            whole.Text = Join(s, 0, s.Count); whole.Translation = Join(t, 0, t.Count);
            if (hit < all * 0.4) return new[] { whole };
            string pendingText = "", pendingTranslation = "";
            foreach (var step in Align(s, sh, t, th)) {
                OcrRow area = null;
                for (int r = 0; r < rows.Length; r++) if (home[r] >= step[0] && home[r] < step[0] + step[1]) area = Union(area, rows[r]);
                string text = Join(s, step[0], step[1]), translated = Join(t, step[2], step[3]);
                if (area != null) { area.Text = pendingText + text; area.Translation = pendingTranslation + translated; pendingText = pendingTranslation = ""; result.Add(area); }
                // 位置の分からない行は、直前の枠に続けて入れ、訳を落とさない。
                else if (result.Count > 0) { var last = result[result.Count - 1]; last.Text += "\n" + text; last.Translation += "\n" + translated; }
                else { pendingText += text + "\n"; pendingTranslation += translated + "\n"; }
            }
            return result.Count > 0 ? result.ToArray() : new[] { whole };
        }
    }
}
"@ 'Foundation','Globalization','Graphics','Media','Storage'
}
function Start-YakuOcrRows([byte[]]$Image,[string]$Language='ja'){
    # 別のスレッドで読み始める。Image を省くと、準備（型の作成）だけを済ませる。
    $ps=[powershell]::Create()
    [void]$ps.AddScript({
        param($File,$Image,$Language)
        $ErrorActionPreference='Stop'
        . $File
        $reader=Get-YakuOcrReader
        if($Image){foreach($row in $reader::Read($Image,$Language)){$row}}
    }).AddArgument("$PSScriptRoot\OcrLines.ps1").AddArgument($Image).AddArgument($Language)
    @{shell=$ps;task=$ps.BeginInvoke()}
}
function Receive-YakuOcrRows($Reader){
    # 文字認識を使えない PC では空。位置が無くても、読み取りと翻訳はそのまま続けられる。
    try{foreach($row in $Reader.shell.EndInvoke($Reader.task)){$row}}
    catch{Write-Verbose '画像の文字の位置を読めませんでした。'}
    finally{$Reader.shell.Dispose()}
}
function Get-YakuOcrOverlays([object[]]$Rows,[string]$Source,[string]$Translation){
    if(!$Rows.Count){return}
    $reader=Get-YakuOcrReader
    foreach($row in $reader::Place($Rows,$Source,$Translation)){@{x=$row.X;y=$row.Y;w=$row.W;h=$row.H;source=$row.Text;translation=$row.Translation}}
}
