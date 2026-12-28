// XlsxLayoutCore.cs — 方眼紙帳票の寸法・有効視覚枠・文字の収め込み・検査用コピー・プレビュー。
// 長さは pt。列幅・自動行高・改ページ・印刷倍率は隔離 Excel の実測値（geometry）を優先し、無い項目だけブックの値から計算する。
// C# 5 / .NET Framework 標準のみ（OpenXmlCore.cs と同じアセンブリにコンパイルする）。
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Text;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Xml.Linq;

namespace YakuV0
{
    // =====================================================================================================
    // 文字幅（GDI+ の字送り）と行送り
    // =====================================================================================================
    public static class TextRuler
    {
        public class Face
        {
            public string Family;
            public double Latin;   // 業務英文の平均字送り（em）
            public double Drawn;   // 図形の中の行送り（1pt あたり）
            internal double Step, Gap;
            internal Font Font;
            internal readonly Dictionary<int, double> Adv = new Dictionary<int, double>();
            // セルの中の 1 行が、印刷した紙の上で取る高さ（pt）。
            public double Line(double size) { return Step * size + Gap; }
        }

        [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr dc, IntPtr item);
        [DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr item);
        [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] static extern uint GetGlyphIndicesW(IntPtr dc, string text, int count, [Out] ushort[] glyphs, uint flags);

        const float Em = 200f;
        static readonly object Gate = new object();
        static readonly Dictionary<string, Face> Faces = new Dictionary<string, Face>(StringComparer.OrdinalIgnoreCase);
        static readonly Dictionary<string, string> Aliases = new Dictionary<string, string>
        {
            { "ＭＳ Ｐゴシック", "MS PGothic" }, { "ＭＳ ゴシック", "MS Gothic" }, { "ＭＳ Ｐ明朝", "MS PMincho" }, { "ＭＳ 明朝", "MS Mincho" },
            { "メイリオ", "Meiryo" }, { "游ゴシック", "Yu Gothic" }, { "游ゴシック Light", "Yu Gothic Light" }, { "游明朝", "Yu Mincho" }
        };
        static Graphics canvas;
        static StringFormat format;

        static FontFamily Find(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            try { return new FontFamily(name); } catch (ArgumentException) { return null; }
        }

        // 1 行の高さ＝行間 × 大きさ ＋ 余白。Excel から 6.5〜16pt で印刷して測った値で、表に無いフォントは自身の行間 ＋ 1.4pt とみなす。
        static readonly Tuple<string, double, double>[] Lines =
        {
            Tuple.Create("MS ", 1.0, 1.45), Tuple.Create("Meiryo UI", 1.3, 1.5), Tuple.Create("Meiryo", 1.53, 1.5), Tuple.Create("Yu Gothic UI", 1.38, 1.65),
            Tuple.Create("Yu ", 1.56, 1.2), Tuple.Create("Segoe UI", 1.38, 1.65), Tuple.Create("Calibri", 1.221, 1.0)
        };

        // 漢字を持つフォントか。図形の中では、漢字を持つフォントの行送りだけが 1.3 倍になる。
        static bool Kanji(Font font)
        {
            var dc = canvas.GetHdc(); IntPtr item = font.ToHfont(), old = SelectObject(dc, item);
            try { var glyph = new ushort[1]; GetGlyphIndicesW(dc, "国", 1, glyph, 1); return glyph[0] != 0xFFFF; }
            finally { SelectObject(dc, old); DeleteObject(item); canvas.ReleaseHdc(dc); }
        }

        public static Face Get(string name, bool bold)
        {
            string key = (bold ? "b|" : "r|") + name;
            lock (Gate)
            {
                Face face; if (Faces.TryGetValue(key, out face)) return face;
                if (canvas == null)
                {
                    canvas = Graphics.FromImage(new Bitmap(1, 1));
                    canvas.TextRenderingHint = TextRenderingHint.AntiAlias;
                    format = new StringFormat(StringFormat.GenericTypographic);
                    format.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces;
                }
                string alias;
                var family = Find(name);
                if (family == null && name != null && Aliases.TryGetValue(name, out alias)) family = Find(alias);
                if (family == null) family = Find("MS PGothic") ?? Find("Yu Gothic") ?? FontFamily.GenericSansSerif;
                var style = new[] { bold ? FontStyle.Bold : FontStyle.Regular, FontStyle.Regular, FontStyle.Bold, FontStyle.Italic }.FirstOrDefault(family.IsStyleAvailable);
                face = new Face { Family = family.GetName(0x409), Font = new Font(family, Em, style, GraphicsUnit.Pixel) };
                double em = family.GetEmHeight(style), line = family.GetLineSpacing(style) / em;
                face.Drawn = Kanji(face.Font) ? (family.GetCellAscent(style) + family.GetCellDescent(style)) / em * 1.3 : line;
                var known = Lines.FirstOrDefault(x => face.Family.StartsWith(x.Item1, StringComparison.OrdinalIgnoreCase));
                face.Step = known == null ? line : known.Item2; face.Gap = known == null ? 1.4 : known.Item3;
                Faces[key] = face;
                const string sample = "Total operating profit by segment for the fiscal year";
                double sum = 0; int used; for (int i = 0; i < sample.Length; i++) sum += Advance(face, sample, i, out used);
                face.Latin = sum / sample.Length;
                return face;
            }
        }

        public static double Advance(Face face, string text, int index, out int used)
        {
            used = char.IsHighSurrogate(text[index]) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]) ? 2 : 1;
            int code = used == 2 ? char.ConvertToUtf32(text[index], text[index + 1]) : text[index];
            if (code < 0x20) return 0;
            lock (Gate)
            {
                double width; if (face.Adv.TryGetValue(code, out width)) return width;
                width = canvas.MeasureString(text.Substring(index, used), face.Font, PointF.Empty, format).Width / Em;
                face.Adv[code] = width;
                return width;
            }
        }
    }

    // 1 項目分の字送り。大きさ 1pt のときの幅で持ち、折返し行数を数える。
    public class Glyphs
    {
        readonly StringBuilder text = new StringBuilder();
        readonly List<double> adv = new List<double>();
        readonly bool drawn; double step, gap;
        public double Total;
        public Glyphs(bool inShape) { drawn = inShape; }
        // 1 行の高さ（pt）。書体が混ざるときは、いちばん高い書体に合わせる。
        public double Line(double size) { return step * size + gap; }
        public void Stand(TextRuler.Face face, double rel) { step = Math.Max(step, (drawn ? face.Drawn : face.Step) * rel); if (!drawn) gap = Math.Max(gap, face.Gap); }
        public string Text { get { return text.ToString(); } }
        public double Average { get { return text.Length == 0 ? 0.5 : Math.Max(0.1, Total / text.Length); } }

        public static bool East(char ch) { return (ch >= 0x2E80 && ch < 0xD800) || ch >= 0xF900 || char.IsSurrogate(ch); }

        // east が null のときは 1 書体で全文字を測る。rel は基準サイズに対する比。
        public void Add(string s, TextRuler.Face latin, TextRuler.Face east, double rel)
        {
            if (string.IsNullOrEmpty(s)) return;
            for (int i = 0; i < s.Length; )
            {
                var face = east != null && East(s[i]) ? east : latin;
                int used; double w = TextRuler.Advance(face, s, i, out used) * rel;
                text.Append(s, i, used); adv.Add(w); for (int k = 1; k < used; k++) adv.Add(0);
                Total += w; i += used; Stand(face, rel);
            }
        }

        public double Widest()
        {
            double max = 0, cur = 0;
            for (int i = 0; i < adv.Count; i++) { if (text[i] == '\n') { max = Math.Max(max, cur); cur = 0; } else cur += adv[i]; }
            return Math.Max(max, cur);
        }

        const string NoStart = "、。，．・：；？！゛゜ヽヾゝゞ々ー’”）〕］｝〉》」』】°％ぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ,.:;?!)]}%";
        const string NoEnd = "‘“（〔［｛〈《「『【([{¥$￥＄£";

        // broken は「1 語が枠より長く、語の途中で折れる」こと。
        public int Lines(double size, double width, out bool broken)
        {
            broken = false; int lines = 0, start = 0; double room = width / size;
            for (int i = 0; i <= adv.Count; i++)
            {
                if (i < adv.Count && text[i] != '\n') continue;
                lines += Count(start, i, room, ref broken); start = i + 1;
            }
            return Math.Max(1, lines);
        }

        int Count(int from, int to, double room, ref bool broken)
        {
            int lines = 1; double cur = 0; int i = from;
            while (i < to)
            {
                int j = i; double unit = 0; bool east = East(text[i]);
                if (east) { do { unit += adv[j]; j++; } while (j < to && (char.IsLowSurrogate(text[j]) || NoStart.IndexOf(text[j]) >= 0 || NoEnd.IndexOf(text[j - 1]) >= 0)); }
                else while (j < to && text[j] != ' ' && text[j] != '\t' && (!East(text[j]) || NoStart.IndexOf(text[j]) >= 0)) { unit += adv[j]; j++; }
                double space = 0; while (j < to && (text[j] == ' ' || text[j] == '\t' || text[j] == '　')) { space += adv[j]; j++; }
                if (cur > 0 && cur + unit > room) { lines++; cur = 0; }
                if (unit > room)
                {
                    if (!east) broken = true;
                    double x = 0; for (int k = i; k < j; k++) { if (x > 0 && x + adv[k] > room) { lines++; x = 0; } x += adv[k]; }
                    cur = x;
                }
                else cur += unit + space;
                i = j;
            }
            return lines;
        }
    }

    // =====================================================================================================
    // 書式（フォント・罫線・塗り・配置・色）
    // =====================================================================================================
    public class CellLook
    {
        public string Font = "MS PGothic", Color, Fill, H, V, Format;
        public double Size = 11;
        public bool Bold, Italic, Underline, Strike, Wrap, Shrink;
        public int Indent, Rotation, NumFmt;
        public string[] Edge = new string[4], EdgeColor = new string[4];   // 上・右・下・左
        public bool Inked { get { return Fill != null || Edge[0] != null || Edge[1] != null || Edge[2] != null || Edge[3] != null; } }
    }

    public class Palette
    {
        static readonly string[] Basic = ("000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF " +
            "800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 0066CC CCCCFF " +
            "000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF FF99CC CC99FF FFCC99 " +
            "3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 993300 993366 333399 333333 000000 FFFFFF").Split(' ');
        readonly string[] theme = "FFFFFF 000000 EEECE1 1F497D 4F81BD C0504D 9BBB59 8064A2 4BACC6 F79646 0000FF 800080".Split(' ');
        readonly List<string> indexed;
        public string Latin, East;

        public Palette(Book b)
        {
            foreach (var rel in b.Rels(b.WbPath).Values)
            {
                if (!rel.Item2.EndsWith("/theme")) continue;
                var doc = b.Part(rel.Item1); if (doc == null) continue;
                var scheme = doc.Descendants(NS.A + "clrScheme").FirstOrDefault();
                if (scheme != null)
                {
                    var names = new[] { "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink" };
                    for (int i = 0; i < names.Length; i++)
                    {
                        var c = scheme.Element(NS.A + names[i]); var v = c == null ? null : c.Elements().FirstOrDefault(); if (v == null) continue;
                        string hex = v.Name.LocalName == "sysClr" ? Util.Attr(v, "lastClr") : Util.Attr(v, "val");
                        if (hex != null && Regex.IsMatch(hex, "^[0-9A-Fa-f]{6}$")) theme[i] = hex;
                    }
                }
                var minor = doc.Descendants(NS.A + "minorFont").FirstOrDefault();
                if (minor != null)
                {
                    Latin = Util.Attr(minor.Element(NS.A + "latin"), "typeface"); East = Util.Attr(minor.Element(NS.A + "ea"), "typeface");
                    if (string.IsNullOrEmpty(East)) East = Util.Attr(minor.Elements(NS.A + "font").FirstOrDefault(f => Util.Attr(f, "script") == "Jpan"), "typeface");
                }
            }
            var own = b.Styles == null ? null : b.Styles.Root.Descendants(NS.S + "indexedColors").FirstOrDefault();
            if (own != null) indexed = own.Elements(NS.S + "rgbColor").Select(x => (Util.Attr(x, "rgb") ?? "FF000000")).Select(x => x.Substring(Math.Max(0, x.Length - 6))).ToList();
        }

        // #RRGGBB。自動色は null。
        public string Of(XElement color)
        {
            if (color == null || Util.Attr(color, "auto") == "1") return null;
            string hex = Util.Attr(color, "rgb"); int n;
            if (hex != null) hex = hex.Substring(Math.Max(0, hex.Length - 6));
            else if (int.TryParse(Util.Attr(color, "theme"), out n) && n >= 0 && n < theme.Length) hex = theme[n];
            else if (int.TryParse(Util.Attr(color, "indexed"), out n) && n >= 0)
            {
                if (n == 64) return null;
                hex = indexed != null && n < indexed.Count ? indexed[n] : n < Basic.Length ? Basic[n] : null;
            }
            if (hex == null || !Regex.IsMatch(hex, "^[0-9A-Fa-f]{6}$")) return null;
            double tint; if (double.TryParse(Util.Attr(color, "tint"), NumberStyles.Float, CultureInfo.InvariantCulture, out tint) && tint != 0) hex = Tint(hex, tint);
            return "#" + hex.ToUpperInvariant();
        }

        static string Tint(string hex, double tint)
        {
            var c = System.Drawing.Color.FromArgb(int.Parse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture));
            double h = c.GetHue() / 360.0, s = c.GetSaturation(), l = c.GetBrightness();
            l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
            double q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
            var sb = new StringBuilder();
            foreach (double shift in new[] { 1 / 3.0, 0, -1 / 3.0 })
            {
                double t = h + shift; if (t < 0) t += 1; if (t > 1) t -= 1;
                double v = t < 1 / 6.0 ? p + (q - p) * 6 * t : t < 0.5 ? q : t < 2 / 3.0 ? p + (q - p) * (2 / 3.0 - t) * 6 : p;
                sb.Append(((int)Math.Round(Math.Max(0, Math.Min(1, v)) * 255)).ToString("X2", CultureInfo.InvariantCulture));
            }
            return sb.ToString();
        }
    }

    public class Looks
    {
        static readonly Dictionary<int, string> BuiltIn = new Dictionary<int, string>
        {
            { 1, "0" }, { 2, "0.00" }, { 3, "#,##0" }, { 4, "#,##0.00" }, { 5, "¥#,##0;¥-#,##0" }, { 6, "¥#,##0;¥-#,##0" }, { 7, "¥#,##0.00;¥-#,##0.00" }, { 8, "¥#,##0.00;¥-#,##0.00" },
            { 9, "0%" }, { 10, "0.00%" }, { 11, "0.00E+00" }, { 14, "yyyy/m/d" }, { 15, "d-mmm-yy" }, { 16, "d-mmm" }, { 17, "mmm-yy" }, { 18, "h:mm AM/PM" }, { 19, "h:mm:ss AM/PM" },
            { 20, "h:mm" }, { 21, "h:mm:ss" }, { 22, "yyyy/m/d h:mm" }, { 30, "m/d/yy" }, { 31, "yyyy\"年\"m\"月\"d\"日\"" }, { 32, "h\"時\"mm\"分\"" }, { 33, "h\"時\"mm\"分\"ss\"秒\"" },
            { 37, "#,##0;(#,##0)" }, { 38, "#,##0;(#,##0)" }, { 39, "#,##0.00;(#,##0.00)" }, { 40, "#,##0.00;(#,##0.00)" }, { 41, "#,##0;-#,##0;\"-\"" }, { 42, "¥#,##0;¥-#,##0;\"-\"" },
            { 43, "#,##0.00;-#,##0.00;\"-\"" }, { 44, "¥#,##0.00;¥-#,##0.00;\"-\"" }, { 45, "mm:ss" }, { 46, "h:mm:ss" }, { 49, "@" }, { 55, "yyyy\"年\"m\"月\"" }, { 56, "m\"月\"d\"日\"" }
        };
        readonly List<CellLook> xfs = new List<CellLook>();
        readonly CellLook plain = new CellLook();
        public readonly Palette Colors;
        public readonly CellLook Default;

        static bool On(XElement parent, string name) { var e = parent == null ? null : parent.Element(NS.S + name); string v = Util.Attr(e, "val"); return e != null && v != "0" && v != "false" && v != "none"; }
        static bool Flag(XElement e, string name) { string v = Util.Attr(e, name); return v == "1" || v == "true"; }
        static int Int(XElement e, string name) { int v; return int.TryParse(Util.Attr(e, name), out v) ? v : 0; }

        public Looks(Book b)
        {
            Colors = new Palette(b);
            var root = b.Styles == null ? null : b.Styles.Root;
            if (root != null)
            {
                var fonts = b.Fonts();
                Func<string, string, List<XElement>> list = (group, name) => { var g = root.Element(NS.S + group); return g == null ? new List<XElement>() : g.Elements(NS.S + name).ToList(); };
                var fills = list("fills", "fill"); var borders = list("borders", "border"); var codes = new Dictionary<int, string>(BuiltIn);
                foreach (var n in list("numFmts", "numFmt")) codes[Int(n, "numFmtId")] = Util.Attr(n, "formatCode");
                foreach (var xf in b.CellXfs())
                {
                    var look = new CellLook(); int id = Int(xf, "fontId");
                    if (id >= 0 && id < fonts.Count) ReadFont(look, fonts[id]);
                    id = Int(xf, "fillId"); if (id >= 0 && id < fills.Count) look.Fill = FillOf(fills[id]);
                    id = Int(xf, "borderId");
                    if (id >= 0 && id < borders.Count)
                    {
                        var names = new[] { "top", "right", "bottom", "left" };
                        for (int i = 0; i < 4; i++)
                        {
                            var side = borders[id].Element(NS.S + names[i]) ?? borders[id].Element(NS.S + (i == 1 ? "end" : i == 3 ? "start" : names[i])); string style = Util.Attr(side, "style");
                            if (style == null || style == "none") continue;
                            look.Edge[i] = style; look.EdgeColor[i] = Colors.Of(side.Element(NS.S + "color")) ?? "#000000";
                        }
                    }
                    var al = xf.Element(NS.S + "alignment");
                    if (al != null) { look.H = Util.Attr(al, "horizontal"); look.V = Util.Attr(al, "vertical"); look.Wrap = Flag(al, "wrapText"); look.Shrink = Flag(al, "shrinkToFit"); look.Indent = Int(al, "indent"); look.Rotation = Int(al, "textRotation"); }
                    look.NumFmt = Int(xf, "numFmtId"); codes.TryGetValue(look.NumFmt, out look.Format);
                    xfs.Add(look);
                }
                Default = new CellLook(); if (fonts.Count > 0) ReadFont(Default, fonts[0]);
            }
            else Default = plain;
        }

        void ReadFont(CellLook look, XElement f)
        {
            look.Font = Util.Attr(f.Element(NS.S + "name"), "val") ?? look.Font;
            double size; if (double.TryParse(Util.Attr(f.Element(NS.S + "sz"), "val"), NumberStyles.Float, CultureInfo.InvariantCulture, out size) && size > 0) look.Size = size;
            look.Bold = On(f, "b"); look.Italic = On(f, "i"); look.Strike = On(f, "strike"); look.Underline = On(f, "u"); look.Color = Colors.Of(f.Element(NS.S + "color"));
        }

        string FillOf(XElement fill)
        {
            var p = fill.Element(NS.S + "patternFill");
            if (p != null)
            {
                string type = Util.Attr(p, "patternType"); if (type == null || type == "none") return null;
                if (type == "solid") return Colors.Of(p.Element(NS.S + "fgColor")) ?? "#000000";
                return Colors.Of(p.Element(NS.S + "bgColor")) ?? "#E6E6E6";
            }
            var stop = fill.Descendants(NS.S + "stop").FirstOrDefault();
            return stop == null ? null : Colors.Of(stop.Element(NS.S + "color"));
        }

        public CellLook Of(int s) { return s >= 0 && s < xfs.Count ? xfs[s] : xfs.Count > 0 ? xfs[0] : plain; }
    }

    // =====================================================================================================
    // 数値セルの表示文字（隔離 Excel の .Text が無いときの簡易書式）
    // =====================================================================================================
    public static class NumberText
    {
        static readonly Regex DateToken = new Regex("yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|aaaa|aaa|ggge|gge|ge|hh|h|ss|s|AM/PM|\"[^\"]*\"|\\\\.|.", RegexOptions.IgnoreCase | RegexOptions.Singleline);

        public static string Format(string raw, string code, bool date1904)
        {
            double v; if (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out v)) return raw;
            if (string.IsNullOrEmpty(code) || code == "@" || code.StartsWith("General", StringComparison.OrdinalIgnoreCase) || code.StartsWith("G/", StringComparison.Ordinal)) return v.ToString("G10", CultureInfo.InvariantCulture);
            try
            {
                var parts = code.Split(';'); bool negative = v < 0;
                string part = parts[0]; if (negative && parts.Length > 1) { part = parts[1]; v = -v; } else if (v == 0 && parts.Length > 2) part = parts[2];
                part = Regex.Replace(part, @"\[(?!h|m|s)[^\]]*\]", ""); part = Regex.Replace(part, @"_.", ""); part = Regex.Replace(part, @"\*.", "");
                string bare = Regex.Replace(part, "\"[^\"]*\"|\\\\.", "");
                if (Regex.IsMatch(bare, "[ymdhsge]", RegexOptions.IgnoreCase) && !Regex.IsMatch(bare, "[#0]")) return Date(v, part, date1904);
                return v.ToString(part.Replace("?", "#").Replace("¥", "\\¥"), CultureInfo.InvariantCulture);
            }
            catch (FormatException) { return v.ToString("G10", CultureInfo.InvariantCulture); }
            catch (ArgumentException) { return v.ToString("G10", CultureInfo.InvariantCulture); }
        }

        static string Date(double v, string code, bool date1904)
        {
            var d = DateTime.FromOADate(date1904 ? v + 1462 : v); var sb = new StringBuilder(); bool time = false; var ja = CultureInfo.GetCultureInfo("ja-JP");
            bool half = code.IndexOf("AM/PM", StringComparison.OrdinalIgnoreCase) >= 0;
            var tokens = DateToken.Matches(code.Replace("[", "").Replace("]", "")).Cast<Match>().Select(m => m.Value).ToList();
            for (int i = 0; i < tokens.Count; i++)
            {
                string t = tokens[i], k = t.ToLowerInvariant();
                if (t[0] == '"') { sb.Append(t.Trim('"')); continue; }
                if (t[0] == '\\') { sb.Append(t.Substring(1)); continue; }
                bool minute = (k == "m" || k == "mm") && (time || tokens.Skip(i + 1).FirstOrDefault(x => char.IsLetter(x[0])) != null && tokens.Skip(i + 1).First(x => char.IsLetter(x[0])).ToLowerInvariant().StartsWith("s"));
                if (char.IsLetter(t[0])) time = k[0] == 'h';
                if (minute) sb.Append(d.ToString(k == "mm" ? "mm" : "%m", ja));
                else if (k == "h" || k == "hh") sb.Append(d.ToString(half ? (k == "h" ? "%h" : "hh") : (k == "h" ? "%H" : "HH"), ja));
                else if (k == "am/pm") sb.Append(d.Hour < 12 ? "AM" : "PM");
                else if (k == "m") sb.Append(d.Month); else if (k == "mm") sb.Append(d.ToString("MM", ja));
                else if (k == "mmm" || k == "mmmm") sb.Append(d.ToString(k.ToUpperInvariant(), CultureInfo.InvariantCulture));
                else if (k == "d") sb.Append(d.Day); else if (k == "aaa") sb.Append(d.ToString("ddd", ja)); else if (k == "aaaa") sb.Append(d.ToString("dddd", ja));
                else if (k == "ddd" || k == "dddd") sb.Append(d.ToString(k, CultureInfo.InvariantCulture));
                else if (k == "yyyy" || k == "yy" || k == "dd" || k == "ss") sb.Append(d.ToString(k, ja)); else if (k == "s") sb.Append(d.Second);
                else if (k.EndsWith("e") && k[0] == 'g')
                {
                    var c = new CultureInfo("ja-JP"); c.DateTimeFormat.Calendar = new JapaneseCalendar();
                    string era = d.ToString("gg", c); sb.Append(k == "ge" ? new Dictionary<string, string> { { "令和", "R" }, { "平成", "H" }, { "昭和", "S" }, { "大正", "T" }, { "明治", "M" } }[era] : k == "gge" ? era.Substring(0, 1) : era).Append(c.DateTimeFormat.Calendar.GetYear(d));
                }
                else sb.Append(t);
            }
            return sb.ToString();
        }
    }

    // =====================================================================================================
    // シートの寸法・印刷範囲・有効視覚枠
    // =====================================================================================================
    public class Box
    {
        public double W, H, Own;           // 有効視覚枠の幅・高さ、セル自身（結合範囲）の幅
        public int R1, R2, C1, C2, Span;
        public bool Merged, Closed, Multi; // Closed: 枠がセル自身に閉じる。Multi: 折返しで複数行を許す
        public bool Turned;                // 90 度回転（長さ方向が高さ）
        public double Length { get { return Turned ? H : W; } }
        public double Depth { get { return Turned ? W : H; } }
    }

    public class ShapeFrame
    {
        public XElement Element; public string Part, Name, Kind; public double X, Y, W, H; public int R1, C1, R2, C2;
        public bool Rigid;   // 大きさが pt で決まっていて、印刷で行や列と一緒に伸び縮みしない
    }

    public class SheetLayout
    {
        class Band { public int R1, R2; public double Slack; }

        public readonly Book Book; public readonly SheetInfo Info; public readonly Looks Looks;
        public int Rows, Cols, LimitCol = 1, LimitRow = 1, Pages;
        public double[] RowPt, ColPt, X, Y;      // 1 始まり。X[c]・Y[r] は左端・上端
        public List<Rect> Areas = new List<Rect>();
        public string AreaRef;
        public double LimitX, Scale = 100, PaperW = 595.3, PaperH = 841.9, Left, Right, Top, Bottom, Tight = 1;
        public int Paper = 9, FitW = 1, FitH = 1; public bool FitPage, Landscape, FixedRows;
        public List<ShapeFrame> Shapes = new List<ShapeFrame>();
        public Dictionary<string, string> Texts = new Dictionary<string, string>();
        public Dictionary<int, double> Extra = new Dictionary<int, double>();      // 広げた行と増分
        public HashSet<int> ExplicitRows = new HashSet<int>();                     // 利用者が高さを指定した行
        readonly Dictionary<long, int> mergeAt = new Dictionary<long, int>();
        readonly List<int> wideMerges = new List<int>();
        readonly Dictionary<int, int> rowStyle = new Dictionary<int, int>();
        readonly List<int[]> colStyle = new List<int[]>();
        readonly HashSet<int> sizedRows = new HashSet<int>();
        readonly List<Band> bands = new List<Band>();
        double rowPrint = 1.02;
        // 印刷すると、行と列は標準フォントに応じて画面の寸法から数 % 伸び縮みする（文字は縮まない）。その比の控えめな値。
        public double RowRatio = 1, ColRatio = 1;

        static double Num(XElement e, string name, double fallback) { double v; return double.TryParse(Util.Attr(e, name), NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v : fallback; }
        static bool Flag(XElement e, string name) { string v = Util.Attr(e, name); return v == "1" || v == "true"; }

        static object Get(Dictionary<string, object> d, string key) { object v; return d != null && d.TryGetValue(key, out v) ? v : null; }
        static double Get(Dictionary<string, object> d, string key, double fallback) { object v = Get(d, key); return v == null ? fallback : Convert.ToDouble(v, CultureInfo.InvariantCulture); }

        // 用紙番号 → 縦置きの幅・高さ（mm）
        static double[] PaperMm(int n)
        {
            switch (n)
            {
                case 1: case 2: return new[] { 215.9, 279.4 }; case 3: return new[] { 279.4, 431.8 }; case 5: return new[] { 215.9, 355.6 }; case 7: return new[] { 184.2, 266.7 };
                case 8: return new[] { 297.0, 420 }; case 11: return new[] { 148.0, 210 }; case 12: return new[] { 257.0, 364 }; case 13: return new[] { 182.0, 257 };
                case 43: return new[] { 100.0, 148 }; case 66: return new[] { 420.0, 594 }; case 70: return new[] { 105.0, 148 }; case 88: return new[] { 128.0, 182 };
                default: return new[] { 210.0, 297 };
            }
        }

        public SheetLayout(Book b, SheetInfo s, Looks looks, Dictionary<string, object> geometry)
        {
            Book = b; Info = s; Looks = looks;
            var ws = s.Doc.Root; var fmt = ws.Element(NS.S + "sheetFormatPr");
            for (int i = 0; i < s.Merges.Count; i++)
            {
                var m = s.Merges[i];
                if ((long)(m.R2 - m.R1 + 1) * (m.C2 - m.C1 + 1) > 20000) { wideMerges.Add(i); continue; }
                for (int r = m.R1; r <= m.R2; r++) for (int c = m.C1; c <= m.C2; c++) mergeAt[SheetInfo.Key(r, c)] = i;
            }
            var cols = ws.Element(NS.S + "cols");
            if (cols != null) foreach (var c in cols.Elements(NS.S + "col")) if (Util.Attr(c, "style") != null) colStyle.Add(new[] { int.Parse(Util.Attr(c, "min")), int.Parse(Util.Attr(c, "max")), int.Parse(Util.Attr(c, "style")) });
            var rowEls = new Dictionary<int, XElement>(); int last = 0;
            var data = ws.Element(NS.S + "sheetData");
            if (data != null) foreach (var row in data.Elements(NS.S + "row"))
                {
                    int r; if (!int.TryParse(Util.Attr(row, "r"), out r)) r = last + 1; last = r; rowEls[r] = row;
                    int st; if (Flag(row, "customFormat") && int.TryParse(Util.Attr(row, "s"), out st)) rowStyle[r] = st;
                }
            ReadPage(ws, geometry);
            foreach (var kv in s.Cells)
            {
                int r = (int)(kv.Key / 20000L), c = (int)(kv.Key % 20000L);
                if (!b.CellHasValue(kv.Value) && !looks.Of(Book.StyleIndex(kv.Value)).Inked) continue;
                Rect m; if (Merge(r, c, out m)) { LimitCol = Math.Max(LimitCol, m.C2); LimitRow = Math.Max(LimitRow, m.R2); } else { LimitCol = Math.Max(LimitCol, c); LimitRow = Math.Max(LimitRow, r); }
            }
            // 寸法。図形の右下と用紙幅まで含めて配列にする。
            Rows = Math.Min(60000, Math.Max(Math.Max(LimitRow, Areas.Count == 0 ? 1 : Areas.Max(a => a.R2)), 60) + 40);
            Cols = Math.Min(16384, Math.Max(Math.Max(LimitCol, Areas.Count == 0 ? 1 : Areas.Max(a => a.C2)), 60) + 40);
            ColPt = new double[Cols + 2]; RowPt = new double[Rows + 2]; X = new double[Cols + 2]; Y = new double[Rows + 2];
            var colGeo = Get(geometry, "cols") as Dictionary<string, object>; var rowGeo = Get(geometry, "rows") as Dictionary<string, object>;
            double mdw = MaxDigit(looks.Default);
            for (int c = 1; c <= Cols; c++) ColPt[c] = s.ColHidden(c) ? 0 : Get(colGeo, WidthKey(s, c), ColumnPt(s.ColWidth(c), mdw));
            double std = Get(geometry, "stdRow", s.DefaultRowHeight); bool zero = Flag(fmt, "zeroHeight");
            for (int r = 1; r <= Rows; r++)
            {
                XElement row; double ht = 0; bool has = rowEls.TryGetValue(r, out row), sized = has && double.TryParse(Util.Attr(row, "ht"), NumberStyles.Float, CultureInfo.InvariantCulture, out ht);
                if (sized) sizedRows.Add(r);
                RowPt[r] = s.HiddenRows.Contains(r) || (!has && zero) ? 0 : sized ? ht : Get(rowGeo, r.ToString(CultureInfo.InvariantCulture), std);
            }
            Measure();
            var normal = TextRuler.Get(looks.Default.Font, false); string family = normal.Family; bool classic = family.StartsWith("MS ", StringComparison.OrdinalIgnoreCase), meiryo = family.StartsWith("Meiryo", StringComparison.OrdinalIgnoreCase);
            // 印刷では、標準フォントの 1 行がプリンターでの高さになり、ほかの行も同じ比で伸び縮みする。画面での 1 行の高さを測れていないときは、幅を持たせて控えめに見る。
            double fontRow = Get(geometry, "fontRow", 0), ratio = normal.Line(looks.Default.Size) / Math.Max(1, fontRow > 0 ? fontRow : std) * 0.985; bool tightFont = normal.Step <= 1.05;
            RowRatio = fontRow > 0 ? Math.Max(0.88, Math.Min(1.05, ratio)) : Math.Max(tightFont ? 0.9 : 0.98, Math.Min(tightFont ? 0.96 : 1.03, ratio)); if (meiryo) ColRatio = 0.97;
            foreach (var part in s.PathsOfType("/drawing")) ReadShapes(part);
            foreach (var sh in Shapes) { LimitCol = Math.Max(LimitCol, sh.C2); LimitRow = Math.Max(LimitRow, sh.R2); }
            LimitCol = Math.Min(LimitCol, Cols); LimitRow = Math.Min(LimitRow, Rows);
            var texts = Get(geometry, "texts") as Dictionary<string, object>; if (texts != null) foreach (var kv in texts) Texts[kv.Key] = Convert.ToString(kv.Value, CultureInfo.InvariantCulture);
            rowPrint = classic ? 0.956 : meiryo ? 1.07 : 1.02;
            if (geometry == null) Scale = GuessScale();
            SetLimit(geometry); SetBands(geometry);
        }

        public static string WidthKey(SheetInfo s, int c)
        {
            foreach (var x in s.Cols) if (c >= x[0] && c <= x[1] && x[2] > 0) return x[2].ToString("R", CultureInfo.InvariantCulture);
            return "default";
        }
        static double MaxDigit(CellLook look)
        {
            var face = TextRuler.Get(look.Font, look.Bold); double max = 0; int used;
            for (int i = 0; i < 10; i++) max = Math.Max(max, TextRuler.Advance(face, "0123456789", i, out used));
            if (face.Family.StartsWith("Calibri", StringComparison.OrdinalIgnoreCase)) return Math.Max(1, Math.Floor(max * Math.Round(look.Size * 96 / 72)));
            return Math.Max(1, Math.Round(max * Math.Round(look.Size * 96 / 72), MidpointRounding.AwayFromZero));
        }
        static double ColumnPt(double width, double mdw) { return Math.Truncate((256 * width + Math.Truncate(128 / mdw)) / 256 * mdw) * 0.75; }

        void Measure()
        {
            for (int c = 1; c <= Cols; c++) X[c + 1] = X[c] + ColPt[c];
            for (int r = 1; r <= Rows; r++) { double add; Extra.TryGetValue(r, out add); Y[r + 1] = Y[r] + RowPt[r] + add; }
        }

        void ReadPage(XElement ws, Dictionary<string, object> geometry)
        {
            var setup = ws.Element(NS.S + "pageSetup"); var margins = ws.Element(NS.S + "pageMargins"); var pr = ws.Element(NS.S + "sheetPr");
            FitPage = Flag(pr == null ? null : pr.Element(NS.S + "pageSetUpPr"), "fitToPage");
            FitW = (int)Num(setup, "fitToWidth", 1); FitH = (int)Num(setup, "fitToHeight", 1);
            Landscape = Util.Attr(setup, "orientation") == "landscape"; Paper = (int)Get(geometry, "paper", Num(setup, "paperSize", 9));
            Scale = Get(geometry, "scale", FitPage ? 100 : Num(setup, "scale", 100)); Pages = (int)Get(geometry, "pages", 0);
            var mm = PaperMm(Paper); PaperW = mm[Landscape ? 1 : 0] * 72 / 25.4; PaperH = mm[Landscape ? 0 : 1] * 72 / 25.4;
            Left = Num(margins, "left", 0.7) * 72; Right = Num(margins, "right", 0.7) * 72; Top = Num(margins, "top", 0.75) * 72; Bottom = Num(margins, "bottom", 0.75) * 72;
            var names = Book.Wb.Root.Element(NS.S + "definedNames"); if (names == null) return;
            foreach (var n in names.Elements(NS.S + "definedName"))
            {
                int local; if (Util.Attr(n, "name") != "_xlnm.Print_Area" || !int.TryParse(Util.Attr(n, "localSheetId"), out local) || local != Info.Index) continue;
                AreaRef = n.Value;
                foreach (var tok in Formula.Tokenize(n.Value)) if (tok.Kind == "ref") foreach (var r in Formula.Resolve(Book, Info, tok, 0, 0, 0)) if (r.Item1 == Info.Name) Areas.Add(r.Item2);
            }
        }

        double Wide(int c1, int c2) { return X[Math.Min(c2, Cols) + 1] - X[Math.Min(c1, Cols + 1)]; }
        public double High(int r1, int r2) { return Y[Math.Min(r2, Rows) + 1] - Y[Math.Min(r1, Rows + 1)]; }

        public bool Merge(int r, int c, out Rect rect)
        {
            int i; if (mergeAt.TryGetValue(SheetInfo.Key(r, c), out i)) { rect = Info.Merges[i]; return true; }
            foreach (int w in wideMerges) if (Info.Merges[w].Contains(r, c)) { rect = Info.Merges[w]; return true; }
            rect = new Rect(); return false;
        }

        public CellLook LookAt(int r, int c)
        {
            var cell = Info.Cell(r, c); if (cell != null) return Looks.Of(Book.StyleIndex(cell));
            int s; if (rowStyle.TryGetValue(r, out s)) return Looks.Of(s);
            foreach (var x in colStyle) if (c >= x[0] && c <= x[1]) return Looks.Of(x[2]);
            return Looks.Of(0);
        }

        double GuessScale()
        {
            Rect a = Areas.Count > 0 ? Areas[0] : new Rect(1, 1, LimitRow, LimitCol); double s = 100;
            if (!FitPage)
            {
                // Excel で測れないときの列幅は数 % 広めに出る。1 ページ幅をわずかに超える帳票は、幅 1 ページに収まる倍率で近似する。
                double over = Wide(a.C1, a.C2) * Scale / 100 / (PaperW - Left - Right); return over > 1 && over <= 1.12 ? Math.Floor(Scale / over) : Scale;
            }
            if (FitW > 0) s = Math.Min(s, FitW * (PaperW - Left - Right) / Math.Max(1, Wide(a.C1, a.C2) * 1.034) * 100);
            if (FitH > 0) s = Math.Min(s, FitH * (PaperH - Top - Bottom) / Math.Max(1, High(a.R1, a.R2) * rowPrint) * 100);
            return Math.Max(10, Math.Floor(s));
        }

        // 印刷範囲が無いときに文字を伸ばしてよい右端：既に印刷される範囲、または同じページの余白まで。
        void SetLimit(Dictionary<string, object> geometry)
        {
            LimitX = X[LimitCol + 1];
            if (Areas.Count > 0) return;
            foreach (var kv in Info.Cells)
            {
                string t = Book.CellText(kv.Value); if (string.IsNullOrEmpty(t)) continue;
                int r = (int)(kv.Key / 20000L), c = (int)(kv.Key % 20000L); var look = Looks.Of(Book.StyleIndex(kv.Value)); Rect m;
                if (look.Wrap || c > Cols || (look.H != null && look.H != "left" && look.H != "general") || Merge(r, c, out m)) continue;
                int right = c; while (right < Cols && !Book.CellHasValue(Info.Cell(r, right + 1))) right++;
                var g = new Glyphs(false); g.Add(t.Replace("\n", ""), TextRuler.Get(look.Font, look.Bold), null, 1);
                LimitX = Math.Max(LimitX, Math.Min(X[right + 1], X[c] + 2 + g.Total * look.Size));
            }
            if (FitPage || Flag(Info.Doc.Root.Element(NS.S + "printOptions"), "horizontalCentered")) return;
            double page = (PaperW - Left - Right) / (Scale / 100) / 1.034; int first = 1;
            // Excel は 1 ページのシートでも用紙右端の次の列を改ページとして返すことがある。
            var breaks = Get(geometry, "colBreaks") as object[];
            if (Get(geometry, "pages", 0) == 1)
            {
                double edge = X[1] + page * 0.98;
                if (breaks != null && breaks.Length > 0) edge = Math.Min(edge, X[Math.Min(Cols, Convert.ToInt32(breaks[0], CultureInfo.InvariantCulture))]);
                LimitX = Math.Max(X[LimitCol + 1], edge);
                return;
            }
            if (breaks != null && breaks.Length > 0) first = Math.Min(Cols, Convert.ToInt32(breaks[breaks.Length - 1], CultureInfo.InvariantCulture));
            else if (LimitX - X[1] > page) return;
            LimitX = Math.Max(LimitX, X[first] + page * 0.98);
        }

        // 各ページの行範囲と、行を広げてもページが増えない余り。
        void SetBands(Dictionary<string, object> geometry)
        {
            double page = (PaperH - Top - Bottom) / (Scale / 100); var starts = new List<int>();
            var given = Get(geometry, "rowBreaks") as object[]; if (given != null) foreach (var o in given) starts.Add(Convert.ToInt32(o, CultureInfo.InvariantCulture));
            double titles = 0; var names = Book.Wb.Root.Element(NS.S + "definedNames");
            if (names != null) foreach (var n in names.Elements(NS.S + "definedName")) if (Util.Attr(n, "name") == "_xlnm.Print_Titles" && Util.Attr(n, "localSheetId") == Info.Index.ToString(CultureInfo.InvariantCulture))
                        foreach (Match m in Regex.Matches(n.Value, @"\$(\d+):\$(\d+)")) titles = High(int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture), Math.Min(Rows, int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture))) * rowPrint;
            foreach (var a in Areas.Count > 0 ? Areas : new List<Rect> { new Rect(1, 1, LimitRow, LimitCol) })
            {
                int r1 = a.R1, end = Math.Min(a.R2, Rows); double used = 0;
                for (int r = a.R1; r <= end; r++)
                {
                    double h = RowPt[r] * rowPrint; bool cut = given != null ? starts.Contains(r) : used + h > page && r > r1;
                    if (cut && r > r1) { bands.Add(new Band { R1 = r1, R2 = r - 1, Slack = page - used - 2 }); r1 = r; used = titles; }
                    used += h;
                }
                bands.Add(new Band { R1 = r1, R2 = end, Slack = page - used - 2 });
            }
        }

        // 初回翻訳では原本の行高を変えず、同じ行の複数の見出しには最大の増分だけを予約する。
        readonly Dictionary<int, double> reserved = new Dictionary<int, double>();
        public bool ReserveLines(int row, double add)
        {
            double prior; reserved.TryGetValue(row, out prior);
            add = Math.Ceiling(add * 2) / 2;
            if (add <= prior) return !FixedRows && !ExplicitRows.Contains(row);
            if (RowPt[row] + add > 400 || !CanGrow(row, add - prior)) return false;
            bands.First(x => row >= x.R1 && row <= x.R2).Slack -= (add - prior) * rowPrint;
            reserved[row] = add;
            return true;
        }

        bool CanGrow(int row, double add)
        {
            if (FixedRows || ExplicitRows.Contains(row)) return false;
            double now; Extra.TryGetValue(row, out now);
            var band = bands.FirstOrDefault(x => row >= x.R1 && row <= x.R2);
            return band != null && band.Slack >= Math.Ceiling(add * 2) / 2 * rowPrint && RowPt[row] + now + add <= 400;
        }

        public bool Grow(int row, double add)
        {
            if (FixedRows || ExplicitRows.Contains(row)) return false;
            add = Math.Ceiling(add * 2) / 2.0; if (add <= 0) return true;
            double now; Extra.TryGetValue(row, out now);
            var band = bands.FirstOrDefault(x => row >= x.R1 && row <= x.R2);
            if (!CanGrow(row, add)) return false;
            band.Slack -= add * rowPrint; Extra[row] = now + add; Measure(); return true;
        }

        public void SetRow(int row, double height)
        {
            if (row < 1 || row > Rows) return;
            Extra[row] = Math.Max(1, Math.Min(409, height)) - RowPt[row]; ExplicitRows.Add(row); Measure();
        }

        public bool HasOwnHeight(int row) { return sizedRows.Contains(row); }

        // 隣の空きセルへ文字を伸ばせるか。値・結合・縦罫線・印刷範囲の端で止まる。
        bool Open(int r, int from, int to, bool continuous)
        {
            int a = Math.Min(from, to), b = Math.Max(from, to); Rect m;
            if (to < 1 || to > Cols || Book.CellHasValue(Info.Cell(r, to)) || Merge(r, to, out m)) return false;
            if (LookAt(r, a).Edge[1] != null || LookAt(r, b).Edge[3] != null) return false;
            return !continuous || LookAt(r, to).H == "centerContinuous";
        }

        public Box BoxOf(int r, int c, CellLook look)
        {
            Rect m; var box = new Box { R1 = r, R2 = r, C1 = c, C2 = c, Merged = Merge(r, c, out m) };
            if (box.Merged) { box.R1 = m.R1; box.R2 = Math.Min(m.R2, Rows); box.C1 = m.C1; box.C2 = Math.Min(m.C2, Cols); }
            box.W = box.Own = Wide(box.C1, box.C2); box.H = High(box.R1, box.R2);
            box.Turned = look.Rotation == 90 || look.Rotation == 180 || look.Rotation == 255;
            string h = look.H ?? "general";
            box.Closed = box.Merged || look.Wrap || look.Shrink || look.Rotation != 0 || h == "justify" || h == "distributed" || h == "fill";
            if (!box.Closed)
            {
                int low = 1, high = Cols; double edge = LimitX;
                foreach (var a in Areas) if (a.Contains(r, c)) { low = a.C1; high = Math.Min(a.C2, Cols); edge = X[high + 1]; break; }
                int right = c, left = c; bool run = h == "centerContinuous";
                if (h != "right") while (right < high && X[right + 1] < edge - 0.5 && Open(r, right, right + 1, run)) right++;
                if (h == "right" || h == "center") while (left > low && Open(r, left, left - 1, false)) left--;
                double from = X[left], to = Math.Max(X[c + 1], Math.Min(X[right + 1], edge));
                if (h == "center") { double half = Math.Min(X[c] - from, to - X[c + 1]); from = X[c] - half; to = X[c + 1] + half; }
                box.W = to - from;
                while (box.C1 > 1 && X[box.C1] > from + 0.5) box.C1--;
                while (box.C2 < Cols && X[box.C2 + 1] < to - 0.5) box.C2++;
                if (box.C1 == c && box.C2 == c) box.Closed = true;
            }
            box.Span = box.C2 - box.C1 + 1;
            return box;
        }

        // ---- 図形
        public void RefreshShapeAnchors()
        {
            if (Extra.Count == 0 || Shapes.Count == 0) return;
            // Re-read the anchors against the final row boundaries before fitting and previewing.
            Shapes.Clear();
            foreach (var part in Info.PathsOfType("/drawing")) ReadShapes(part);
        }

        void ReadShapes(string part)
        {
            var doc = Book.Part(part); if (doc == null) return;
            foreach (var node in doc.Root.Elements())
            {
                var anchors = node.Name == NS.MC + "AlternateContent" ? (node.Element(NS.MC + "Choice") ?? node).Elements() : new[] { node };
                foreach (var a in anchors)
                {
                    double[] p = Corner(a.Element(NS.XDR + "from")), q = Corner(a.Element(NS.XDR + "to")); var ext = a.Element(NS.XDR + "ext"); var pos = a.Element(NS.XDR + "pos");
                    if (p == null && pos != null) p = new[] { Num(pos, "x", 0) / 12700, Num(pos, "y", 0) / 12700 };
                    if (p == null) continue;
                    bool rigid = q == null; int first = Shapes.Count; if (rigid) q = new[] { p[0] + Num(ext, "cx", 0) / 12700, p[1] + Num(ext, "cy", 0) / 12700 };
                    foreach (var child in a.Elements()) Walk(part, child, p[0], p[1], Math.Max(0, q[0] - p[0]), Math.Max(0, q[1] - p[1]));
                    foreach (var shape in Shapes.Skip(first)) shape.Rigid = rigid;
                }
            }
        }

        double[] Corner(XElement e)
        {
            if (e == null) return null;
            int c = Math.Min(Cols, int.Parse(e.Element(NS.XDR + "col").Value, CultureInfo.InvariantCulture) + 1), r = Math.Min(Rows, int.Parse(e.Element(NS.XDR + "row").Value, CultureInfo.InvariantCulture) + 1);
            double dx = double.Parse(e.Element(NS.XDR + "colOff").Value, CultureInfo.InvariantCulture) / 12700, dy = double.Parse(e.Element(NS.XDR + "rowOff").Value, CultureInfo.InvariantCulture) / 12700;
            return new[] { X[c] + Math.Max(0, Math.Min(dx, ColPt[c])), Y[r] + Math.Max(0, Math.Min(dy, RowPt[r])) };
        }

        void Walk(string part, XElement e, double x, double y, double w, double h)
        {
            if (e.Name == NS.MC + "AlternateContent") { var ch = e.Element(NS.MC + "Choice"); if (ch != null) foreach (var k in ch.Elements()) Walk(part, k, x, y, w, h); return; }
            if (e.Name == NS.XDR + "grpSp")
            {
                var g = e.Element(NS.XDR + "grpSpPr"); var xf = g == null ? null : g.Element(NS.A + "xfrm"); if (xf == null) return;
                var co = xf.Element(NS.A + "chOff"); var ce = xf.Element(NS.A + "chExt"); double cw = Math.Max(1, Num(ce, "cx", 1)), chh = Math.Max(1, Num(ce, "cy", 1));
                foreach (var k in e.Elements())
                {
                    var body = k.Element(NS.XDR + "spPr") ?? k.Element(NS.XDR + "grpSpPr"); var kx = body == null ? null : body.Element(NS.A + "xfrm"); if (kx == null) continue;
                    var off = kx.Element(NS.A + "off"); var ex = kx.Element(NS.A + "ext"); if (off == null || ex == null) continue;
                    Walk(part, k, x + (Num(off, "x", 0) - Num(co, "x", 0)) / cw * w, y + (Num(off, "y", 0) - Num(co, "y", 0)) / chh * h, Num(ex, "cx", 0) / cw * w, Num(ex, "cy", 0) / chh * h);
                }
                return;
            }
            string kind = e.Name == NS.XDR + "sp" ? "shape" : e.Name == NS.XDR + "cxnSp" ? "line" : e.Name == NS.XDR + "pic" ? "picture" : e.Name == NS.XDR + "graphicFrame" ? "chart" : null;
            if (kind == null) return;
            var nv = e.Descendants(NS.XDR + "cNvPr").FirstOrDefault(); if (Flag(nv, "hidden")) return;
            var s = new ShapeFrame { Element = e, Part = part, Kind = kind, Name = Util.Attr(nv, "name") ?? "", X = x, Y = y, W = w, H = h };
            s.C1 = At(X, Cols, x); s.C2 = Math.Max(s.C1, At(X, Cols, x + w - 0.5)); s.R1 = At(Y, Rows, y); s.R2 = Math.Max(s.R1, At(Y, Rows, y + h - 0.5));
            Shapes.Add(s);
        }

        static int At(double[] edges, int count, double v)
        {
            int i = Array.BinarySearch(edges, 1, count, v); if (i < 0) i = ~i - 1;
            while (i < count && edges[i + 1] <= v) i++;
            return Math.Max(1, Math.Min(count, i));
        }
    }

    // =====================================================================================================
    // 収め込み（元サイズ → 折返し → 段階縮小 → 行高 → 下限）
    // =====================================================================================================
    public class ItemFit
    {
        public Item Item; public Box Box; public ShapeFrame Shape;
        public double Orig, Size, Effective, Width, Height;
        public bool Wrap, Shrink, Overflow, Adjusted, Turned, Fixed, Grown, Inset;
        public int Lines = 1, Budget, MaxChars;
        public string Text;
    }

    public class LayoutPlan
    {
        const double Pad = 4, Safety = 1.03, IndentPt = 6.75;
        public readonly Dictionary<string, SheetLayout> Sheets = new Dictionary<string, SheetLayout>();
        public readonly Dictionary<string, ItemFit> Fits = new Dictionary<string, ItemFit>();
        readonly Dictionary<string, double> pageScale = new Dictionary<string, double>();
        readonly Book book; readonly bool english; readonly double minimum;

        static string S(Dictionary<string, object> d, string k) { object v; return d != null && d.TryGetValue(k, out v) && v != null ? Convert.ToString(v, CultureInfo.InvariantCulture) : null; }
        static bool? B(Dictionary<string, object> d, string k) { object v; return d != null && d.TryGetValue(k, out v) && v is bool ? (bool?)(bool)v : null; }
        static double? D(Dictionary<string, object> d, string k) { object v; return d != null && d.TryGetValue(k, out v) && v != null ? (double?)Convert.ToDouble(v, CultureInfo.InvariantCulture) : null; }
        static Dictionary<string, object> Map(Dictionary<string, object> d, string k) { object v; return d != null && d.TryGetValue(k, out v) ? v as Dictionary<string, object> : null; }

        // asks が null のときは原文の寸法と文字数の目安だけを出す。
        public LayoutPlan(Book b, Discovery disc, Dictionary<string, Dictionary<string, object>> asks, Dictionary<string, object> req)
        {
            book = b; english = (S(req, "direction") ?? "ja_to_en") != "en_to_ja"; minimum = D(req, "minFontPt") ?? 6.5;
            var looks = new Looks(b); var geometry = Map(req, "geometry"); var tight = Map(req, "tight"); var scales = Map(req, "pageScale");
            object raw; var still = new HashSet<string>(req.TryGetValue("fixedRows", out raw) && raw is object[] ? ((object[])raw).Select(x => Convert.ToString(x)) : new string[0]);
            bool drop;
            foreach (var s in b.Sheets.Where(x => x.IsWorksheet && x.State == "visible"))
            {
                var sl = new SheetLayout(b, s, looks, Map(geometry, s.Name)); sl.FixedRows = still.Contains(s.Name); sl.Tight = D(tight, s.Name) ?? 1;
                double? sc = D(scales, s.Name); if (sc.HasValue && !sl.FitPage) { sl.Scale = sc.Value; pageScale[s.Name] = sc.Value; }
                Sheets[s.Name] = sl;
            }
            foreach (var group in disc.Items.Where(i => i.Kind == "cell").GroupBy(i => i.Sheet))
            {
                SheetLayout sl; if (!Sheets.TryGetValue(group.Key, out sl)) continue;
                var list = group.OrderBy(i => i.Row).ThenBy(i => i.Col).ToList();
                if (asks != null) foreach (var it in list) { Dictionary<string, object> ask; double? h; if (asks.TryGetValue(it.LocalId, out ask) && (h = D(ask, "rowHeightPt")).HasValue) sl.SetRow(it.Row, h.Value); }
                foreach (var it in list)
                {
                    Dictionary<string, object> ask = null; if (asks != null && !asks.TryGetValue(it.LocalId, out ask)) continue;
                    Fits[it.LocalId] = Cell(sl, it, Rich.Map(it.Plan, S(ask, "text") ?? it.Text, out drop), ask);
                }
                if (asks == null || sl.Extra.Count == 0) continue;
                // 後の項目が広げた行では、先に小さくした文字を大きく戻せることがある。
                bool still0 = sl.FixedRows; sl.FixedRows = true;
                foreach (var it in list)
                {
                    ItemFit f; if (!Fits.TryGetValue(it.LocalId, out f) || f.Grown || f.Fixed || (f.Size >= f.Orig && !f.Overflow)) continue;
                    if (sl.Extra.Keys.Any(r => r >= f.Box.R1 && r <= f.Box.R2)) Fits[it.LocalId] = Cell(sl, it, Rich.Map(it.Plan, S(asks[it.LocalId], "text") ?? it.Text, out drop), asks[it.LocalId]);
                }
                sl.FixedRows = still0;
                sl.RefreshShapeAnchors();
            }
            foreach (var group in disc.Items.Where(i => i.Kind == "shape").GroupBy(i => i.Para.Parent.Parent))
            {
                SheetLayout sl; if (!Sheets.TryGetValue(group.First().Sheet, out sl)) continue;
                var frame = sl.Shapes.FirstOrDefault(x => object.ReferenceEquals(x.Element, group.Key)); if (frame == null) continue;
                Shape(sl, frame, group.ToList(), asks);
            }
        }

        static Glyphs CellGlyphs(IEnumerable<Run> runs, CellLook look)
        {
            var g = new Glyphs(false);
            foreach (var r in runs)
            {
                string font = look.Font; bool bold = look.Bold; double rel = 1;
                if (r.Props != null)
                {
                    font = Util.Attr(r.Props.Element(NS.S + "rFont"), "val") ?? font; var b = r.Props.Element(NS.S + "b"); bold = b != null && Util.Attr(b, "val") != "0" && Util.Attr(b, "val") != "false";
                    double sz; if (double.TryParse(Util.Attr(r.Props.Element(NS.S + "sz"), "val"), NumberStyles.Float, CultureInfo.InvariantCulture, out sz) && sz > 0) rel = sz / look.Size;
                }
                g.Add(r.Text, TextRuler.Get(font, bold), null, rel);
            }
            return g;
        }

        static double Half(double v) { return Math.Floor(v * 2 + 1e-6) / 2.0; }

        static int VisualWidth(string text)
        {
            return Rich.StripTags(text).Sum(c => c == '\n' || c == '\r' ? 0 :
                c < 0x250 || (c >= 0xff61 && c <= 0xff9f) || (c >= 0x2010 && c <= 0x2027) || c == 0x25aa || char.IsSurrogate(c) ? 1 : 2);
        }

        // Excel の PDF では小さい文字でも行送りとセル上下の余白が必要。実際に書く pt で判定する。
        static double WrappedHeight(int lines, double size, double line, double ratio)
        {
            return Math.Ceiling(Math.Max(lines * size * 1.48, lines * line / ratio) + 5);
        }

        ItemFit Cell(SheetLayout sl, Item it, List<Run> runs, Dictionary<string, object> ask)
        {
            var look = sl.Looks.Of(Book.StyleIndex(it.Cell)); var box = sl.BoxOf(it.Row, it.Col, look); var g = CellGlyphs(runs, look); var face = TextRuler.Get(look.Font, look.Bold);
            var f = new ItemFit { Item = it, Box = box, Orig = look.Size, Size = look.Size, Wrap = look.Wrap, Shrink = look.Shrink && !look.Wrap, Width = box.W, Height = box.H, Text = g.Text };
            bool stacked = look.Rotation == 255; if (stacked && english && ask != null) { f.Turned = true; stacked = false; }
            double scale = sl.Scale / 100, floor = Math.Min(look.Size, Math.Ceiling(minimum / scale * 2 - 1e-6) / 2.0);
            double? askSize = D(ask, "fontSizePt"); bool? askWrap = B(ask, "wrap"), askShrink = B(ask, "shrinkToFit");
            double top = askSize ?? look.Size, low = askSize ?? floor; f.Fixed = askSize.HasValue;
            // シート単位の余裕（tight）は、隣へはみ出す文字だけに掛ける。項目の tight は画像チェックで指摘された分。
            double slim = (box.Closed ? 1 : sl.Tight) * (D(ask, "tight") ?? 1);
            double rows = sl.RowRatio, cols = sl.ColRatio;
            double indent = look.Indent * IndentPt, line = Math.Max(1, (box.Length * (box.Turned ? Math.Min(1, rows) : cols) - Pad - indent) * slim) / Safety, own = box.Turned ? line : Math.Max(1, (box.Own * cols - Pad - indent) * slim) / Safety;
            // 自動の折返しは、枠がセル自身に閉じていて 2 行入るとき（または元から折返し・改行ありのとき）だけ。
            bool closed = box.Closed || box.Own >= box.W * 0.6;
            Func<double> depth = () => box.Turned ? box.W * cols : sl.High(box.R1, box.R2) * rows;
            box.Multi = !stacked && closed && (look.Wrap || depth() + 1 >= 2 * face.Line(Math.Max(low, top * 0.85)));
            bool body = it.Role == "body" && closed && !box.Turned && !stacked;
            int labelWidth = !box.Multi && it.Role == "table_label" && closed && !box.Turned && !stacked ? VisualWidth(it.Text) : 0;
            bool longLabel = labelWidth >= 10;
            bool may = askWrap ?? (box.Multi || body || longLabel), wrap = askWrap ?? look.Wrap;
            double average = english ? face.Latin : 1.0;
            int fit = box.Multi ? Math.Max(1, (int)Math.Floor((depth() + 1) / face.Line(look.Size))) : 1;
            f.Budget = Math.Max(1, (int)Math.Floor((fit > 1 ? own * fit * 0.92 : line) / (average * look.Size)));
            // 長い見出しは、同じページの余白で実現できる行数まで初回の文字数を広げる。
            if (longLabel && ask == null && f.Budget < labelWidth)
            {
                int limit = Math.Max((int)Math.Ceiling(labelWidth * 1.05), 2 * f.Budget);
                for (int count = Math.Min(3, (limit + f.Budget - 1) / f.Budget); count >= 2; count--)
                {
                    if (!sl.ReserveLines(box.R2, WrappedHeight(count, look.Size, face.Line(look.Size), rows) - sl.High(box.R1, box.R2))) continue;
                    f.Budget = Math.Min(limit, f.Budget * count);
                    break;
                }
            }
            if (ask == null) { f.Effective = look.Size * scale; return f; }

            Func<double> available = () => box.Turned ? depth() + 1 : sl.High(box.R1, box.R2);
            double single = stacked ? g.Text.Length * 1.15 : g.Total;
            int maxLines = 3;
            Func<double, double> need = s =>
            {
                bool cut; int n = g.Lines(s, own, out cut);
                // 縮小して 1 行になった場合も、下の 1 行用の予算判定に通す。
                if (cut || (longLabel && !askWrap.HasValue && (n < 2 || n > maxLines))) return double.MaxValue;
                return n <= 1 ? 0 : box.Turned ? n * g.Line(s) : WrappedHeight(n, s, g.Line(s), rows);
            };
            Func<double, double, bool> shrink = (from, to) => { for (double s = from; s >= to - 0.01; s -= 0.5) if (need(s) <= available()) { f.Size = s; return true; } return false; };
            Func<double, double, bool> grow = (from, to) =>
            {
                if (box.Turned) return false;
                for (double s = from; s >= to - 0.01; s -= 0.5) { double n = need(s); if (n < double.MaxValue && sl.Grow(box.R2, n - available())) { f.Size = s; f.Grown = true; return true; } }
                return false;
            };
            bool fallback = false;
            if (!wrap && single * top <= line) f.Size = top;
            else if (wrap && need(top) <= available()) f.Size = top;
            else
            {
                double one = Half(line / single), mid = Math.Max(low, Half(top * 0.8)); bool done = false;
                if (!wrap && one >= Math.Max(low, top * 0.9)) { f.Size = Math.Min(top, one); done = true; }
                if (!done && may)
                {
                    wrap = true;
                    // 見出しは軽い縮小で 2 行になるなら、3 行へ広げる前に試す。
                    if (longLabel && !askWrap.HasValue)
                    {
                        maxLines = 2;
                        done = grow(top, mid);
                        maxLines = 3;
                    }
                    done = done || (box.Multi || askWrap == true || look.Wrap) && shrink(top, mid) || grow(top, mid) || shrink(mid, low) || grow(low, low);
                    if (!done)
                    {
                        // 高さを確保できないときは 1 行に戻し、幅も足りなければ短縮対象にする。
                        wrap = false;
                        fallback = longLabel && !askWrap.HasValue && !askSize.HasValue && g.Text.Length > f.Budget;
                        if (one >= low) { f.Size = Math.Min(top, one); done = true; }
                    }
                }
                else if (!done && one >= low) { f.Size = Math.Min(top, one); done = true; }
                if (!done) { f.Size = low; f.Overflow = true; }
            }
            // 行高を確保できず 1 行へ戻したときは、初回の複数行予算を引き継がない。
            if (fallback) f.Overflow = true;
            f.Wrap = wrap;
            f.Shrink = !wrap && (askShrink ?? (!f.Overflow && box.Closed && (look.Shrink || f.Size < look.Size)));
            bool broken; f.Lines = wrap ? g.Lines(f.Size, own, out broken) : 1;
            if (askSize.HasValue && !f.Shrink) f.Overflow = wrap ? need(f.Size) > available() : single * f.Size > line;
            f.Effective = f.Size * scale * (f.Shrink ? Math.Min(1, line / Math.Max(0.01, single * f.Size)) : 1);
            if (!box.Turned) f.Height = sl.High(box.R1, box.R2);
            if (f.Overflow)
            {
                f.MaxChars = Math.Max(3, (int)Math.Floor(line * 0.97 / (g.Average * f.Size)));
                if (fallback) f.MaxChars = Math.Min(f.Budget, f.MaxChars);
                if (f.MaxChars >= g.Text.Length) f.MaxChars = Math.Max(3, (int)(g.Text.Length * 0.85));
            }
            f.Adjusted = f.Size != look.Size || f.Wrap != look.Wrap || f.Shrink != (look.Shrink && !look.Wrap) || f.Grown || f.Turned || sl.ExplicitRows.Contains(it.Row);
            return f;
        }

        // ---- 図形の文字
        class Para { public Item Item; public Glyphs G; public double Size, Before, Line = 1, Margin; public bool Points; }

        static double SizeOf(XElement p) { double v; return double.TryParse(Util.Attr(p, "sz"), NumberStyles.Float, CultureInfo.InvariantCulture, out v) && v > 0 ? v / 100 : 0; }
        static double Emu(XElement e, string name, double fallback) { double v; return double.TryParse(Util.Attr(e, name), NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? v / 12700 : fallback; }

        TextRuler.Face ShapeFace(XElement props, bool east)
        {
            var e = props == null ? null : props.Element(NS.A + (east ? "ea" : "latin")); string name = Util.Attr(e, "typeface"); var colors = Sheets.Values.First().Looks.Colors;
            // テーマの無いブックでは、Excel は自分の既定のテーマで描く。
            if (string.IsNullOrEmpty(name) || name.StartsWith("+")) name = (east ? colors.East : colors.Latin) ?? (east ? "Yu Gothic" : "Aptos Narrow");
            return TextRuler.Get(name, Util.Attr(props, "b") == "1");
        }

        // 図形の文字を k 倍に縮めたときの大きさ。7pt より小さくはしない（元から小さい文字はそのまま）。
        static double Smaller(double size, double k) { return Math.Max(size * k, Math.Min(7, size)); }

        // 図形の中で文字を置ける四角（Office の図形の定義）。幅＝W×1 番目−短辺×2 番目、高さ＝H×3 番目−短辺×4 番目。表に無い図形は全体に置ける。
        static readonly Dictionary<string, double[]> TextAreas = new[]
        {
            "1 .0976 1 .0976 roundRect bracketPair wedgeRoundRectCallout flowChartAlternateProcess round2DiagRect", "1 .0488 1 0 round1Rect", "1 .0976 1 .0488 round2SameRect snipRoundRect",
            "1 .0833 1 .0833 snip1Rect", "1 .1667 1 .0833 snip2SameRect", "1 .1667 1 .1667 snip2DiagRect", "1 .2155 1 .1321 bracePair", "1 0 1 .1667 foldedCorner", "1 .2357 1 .2357 plaque",
            "1 .2929 1 .2929 octagon", "1 .25 1 .25 cube bevel frame verticalScroll horizontalScroll", "1 0 1 .375 can", "1 .25 1 0 homePlate", "1 1 1 0 chevron", "1 0 .5 0 plus wave flowChartMagneticDisk", "1 0 .75 0 doubleWave",
            ".7071 0 .7071 0 ellipse donut noSmoking teardrop smileyFace wedgeEllipseCallout flowChartConnector flowChartSummingJunction flowChartOr flowChartMagneticTape",
            ".5 0 .5 0 diamond triangle flowChartDecision flowChartCollate flowChartSort flowChartExtract flowChartMerge", ".5 0 .3333 0 rtTriangle", ".7 0 .7 0 hexagon parallelogram dodecagon", ".75 0 .85 0 trapezoid",
            ".62 0 .76 0 pentagon", ".8 0 .6 0 heptagon decagon", ".6532 0 .6516 0 cloud cloudCallout", ".55 0 .35 0 irregularSeal1", ".42 0 .44 0 irregularSeal2", ".67 0 .5 0 star6", ".69 0 .69 0 star8", ".53 0 .53 0 star12 star16 star24",
            ".38 0 .38 0 star5", ".17 0 .17 0 star4", ".67 0 .41 0 heart", ".5 0 .8333 0 ribbon ribbon2", ".5 0 .71 0 ellipseRibbon ellipseRibbon2",
            "1 .25 .5 0 rightArrow leftArrow", "1 .5 .5 0 leftRightArrow notchedRightArrow stripedRightArrow", ".5 0 1 .25 upArrow downArrow", ".5 0 1 .5 upDownArrow",
            ".64 0 1 0 rightArrowCallout leftArrowCallout", "1 0 .64 0 upArrowCallout downArrowCallout", ".48 0 1 0 leftRightArrowCallout", ".71 0 .95 0 leftBracket rightBracket", ".35 0 .95 0 leftBrace rightBrace",
            ".6 0 1 0 flowChartInputOutput flowChartPreparation flowChartManualOperation", ".75 0 1 0 flowChartPredefinedProcess", "1 0 .8 0 flowChartDocument flowChartManualInput flowChartPunchedCard flowChartOffpageConnector", "1 0 .6 0 flowChartPunchedTape",
            ".86 0 .79 0 flowChartMultidocument", ".905 0 .7071 0 flowChartTerminator", ".8535 0 .7071 0 flowChartDelay", ".875 0 .875 0 flowChartInternalStorage", ".6667 0 1 0 flowChartOnlineStorage flowChartDisplay", ".5 0 1 0 flowChartMagneticDrum"
        }.Select(x => x.Split(' ')).SelectMany(x => x.Skip(4).Select(name => new { name, area = x.Take(4).Select(v => double.Parse(v, CultureInfo.InvariantCulture)).ToArray() })).ToDictionary(x => x.name, x => x.area);

        // 形を変えるつまみの値。
        static double Knob(XElement geometry, string name, double fallback)
        {
            string f = Util.Attr(geometry.Descendants(NS.A + "gd").FirstOrDefault(x => Util.Attr(x, "name") == name), "fmla"); double v;
            return f != null && f.StartsWith("val ") && double.TryParse(f.Substring(4), NumberStyles.Float, CultureInfo.InvariantCulture, out v) ? Math.Max(0, v) : fallback;
        }

        static double[] TextArea(XElement shape, double w, double h)
        {
            var geometry = shape.Descendants(NS.A + "prstGeom").FirstOrDefault(); string name = Util.Attr(geometry, "prst"); double[] a; if (name == null || !TextAreas.TryGetValue(name, out a)) return new[] { w, h };
            double side = Math.Min(w, h), cutW = a[1], cutH = a[3], partW = a[0], partH = a[2];
            if (name == "roundRect" || name == "bracketPair" || name == "wedgeRoundRectCallout") cutW = cutH = Math.Min(50000, Knob(geometry, name == "wedgeRoundRectCallout" ? "adj3" : "adj", 16667)) / 100000 * 0.5858;
            else if (name.EndsWith("Arrow"))
            {
                // 軸の太さと矢じりの長さ。
                double shaft = Math.Min(100000, Knob(geometry, "adj1", 50000)) / 50000, head = shaft * Knob(geometry, "adj2", 50000) / 50000; cutW *= head; cutH *= head; if (partH < 1) partH *= shaft; else partW *= shaft;
            }
            return new[] { w * partW - side * cutW, h * partH - side * cutH };
        }

        void Shape(SheetLayout sl, ShapeFrame frame, List<Item> items, Dictionary<string, Dictionary<string, object>> asks)
        {
            var tx = frame.Element.Element(NS.XDR + "txBody"); var body = tx.Element(NS.A + "bodyPr"); var source = new List<Para>(); var target = new List<Para>(); double max = 0;
            foreach (var p in tx.Elements(NS.A + "p"))
            {
                var own = Rich.DmlParagraphRuns(p); double size = own.Select(r => SizeOf(r.Props)).DefaultIfEmpty(0).Max(); if (size == 0) size = SizeOf(p.Element(NS.A + "endParaRPr")); if (size == 0) size = 11;
                max = Math.Max(max, size);
                var item = items.FirstOrDefault(i => object.ReferenceEquals(i.Para, p)); Dictionary<string, object> ask = null; if (item != null && asks != null) asks.TryGetValue(item.LocalId, out ask);
                source.Add(Read(p, item, own, size)); bool fb;
                target.Add(ask == null || S(ask, "text") == null ? source[source.Count - 1] : Read(p, item, Rich.Map(item.Plan, S(ask, "text"), out fb), size));
            }
            string vert = Util.Attr(body, "vert") ?? "horz"; bool turned = vert != "horz", nowrap = Util.Attr(body, "wrap") == "none";
            double fontScale = 1; var auto = body == null ? null : body.Element(NS.A + "normAutofit"); double fs; if (double.TryParse(Util.Attr(auto, "fontScale"), NumberStyles.Float, CultureInfo.InvariantCulture, out fs)) fontScale = fs / 100000;
            double l = Emu(body, "lIns", 7.2), r2 = Emu(body, "rIns", 7.2), t = Emu(body, "tIns", 3.6), bt = Emu(body, "bIns", 3.6), scale = sl.Scale / 100, slim = 1;
            if (asks != null) foreach (var i in items) { Dictionary<string, object> a; if (asks.TryGetValue(i.LocalId, out a)) slim = Math.Min(slim, D(a, "tight") ?? 1); }
            // 図形はセルと一緒に縮んで印刷されるが、中の文字は縮まない。
            var area = TextArea(frame.Element, frame.W * (frame.Rigid ? 1 : sl.ColRatio), frame.H * (frame.Rigid ? 1 : Math.Min(1, sl.RowRatio)));
            Func<bool, double[]> room = small =>
            {
                double w = area[0] - (small ? Math.Min(l, 3.6) + Math.Min(r2, 3.6) : l + r2), h = area[1] - (small ? Math.Min(t, 1.8) + Math.Min(bt, 1.8) : t + bt);
                return turned ? new[] { Math.Max(1, h) / Safety * slim, Math.Max(1, w) } : new[] { Math.Max(1, w) / Safety * slim, Math.Max(1, h) };
            };
            Func<List<Para>, double, double[], double[]> need = (list, k, a) =>
            {
                double high = 0, wide = 0; bool any = false;
                foreach (var p in list)
                {
                    bool cut = false; double s = Smaller(p.Size, k) * fontScale, w = Math.Max(1, a[0] - p.Margin); int n = nowrap ? p.G.Text.Count(c => c == '\n') + 1 : p.G.Lines(s, w, out cut);
                    high += p.Before + (p.Points ? n * p.Line : n * p.G.Line(s) * p.Line); if (nowrap) wide = Math.Max(wide, p.G.Widest() * s + p.Margin); any |= cut;
                }
                return new[] { any ? double.MaxValue : high, wide };
            };
            var full = room(false); var tightRoom = room(true); var was = need(source, 1, full);
            // 枠に少しでも入りきらない行は、丸ごと印刷されない。はみ出しても見せる設定（overflow）の図形だけ、原文と同じはみ出しを半行まで許す。
            bool spill = (Util.Attr(body, "vertOverflow") ?? "overflow") == "overflow";
            double half = source.Max(p => p.G.Line(p.Size * fontScale)) / 2, excess = was[0] - full[1], depth0 = full[1] + (spill && excess > 0 && excess <= half ? excess : 0);
            double width0 = Util.Attr(body, "horzOverflow") == "clip" ? full[0] : Math.Max(full[0], Math.Min(was[1], full[0] * 1.15));
            double depth1 = Math.Max(tightRoom[1], depth0), width1 = Math.Max(tightRoom[0], width0), floor = Math.Min(max, Math.Max(7, Math.Ceiling(minimum / scale * 2 - 1e-6) / 2.0)), chosen = max; bool inset = false, over = false;
            Func<double, bool, bool> ok = (s, small) => { var a = small ? new[] { width1, depth1 } : new[] { width0, depth0 }; var n = need(target, s / max, small ? new[] { Math.Max(tightRoom[0], full[0]), 0 } : full); return n[0] <= a[1] + 0.05 && n[1] <= a[0]; };
            if (asks != null && !ok(max, false))
            {
                inset = true; chosen = 0;
                for (double s = max; s >= floor - 0.01; s -= 0.5) if (ok(s, true)) { chosen = s; break; }
                if (chosen == 0) { chosen = floor; over = true; }
            }
            foreach (var p in target.Where(x => x.Item != null))
            {
                Dictionary<string, object> ask = null; if (asks != null && !asks.TryGetValue(p.Item.LocalId, out ask)) continue;
                double? askSize = D(ask, "fontSizePt"); double k = chosen / max, size = askSize ?? (k < 1 ? Smaller(p.Size, Half(p.Size * k) / p.Size) : p.Size);
                var f = new ItemFit { Item = p.Item, Shape = frame, Orig = p.Size, Size = size, Wrap = !nowrap, Overflow = over, Inset = inset, Fixed = askSize.HasValue, Width = turned ? full[1] : full[0], Height = turned ? full[0] : full[1], Text = p.G.Text };
                f.Effective = size * fontScale * scale; f.Adjusted = inset || size != p.Size;
                var face = ShapeFace(null, !english); double share = full[1] / Math.Max(1, target.Count(x => x.G.Text.Trim().Length > 0)); int lines = nowrap ? 1 : Math.Max(1, (int)Math.Floor(share / (face.Drawn * p.Size)));
                f.Budget = Math.Max(1, (int)Math.Floor(full[0] * lines * (lines > 1 ? 0.92 : 1) / ((english ? face.Latin : 1) * p.Size)));
                if (over) f.MaxChars = Math.Max(3, (int)(p.G.Text.Length * Math.Min(0.85, 0.9 * Math.Min(depth1 / Math.Max(1, Math.Min(1e6, need(target, k, tightRoom)[0])), nowrap ? width1 / Math.Max(1, need(target, k, tightRoom)[1]) : 1))));
                Fits[p.Item.LocalId] = f;
            }
        }

        Para Read(XElement p, Item item, List<Run> runs, double size)
        {
            var g = new Glyphs(true); foreach (var r in runs) { double s = SizeOf(r.Props); g.Add(r.Text, ShapeFace(r.Props, false), ShapeFace(r.Props, true), s > 0 ? s / size : 1); }
            if (g.Total == 0) g.Stand(ShapeFace(p.Element(NS.A + "endParaRPr"), false), 1);
            var o = new Para { Item = item, G = g, Size = size }; var pr = p.Element(NS.A + "pPr"); if (pr == null) return o;
            o.Margin = Math.Max(0, Emu(pr, "marL", 0));
            var sp = pr.Element(NS.A + "lnSpc"); double v;
            if (sp != null && sp.Element(NS.A + "spcPct") != null && double.TryParse(Util.Attr(sp.Element(NS.A + "spcPct"), "val"), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) o.Line = v / 100000;
            if (sp != null && sp.Element(NS.A + "spcPts") != null && double.TryParse(Util.Attr(sp.Element(NS.A + "spcPts"), "val"), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) { o.Line = v / 100; o.Points = true; }
            foreach (var n in new[] { "spcBef", "spcAft" }) { var q = pr.Element(NS.A + n); if (q != null && double.TryParse(Util.Attr(q.Element(NS.A + "spcPts"), "val"), NumberStyles.Float, CultureInfo.InvariantCulture, out v)) o.Before += v / 100; }
            return o;
        }

        // ---- 書込み。セルの書式は Writer.WriteCell が Fits を見て書き、ここでは行高・図形・印刷倍率を書く。
        public void Apply()
        {
            foreach (var sl in Sheets.Values)
            {
                var rows = new HashSet<int>(sl.Extra.Keys);
                // 高さの無い行は、書式が変わると Excel が開くたびに自動調整する。訳した行だけ元の高さで固定する。
                foreach (var f in Fits.Values) if (f.Box != null && f.Item.Sheet == sl.Info.Name && f.Item.Row <= sl.Rows && !sl.HasOwnHeight(f.Item.Row) && sl.RowPt[f.Item.Row] > 0) rows.Add(f.Item.Row);
                foreach (int r in rows.OrderBy(x => x)) { double add; sl.Extra.TryGetValue(r, out add); SetHeight(sl.Info, r, sl.RowPt[r] + add); }
                double scale; if (pageScale.TryGetValue(sl.Info.Name, out scale)) SetScale(sl.Info, scale);
                if (rows.Count > 0 || pageScale.ContainsKey(sl.Info.Name)) book.Modified.Add(sl.Info.Path);
            }
            foreach (var shape in Fits.Values.Where(f => f.Shape != null).GroupBy(f => f.Shape))
            {
                if (!shape.Any(f => f.Adjusted)) continue;
                var tx = shape.Key.Element.Element(NS.XDR + "txBody"); var body = tx.Element(NS.A + "bodyPr");
                if (shape.Any(f => f.Inset) && body != null)
                    foreach (var side in new[] { Tuple.Create("lIns", 91440, 45720), Tuple.Create("tIns", 45720, 22860), Tuple.Create("rIns", 91440, 45720), Tuple.Create("bIns", 45720, 22860) })
                    { int now; if (!int.TryParse(Util.Attr(body, side.Item1), out now)) now = side.Item2; if (now > side.Item3) body.SetAttributeValue(side.Item1, side.Item3); }
                var moved = shape.FirstOrDefault(f => !f.Fixed && f.Size < f.Orig); double k = moved == null ? 1 : moved.Size / moved.Orig;
                foreach (var p in tx.Elements(NS.A + "p"))
                {
                    var f = shape.FirstOrDefault(x => object.ReferenceEquals(x.Item.Para, p)); double factor = f == null ? k : f.Size / f.Orig; if (factor == 1) continue;
                    foreach (var r in p.Elements().Where(x => x.Name == NS.A + "r" || x.Name == NS.A + "br" || x.Name == NS.A + "fld")) if (r.Element(NS.A + "rPr") == null) r.AddFirst(new XElement(NS.A + "rPr"));
                    foreach (var pr in p.Descendants().Where(x => x.Name == NS.A + "rPr" || x.Name == NS.A + "endParaRPr"))
                    {
                        double s = SizeOf(pr); if (s == 0) s = f == null ? 11 : f.Orig; int size = (int)Math.Floor(s * factor * 2 + 1e-6) * 50;
                        if (f == null || !f.Fixed) size = Math.Max(size, (int)Math.Min(700, s * 100));
                        pr.SetAttributeValue("sz", size.ToString(CultureInfo.InvariantCulture));
                    }
                }
                book.Modified.Add(shape.Key.Part);
            }
        }

        static void SetHeight(SheetInfo s, int row, double height)
        {
            var data = s.Doc.Root.Element(NS.S + "sheetData"); XElement el = null, after = null; int last = 0;
            foreach (var r in data.Elements(NS.S + "row")) { int n; if (!int.TryParse(Util.Attr(r, "r"), out n)) n = last + 1; last = n; if (n == row) { el = r; break; } if (n > row) { after = r; break; } }
            if (el == null) { el = new XElement(NS.S + "row", new XAttribute("r", row)); if (after != null) after.AddBeforeSelf(el); else data.Add(el); }
            el.SetAttributeValue("ht", height.ToString("0.##", CultureInfo.InvariantCulture)); el.SetAttributeValue("customHeight", "1");
        }

        static void SetScale(SheetInfo s, double scale)
        {
            var setup = s.Doc.Root.Element(NS.S + "pageSetup");
            if (setup == null)
            {
                setup = new XElement(NS.S + "pageSetup"); var before = new HashSet<string> { "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst" };
                var next = s.Doc.Root.Elements().FirstOrDefault(e => before.Contains(e.Name.LocalName) || e.Name.Namespace == NS.MC); if (next != null) next.AddBeforeSelf(setup); else s.Doc.Root.Add(setup);
            }
            setup.SetAttributeValue("scale", ((int)scale).ToString(CultureInfo.InvariantCulture));
        }

        static double R(double v) { return Math.Round(v, 2); }

        public object Describe(ItemFit f)
        {
            double add = 0, row = 0; SheetLayout sl; if (f.Box != null && Sheets.TryGetValue(f.Item.Sheet, out sl)) { sl.Extra.TryGetValue(f.Item.Row, out add); row = sl.RowPt[f.Item.Row] + add; }
            return Util.J("itemId", f.Item.LocalId, "fontSizePt", f.Size, "originalFontSizePt", f.Orig, "effectiveFontPt", R(f.Effective), "wrap", f.Wrap, "shrinkToFit", f.Shrink, "lines", f.Lines, "adjusted", f.Adjusted, "overflow", f.Overflow, "maxChars", f.MaxChars, "grown", f.Grown,
                "effectiveWidthPt", R(f.Width), "effectiveHeightPt", R(f.Height), "effectiveColSpan", f.Box == null ? 0 : f.Box.Span, "charBudget", f.Budget, "multiline", f.Box == null ? f.Wrap : f.Box.Multi, "rowHeightPt", f.Box == null ? null : (object)R(row));
        }

        public object Summary()
        {
            var shown = Fits.Values.Where(f => f.Item.Kind == "cell" || f.Item.Kind == "shape").ToList();
            return Util.J("adjustedCells", shown.Count(f => f.Adjusted), "minEffectiveFontPt", shown.Count == 0 ? null : (object)R(shown.Min(f => f.Effective)),
                "printScalePercent", Sheets.Count == 0 ? 100 : Sheets.Values.Min(s => s.Scale), "belowMinimum", shown.Count(f => f.Effective < minimum - 0.005 && !f.Overflow),
                "overflow", shown.Where(f => f.Overflow).Select(f => Util.J("itemId", f.Item.LocalId, "sheet", f.Item.Sheet, "address", f.Item.Address, "maxChars", f.MaxChars)).ToList(),
                "grownSheets", shown.Where(f => f.Grown).Select(f => f.Item.Sheet).Distinct().ToList(), "items", Fits.Values.Select(Describe).ToList());
        }

        // =================================================================================================
        // プレビュー（HTML 方眼紙グリッド・印刷 HTML の共通データ）
        // =================================================================================================
        public List<object> Preview(out bool truncated) { return Preview(out truncated, true); }

        public List<object> Preview(out bool truncated, bool detail)
        {
            var sheets = new List<object>(); truncated = false; int budget = 24000; bool date1904 = Util.Attr(book.Wb.Root.Element(NS.S + "workbookPr"), "date1904") == "1";
            foreach (var sl in Sheets.Values)
            {
                int rows = Math.Min(sl.Areas.Count > 0 ? Math.Max(sl.LimitRow, sl.Areas.Max(a => a.R2)) : sl.LimitRow, sl.Rows), cols = Math.Min(sl.Areas.Count > 0 ? Math.Max(sl.LimitCol, sl.Areas.Max(a => a.C2)) : sl.LimitCol, sl.Cols);
                while (cols < sl.Cols && sl.X[cols + 1] < Math.Min(sl.LimitX, sl.X[sl.Cols]) - 0.5 && sl.Areas.Count == 0) cols++;
                var cells = new List<object>(); var byCell = Fits.Values.Where(f => f.Box != null && f.Item.Sheet == sl.Info.Name).ToDictionary(f => SheetInfo.Key(f.Item.Row, f.Item.Col));
                if (detail) foreach (var kv in sl.Info.Cells.OrderBy(k => k.Key))
                {
                    int r = (int)(kv.Key / 20000L), c = (int)(kv.Key % 20000L); if (r > rows || c > cols) continue;
                    Rect m; bool merged = sl.Merge(r, c, out m); if (merged && (m.R1 != r || m.C1 != c)) continue;
                    int r2 = merged ? Math.Min(m.R2, rows) : r, c2 = merged ? Math.Min(m.C2, cols) : c; if (sl.High(r, r2) <= 0 || sl.X[c2 + 1] - sl.X[c] <= 0) continue;
                    var look = sl.Looks.Of(Book.StyleIndex(kv.Value)); ItemFit f; byCell.TryGetValue(kv.Key, out f);
                    string text = Shown(sl, kv.Value, look, r, c, date1904);
                    if (text.Length == 0 && !look.Inked && !merged) continue;
                    if (--budget < 0) { truncated = true; break; }
                    var d = (Dictionary<string, object>)Util.J("r", r, "c", c, "addr", Util.Addr(r, c), "font", look.Font, "sizePt", f == null ? look.Size : f.Size);
                    if (r2 > r) d["rs"] = r2 - r + 1; if (c2 > c) d["cs"] = c2 - c + 1;
                    if (f != null)
                    {
                        d["text"] = Rich.StripTags(f.Text); d["source"] = Rich.StripTags(f.Item.Text); d["kind"] = "text"; d["role"] = f.Item.Role;
                        foreach (var k in (Dictionary<string, object>)Describe(f)) if (k.Key != "fontSizePt") d[k.Key] = k.Value;
                    }
                    else if (text.Length > 0) { d["text"] = text; string t = Util.Attr(kv.Value, "t"); d["kind"] = t == "s" || t == "inlineStr" || t == "str" ? "fixed" : "number"; }
                    string h = look.H; if (h == null || h == "general") { string t = Util.Attr(kv.Value, "t"); h = t == null || t == "n" || t == "d" ? "right" : t == "b" || t == "e" ? "center" : "left"; }
                    d["align"] = h; d["valign"] = look.V ?? "bottom";
                    if (f == null && look.Wrap) d["wrap"] = true; if (f == null && look.Shrink) d["shrinkToFit"] = true;
                    if (look.Indent > 0) d["indent"] = look.Indent; int turn = f != null && f.Turned ? 90 : look.Rotation; if (turn != 0) d["rotation"] = turn;
                    if (look.Bold) d["bold"] = true; if (look.Italic) d["italic"] = true; if (look.Underline) d["underline"] = true; if (look.Strike) d["strike"] = true;
                    if (look.Color != null) d["color"] = look.Color; if (look.Fill != null) d["fill"] = look.Fill;
                    var edges = Edges(sl, look, merged, r, c, r2, c2); if (edges != null) d["borders"] = edges;
                    cells.Add(d);
                }
                var shapes = new List<object>();
                if (detail) foreach (var s in sl.Shapes)
                {
                    var own = Fits.Values.Where(f => object.ReferenceEquals(f.Shape, s)).ToList(); var tx = s.Element.Element(NS.XDR + "txBody"); var paras = new List<object>();
                    if (tx != null) foreach (var p in tx.Elements(NS.A + "p"))
                        {
                            var f = own.FirstOrDefault(x => object.ReferenceEquals(x.Item.Para, p)); string text = string.Concat(Rich.DmlParagraphRuns(p).Select(x => x.Text).ToArray());
                            if (f == null) { if (text.Trim().Length > 0) paras.Add(Util.J("text", text)); continue; }
                            var d = new Dictionary<string, object>((Dictionary<string, object>)Describe(f)); d["text"] = Rich.StripTags(f.Text); d["source"] = Rich.StripTags(f.Item.Text); paras.Add(d);
                        }
                    shapes.Add(Util.J("name", s.Name, "kind", s.Kind, "fromRow", s.R1, "fromCol", s.C1, "toRow", s.R2, "toCol", s.C2, "xPt", R(s.X), "yPt", R(s.Y), "widthPt", R(s.W), "heightPt", R(s.H), "itemIds", own.Select(f => f.Item.LocalId).ToList(), "paragraphs", paras));
                }
                object area = null; if (sl.Areas.Count > 0) { var a = sl.Areas[0]; area = Util.J("ref", sl.AreaRef, "r1", a.R1, "c1", a.C1, "r2", a.R2, "c2", a.C2); }
                sheets.Add(Util.J("name", sl.Info.Name, "index", sl.Info.Index, "colsPt", Enumerable.Range(1, cols).Select(c => R(sl.ColPt[c])).ToList(), "rowsPt", Enumerable.Range(1, rows).Select(r => R(sl.High(r, r))).ToList(), "printArea", area,
                    "pageSetup", Util.J("orientation", sl.Landscape ? "landscape" : "portrait", "paperSize", sl.Paper, "paperWidthPt", R(sl.PaperW), "paperHeightPt", R(sl.PaperH), "scale", sl.Scale, "fitToPage", sl.FitPage, "fitToWidth", sl.FitW, "fitToHeight", sl.FitH),
                    "pageMargins", Util.J("left", R(sl.Left), "right", R(sl.Right), "top", R(sl.Top), "bottom", R(sl.Bottom)), "cells", cells, "shapes", shapes));
            }
            return sheets;
        }

        string Shown(SheetLayout sl, XElement cell, CellLook look, int r, int c, bool date1904)
        {
            string text = book.CellText(cell); if (text != null) return text;
            if (!book.LocalizedFormats.Contains(look.NumFmt.ToString(CultureInfo.InvariantCulture)) && sl.Texts.TryGetValue(r.ToString(CultureInfo.InvariantCulture) + "," + c.ToString(CultureInfo.InvariantCulture), out text)) return text;
            var v = cell.Element(NS.S + "v"); if (v == null || v.Value.Length == 0) return "";
            string t = Util.Attr(cell, "t"); if (t == "b") return v.Value == "1" ? "TRUE" : "FALSE"; if (t == "e" || t == "d") return v.Value;
            return NumberText.Format(v.Value, look.Format, date1904);
        }

        // 結合範囲は外周のセルの罫線を集める。[上, 右, 下, 左] の {style,color} または null。
        static object Edges(SheetLayout sl, CellLook look, bool merged, int r, int c, int r2, int c2)
        {
            var of = new[] { look, merged ? sl.LookAt(r, c2) : look, merged ? sl.LookAt(r2, c) : look, look }; if (Enumerable.Range(0, 4).All(i => of[i].Edge[i] == null)) return null;
            return Enumerable.Range(0, 4).Select(i => of[i].Edge[i] == null ? null : Util.J("style", of[i].Edge[i], "color", of[i].EdgeColor[i])).ToList();
        }
    }

    // =====================================================================================================
    // 検査用コピー：紙面に出るすべての数字を 8 にし、画像・埋込み・コメントを外したブック。画像を外へ渡すのはこのコピーだけ。
    // =====================================================================================================
    public static class InspectionCopy
    {
        public static string Eight(string s) { return Regex.Replace(s ?? "", "[0-9０-９]", m => m.Value[0] >= '０' ? "８" : "8"); }

        static string Number(string v, string code)
        {
            string bare = Regex.Replace(code ?? "", "\"[^\"]*\"|\\\\.|\\[[^\\]]*\\]", "");
            if (Regex.IsMatch(bare, "[ymdhsg]", RegexOptions.IgnoreCase) && !Regex.IsMatch(bare, "[#0]") && bare.IndexOf("General", StringComparison.OrdinalIgnoreCase) < 0) { double n; return double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out n) && n < 1 ? "0.338889" : "68888.338889"; }   // 2088/8/8 8:08
            int e = v.IndexOfAny(new[] { 'e', 'E' }); return e < 0 ? Eight(v) : Eight(v.Substring(0, e)) + v.Substring(e);
        }

        // 図形・グラフの文字の数字を 8 にし、塗りに使われた画像を外す。
        static void Clean(XElement root)
        {
            foreach (var t in root.Descendants().Where(x => x.Name == NS.A + "t" || x.Name == NS.C + "v")) t.Value = Eight(t.Value);
            foreach (var fill in root.Descendants(NS.A + "blipFill").ToList()) fill.ReplaceWith(new XElement(NS.A + "solidFill", new XElement(NS.A + "srgbClr", new XAttribute("val", "D9D9D9"))));
        }

        public static byte[] Build(byte[] workbook)
        {
            var b = Book.Load(workbook); var looks = new Looks(b); var parts = new HashSet<string>(StringComparer.OrdinalIgnoreCase); XNamespace s = NS.S; var repl = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            if (b.Sst != null) { foreach (var t in b.Sst.Descendants(s + "t")) t.Value = Eight(t.Value); parts.Add(b.SstPath); }
            // 表示形式に書き込まれた文字（"2026年度予算" など）の数字。
            if (b.Styles != null) { foreach (var code in b.Styles.Descendants(s + "numFmt").Attributes("formatCode")) code.Value = Regex.Replace(code.Value, "\"[^\"]*\"|\\\\[0-9０-９]", m => Eight(m.Value)); parts.Add(b.StylesPath); }
            foreach (var sheet in b.Sheets.Where(x => x.IsWorksheet))
            {
                foreach (var c in sheet.Cells.Values)
                {
                    string type = Util.Attr(c, "t"); var v = c.Element(s + "v"); var f = c.Element(s + "f"); c.SetAttributeValue("vm", null);   // vm はセルに埋め込んだ画像
                    if (type == "inlineStr") { foreach (var t in c.Descendants(s + "t")) t.Value = Eight(t.Value); }
                    else if (v != null && type == "str") v.Value = Eight(v.Value);
                    else if (v != null && (type == null || type == "n" || type == "d")) { v.Value = type == "d" ? "2088-08-08" : Number(v.Value, looks.Of(Book.StyleIndex(c)).Format); }
                    if (f == null) continue;
                    // 計算し直されても同じ表示になるよう、数式は表示値の定数に置き換える（calcChain はそのまま使える）。
                    string shown = v == null ? "" : v.Value;
                    f.RemoveAttributes(); f.Value = type == "str" || v == null ? "\"" + shown.Replace("\"", "\"\"") + "\"" : type == "b" ? (shown == "1" ? "TRUE" : "FALSE") : type == "e" ? "NA()" : shown;
                    if (type == "e") { v.Value = "#N/A"; }
                }
                var root = sheet.Doc.Root;
                foreach (var name in new[] { "dataValidations", "legacyDrawingHF", "picture", "oleObjects", "controls", "tableParts", "hyperlinks" }) root.Elements(s + name).Remove();
                root.Elements(NS.MC + "AlternateContent").Remove();
                var page = root.Element(s + "pageSetup"); if (page != null) page.SetAttributeValue("cellComments", null);
                // ボタンなどの見出し（VML）。
                foreach (var part in sheet.PathsOfType("/vmlDrawing")) if (b.Zip.Has(part)) repl[part] = Encoding.UTF8.GetBytes(Regex.Replace(Encoding.UTF8.GetString(b.Zip.Read(part)), @"(?s)<v:textbox\b.*?</v:textbox>", box => Regex.Replace(box.Value, ">[^<]+<", t => Eight(t.Value))));
                var hf = root.Element(s + "headerFooter");
                if (hf != null) foreach (var h in hf.Elements()) h.Value = string.Concat(HeaderFooter.Tokenize(h.Value).Select(t => !t.Item1 ? Eight(t.Item2).Replace("&", "&&") : Regex.IsMatch(t.Item2, "^&[AFZGafzg]$") ? "" : t.Item2).ToArray());
                parts.Add(sheet.Path);
                foreach (var part in sheet.PathsOfType("/drawing"))
                {
                    var d = b.Part(part); if (d == null) continue; parts.Add(part);
                    foreach (var e in d.Root.Descendants().Where(e => e.Name == NS.XDR + "pic" || (e.Name == NS.XDR + "graphicFrame" && !e.Descendants(NS.A + "graphicData").Any(g => (Util.Attr(g, "uri") ?? "").EndsWith("/chart")))).ToList())
                    { var anchor = e.Ancestors().LastOrDefault(a => a.Parent != null && a.Parent.Parent == null); if (e.Parent != null && e.Parent.Name == NS.XDR + "grpSp") e.Remove(); else if (anchor != null && anchor.Parent != null) anchor.Remove(); }
                    Clean(d.Root);
                    foreach (var rel in b.Rels(part).Values) if (rel.Item2.EndsWith("/chart"))
                        {
                            var chart = b.Part(rel.Item1); if (chart == null) continue; parts.Add(rel.Item1); Clean(chart.Root);
                            // グラフの上に描いた図形。
                            foreach (var over in b.Rels(rel.Item1).Values) if (over.Item2.EndsWith("/chartUserShapes"))
                                {
                                    var top = b.Part(over.Item1); if (top == null) continue; parts.Add(over.Item1); Clean(top.Root);
                                    top.Root.Elements().Where(x => x.Descendants().Any(y => y.Name.LocalName == "pic")).Remove();
                                }
                        }
                }
            }
            var names = b.Wb.Root.Element(s + "definedNames"); if (names != null) { names.Elements().Where(n => !(Util.Attr(n, "name") ?? "").StartsWith("_xlnm.Print_")).Remove(); if (!names.HasElements) names.Remove(); parts.Add(b.WbPath); }
            foreach (var p in parts) repl[p] = Util.SaveXml(b.Parts[p]);
            return b.Zip.Rewrite(repl);
        }
    }

    // =====================================================================================================
    // Excel が無い環境の印刷 HTML（Edge headless で PDF にする）
    // =====================================================================================================
    public static class PrintHtml
    {
        static string N(double v) { return v.ToString("0.##", CultureInfo.InvariantCulture); }
        static string Html(string s) { return System.Security.SecurityElement.Escape(Util.CleanXmlText(s ?? "")).Replace("\n", "<br>"); }

        public static string Build(LayoutPlan plan, List<object> sheets)
        {
            var css = new StringBuilder(); var body = new StringBuilder(); int n = 0;
            foreach (Dictionary<string, object> sheet in sheets)
            {
                var sl = plan.Sheets[(string)sheet["name"]]; n++; double k = sl.Scale / 100;
                css.Append("@page p" + n + "{size:" + N(sl.PaperW) + "pt " + N(sl.PaperH) + "pt;margin:" + N(sl.Top) + "pt " + N(sl.Right) + "pt " + N(sl.Bottom) + "pt " + N(sl.Left) + "pt}.p" + n + "{page:p" + n + "}");
                var layer = new StringBuilder();
                foreach (Dictionary<string, object> c in (List<object>)sheet["cells"]) Cell(layer, sl, c);
                foreach (Dictionary<string, object> s in (List<object>)sheet["shapes"]) Shape(layer, s);
                double pageW = (sl.PaperW - sl.Left - sl.Right) / k, pageH = (sl.PaperH - sl.Top - sl.Bottom) / k;
                foreach (var a in sl.Areas.Count > 0 ? sl.Areas : new List<Rect> { new Rect(1, 1, sl.LimitRow, ((System.Collections.ICollection)sheet["colsPt"]).Count) })
                {
                    double right = sl.X[Math.Min(a.C2, sl.Cols) + 1]; if (sl.Areas.Count == 0) right = Math.Min(right, sl.LimitX);
                    foreach (var y in Cuts(sl.Y, a.R1, Math.Min(a.R2, sl.Rows), pageH)) foreach (var x in Cuts(sl.X, a.C1, Math.Min(a.C2, sl.Cols), pageW))
                        {
                            double w = Math.Min(x[1], right) - x[0], h = y[1] - y[0]; if (w <= 0 || h <= 0) continue;
                            body.Append("<div class=\"page p" + n + "\"><div class=\"clip\" style=\"width:" + N(w * k) + "pt;height:" + N(h * k) + "pt\"><div class=\"grid\" style=\"transform:scale(" + k.ToString("0.####", CultureInfo.InvariantCulture) + ") translate(" + N(-x[0]) + "pt," + N(-y[0]) + "pt)\">" + layer + "</div></div></div>");
                        }
                }
            }
            return "<!doctype html><html><head><meta charset=\"utf-8\"><style>*{box-sizing:border-box}body{margin:0;-webkit-print-color-adjust:exact;print-color-adjust:exact}.page{break-after:page}.page:last-child{break-after:auto}.clip{position:relative;overflow:hidden}.grid{position:absolute;left:0;top:0;transform-origin:0 0}.c{position:absolute;display:flex}.c>span{padding:0 2pt;white-space:pre;flex:none}.w>span{white-space:pre-wrap;flex:0 1 auto;overflow-wrap:anywhere;width:100%}" + css + "</style></head><body>" + body + "</body></html>";
        }

        static List<double[]> Cuts(double[] edges, int from, int to, double page)
        {
            var list = new List<double[]>(); int start = from;
            for (int i = from; i <= to; i++) if (i > start && edges[i + 1] - edges[start] > page + 0.5) { list.Add(new[] { edges[start], edges[i] }); start = i; }
            list.Add(new[] { edges[start], edges[to + 1] }); return list;
        }

        static object Of(Dictionary<string, object> d, string k) { object v; return d.TryGetValue(k, out v) ? v : null; }

        static void Cell(StringBuilder sb, SheetLayout sl, Dictionary<string, object> c)
        {
            int r = (int)c["r"], col = (int)c["c"], r2 = r + (Of(c, "rs") == null ? 1 : (int)c["rs"]) - 1, c2 = col + (Of(c, "cs") == null ? 1 : (int)c["cs"]) - 1;
            double x = sl.X[col], y = sl.Y[r], w = sl.X[c2 + 1] - x, h = sl.High(r, r2); string text = Of(c, "text") as string; bool wrap = Of(c, "wrap") is bool && (bool)c["wrap"];
            var st = new StringBuilder("left:" + N(x) + "pt;top:" + N(y) + "pt;width:" + N(w) + "pt;height:" + N(h) + "pt;"); if (Of(c, "fill") != null) st.Append("background:" + c["fill"] + ";");
            var edges = Of(c, "borders") as System.Collections.IList; var sides = new[] { "top", "right", "bottom", "left" };
            if (edges != null) for (int i = 0; i < 4; i++) { var e = edges[i] as Dictionary<string, object>; if (e == null) continue; string s = (string)e["style"]; st.Append("border-" + sides[i] + ":" + (s == "thick" ? "2pt solid " : s.StartsWith("medium") ? "1.5pt solid " : s == "double" ? "2pt double " : s == "dotted" || s == "hair" ? "0.5pt dotted " : s.Contains("ash") ? "0.5pt dashed " : "0.5pt solid ") + e["color"] + ";"); }
            if (!string.IsNullOrEmpty(text))
            {
                string align = (string)c["align"], v = (string)c["valign"]; double size = Convert.ToDouble(c["sizePt"], CultureInfo.InvariantCulture); int turn = Of(c, "rotation") == null ? 0 : (int)c["rotation"];
                st.Append("font:" + (Of(c, "italic") != null ? "italic " : "") + (Of(c, "bold") != null ? "bold " : "") + N(size) + "pt/1.18 '" + ((string)c["font"]).Replace("'", "").Replace("<", "").Replace("\"", "") + "','MS PGothic',sans-serif;"); if (Of(c, "color") != null) st.Append("color:" + c["color"] + ";");
                st.Append("justify-content:" + (align == "right" ? "flex-end" : align.StartsWith("center") ? "center" : "flex-start") + ";text-align:" + (align == "right" ? "right" : align.StartsWith("center") ? "center" : "left") + ";align-items:" + (v == "top" ? "flex-start" : v == "center" ? "center" : "flex-end") + ";");
                if (turn == 90 || turn == 255) st.Append("writing-mode:vertical-rl;" + (turn == 90 ? "transform:rotate(180deg);" : "text-orientation:upright;"));
                if (Of(c, "cs") != null || wrap) st.Append("overflow:hidden;");
            }
            sb.Append("<div class=\"c" + (wrap ? " w" : "") + "\" style=\"" + st + "\">" + (string.IsNullOrEmpty(text) ? "" : "<span>" + Html(text) + "</span>") + "</div>");
        }

        static void Shape(StringBuilder sb, Dictionary<string, object> s)
        {
            if ((string)s["kind"] == "line") return; double size = 11; var lines = new List<string>();
            foreach (Dictionary<string, object> p in (List<object>)s["paragraphs"]) { lines.Add(Html((string)p["text"])); if (Of(p, "fontSizePt") != null) size = Convert.ToDouble(p["fontSizePt"], CultureInfo.InvariantCulture); }
            sb.Append("<div style=\"position:absolute;left:" + N((double)s["xPt"]) + "pt;top:" + N((double)s["yPt"]) + "pt;width:" + N((double)s["widthPt"]) + "pt;height:" + N((double)s["heightPt"]) + "pt;border:0.5pt solid #666;padding:2pt;overflow:hidden;font:" + N(size) + "pt/1.2 'MS PGothic',sans-serif\">" + string.Join("<br>", lines) + "</div>");
        }
    }

    // =====================================================================================================
    // 隔離した Excel の見張り。自分が起動した 1 プロセスだけを対象にし、既存の Excel の PID は拒む。
    // 処理中に利用者がブックを開くと、隠れているこの Excel に入ることがある。窓が見えたら利用者のものとして残す。
    // =====================================================================================================
    public sealed class ExcelGuard : IDisposable
    {
        [StructLayout(LayoutKind.Sequential)]
        struct Limits { public long a, b; public uint Flags; public UIntPtr c, d; public uint e; public UIntPtr f; public uint g, h; public ulong i, j, k, l, m, n; public UIntPtr o, p, q, r; }
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint pid);
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] static extern IntPtr CreateJobObject(IntPtr security, string name);
        [DllImport("kernel32.dll")] static extern bool SetInformationJobObject(IntPtr job, int kind, ref Limits info, int size);
        [DllImport("kernel32.dll")] static extern bool AssignProcessToJobObject(IntPtr job, IntPtr process);
        [DllImport("kernel32.dll")] static extern bool CloseHandle(IntPtr handle);
        delegate bool WindowCheck(IntPtr window, IntPtr state);
        [DllImport("user32.dll")] static extern bool EnumWindows(WindowCheck check, IntPtr state);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr window, StringBuilder name, int size);

        readonly object gate = new object(); readonly Process process; readonly Timer timer; IntPtr job;
        public readonly int Id;

        public static int PidOf(IntPtr window) { uint pid; GetWindowThreadProcessId(window, out pid); return (int)pid; }

        public ExcelGuard(int pid, int[] before)
        {
            if (pid <= 0 || before.Contains(pid)) throw new InvalidOperationException("shared_excel");
            process = Process.GetProcessById(pid); Id = pid;
            if (!string.Equals(process.ProcessName, "EXCEL", StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("shared_excel");
            var handle = process.Handle;
            // このプロセスが異常終了しても、自分の Excel だけは一緒に終わらせる（KILL_ON_JOB_CLOSE）。
            job = CreateJobObject(IntPtr.Zero, null);
            if (job != IntPtr.Zero && (!Limit(0x2000) || !AssignProcessToJobObject(job, handle))) { CloseHandle(job); job = IntPtr.Zero; }
            timer = new Timer(delegate { Kill(); }, null, Timeout.Infinite, Timeout.Infinite);
        }
        bool Limit(uint flags) { var limits = new Limits { Flags = flags }; return SetInformationJobObject(job, 9, ref limits, Marshal.SizeOf(typeof(Limits))); }

        public bool Shown()
        {
            var shown = false; var name = new StringBuilder(32);
            EnumWindows(delegate(IntPtr window, IntPtr state)
            {
                if (IsWindowVisible(window) && PidOf(window) == Id && GetClassName(window, name, name.Capacity) > 0 && name.ToString() == "XLMAIN") shown = true;
                return !shown;
            }, IntPtr.Zero);
            return shown;
        }
        // 利用者へ渡す。以後は、このプロセスが終わっても Excel を閉じない。
        public void Keep() { lock (gate) { if (job != IntPtr.Zero) Limit(0); } }

        public void Arm(int seconds) { timer.Change(seconds * 1000, Timeout.Infinite); }
        public void Disarm() { timer.Change(Timeout.Infinite, Timeout.Infinite); }
        public bool WaitExit(int milliseconds) { return process.WaitForExit(milliseconds); }
        public void Kill()
        {
            lock (gate)
            {
                if (Shown()) { Keep(); return; }
                try { if (!process.HasExited) { process.Kill(); process.WaitForExit(5000); } }
                catch (InvalidOperationException) { }
                catch (System.ComponentModel.Win32Exception) { }
            }
        }
        public void Dispose() { timer.Dispose(); lock (gate) { if (job != IntPtr.Zero) { CloseHandle(job); job = IntPtr.Zero; } } process.Dispose(); }
    }
}
