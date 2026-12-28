// OpenXmlCore.cs — Yakulingo V92.00 OpenXML core (PowerShell 5.1 Add-Type, .NET Framework 4.x standard assemblies only).
// ZIP raw-byte preservation, sharedStrings append-only, 3-layer rich text mapping, styles.xml clone with ECMA-376 order,
// workbook-wide protection scan (lookup keys / tables / pivots / data validation), chart strCache sync, TxLink, comments,
// header/footer tokenizer, and integrity verification. C# 5 syntax only (CodeDOM compiler).
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;
using System.Xml;
using System.Xml.Linq;

namespace YakuV0
{
    // =====================================================================================================
    // ZIP (raw copy of untouched entries, deflate for replaced entries)
    // =====================================================================================================
    public class RawEntry
    {
        public string Name;
        public byte[] NameBytes;
        public ushort VersionMadeBy, VersionNeeded, Flags, Method, ModTime, ModDate, InternalAttr;
        public uint Crc, ExternalAttr;
        public long CompSize, UncompSize, LocalOffset, DataStart, LocalRecordEnd;
        public byte[] CentralExtra, Comment;
    }

    public class RawZip
    {
        public byte[] Data;
        public List<RawEntry> Entries = new List<RawEntry>();
        public Dictionary<string, RawEntry> ByName = new Dictionary<string, RawEntry>(StringComparer.OrdinalIgnoreCase);
        public byte[] ArchiveComment = new byte[0];

        static ushort U16(byte[] b, long o) { return (ushort)(b[o] | (b[o + 1] << 8)); }
        static uint U32(byte[] b, long o) { return (uint)(b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)); }

        public static RawZip Load(byte[] data)
        {
            var z = new RawZip(); z.Data = data;
            long eocd = -1;
            long min = Math.Max(0, data.Length - 65557);
            for (long i = data.Length - 22; i >= min; i--) { if (U32(data, i) == 0x06054b50) { eocd = i; break; } }
            if (eocd < 0) throw new InvalidDataException("ZIP end of central directory not found");
            int total = U16(data, eocd + 10);
            long cdSize = U32(data, eocd + 12), cdOff = U32(data, eocd + 16);
            int cl = U16(data, eocd + 20);
            z.ArchiveComment = new byte[cl]; Array.Copy(data, eocd + 22, z.ArchiveComment, 0, Math.Min(cl, data.Length - (int)eocd - 22));
            if (total == 0xFFFF || cdOff == 0xFFFFFFFF) throw new NotSupportedException("ZIP64 archives are not supported");
            long p = cdOff;
            for (int n = 0; n < total; n++)
            {
                if (U32(data, p) != 0x02014b50) throw new InvalidDataException("bad central directory");
                var e = new RawEntry();
                e.VersionMadeBy = U16(data, p + 4); e.VersionNeeded = U16(data, p + 6); e.Flags = U16(data, p + 8); e.Method = U16(data, p + 10);
                e.ModTime = U16(data, p + 12); e.ModDate = U16(data, p + 14); e.Crc = U32(data, p + 16);
                e.CompSize = U32(data, p + 20); e.UncompSize = U32(data, p + 24);
                int nl = U16(data, p + 28), xl = U16(data, p + 30), kl = U16(data, p + 32);
                e.InternalAttr = U16(data, p + 36); e.ExternalAttr = U32(data, p + 38); e.LocalOffset = U32(data, p + 42);
                e.NameBytes = new byte[nl]; Array.Copy(data, p + 46, e.NameBytes, 0, nl);
                e.CentralExtra = new byte[xl]; Array.Copy(data, p + 46 + nl, e.CentralExtra, 0, xl);
                e.Comment = new byte[kl]; Array.Copy(data, p + 46 + nl + xl, e.Comment, 0, kl);
                Encoding enc = (e.Flags & 0x0800) != 0 ? Encoding.UTF8 : Encoding.GetEncoding(437);
                e.Name = enc.GetString(e.NameBytes);
                p += 46 + nl + xl + kl;
                long lo = e.LocalOffset;
                if (U32(data, lo) != 0x04034b50) throw new InvalidDataException("bad local header: " + e.Name);
                int lnl = U16(data, lo + 26), lxl = U16(data, lo + 28);
                e.DataStart = lo + 30 + lnl + lxl;
                long end = e.DataStart + e.CompSize;
                if ((e.Flags & 0x0008) != 0)
                {
                    if (end + 4 <= data.Length && U32(data, end) == 0x08074b50) end += 16; else end += 12;
                }
                e.LocalRecordEnd = end;
                z.Entries.Add(e);
                z.ByName[e.Name] = e;
            }
            return z;
        }

        public bool Has(string name) { return ByName.ContainsKey(name); }

        public byte[] Read(string name) { RawEntry e; if (!ByName.TryGetValue(name, out e)) return null; return Read(e); }

        public byte[] Read(RawEntry e)
        {
            if (e.Method == 0) { var b = new byte[e.CompSize]; Array.Copy(Data, e.DataStart, b, 0, e.CompSize); return b; }
            if (e.Method != 8) throw new NotSupportedException("compression method " + e.Method);
            using (var src = new MemoryStream(Data, (int)e.DataStart, (int)e.CompSize))
            using (var ds = new DeflateStream(src, CompressionMode.Decompress))
            using (var ms = new MemoryStream()) { ds.CopyTo(ms); return ms.ToArray(); }
        }

        static readonly uint[] CrcTable = MakeCrcTable();
        static uint[] MakeCrcTable()
        {
            var t = new uint[256];
            for (uint n = 0; n < 256; n++) { uint c = n; for (int k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1; t[n] = c; }
            return t;
        }
        public static uint Crc32(byte[] b) { uint c = 0xFFFFFFFFu; for (int i = 0; i < b.Length; i++) c = CrcTable[(c ^ b[i]) & 0xFF] ^ (c >> 8); return c ^ 0xFFFFFFFFu; }

        static void W16(Stream s, int v) { s.WriteByte((byte)(v & 0xFF)); s.WriteByte((byte)((v >> 8) & 0xFF)); }
        static void W32(Stream s, long v) { W16(s, (int)(v & 0xFFFF)); W16(s, (int)((v >> 16) & 0xFFFF)); }

        // Untouched entries are copied byte-for-byte (local header + compressed stream + data descriptor).
        public byte[] Rewrite(Dictionary<string, byte[]> replacements)
        {
            var ms = new MemoryStream();
            var central = new List<Tuple<RawEntry, long, uint, long, long, ushort, ushort>>();
            foreach (var e in Entries)
            {
                long off = ms.Position;
                byte[] repl;
                if (replacements != null && replacements.TryGetValue(e.Name, out repl))
                {
                    uint crc = Crc32(repl);
                    byte[] comp;
                    using (var cs = new MemoryStream())
                    {
                        using (var ds = new DeflateStream(cs, CompressionLevel.Optimal, true)) ds.Write(repl, 0, repl.Length);
                        comp = cs.ToArray();
                    }
                    ushort flags = (ushort)(e.Flags & 0x0800);
                    W32(ms, 0x04034b50); W16(ms, 20); W16(ms, flags); W16(ms, 8); W16(ms, e.ModTime); W16(ms, e.ModDate);
                    W32(ms, crc); W32(ms, comp.Length); W32(ms, repl.Length); W16(ms, e.NameBytes.Length); W16(ms, 0);
                    ms.Write(e.NameBytes, 0, e.NameBytes.Length);
                    ms.Write(comp, 0, comp.Length);
                    central.Add(Tuple.Create(e, off, crc, (long)comp.Length, (long)repl.Length, flags, (ushort)8));
                }
                else
                {
                    ms.Write(Data, (int)e.LocalOffset, (int)(e.LocalRecordEnd - e.LocalOffset));
                    central.Add(Tuple.Create(e, off, e.Crc, e.CompSize, e.UncompSize, e.Flags, e.Method));
                }
            }
            long cdStart = ms.Position;
            foreach (var t in central)
            {
                var e = t.Item1;
                W32(ms, 0x02014b50); W16(ms, e.VersionMadeBy); W16(ms, t.Item7 == 8 && t.Item6 != e.Flags ? (ushort)Math.Max((int)e.VersionNeeded, 20) : e.VersionNeeded);
                W16(ms, t.Item6); W16(ms, t.Item7); W16(ms, e.ModTime); W16(ms, e.ModDate);
                W32(ms, t.Item3); W32(ms, t.Item4); W32(ms, t.Item5);
                W16(ms, e.NameBytes.Length); W16(ms, e.CentralExtra.Length); W16(ms, e.Comment.Length); W16(ms, 0); W16(ms, e.InternalAttr); W32(ms, e.ExternalAttr); W32(ms, t.Item2);
                ms.Write(e.NameBytes, 0, e.NameBytes.Length); ms.Write(e.CentralExtra, 0, e.CentralExtra.Length); ms.Write(e.Comment, 0, e.Comment.Length);
            }
            long cdSize = ms.Position - cdStart;
            W32(ms, 0x06054b50); W16(ms, 0); W16(ms, 0); W16(ms, central.Count); W16(ms, central.Count); W32(ms, cdSize); W32(ms, cdStart); W16(ms, ArchiveComment.Length);
            ms.Write(ArchiveComment, 0, ArchiveComment.Length);
            return ms.ToArray();
        }
    }

    // =====================================================================================================
    // Helpers
    // =====================================================================================================
    public static class NS
    {
        public static readonly XNamespace S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        public static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        public static readonly XNamespace PR = "http://schemas.openxmlformats.org/package/2006/relationships";
        public static readonly XNamespace XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
        public static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        public static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        public static readonly XNamespace MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        public static readonly XNamespace TC = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
        public static readonly XNamespace X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        public static readonly XNamespace XM = "http://schemas.microsoft.com/office/excel/2006/main";
        public static readonly XNamespace XML = "http://www.w3.org/XML/1998/namespace";
    }

    public struct Rect
    {
        public int R1, C1, R2, C2;
        public Rect(int r1, int c1, int r2, int c2) { R1 = Math.Min(r1, r2); R2 = Math.Max(r1, r2); C1 = Math.Min(c1, c2); C2 = Math.Max(c1, c2); }
        public bool Contains(int r, int c) { return r >= R1 && r <= R2 && c >= C1 && c <= C2; }
        public bool Intersects(Rect o) { return !(o.R1 > R2 || o.R2 < R1 || o.C1 > C2 || o.C2 < C1); }
    }

    public static class Util
    {
        public static readonly Regex JaChar = new Regex("[぀-ヿ㐀-䶿一-鿿豈-﫿ｦ-ﾟ々〆]");
        public static readonly Regex Latin2 = new Regex("[A-Za-z]{2,}");

        public static int ColToNum(string col) { int n = 0; foreach (char ch in col.ToUpperInvariant()) { if (ch < 'A' || ch > 'Z') continue; n = n * 26 + (ch - 'A' + 1); } return n; }
        public static string NumToCol(int c) { var sb = new StringBuilder(); while (c > 0) { int r = (c - 1) % 26; sb.Insert(0, (char)('A' + r)); c = (c - 1) / 26; } return sb.ToString(); }
        static readonly Regex CellRe = new Regex(@"^\$?([A-Za-z]{1,3})\$?(\d+)$");
        public static bool ParseCell(string s, out int row, out int col)
        {
            row = 0; col = 0; var m = CellRe.Match(s == null ? "" : s.Trim());
            if (!m.Success) return false; col = ColToNum(m.Groups[1].Value); row = int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture); return true;
        }
        public static string Addr(int row, int col) { return NumToCol(col) + row.ToString(CultureInfo.InvariantCulture); }
        public static bool ParseRange(string s, out Rect r)
        {
            r = new Rect(); if (string.IsNullOrEmpty(s)) return false;
            var parts = s.Split(':'); int r1, c1, r2, c2;
            if (!ParseCell(parts[0], out r1, out c1)) return false;
            if (parts.Length > 1) { if (!ParseCell(parts[1], out r2, out c2)) return false; } else { r2 = r1; c2 = c1; }
            r = new Rect(r1, c1, r2, c2); return true;
        }
        public static List<Rect> ParseSqref(string sqref)
        {
            var list = new List<Rect>();
            if (string.IsNullOrEmpty(sqref)) return list;
            foreach (var part in sqref.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)) { Rect r; if (ParseRange(part, out r)) list.Add(r); }
            return list;
        }

        public static XDocument LoadXml(byte[] bytes)
        {
            using (var ms = new MemoryStream(bytes))
            {
                var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
                using (var xr = XmlReader.Create(ms, settings)) return XDocument.Load(xr, LoadOptions.PreserveWhitespace);
            }
        }
        public static byte[] SaveXml(XDocument doc)
        {
            if (doc.Declaration == null) doc.Declaration = new XDeclaration("1.0", "UTF-8", "yes");
            var settings = new XmlWriterSettings { Encoding = new UTF8Encoding(false), Indent = false, NewLineHandling = NewLineHandling.None };
            using (var ms = new MemoryStream())
            {
                using (var xw = XmlWriter.Create(ms, settings)) doc.Save(xw);
                return ms.ToArray();
            }
        }
        public static string ResolveTarget(string basePart, string target)
        {
            if (target.StartsWith("/")) return target.TrimStart('/');
            string dir = basePart.Contains("/") ? basePart.Substring(0, basePart.LastIndexOf('/')) : "";
            var stack = new List<string>(dir.Length == 0 ? new string[0] : dir.Split('/'));
            foreach (var seg in target.Split('/'))
            {
                if (seg == "..") { if (stack.Count > 0) stack.RemoveAt(stack.Count - 1); }
                else if (seg != "." && seg.Length > 0) stack.Add(seg);
            }
            return string.Join("/", stack);
        }
        public static string RelsPath(string part)
        {
            int i = part.LastIndexOf('/');
            return (i < 0 ? "" : part.Substring(0, i + 1)) + "_rels/" + part.Substring(i + 1) + ".rels";
        }
        public static string CleanXmlText(string s)
        {
            if (s == null) return "";
            var sb = new StringBuilder(s.Length);
            foreach (char ch in s.Replace("\r\n", "\n").Replace("\r", "\n"))
            {
                if (ch == '\t' || ch == '\n' || ch >= 0x20) { if (ch != 0xFFFE && ch != 0xFFFF) sb.Append(ch); }
            }
            return sb.ToString();
        }
        public static bool NeedsPreserve(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            return char.IsWhiteSpace(s[0]) || char.IsWhiteSpace(s[s.Length - 1]) || s.Contains("  ") || s.Contains("\t") || s.Contains("\n");
        }
        public static XElement MakeT(XName name, string text)
        {
            var t = new XElement(name, CleanXmlText(text));
            if (NeedsPreserve(CleanXmlText(text))) t.SetAttributeValue(NS.XML + "space", "preserve");
            return t;
        }
        public static string Sha256Hex(byte[] b) { using (var sha = SHA256.Create()) return BitConverter.ToString(sha.ComputeHash(b)).Replace("-", "").ToLowerInvariant(); }
        public static string Sha256Hex(string s) { return Sha256Hex(Encoding.UTF8.GetBytes(s)); }
        public static double DisplayWidth(string s)
        {
            double w = 0;
            foreach (char ch in s ?? "")
            {
                if (ch == '\n') continue;
                if (ch >= 0x2E80) w += 2.0;
                else if (ch >= 'A' && ch <= 'Z') w += 1.15;
                else if (ch == ' ') w += 0.55;
                else if (ch == 'i' || ch == 'l' || ch == '.' || ch == ',' || ch == '\'' || ch == ':' || ch == ';' || ch == '|') w += 0.45;
                else if (ch == 'm' || ch == 'w' || ch == 'W' || ch == 'M') w += 1.45;
                else w += 0.95;
            }
            return w;
        }
        public static bool HasTarget(string text, string direction)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            if (direction == "en_to_ja")
            {
                int lat = Regex.Matches(text, "[A-Za-z]").Count; int ja = JaChar.Matches(text).Count;
                if (!Latin2.IsMatch(text) || ja >= lat) return false;
                string t = text.Trim();
                if (Regex.IsMatch(t, @"^(FY\s?\d{2,4}(/\d{1,2})?)?\s?(\d[QH]|Q\d|[12]H)?$")) return false;
                return true;
            }
            return JaChar.IsMatch(text);
        }
        public static string Role(string text)
        {
            string t = (text ?? "").Trim();
            if (t.StartsWith("※") || t.StartsWith("注") || t.StartsWith("(注") || t.StartsWith("（注")) return "note";
            if (t.Contains("。") || DisplayWidth(t) >= 44) return "body";
            if (t.Contains("\n") && DisplayWidth(t) >= 30) return "body";
            if ((t.StartsWith("・") || t.StartsWith("■") || t.StartsWith("●") || t.StartsWith("▪")) && DisplayWidth(t) >= 24) return "body";
            return "table_label";
        }
        public static object J(params object[] kv)
        {
            var d = new Dictionary<string, object>();
            for (int i = 0; i + 1 < kv.Length; i += 2) d[(string)kv[i]] = kv[i + 1];
            return d;
        }
        public static JavaScriptSerializer Json() { var j = new JavaScriptSerializer(); j.MaxJsonLength = int.MaxValue; j.RecursionLimit = 256; return j; }
        public static string Attr(XElement e, XName n) { if (e == null) return null; var a = e.Attribute(n); return a == null ? null : a.Value; }
    }

    // =====================================================================================================
    // Runs and rich text mapping (3 layers)
    // =====================================================================================================
    public class Run
    {
        public string Text;
        public XElement Props;   // <rPr> (SpreadsheetML CT_RPrElt) or <a:rPr> (DrawingML), may be null
        public bool Drawing;
        public string Sig;
        public Run(string t, XElement p, bool drawing) { Text = t; Props = p; Drawing = drawing; }
    }

    public class RichPlan
    {
        public int Layer;                 // 0 = plain, 1 = uniform, 2 = per line, 3 = tagged spans
        public string Text;               // text sent to translation (tags for layer 3)
        public List<string> StyleIds = new List<string>();
        public Dictionary<string, XElement> StyleMap = new Dictionary<string, XElement>();
        public XElement BaseProps;
        public List<XElement> LineProps = new List<XElement>();
        public bool PresetFallback;       // K > 6 spans: send plain, output base format, report style_span_fallback
        public bool Drawing;
    }

    public static class Rich
    {
        static readonly string[] SmlOrder = { "rFont", "charset", "family", "b", "i", "strike", "outline", "shadow", "condense", "extend", "color", "sz", "u", "vertAlign", "scheme" };
        public static readonly string[] FontOrder = { "b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme" };
        static readonly string[] DmlTail = { "ea", "cs", "sym", "hlinkClick", "hlinkMouseOver", "rtl", "extLst" };

        public static string SmlSig(XElement rPr)
        {
            if (rPr == null) return "base";
            var sb = new StringBuilder();
            foreach (var n in new[] { "b", "i", "strike", "u", "vertAlign", "sz", "color" })
            {
                var e = rPr.Element(NS.S + n);
                if (e == null) { sb.Append(n).Append("=;"); continue; }
                string v = Util.Attr(e, "val");
                if (n == "color") v = string.Join(",", e.Attributes().OrderBy(a => a.Name.LocalName).Select(a => a.Name.LocalName + ":" + a.Value).ToArray());
                if ((n == "b" || n == "i" || n == "strike") && (v == "0" || v == "false")) { sb.Append(n).Append("=;"); continue; }
                if (n == "u" && v == null) v = "single";
                if ((n == "b" || n == "i" || n == "strike") && v == null) v = "1";
                sb.Append(n).Append("=").Append(v).Append(";");
            }
            return sb.ToString();
        }

        public static string DmlSig(XElement rPr)
        {
            if (rPr == null) return "b=;i=;u=;strike=;sz=;base=;fill=;";
            var sb = new StringBuilder();
            foreach (var n in new[] { "b", "i", "u", "strike", "sz", "baseline" })
            {
                string v = Util.Attr(rPr, n);
                if ((n == "b" || n == "i") && v == "0") v = null;
                if (n == "u" && v == "none") v = null;
                if (n == "strike" && v == "noStrike") v = null;
                sb.Append(n).Append("=").Append(v).Append(";");
            }
            var fill = rPr.Element(NS.A + "solidFill");
            sb.Append("fill=").Append(fill == null ? "" : fill.ToString(SaveOptions.DisableFormatting)).Append(";");
            var u = rPr.Element(NS.A + "uFill"); if (u != null) sb.Append("ufill=").Append(u.ToString(SaveOptions.DisableFormatting));
            return sb.ToString();
        }

        // Base font signature (cell font) so that rPr-less runs compare equal to explicit runs with the same look.
        public static string SmlSigFromFont(XElement font)
        {
            if (font == null) return "base";
            var r = new XElement(NS.S + "rPr");
            foreach (var n in new[] { "b", "i", "strike", "u", "vertAlign", "sz", "color" }) { var e = font.Element(NS.S + n); if (e != null) r.Add(new XElement(e)); }
            return SmlSig(r);
        }

        public static RichPlan Plan(List<Run> runs, bool drawing, string baseSig)
        {
            var plan = new RichPlan(); plan.Drawing = drawing;
            foreach (var r in runs) r.Sig = r.Props == null ? (drawing ? DmlSig(null) : baseSig) : (drawing ? DmlSig(r.Props) : SmlSig(r.Props));
            string text = string.Concat(runs.Select(r => r.Text).ToArray());
            var nonWs = runs.Where(r => r.Text.Trim().Length > 0).ToList();
            if (nonWs.Count == 0 || nonWs.Select(r => r.Sig).Distinct().Count() == 1)
            {
                plan.Layer = runs.Count <= 1 && (runs.Count == 0 || runs[0].Props == null) ? 0 : 1;
                plan.Text = text;
                plan.BaseProps = nonWs.Count > 0 ? nonWs[0].Props : (runs.Count > 0 ? runs[0].Props : null);
                return plan;
            }
            // Layer 2: each line uniformly formatted.
            if (text.Contains("\n"))
            {
                var lines = SplitRunsByLine(runs);
                bool uniform = true; var lineProps = new List<XElement>();
                foreach (var line in lines)
                {
                    var nw = line.Where(r => r.Text.Trim().Length > 0).ToList();
                    if (nw.Select(r => r.Sig).Distinct().Count() > 1) { uniform = false; break; }
                    lineProps.Add(nw.Count > 0 ? nw[0].Props : (line.Count > 0 ? line[0].Props : null));
                }
                if (uniform && lines.Count >= 2)
                {
                    plan.Layer = 2; plan.Text = text; plan.LineProps = lineProps;
                    plan.BaseProps = MostCommon(runs).Props;
                    return plan;
                }
            }
            // Layer 3: tag spans that differ from the base signature.
            var baseRun = MostCommon(runs);
            plan.BaseProps = baseRun.Props;
            string bsig = baseRun.Sig;
            var segs = new List<Tuple<string, string, XElement>>(); // sig, text, props
            foreach (var r in runs)
            {
                string sig = r.Text.Trim().Length == 0 && segs.Count > 0 ? segs[segs.Count - 1].Item1 : r.Sig;
                XElement props = r.Text.Trim().Length == 0 && segs.Count > 0 ? segs[segs.Count - 1].Item3 : r.Props;
                if (segs.Count > 0 && segs[segs.Count - 1].Item1 == sig) segs[segs.Count - 1] = Tuple.Create(sig, segs[segs.Count - 1].Item2 + r.Text, segs[segs.Count - 1].Item3);
                else segs.Add(Tuple.Create(sig, r.Text, props));
            }
            int k = segs.Count(s => s.Item1 != bsig);
            if (k > 6)
            {
                plan.Layer = 3; plan.Text = text; plan.PresetFallback = true; return plan;
            }
            var sb = new StringBuilder(); int idx = 0;
            foreach (var s in segs)
            {
                if (s.Item1 == bsig) { sb.Append(s.Item2); continue; }
                idx++; string id = "s" + idx.ToString(CultureInfo.InvariantCulture);
                // keep surrounding whitespace outside the tag
                string inner = s.Item2; string lead = inner.Substring(0, inner.Length - inner.TrimStart().Length); string trail = inner.Substring(inner.TrimEnd().Length);
                if (inner.Trim().Length == 0) { sb.Append(inner); idx--; continue; }
                sb.Append(lead).Append("⟪").Append(id).Append("⟫").Append(inner.Trim()).Append("⟪/").Append(id).Append("⟫").Append(trail);
                plan.StyleIds.Add(id); plan.StyleMap[id] = s.Item3;
            }
            plan.Layer = 3; plan.Text = sb.ToString();
            return plan;
        }

        static Run MostCommon(List<Run> runs)
        {
            var groups = runs.Where(r => r.Text.Trim().Length > 0).GroupBy(r => r.Sig).Select(g => new { g.Key, Len = g.Sum(x => x.Text.Trim().Length), First = g.First() }).OrderByDescending(g => g.Len).ToList();
            return groups.Count > 0 ? groups[0].First : runs[0];
        }

        static List<List<Run>> SplitRunsByLine(List<Run> runs)
        {
            var lines = new List<List<Run>>(); var cur = new List<Run>();
            foreach (var r in runs)
            {
                var parts = r.Text.Split('\n');
                for (int i = 0; i < parts.Length; i++)
                {
                    if (i > 0) { lines.Add(cur); cur = new List<Run>(); }
                    if (parts[i].Length > 0) cur.Add(new Run(parts[i], r.Props, r.Drawing) { Sig = r.Sig });
                }
            }
            lines.Add(cur);
            return lines;
        }

        static readonly Regex TagRe = new Regex("⟪(/?)s(\\d+)⟫");
        public static string StripTags(string s) { return TagRe.Replace(s ?? "", ""); }

        // Build output runs from the translated text. Returns null props for runs that use the base/cell format.
        public static List<Run> Map(RichPlan plan, string translated, out bool fallback)
        {
            fallback = plan.PresetFallback;
            var outRuns = new List<Run>();
            if (plan.Layer == 2)
            {
                string clean = StripTags(translated);
                var lines = clean.Split('\n');
                if (lines.Length == plan.LineProps.Count)
                {
                    for (int i = 0; i < lines.Length; i++) outRuns.Add(new Run(lines[i] + (i < lines.Length - 1 ? "\n" : ""), plan.LineProps[i], plan.Drawing));
                    return Merge(outRuns);
                }
                fallback = true;
                outRuns.Add(new Run(clean, plan.BaseProps, plan.Drawing)); return outRuns;
            }
            if (plan.Layer == 3 && !plan.PresetFallback && plan.StyleIds.Count > 0)
            {
                var ms = TagRe.Matches(translated ?? "");
                bool ok = true; string open = null; var seen = new HashSet<string>();
                foreach (Match m in ms)
                {
                    string id = "s" + m.Groups[2].Value; bool close = m.Groups[1].Value == "/";
                    if (!plan.StyleMap.ContainsKey(id)) { ok = false; break; }
                    if (!close) { if (open != null || seen.Contains(id)) { ok = false; break; } open = id; }
                    else { if (open != id) { ok = false; break; } seen.Add(id); open = null; }
                }
                if (ok && open == null && seen.Count == plan.StyleIds.Count)
                {
                    int pos = 0; string cur = null;
                    foreach (Match m in ms)
                    {
                        string seg = translated.Substring(pos, m.Index - pos);
                        if (seg.Length > 0) outRuns.Add(new Run(seg, cur == null ? plan.BaseProps : plan.StyleMap[cur], plan.Drawing));
                        cur = m.Groups[1].Value == "/" ? null : "s" + m.Groups[2].Value;
                        pos = m.Index + m.Length;
                    }
                    if (pos < translated.Length) outRuns.Add(new Run(translated.Substring(pos), plan.BaseProps, plan.Drawing));
                    return Merge(outRuns);
                }
                fallback = true;
            }
            outRuns.Add(new Run(StripTags(translated), plan.BaseProps, plan.Drawing));
            return outRuns;
        }

        static List<Run> Merge(List<Run> runs)
        {
            var o = new List<Run>();
            foreach (var r in runs)
            {
                if (r.Text.Length == 0) continue;
                if (o.Count > 0 && object.ReferenceEquals(o[o.Count - 1].Props, r.Props)) o[o.Count - 1].Text += r.Text;
                else o.Add(new Run(r.Text, r.Props, r.Drawing));
            }
            return o;
        }

        // SpreadsheetML <rPr> for ja_to_en: drop rFont/charset/family/scheme, set Arial; keep b/i/u/strike/vertAlign/color/sz.
        public static XElement SmlProps(XElement src, bool arial, double? newSize, double? origSize)
        {
            var r = src == null ? new XElement(NS.S + "rPr") : new XElement(src);
            if (arial)
            {
                foreach (var n in new[] { "rFont", "charset", "family", "scheme" }) r.Elements(NS.S + n).Remove();
                r.Add(new XElement(NS.S + "rFont", new XAttribute("val", "Arial")));
                r.Add(new XElement(NS.S + "family", new XAttribute("val", "2")));
            }
            if (newSize.HasValue)
            {
                var sz = r.Element(NS.S + "sz");
                double baseSz = origSize.HasValue ? origSize.Value : newSize.Value;
                double cur = sz != null ? double.Parse(Util.Attr(sz, "val"), CultureInfo.InvariantCulture) : baseSz;
                double scaled = Math.Max(1, Math.Round((cur * newSize.Value / baseSz) * 2, MidpointRounding.AwayFromZero) / 2.0);
                r.Elements(NS.S + "sz").Remove();
                r.Add(new XElement(NS.S + "sz", new XAttribute("val", scaled.ToString(CultureInfo.InvariantCulture))));
            }
            return Sort(r, SmlOrder);
        }

        public static XElement Sort(XElement e, string[] order)
        {
            var kids = e.Elements().ToList();
            var sorted = kids.OrderBy(k => { int i = Array.IndexOf(order, k.Name.LocalName); return i < 0 ? 999 : i; }).ToList();
            foreach (var k in kids) k.Remove();
            foreach (var k in sorted) e.Add(k);
            return e;
        }

        public static XElement DmlProps(XElement src, bool arial, bool english)
        {
            var r = src == null ? new XElement(NS.A + "rPr") : new XElement(src);
            if (english) { r.SetAttributeValue("lang", "en-US"); }
            if (arial)
            {
                r.Elements(NS.A + "latin").Remove();
                var latin = new XElement(NS.A + "latin", new XAttribute("typeface", "Arial"));
                XElement before = r.Elements().FirstOrDefault(k => Array.IndexOf(DmlTail, k.Name.LocalName) >= 0);
                if (before != null) before.AddBeforeSelf(latin); else r.Add(latin);
            }
            return r;
        }

        // Plain-text and runs readers
        public static List<Run> SmlRuns(XElement si)
        {
            var runs = new List<Run>();
            if (si == null) return runs;
            var rs = si.Elements(NS.S + "r").ToList();
            if (rs.Count == 0)
            {
                var t = si.Element(NS.S + "t");
                runs.Add(new Run(t == null ? "" : t.Value, null, false));
                return runs;
            }
            foreach (var r in rs) { var t = r.Element(NS.S + "t"); runs.Add(new Run(t == null ? "" : t.Value, r.Element(NS.S + "rPr"), false)); }
            return runs;
        }
        public static string SmlText(XElement si) { return string.Concat(SmlRuns(si).Select(r => r.Text).ToArray()); }

        public static XElement BuildSml(XName container, List<Run> runs, bool arial, double? newSize, double? origSize, bool keepRunsWhenSingle)
        {
            // rPr-less runs use the cell font (cloned to Arial / new size through the xf), so they stay rPr-less.
            var si = new XElement(container);
            if (runs.Count == 0 || (runs.Count == 1 && runs[0].Props == null)) { si.Add(Util.MakeT(NS.S + "t", runs.Count > 0 ? runs[0].Text : "")); return si; }
            foreach (var r in runs)
            {
                var re = new XElement(NS.S + "r");
                if (r.Props != null) re.Add(SmlProps(r.Props, arial, newSize, origSize));
                re.Add(Util.MakeT(NS.S + "t", r.Text));
                si.Add(re);
            }
            return si;
        }

        public static List<Run> DmlParagraphRuns(XElement p)
        {
            var runs = new List<Run>();
            foreach (var k in p.Elements())
            {
                if (k.Name == NS.A + "r") { var t = k.Element(NS.A + "t"); runs.Add(new Run(t == null ? "" : t.Value, k.Element(NS.A + "rPr"), true)); }
                else if (k.Name == NS.A + "br") runs.Add(new Run("\n", k.Element(NS.A + "rPr"), true));
                else if (k.Name == NS.A + "fld") { var t = k.Element(NS.A + "t"); runs.Add(new Run(t == null ? "" : t.Value, k.Element(NS.A + "rPr"), true)); }
            }
            return runs;
        }

        public static void RebuildDmlParagraph(XElement p, List<Run> runs, bool arial, bool english)
        {
            var pPr = p.Element(NS.A + "pPr"); var end = p.Element(NS.A + "endParaRPr");
            foreach (var k in p.Elements().Where(k => k.Name == NS.A + "r" || k.Name == NS.A + "br" || k.Name == NS.A + "fld").ToList()) k.Remove();
            var anchor = end;
            foreach (var r in runs)
            {
                var parts = r.Text.Split('\n');
                for (int i = 0; i < parts.Length; i++)
                {
                    if (i > 0) { var br = new XElement(NS.A + "br", DmlProps(r.Props, arial, english)); if (anchor != null) anchor.AddBeforeSelf(br); else p.Add(br); }
                    if (parts[i].Length == 0) continue;
                    var re = new XElement(NS.A + "r", DmlProps(r.Props, arial, english), new XElement(NS.A + "t", Util.CleanXmlText(parts[i])));
                    if (anchor != null) anchor.AddBeforeSelf(re); else p.Add(re);
                }
            }
        }
    }

    // =====================================================================================================
    // Workbook model
    // =====================================================================================================
    public class SheetInfo
    {
        public string Name, Path, State, RelId, SheetId; public int Index; public bool IsWorksheet = true;
        public XDocument Doc;
        public Dictionary<long, XElement> Cells = new Dictionary<long, XElement>();
        public HashSet<int> HiddenRows = new HashSet<int>();
        public Dictionary<int, double> CustomHeights = new Dictionary<int, double>();
        public List<double[]> Cols = new List<double[]>(); // min,max,width,hidden
        public double DefaultColWidth = 8.43, DefaultRowHeight = 15;
        public List<Rect> Merges = new List<Rect>();
        public int MaxRow, MaxCol;
        public bool Protected;
        public Dictionary<string, string> RelTarget = new Dictionary<string, string>();
        public Dictionary<string, string> RelType = new Dictionary<string, string>();
        public List<Tuple<Rect, string>> Protect = new List<Tuple<Rect, string>>();
        public Dictionary<string, Tuple<string, int, int>> SharedFormulas = new Dictionary<string, Tuple<string, int, int>>();
        public static long Key(int r, int c) { return (long)r * 20000L + c; }
        public XElement Cell(int r, int c) { XElement e; return Cells.TryGetValue(Key(r, c), out e) ? e : null; }
        public bool ColHidden(int c) { foreach (var x in Cols) if (c >= x[0] && c <= x[1]) return x[3] > 0; return false; }
        public double ColWidth(int c) { foreach (var x in Cols) if (c >= x[0] && c <= x[1]) return x[2] > 0 ? x[2] : DefaultColWidth; return DefaultColWidth; }
        public Rect? MergeAt(int r, int c) { foreach (var m in Merges) if (m.Contains(r, c)) return m; return null; }
        public IEnumerable<string> PathsOfType(string suffix) { foreach (var kv in RelType) if (kv.Value.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)) yield return RelTarget[kv.Key]; }
    }

    public class TableInfo { public string Name, DisplayName, Sheet; public Rect Ref; public int HeaderRows = 1, TotalsRows; public List<string> Columns = new List<string>(); }

    public class Book
    {
        public RawZip Zip;
        public string WbPath = "xl/workbook.xml";
        public XDocument Wb;
        public List<SheetInfo> Sheets = new List<SheetInfo>();
        public Dictionary<string, SheetInfo> SheetByName = new Dictionary<string, SheetInfo>(StringComparer.OrdinalIgnoreCase);
        public string SstPath, StylesPath;
        public XDocument Sst, Styles;
        public List<XElement> SstItems = new List<XElement>();
        public Dictionary<string, List<string>> Names = new Dictionary<string, List<string>>(StringComparer.OrdinalIgnoreCase);
        public List<TableInfo> Tables = new List<TableInfo>();
        public bool HasMacros;
        public Dictionary<string, XDocument> Parts = new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);
        internal readonly HashSet<string> LocalizedFormats = new HashSet<string>();
        public HashSet<string> Modified = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        public XDocument Part(string path)
        {
            XDocument d; if (Parts.TryGetValue(path, out d)) return d;
            var bytes = Zip.Read(path); if (bytes == null) return null;
            d = Util.LoadXml(bytes); Parts[path] = d; return d;
        }

        public Dictionary<string, Tuple<string, string>> Rels(string part)
        {
            var map = new Dictionary<string, Tuple<string, string>>();
            string rp = part.Length == 0 ? "_rels/.rels" : Util.RelsPath(part);
            if (!Zip.Has(rp)) return map;
            var doc = Part(rp); if (doc == null) return map;
            foreach (var r in doc.Root.Elements(NS.PR + "Relationship"))
            {
                if (Util.Attr(r, "TargetMode") == "External") continue;
                map[Util.Attr(r, "Id")] = Tuple.Create(Util.ResolveTarget(part, Util.Attr(r, "Target")), Util.Attr(r, "Type") ?? "");
            }
            return map;
        }

        public static Book Load(byte[] data)
        {
            var b = new Book(); b.Zip = RawZip.Load(data);
            foreach (var kv in b.Rels("")) if (kv.Value.Item2.EndsWith("/officeDocument")) b.WbPath = kv.Value.Item1;
            if (!b.Zip.Has(b.WbPath)) throw new InvalidDataException("workbook.xml missing");
            b.Wb = b.Part(b.WbPath);
            b.HasMacros = b.Zip.Has("xl/vbaProject.bin");
            var wbRels = b.Rels(b.WbPath);
            foreach (var kv in wbRels)
            {
                if (kv.Value.Item2.EndsWith("/sharedStrings")) b.SstPath = kv.Value.Item1;
                if (kv.Value.Item2.EndsWith("/styles")) b.StylesPath = kv.Value.Item1;
            }
            if (b.SstPath != null && b.Zip.Has(b.SstPath)) { b.Sst = b.Part(b.SstPath); b.SstItems = b.Sst.Root.Elements(NS.S + "si").ToList(); } else b.SstPath = null;
            if (b.StylesPath != null && b.Zip.Has(b.StylesPath)) b.Styles = b.Part(b.StylesPath); else b.StylesPath = null;
            var dn = b.Wb.Root.Element(NS.S + "definedNames");
            if (dn != null) foreach (var n in dn.Elements(NS.S + "definedName"))
                {
                    string name = Util.Attr(n, "name"); if (name == null) continue;
                    List<string> l; if (!b.Names.TryGetValue(name, out l)) { l = new List<string>(); b.Names[name] = l; }
                    l.Add(n.Value);
                }
            int idx = 0;
            var sheetsEl = b.Wb.Root.Element(NS.S + "sheets");
            if (sheetsEl != null) foreach (var s in sheetsEl.Elements(NS.S + "sheet"))
                {
                    var si = new SheetInfo();
                    si.Name = Util.Attr(s, "name"); si.SheetId = Util.Attr(s, "sheetId"); si.State = Util.Attr(s, "state") ?? "visible"; si.RelId = Util.Attr(s, NS.R + "id"); si.Index = idx++;
                    Tuple<string, string> t;
                    if (si.RelId != null && wbRels.TryGetValue(si.RelId, out t)) { si.Path = t.Item1; si.IsWorksheet = t.Item2.EndsWith("/worksheet"); }
                    b.Sheets.Add(si); b.SheetByName[si.Name] = si;
                    if (si.IsWorksheet && si.Path != null && b.Zip.Has(si.Path)) b.LoadSheet(si); else si.IsWorksheet = false;
                }
            foreach (var s in b.Sheets) if (s.IsWorksheet) b.LoadTables(s);
            return b;
        }

        void LoadSheet(SheetInfo s)
        {
            s.Doc = Part(s.Path);
            var ws = s.Doc.Root;
            foreach (var kv in Rels(s.Path)) { s.RelTarget[kv.Key] = kv.Value.Item1; s.RelType[kv.Key] = kv.Value.Item2; }
            var fmt = ws.Element(NS.S + "sheetFormatPr");
            if (fmt != null)
            {
                double d;
                if (double.TryParse(Util.Attr(fmt, "defaultColWidth"), NumberStyles.Float, CultureInfo.InvariantCulture, out d)) s.DefaultColWidth = d;
                else if (double.TryParse(Util.Attr(fmt, "baseColWidth"), NumberStyles.Float, CultureInfo.InvariantCulture, out d)) s.DefaultColWidth = d + 0.71;
                if (double.TryParse(Util.Attr(fmt, "defaultRowHeight"), NumberStyles.Float, CultureInfo.InvariantCulture, out d)) s.DefaultRowHeight = d;
            }
            var cols = ws.Element(NS.S + "cols");
            if (cols != null) foreach (var c in cols.Elements(NS.S + "col"))
                {
                    double w = 0; double.TryParse(Util.Attr(c, "width"), NumberStyles.Float, CultureInfo.InvariantCulture, out w);
                    string h = Util.Attr(c, "hidden");
                    s.Cols.Add(new double[] { int.Parse(Util.Attr(c, "min")), int.Parse(Util.Attr(c, "max")), w, (h == "1" || h == "true") ? 1 : 0 });
                }
            var sd = ws.Element(NS.S + "sheetData");
            if (sd != null)
            {
                int lastRow = 0;
                foreach (var row in sd.Elements(NS.S + "row"))
                {
                    int r = 0; if (!int.TryParse(Util.Attr(row, "r"), out r)) r = lastRow + 1; lastRow = r;
                    string h = Util.Attr(row, "hidden"); if (h == "1" || h == "true") s.HiddenRows.Add(r);
                    string ch = Util.Attr(row, "customHeight");
                    double ht; if ((ch == "1" || ch == "true") && double.TryParse(Util.Attr(row, "ht"), NumberStyles.Float, CultureInfo.InvariantCulture, out ht)) s.CustomHeights[r] = ht;
                    int lastCol = 0;
                    foreach (var c in row.Elements(NS.S + "c"))
                    {
                        int rr, cc;
                        if (!Util.ParseCell(Util.Attr(c, "r"), out rr, out cc)) { rr = r; cc = lastCol + 1; }
                        lastCol = cc;
                        s.Cells[SheetInfo.Key(rr, cc)] = c;
                        if (rr > s.MaxRow) s.MaxRow = rr;
                        if (cc > s.MaxCol) s.MaxCol = cc;
                        var f = c.Element(NS.S + "f");
                        if (f != null && Util.Attr(f, "t") == "shared" && Util.Attr(f, "ref") != null && f.Value.Length > 0)
                            s.SharedFormulas[Util.Attr(f, "si") ?? ""] = Tuple.Create(f.Value, rr, cc);
                    }
                }
            }
            var mc = ws.Element(NS.S + "mergeCells");
            if (mc != null) foreach (var m in mc.Elements(NS.S + "mergeCell")) { Rect r; if (Util.ParseRange(Util.Attr(m, "ref"), out r)) s.Merges.Add(r); }
            s.Protected = ws.Element(NS.S + "sheetProtection") != null;
            if (s.MaxRow == 0) s.MaxRow = 1;
            if (s.MaxCol == 0) s.MaxCol = 1;
        }

        void LoadTables(SheetInfo s)
        {
            foreach (var p in s.PathsOfType("/table"))
            {
                var d = Part(p); if (d == null) continue;
                var t = new TableInfo(); t.Sheet = s.Name; t.Name = Util.Attr(d.Root, "name"); t.DisplayName = Util.Attr(d.Root, "displayName");
                Rect r; if (!Util.ParseRange(Util.Attr(d.Root, "ref"), out r)) continue; t.Ref = r;
                int hr; if (int.TryParse(Util.Attr(d.Root, "headerRowCount"), out hr)) t.HeaderRows = hr;
                int tr; if (int.TryParse(Util.Attr(d.Root, "totalsRowCount"), out tr)) t.TotalsRows = tr;
                var tcs = d.Root.Element(NS.S + "tableColumns");
                if (tcs != null) foreach (var tc in tcs.Elements(NS.S + "tableColumn")) t.Columns.Add(Util.Attr(tc, "name") ?? "");
                Tables.Add(t);
            }
        }

        public string CellText(XElement c)
        {
            if (c == null) return null;
            string t = Util.Attr(c, "t");
            if (t == "s")
            {
                var v = c.Element(NS.S + "v"); int i;
                if (v != null && int.TryParse(v.Value, out i) && i >= 0 && i < SstItems.Count) return Rich.SmlText(SstItems[i]);
                return null;
            }
            if (t == "inlineStr") return Rich.SmlText(c.Element(NS.S + "is"));
            if (t == "str") { var v = c.Element(NS.S + "v"); return v == null ? null : v.Value; }
            return null;
        }
        public bool CellHasValue(XElement c)
        {
            if (c == null) return false;
            if (c.Element(NS.S + "f") != null) return true;
            var v = c.Element(NS.S + "v"); if (v != null && v.Value.Length > 0) return true;
            return c.Element(NS.S + "is") != null;
        }

        // ---- styles
        public List<XElement> Fonts() { var f = Styles == null ? null : Styles.Root.Element(NS.S + "fonts"); return f == null ? new List<XElement>() : f.Elements(NS.S + "font").ToList(); }
        public List<XElement> CellXfs() { var f = Styles == null ? null : Styles.Root.Element(NS.S + "cellXfs"); return f == null ? new List<XElement>() : f.Elements(NS.S + "xf").ToList(); }
        public XElement FontOfStyle(int s)
        {
            var xfs = CellXfs(); if (xfs.Count == 0) return null; if (s < 0 || s >= xfs.Count) s = 0;
            int fid = 0; int.TryParse(Util.Attr(xfs[s], "fontId"), out fid);
            var fonts = Fonts(); return fid >= 0 && fid < fonts.Count ? fonts[fid] : null;
        }
        public double FontSize(int s)
        {
            var f = FontOfStyle(s); if (f == null) return 11;
            var sz = f.Element(NS.S + "sz"); double d;
            return sz != null && double.TryParse(Util.Attr(sz, "val"), NumberStyles.Float, CultureInfo.InvariantCulture, out d) ? d : 11;
        }
        public bool StyleWraps(int s)
        {
            var xfs = CellXfs(); if (s < 0 || s >= xfs.Count) return false;
            var al = xfs[s].Element(NS.S + "alignment"); string w = Util.Attr(al, "wrapText"); return w == "1" || w == "true";
        }
        public static int StyleIndex(XElement c) { int s = 0; int.TryParse(Util.Attr(c, "s"), out s); return s; }

        readonly Dictionary<string, int> xfCache = new Dictionary<string, int>();
        readonly Dictionary<string, int> fontCache = new Dictionary<string, int>();
        public int CloneXf(int s, bool arial, double? size, bool wrap)
        {
            if (Styles == null) return s;
            if (!arial && !size.HasValue && !wrap) return s;
            string key = s + "|" + arial + "|" + (size.HasValue ? size.Value.ToString(CultureInfo.InvariantCulture) : "") + "|" + wrap;
            int found; if (xfCache.TryGetValue(key, out found)) return found;
            var cellXfs = Styles.Root.Element(NS.S + "cellXfs");
            var xfs = cellXfs.Elements(NS.S + "xf").ToList();
            if (s < 0 || s >= xfs.Count) s = 0;
            var xf = new XElement(xfs[s]);
            if (arial || size.HasValue)
            {
                int fid = 0; int.TryParse(Util.Attr(xf, "fontId"), out fid);
                int nf = CloneFont(fid, arial, size);
                xf.SetAttributeValue("fontId", nf); xf.SetAttributeValue("applyFont", "1");
            }
            if (wrap)
            {
                var al = xf.Element(NS.S + "alignment");
                if (al == null) { al = new XElement(NS.S + "alignment"); xf.AddFirst(al); }
                al.SetAttributeValue("wrapText", "1");
                if (al.Attribute("shrinkToFit") != null) al.Attribute("shrinkToFit").Remove();
                xf.SetAttributeValue("applyAlignment", "1");
            }
            return KeepXf(cellXfs, xfs, xf, key);
        }
        // 収め込み用：文字の大きさと配置（折返し・縮小表示・回転）だけを替える。フォント名・罫線・塗り・表示形式は元のまま。
        public int FitXf(int s, double? size, bool wrap, bool shrink, int? rotation)
        {
            if (Styles == null) return s;
            string key = "fit|" + s + "|" + (size.HasValue ? size.Value.ToString(CultureInfo.InvariantCulture) : "") + "|" + wrap + "|" + shrink + "|" + rotation;
            int found; if (xfCache.TryGetValue(key, out found)) return found;
            var cellXfs = Styles.Root.Element(NS.S + "cellXfs");
            var xfs = cellXfs.Elements(NS.S + "xf").ToList();
            if (s < 0 || s >= xfs.Count) s = 0;
            var xf = new XElement(xfs[s]);
            if (size.HasValue)
            {
                int fid = 0; int.TryParse(Util.Attr(xf, "fontId"), out fid);
                xf.SetAttributeValue("fontId", CloneFont(fid, false, size)); xf.SetAttributeValue("applyFont", "1");
            }
            var al = xf.Element(NS.S + "alignment"); string w = Util.Attr(al, "wrapText"), k = Util.Attr(al, "shrinkToFit");
            if (wrap != (w == "1" || w == "true") || shrink != (k == "1" || k == "true") || rotation.HasValue)
            {
                if (al == null) { al = new XElement(NS.S + "alignment"); xf.AddFirst(al); }
                al.SetAttributeValue("wrapText", wrap ? "1" : null); al.SetAttributeValue("shrinkToFit", shrink ? "1" : null);
                if (rotation.HasValue) al.SetAttributeValue("textRotation", rotation.Value.ToString(CultureInfo.InvariantCulture));
                xf.SetAttributeValue("applyAlignment", "1");
            }
            return KeepXf(cellXfs, xfs, xf, key);
        }
        int KeepXf(XElement cellXfs, List<XElement> xfs, XElement xf, string key)
        {
            Rich.Sort(xf, new[] { "alignment", "protection", "extLst" });
            string xml = xf.ToString(SaveOptions.DisableFormatting);
            for (int i = 0; i < xfs.Count; i++) if (xfs[i].ToString(SaveOptions.DisableFormatting) == xml) { xfCache[key] = i; return i; }
            cellXfs.Add(xf);
            int n = cellXfs.Elements(NS.S + "xf").Count();
            cellXfs.SetAttributeValue("count", n);
            Modified.Add(StylesPath);
            xfCache[key] = n - 1;
            return n - 1;
        }
        int CloneFont(int fid, bool arial, double? size)
        {
            var fontsEl = Styles.Root.Element(NS.S + "fonts");
            var fonts = fontsEl.Elements(NS.S + "font").ToList();
            var f = new XElement(fid >= 0 && fid < fonts.Count ? fonts[fid] : new XElement(NS.S + "font"));
            if (arial)
            {
                foreach (var n in new[] { "name", "family", "charset", "scheme" }) f.Elements(NS.S + n).Remove();
                f.Add(new XElement(NS.S + "name", new XAttribute("val", "Arial")));
                f.Add(new XElement(NS.S + "family", new XAttribute("val", "2")));
            }
            if (size.HasValue) { f.Elements(NS.S + "sz").Remove(); f.Add(new XElement(NS.S + "sz", new XAttribute("val", size.Value.ToString(CultureInfo.InvariantCulture)))); }
            Rich.Sort(f, Rich.FontOrder);
            string xml = f.ToString(SaveOptions.DisableFormatting);
            int c; if (fontCache.TryGetValue(xml, out c)) return c;
            for (int i = 0; i < fonts.Count; i++) if (fonts[i].ToString(SaveOptions.DisableFormatting) == xml) { fontCache[xml] = i; return i; }
            fontsEl.Add(f);
            int n2 = fontsEl.Elements(NS.S + "font").Count();
            fontsEl.SetAttributeValue("count", n2);
            Modified.Add(StylesPath);
            fontCache[xml] = n2 - 1;
            return n2 - 1;
        }

        readonly Dictionary<string, int> sstNew = new Dictionary<string, int>();
        public int AppendSst(XElement si)
        {
            string key = si.ToString(SaveOptions.DisableFormatting);
            int i; if (sstNew.TryGetValue(key, out i)) return i;
            // The parsed document is not re-serialized: new <si> are spliced as text (see SstBytes) so that
            // every existing entry stays byte-identical (including raw CR/LF that XML parsing would normalize).
            SstItems.Add(si);
            SstAppended.Add(si);
            i = SstItems.Count - 1;
            sstNew[key] = i;
            Modified.Add(SstPath);
            return i;
        }
        public readonly List<XElement> SstAppended = new List<XElement>();

        public byte[] SstBytes()
        {
            byte[] raw = Zip.Read(SstPath);
            bool bom = raw.Length >= 3 && raw[0] == 0xEF && raw[1] == 0xBB && raw[2] == 0xBF;
            string text = new UTF8Encoding(false).GetString(raw, bom ? 3 : 0, raw.Length - (bom ? 3 : 0));
            var sb = new StringBuilder();
            foreach (var si in SstAppended)
            {
                string x = si.ToString(SaveOptions.DisableFormatting).Replace(" xmlns=\"" + NS.S.NamespaceName + "\"", "");
                sb.Append(x);
            }
            int end = text.LastIndexOf("</sst>", StringComparison.Ordinal);
            int selfClose = -1;
            if (end < 0) { var m0 = Regex.Match(text, @"<sst\b[^>]*/>"); if (!m0.Success) throw new InvalidDataException("sharedStrings root not found"); selfClose = m0.Index + m0.Length - 2; }
            string result;
            if (selfClose >= 0) result = text.Substring(0, selfClose) + ">" + sb.ToString() + "</sst>" + text.Substring(selfClose + 2);
            else result = text.Substring(0, end) + sb.ToString() + text.Substring(end);
            var root = Regex.Match(result, @"<sst\b[^>]*>");
            string tag = root.Value;
            string newTag = Regex.IsMatch(tag, @"\buniqueCount=""\d+""") ? Regex.Replace(tag, @"\buniqueCount=""\d+""", "uniqueCount=\"" + SstItems.Count.ToString(CultureInfo.InvariantCulture) + "\"") : tag;
            result = result.Substring(0, root.Index) + newTag + result.Substring(root.Index + root.Length);
            var body = new UTF8Encoding(false).GetBytes(result);
            if (!bom) return body;
            var withBom = new byte[body.Length + 3]; withBom[0] = 0xEF; withBom[1] = 0xBB; withBom[2] = 0xBF; Array.Copy(body, 0, withBom, 3, body.Length);
            return withBom;
        }
    }

    // =====================================================================================================
    // Formula reference analysis (lookup keys / criteria ranges)
    // =====================================================================================================
    public static class Formula
    {
        public class Tok { public string Kind, Text, Sheet; public bool External; }
        class Frame { public string Name; public List<List<Tok>> Args = new List<List<Tok>>(); public Frame(string n) { Name = n; Args.Add(new List<Tok>()); } public List<Tok> Cur { get { return Args[Args.Count - 1]; } } }

        static bool WordChar(char ch) { return char.IsLetterOrDigit(ch) || ch == '_' || ch == '.' || ch == '$' || ch == ':' || ch == '!' || ch == '\\' || ch > 127; }
        static readonly Regex RefRe = new Regex(@"^(\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)$");

        public static List<Tok> Tokenize(string f)
        {
            var list = new List<Tok>(); int i = 0, n = f.Length;
            while (i < n)
            {
                char ch = f[i];
                if (ch == '"') { i++; while (i < n) { if (f[i] == '"') { if (i + 1 < n && f[i + 1] == '"') { i += 2; continue; } i++; break; } i++; } list.Add(new Tok { Kind = "other" }); continue; }
                if (ch == '{') { while (i < n && f[i] != '}') i++; i++; continue; }
                if (ch == '(') { list.Add(new Tok { Kind = "open" }); i++; continue; }
                if (ch == ')') { list.Add(new Tok { Kind = "close" }); i++; continue; }
                if (ch == ',') { list.Add(new Tok { Kind = "comma" }); i++; continue; }
                if (ch == '#') { i++; while (i < n && (char.IsLetterOrDigit(f[i]) || f[i] == '/' || f[i] == '!' || f[i] == '?')) i++; continue; }
                if (ch == '\'')
                {
                    var sb = new StringBuilder(); i++;
                    while (i < n) { if (f[i] == '\'') { if (i + 1 < n && f[i + 1] == '\'') { sb.Append('\''); i += 2; continue; } i++; break; } sb.Append(f[i]); i++; }
                    string sheet = sb.ToString(); bool ext = sheet.StartsWith("[");
                    if (i < n && f[i] == '!') { i++; int st = i; while (i < n && WordChar(f[i])) i++; list.Add(new Tok { Kind = "ref", Sheet = sheet, Text = f.Substring(st, i - st), External = ext }); }
                    continue;
                }
                if (ch == '[')
                {
                    int depth = 0, st = i;
                    while (i < n) { if (f[i] == '[') depth++; else if (f[i] == ']') { depth--; if (depth == 0) { i++; break; } } i++; }
                    string inner = f.Substring(st, i - st);
                    if (Regex.IsMatch(inner, @"^\[\d+\]$")) { while (i < n && WordChar(f[i])) i++; list.Add(new Tok { Kind = "other", External = true }); continue; }
                    list.Add(new Tok { Kind = "sref", Text = inner, Sheet = "" }); continue;
                }
                if (WordChar(ch))
                {
                    int st = i; while (i < n && WordChar(f[i])) i++;
                    string w = f.Substring(st, i - st);
                    if (i < n && f[i] == '(') { list.Add(new Tok { Kind = "func", Text = w }); i++; continue; }
                    if (i < n && f[i] == '[')
                    {
                        int depth = 0, s2 = i;
                        while (i < n) { if (f[i] == '[') depth++; else if (f[i] == ']') { depth--; if (depth == 0) { i++; break; } } i++; }
                        list.Add(new Tok { Kind = "sref", Sheet = w, Text = f.Substring(s2, i - s2) }); continue;
                    }
                    string sheet = null; string refText = w;
                    int bang = w.LastIndexOf('!');
                    if (bang > 0) { sheet = w.Substring(0, bang); refText = w.Substring(bang + 1); }
                    if (RefRe.IsMatch(refText)) list.Add(new Tok { Kind = "ref", Sheet = sheet, Text = refText });
                    else if (Regex.IsMatch(w, @"^[\d\.]+([eE][\d]+)?$") || w.Equals("TRUE", StringComparison.OrdinalIgnoreCase) || w.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) list.Add(new Tok { Kind = "other" });
                    else list.Add(new Tok { Kind = "name", Text = w, Sheet = sheet });
                    continue;
                }
                i++;
            }
            return list;
        }

        static int ShiftPart(string part, int delta, bool isCol, out bool ok)
        {
            ok = true; bool abs = part.StartsWith("$"); string p = part.TrimStart('$');
            if (isCol) { int c = Util.ColToNum(p); if (c <= 0) ok = false; return abs ? c : c + delta; }
            int r; if (!int.TryParse(p, out r)) ok = false; return abs ? r : r + delta;
        }

        static bool CellPart(string s, int dr, int dc, out int row, out int col)
        {
            row = 0; col = 0;
            var m = Regex.Match(s, @"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$");
            if (!m.Success) return false;
            col = Util.ColToNum(m.Groups[2].Value); if (m.Groups[1].Value.Length == 0) col += dc;
            row = int.Parse(m.Groups[4].Value, CultureInfo.InvariantCulture); if (m.Groups[3].Value.Length == 0) row += dr;
            return row > 0 && col > 0;
        }

        public static List<Tuple<string, Rect>> Resolve(Book b, SheetInfo host, Tok t, int dr, int dc, int depth)
        {
            var res = new List<Tuple<string, Rect>>();
            if (t.External || depth > 4) return res;
            if (t.Kind == "ref")
            {
                string sheetName = t.Sheet ?? host.Name; SheetInfo sh;
                if (!b.SheetByName.TryGetValue(sheetName, out sh) || !sh.IsWorksheet) return res;
                var parts = t.Text.Split(':');
                int r1, c1, r2, c2;
                if (parts.Length == 2 && Regex.IsMatch(parts[0], @"^\$?[A-Za-z]{1,3}$"))
                {
                    bool ok1, ok2; c1 = ShiftPart(parts[0], dc, true, out ok1); c2 = ShiftPart(parts[1], dc, true, out ok2);
                    if (ok1 && ok2) res.Add(Tuple.Create(sh.Name, new Rect(1, c1, Math.Max(1, sh.MaxRow), c2)));
                    return res;
                }
                if (parts.Length == 2 && Regex.IsMatch(parts[0], @"^\$?\d+$"))
                {
                    bool ok1, ok2; r1 = ShiftPart(parts[0], dr, false, out ok1); r2 = ShiftPart(parts[1], dr, false, out ok2);
                    if (ok1 && ok2) res.Add(Tuple.Create(sh.Name, new Rect(r1, 1, r2, Math.Max(1, sh.MaxCol))));
                    return res;
                }
                if (!CellPart(parts[0], dr, dc, out r1, out c1)) return res;
                if (parts.Length == 2) { if (!CellPart(parts[1], dr, dc, out r2, out c2)) return res; } else { r2 = r1; c2 = c1; }
                res.Add(Tuple.Create(sh.Name, new Rect(r1, c1, r2, c2)));
                return res;
            }
            if (t.Kind == "name")
            {
                List<string> defs; if (!b.Names.TryGetValue(t.Text, out defs)) return res;
                foreach (var d in defs) foreach (var tk in Tokenize(d)) if (tk.Kind == "ref" || tk.Kind == "name" || tk.Kind == "sref") res.AddRange(Resolve(b, host, tk, 0, 0, depth + 1));
                return res;
            }
            if (t.Kind == "sref")
            {
                TableInfo table = null;
                if (!string.IsNullOrEmpty(t.Sheet)) table = b.Tables.FirstOrDefault(x => string.Equals(x.Name, t.Sheet, StringComparison.OrdinalIgnoreCase) || string.Equals(x.DisplayName, t.Sheet, StringComparison.OrdinalIgnoreCase));
                if (table == null) return res;
                var cols = new List<string>();
                string inner = t.Text.Length >= 2 ? t.Text.Substring(1, t.Text.Length - 2) : t.Text;
                foreach (Match m in Regex.Matches(inner, @"\[([^\[\]]+)\]")) { string v = m.Groups[1].Value.Trim(); if (!v.StartsWith("#")) cols.Add(v.TrimStart('@')); }
                if (!inner.Contains("[") && inner.Length > 0 && !inner.StartsWith("#")) cols.Add(inner.TrimStart('@'));
                if (cols.Count == 0) { res.Add(Tuple.Create(table.Sheet, table.Ref)); return res; }
                foreach (var c in cols)
                {
                    int ci = table.Columns.FindIndex(x => string.Equals(x, c, StringComparison.OrdinalIgnoreCase));
                    if (ci < 0) { res.Add(Tuple.Create(table.Sheet, table.Ref)); continue; }
                    res.Add(Tuple.Create(table.Sheet, new Rect(table.Ref.R1, table.Ref.C1 + ci, table.Ref.R2, table.Ref.C1 + ci)));
                }
            }
            return res;
        }

        static string Fn(string n) { n = n.ToUpperInvariant(); foreach (var p in new[] { "_XLFN._XLWS.", "_XLFN.", "_XLWS." }) if (n.StartsWith(p)) n = n.Substring(p.Length); return n; }

        public static void Analyze(Book b, SheetInfo host, string formula, int dr, int dc, List<Tuple<string, Rect>> outRects)
        {
            var toks = Tokenize(formula);
            var stack = new List<Frame> { new Frame("") };
            bool expectOpen = false;
            foreach (var t in toks)
            {
                switch (t.Kind)
                {
                    case "func": stack.Add(new Frame(Fn(t.Text))); expectOpen = true; break;
                    case "open": if (expectOpen) expectOpen = false; else stack.Add(new Frame("")); break;
                    case "comma": stack[stack.Count - 1].Args.Add(new List<Tok>()); break;
                    case "close":
                        if (stack.Count > 1)
                        {
                            var f = stack[stack.Count - 1]; stack.RemoveAt(stack.Count - 1);
                            Handle(b, host, f, dr, dc, outRects);
                            foreach (var a in f.Args) stack[stack.Count - 1].Cur.AddRange(a);
                        }
                        break;
                    case "ref": case "name": case "sref": stack[stack.Count - 1].Cur.Add(t); break;
                }
            }
        }

        static IEnumerable<Tuple<string, Rect>> ArgRects(Book b, SheetInfo host, Frame f, int i, int dr, int dc)
        {
            if (i >= f.Args.Count) yield break;
            foreach (var t in f.Args[i]) foreach (var r in Resolve(b, host, t, dr, dc, 0)) yield return r;
        }

        static void Handle(Book b, SheetInfo host, Frame f, int dr, int dc, List<Tuple<string, Rect>> o)
        {
            switch (f.Name)
            {
                case "VLOOKUP":
                    o.AddRange(ArgRects(b, host, f, 0, dr, dc));
                    foreach (var r in ArgRects(b, host, f, 1, dr, dc)) o.Add(Tuple.Create(r.Item1, new Rect(r.Item2.R1, r.Item2.C1, r.Item2.R2, r.Item2.C1)));
                    break;
                case "HLOOKUP":
                    o.AddRange(ArgRects(b, host, f, 0, dr, dc));
                    foreach (var r in ArgRects(b, host, f, 1, dr, dc)) o.Add(Tuple.Create(r.Item1, new Rect(r.Item2.R1, r.Item2.C1, r.Item2.R1, r.Item2.C2)));
                    break;
                case "XLOOKUP": case "MATCH": case "XMATCH": case "LOOKUP":
                case "COUNTIF": case "SUMIF": case "AVERAGEIF":
                    o.AddRange(ArgRects(b, host, f, 0, dr, dc)); o.AddRange(ArgRects(b, host, f, 1, dr, dc)); break;
                case "COUNTIFS":
                    for (int i = 0; i < f.Args.Count; i++) o.AddRange(ArgRects(b, host, f, i, dr, dc)); break;
                case "SUMIFS": case "AVERAGEIFS": case "MAXIFS": case "MINIFS":
                    for (int i = 1; i < f.Args.Count; i++) o.AddRange(ArgRects(b, host, f, i, dr, dc)); break;
            }
        }
    }

    // =====================================================================================================
    // Discovery
    // =====================================================================================================
    public class Item
    {
        public string LocalId, Sheet, Kind, Address, Role, Text, Ctx, ShapeName, PartPath;
        public int SheetIndex, Row, Col;
        public RichPlan Plan;
        public double FontSize = 11;
        public bool TextLinkSource;
        public XElement Cell, Para, ValueElem, CommentText, HfElem;
        public Run AuthorRun;
        public string CommentLead = "";
        public int HfSeg;
    }

    public class Untranslated { public string Sheet, ReasonCode; public List<string> Addresses = new List<string>(); }

    public class Discovery
    {
        public List<Item> Items = new List<Item>();
        public Dictionary<string, Untranslated> Skipped = new Dictionary<string, Untranslated>();
        public Dictionary<string, Dictionary<string, int>> SheetCounts = new Dictionary<string, Dictionary<string, int>>();
        public Dictionary<string, List<string>> SheetTexts = new Dictionary<string, List<string>>();
        public List<Tuple<string, XElement, string>> TxLinks = new List<Tuple<string, XElement, string>>();
        public List<Tuple<string, XElement>> StrRefs = new List<Tuple<string, XElement>>();
        public int JaChars, LatinChars;

        public void Skip(string sheet, string reason, string addr)
        {
            string k = sheet + "\u0001" + reason; Untranslated u;
            if (!Skipped.TryGetValue(k, out u)) { u = new Untranslated { Sheet = sheet, ReasonCode = reason }; Skipped[k] = u; }
            u.Addresses.Add(addr);
        }
        public void Count(string sheet, string key, int n)
        {
            Dictionary<string, int> d; if (!SheetCounts.TryGetValue(sheet, out d)) { d = new Dictionary<string, int>(); SheetCounts[sheet] = d; }
            int v; d.TryGetValue(key, out v); d[key] = v + n;
        }
        public int Get(string sheet, string key) { Dictionary<string, int> d; int v; if (SheetCounts.TryGetValue(sheet, out d) && d.TryGetValue(key, out v)) return v; return 0; }
    }

    public static class Scanner
    {
        public static void BuildProtection(Book b)
        {
            foreach (var s in b.Sheets.Where(x => x.IsWorksheet)) s.Protect.Clear();
            foreach (var s in b.Sheets.Where(x => x.IsWorksheet))
            {
                var rects = new List<Tuple<string, Rect>>();
                foreach (var kv in s.Cells)
                {
                    var f = kv.Value.Element(NS.S + "f"); if (f == null) continue;
                    int r = (int)(kv.Key / 20000L), c = (int)(kv.Key % 20000L);
                    string text = f.Value; int dr = 0, dc = 0;
                    if (Util.Attr(f, "t") == "shared" && text.Length == 0)
                    {
                        Tuple<string, int, int> m; if (!s.SharedFormulas.TryGetValue(Util.Attr(f, "si") ?? "", out m)) continue;
                        text = m.Item1; dr = r - m.Item2; dc = c - m.Item3;
                    }
                    if (text.Length == 0) continue;
                    try { Formula.Analyze(b, s, text, dr, dc, rects); } catch { }
                }
                foreach (var t in rects) { SheetInfo sh; if (b.SheetByName.TryGetValue(t.Item1, out sh)) sh.Protect.Add(Tuple.Create(t.Item2, "formula_lookup_key")); }
            }
            // defined names used as lookup ranges are covered through formulas; tables protect their header rows.
            foreach (var t in b.Tables)
            {
                SheetInfo sh; if (!b.SheetByName.TryGetValue(t.Sheet, out sh) || t.HeaderRows <= 0) continue;
                sh.Protect.Add(Tuple.Create(new Rect(t.Ref.R1, t.Ref.C1, t.Ref.R1 + t.HeaderRows - 1, t.Ref.C2), "table_header"));
            }
            foreach (var s in b.Sheets.Where(x => x.IsWorksheet))
            {
                foreach (var p in s.PathsOfType("/pivotTable"))
                {
                    var d = b.Part(p); if (d == null) continue;
                    var loc = d.Root.Element(NS.S + "location"); Rect r;
                    if (loc != null && Util.ParseRange(Util.Attr(loc, "ref"), out r)) s.Protect.Add(Tuple.Create(r, "pivot_table"));
                    foreach (var rel in b.Rels(p).Values)
                    {
                        if (!rel.Item2.EndsWith("/pivotCacheDefinition")) continue;
                        var cd = b.Part(rel.Item1); if (cd == null) continue;
                        var ws = cd.Root.Descendants(NS.S + "worksheetSource").FirstOrDefault(); if (ws == null) continue;
                        string sheetName = Util.Attr(ws, "sheet"); Rect src; SheetInfo sh;
                        if (sheetName != null && Util.ParseRange(Util.Attr(ws, "ref"), out src) && b.SheetByName.TryGetValue(sheetName, out sh))
                            sh.Protect.Add(Tuple.Create(new Rect(src.R1, src.C1, src.R1, src.C2), "pivot_table"));
                        string nm = Util.Attr(ws, "name");
                        if (nm != null)
                        {
                            var t = b.Tables.FirstOrDefault(x => string.Equals(x.Name, nm, StringComparison.OrdinalIgnoreCase));
                            if (t != null && b.SheetByName.TryGetValue(t.Sheet, out sh)) sh.Protect.Add(Tuple.Create(new Rect(t.Ref.R1, t.Ref.C1, t.Ref.R1, t.Ref.C2), "pivot_table"));
                            List<string> defs;
                            if (b.Names.TryGetValue(nm, out defs)) foreach (var dd in defs) foreach (var tk in Formula.Tokenize(dd)) foreach (var rr in Formula.Resolve(b, s, tk, 0, 0, 0))
                                        if (b.SheetByName.TryGetValue(rr.Item1, out sh)) sh.Protect.Add(Tuple.Create(new Rect(rr.Item2.R1, rr.Item2.C1, rr.Item2.R1, rr.Item2.C2), "pivot_table"));
                        }
                    }
                }
                var dvs = new List<Tuple<string, string>>();
                var dvEl = s.Doc.Root.Element(NS.S + "dataValidations");
                if (dvEl != null) foreach (var dv in dvEl.Elements(NS.S + "dataValidation")) if (Util.Attr(dv, "type") == "list") { var f1 = dv.Element(NS.S + "formula1"); dvs.Add(Tuple.Create(f1 == null ? "" : f1.Value, Util.Attr(dv, "sqref"))); }
                foreach (var dv in s.Doc.Root.Descendants(NS.X14 + "dataValidation")) if (Util.Attr(dv, "type") == "list")
                    {
                        var f1 = dv.Element(NS.X14 + "formula1"); var sq = dv.Element(NS.XM + "sqref");
                        dvs.Add(Tuple.Create(f1 == null ? "" : string.Concat(f1.Descendants(NS.XM + "f").Select(x => x.Value).ToArray()), sq == null ? "" : sq.Value));
                    }
                foreach (var dv in dvs)
                {
                    var values = new HashSet<string>();
                    string f = dv.Item1.Trim();
                    if (f.StartsWith("\"")) { foreach (var v in f.Trim('"').Split(',')) values.Add(v.Trim()); }
                    else
                    {
                        foreach (var t in Formula.Tokenize(f)) foreach (var r in Formula.Resolve(b, s, t, 0, 0, 0))
                            {
                                SheetInfo sh; if (!b.SheetByName.TryGetValue(r.Item1, out sh)) continue;
                                sh.Protect.Add(Tuple.Create(r.Item2, "data_validation_key"));
                                foreach (var kv in sh.Cells) { int rr = (int)(kv.Key / 20000L), cc = (int)(kv.Key % 20000L); if (r.Item2.Contains(rr, cc)) { var tx = b.CellText(kv.Value); if (tx != null) values.Add(tx.Trim()); } }
                            }
                    }
                    foreach (var rect in Util.ParseSqref(dv.Item2))
                        foreach (var kv in s.Cells)
                        {
                            int rr = (int)(kv.Key / 20000L), cc = (int)(kv.Key % 20000L);
                            if (!rect.Contains(rr, cc)) continue;
                            var tx = b.CellText(kv.Value); if (tx != null && values.Contains(tx.Trim())) s.Protect.Add(Tuple.Create(new Rect(rr, cc, rr, cc), "data_validation_key"));
                        }
                }
            }
        }

        public static string ProtectReason(SheetInfo s, int r, int c)
        {
            foreach (var p in s.Protect) if (p.Item1.Contains(r, c)) return p.Item2;
            return null;
        }

        public static bool Hidden(SheetInfo s, int r, int c)
        {
            var m = s.MergeAt(r, c);
            if (m.HasValue)
            {
                bool rowVis = false, colVis = false;
                for (int i = m.Value.R1; i <= m.Value.R2; i++) if (!s.HiddenRows.Contains(i)) { rowVis = true; break; }
                for (int j = m.Value.C1; j <= m.Value.C2; j++) if (!s.ColHidden(j)) { colVis = true; break; }
                return !(rowVis && colVis);
            }
            return s.HiddenRows.Contains(r) || s.ColHidden(c);
        }

        public static Discovery Discover(Book b, string direction, HashSet<string> sheets)
        {
            var d = new Discovery();
            BuildProtection(b);
            foreach (var s in b.Sheets)
            {
                if (!s.IsWorksheet) continue;
                bool selected = sheets == null || sheets.Contains(s.Name);
                var texts = new List<string>();
                d.SheetTexts[s.Name] = texts;
                var txSources = new HashSet<long>();
                foreach (var dp in s.PathsOfType("/drawing")) ScanDrawing(b, s, dp, direction, d, selected, txSources);
                foreach (var kv in s.Cells.OrderBy(k => k.Key))
                {
                    var c = kv.Value; int r = (int)(kv.Key / 20000L), col = (int)(kv.Key % 20000L);
                    string t = Util.Attr(c, "t");
                    var f = c.Element(NS.S + "f");
                    string addr = Util.Addr(r, col);
                    if (f != null)
                    {
                        if (t == "str") { var v = c.Element(NS.S + "v"); if (v != null && Util.HasTarget(v.Value, direction)) { d.Count(s.Name, "formulaStrings", 1); if (selected) d.Skip(s.Name, "formula_string", addr); } }
                        continue;
                    }
                    if (t != "s" && t != "inlineStr") continue;
                    string text = b.CellText(c);
                    if (text == null) continue;
                    texts.Add(text);
                    d.JaChars += Util.JaChar.Matches(text).Count; d.LatinChars += Regex.Matches(text, "[A-Za-z]").Count;
                    if (!Util.HasTarget(text, direction)) continue;
                    var m = s.MergeAt(r, col);
                    if (m.HasValue && (m.Value.R1 != r || m.Value.C1 != col)) continue;
                    if (Hidden(s, r, col)) continue;
                    string reason = ProtectReason(s, r, col);
                    if (reason != null) { d.Count(s.Name, "protectedKeys", 1); if (selected) d.Skip(s.Name, reason, addr); continue; }
                    d.Count(s.Name, "textCells", 1);
                    if (!selected) continue;
                    int si = Book.StyleIndex(c);
                    List<Run> runs = t == "s" ? Rich.SmlRuns(b.SstItems[int.Parse(c.Element(NS.S + "v").Value, CultureInfo.InvariantCulture)]) : Rich.SmlRuns(c.Element(NS.S + "is"));
                    var plan = Rich.Plan(runs, false, Rich.SmlSigFromFont(b.FontOfStyle(si)));
                    var it = new Item { LocalId = s.Name + "::cell::" + addr, Sheet = s.Name, SheetIndex = s.Index, Kind = "cell", Address = addr, Row = r, Col = col, Cell = c, Plan = plan, Text = plan.Text, Role = Util.Role(text), FontSize = b.FontSize(si) };
                    it.TextLinkSource = txSources.Contains(SheetInfo.Key(r, col));
                    for (int cc = col - 1; cc >= Math.Max(1, col - 8); cc--) { var lt = b.CellText(s.Cell(r, cc)); if (!string.IsNullOrWhiteSpace(lt)) { it.Ctx = lt.Length > 30 ? lt.Substring(0, 30) : lt; break; } }
                    d.Items.Add(it);
                }
                // Legacy notes that only mirror a threaded comment ("[Threaded comment] ...") are left as they are.
                var threadedRefs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var tp in s.PathsOfType("/threadedComment")) { var td = b.Part(tp); if (td != null) foreach (var tc in td.Root.Elements(NS.TC + "threadedComment")) threadedRefs.Add(Util.Attr(tc, "ref") ?? ""); }
                foreach (var cp in s.PathsOfType("/comments"))
                {
                    var doc = b.Part(cp); if (doc == null) continue; int ci = 0;
                    foreach (var cm in doc.Root.Descendants(NS.S + "comment"))
                    {
                        ci++;
                        if (threadedRefs.Contains(Util.Attr(cm, "ref") ?? "")) continue;
                        var textEl = cm.Element(NS.S + "text"); if (textEl == null) continue;
                        var runs = Rich.SmlRuns(textEl); Run author = null;
                        if (runs.Count > 1 && runs[0].Props != null && runs[0].Props.Element(NS.S + "b") != null && runs[0].Text.TrimEnd().EndsWith(":")) { author = runs[0]; runs.RemoveAt(0); }
                        string text = string.Concat(runs.Select(x => x.Text).ToArray());
                        if (!Util.HasTarget(text, direction)) continue;
                        d.Count(s.Name, "comments", 1);
                        if (!selected) continue;
                        string lead = text.Substring(0, text.Length - text.TrimStart().Length);
                        if (lead.Length > 0 && runs.Count > 0 && runs[0].Text.StartsWith(lead)) runs[0] = new Run(runs[0].Text.Substring(lead.Length), runs[0].Props, false);
                        var plan = Rich.Plan(runs, false, "base");
                        d.Items.Add(new Item { LocalId = s.Name + "::comment::" + Util.Attr(cm, "ref") + "#" + ci, Sheet = s.Name, SheetIndex = s.Index, Kind = "comment", Address = Util.Attr(cm, "ref"), CommentText = textEl, AuthorRun = author, CommentLead = lead, Plan = plan, Text = plan.Text, Role = "note", PartPath = cp });
                    }
                }
                foreach (var tp in s.PathsOfType("/threadedComment"))
                {
                    var doc = b.Part(tp); if (doc == null) continue; int ti = 0;
                    foreach (var tc in doc.Root.Elements(NS.TC + "threadedComment"))
                    {
                        ti++;
                        var textEl = tc.Element(NS.TC + "text"); if (textEl == null) continue;
                        string text = textEl.Value;
                        if (!Util.HasTarget(text, direction)) continue;
                        d.Count(s.Name, "comments", 1);
                        if (!selected) continue;
                        d.Items.Add(new Item { LocalId = s.Name + "::comment::" + Util.Attr(tc, "ref") + "#t" + ti, Sheet = s.Name, SheetIndex = s.Index, Kind = "comment", Address = Util.Attr(tc, "ref"), ValueElem = textEl, Plan = new RichPlan { Layer = 0, Text = text }, Text = text, Role = "note", PartPath = tp });
                    }
                }
                var hf = s.Doc.Root.Element(NS.S + "headerFooter");
                if (hf != null) foreach (var h in hf.Elements())
                    {
                        var segs = HeaderFooter.Tokenize(h.Value);
                        for (int i = 0; i < segs.Count; i++)
                        {
                            if (segs[i].Item1 || !Util.HasTarget(segs[i].Item2, direction)) continue;
                            d.Count(s.Name, "headerFooter", 1);
                            if (!selected) continue;
                            d.Items.Add(new Item { LocalId = s.Name + "::header_footer::" + h.Name.LocalName + "#" + i, Sheet = s.Name, SheetIndex = s.Index, Kind = "header_footer", Address = h.Name.LocalName, HfElem = h, HfSeg = i, Plan = new RichPlan { Layer = 0, Text = segs[i].Item2 }, Text = segs[i].Item2, Role = "table_label" });
                        }
                    }
            }
            return d;
        }

        static void ScanDrawing(Book b, SheetInfo s, string path, string direction, Discovery d, bool selected, HashSet<long> txSources)
        {
            var doc = b.Part(path); if (doc == null) return;
            var rels = b.Rels(path);
            foreach (var anchor in Anchors(doc.Root))
                foreach (var child in anchor.Elements()) Walk(b, s, path, rels, child, direction, d, selected, txSources);
        }

        static IEnumerable<XElement> Anchors(XElement root)
        {
            foreach (var e in root.Elements())
            {
                if (e.Name == NS.MC + "AlternateContent") { var ch = e.Element(NS.MC + "Choice"); if (ch != null) foreach (var a in ch.Elements()) yield return a; }
                else yield return e;
            }
        }

        static void Walk(Book b, SheetInfo s, string path, Dictionary<string, Tuple<string, string>> rels, XElement e, string direction, Discovery d, bool selected, HashSet<long> txSources)
        {
            if (e.Name == NS.MC + "AlternateContent") { var ch = e.Element(NS.MC + "Choice"); if (ch != null) foreach (var x in ch.Elements()) Walk(b, s, path, rels, x, direction, d, selected, txSources); return; }
            if (e.Name == NS.XDR + "grpSp") { foreach (var x in e.Elements()) Walk(b, s, path, rels, x, direction, d, selected, txSources); return; }
            if (e.Name == NS.XDR + "pic") { d.Count(s.Name, "images", 1); if (selected) d.Skip(s.Name, "image_skipped", ShapeName(e)); return; }
            if (e.Name == NS.XDR + "graphicFrame")
            {
                var gd = e.Descendants(NS.A + "graphicData").FirstOrDefault(); string uri = gd == null ? "" : (Util.Attr(gd, "uri") ?? "");
                if (uri.EndsWith("/chart"))
                {
                    var cref = gd.Elements().FirstOrDefault(); string rid = cref == null ? null : Util.Attr(cref, NS.R + "id");
                    // 翻訳対象の文字を 1 件以上抽出できたグラフだけを「図形・グラフ」件数に数える（S2 件数と実行件数の一致）。
                    Tuple<string, string> rel;
                    if (rid != null && rels.TryGetValue(rid, out rel) && ScanChart(b, s, rel.Item1, ShapeName(e), direction, d, selected) > 0) d.Count(s.Name, "charts", 1);
                }
                else if (uri.Contains("/diagram")) { d.Count(s.Name, "smartart", 1); if (selected) d.Skip(s.Name, "smartart_skipped", ShapeName(e)); }
                else { if (selected) d.Skip(s.Name, "ole_object", ShapeName(e)); }
                return;
            }
            // 通常図形 <xdr:sp> とコネクタ <xdr:cxnSp>（矢印・線に付いた文字）を同じ規則で走査する。
            if (e.Name != NS.XDR + "sp" && e.Name != NS.XDR + "cxnSp") return;
            string name = ShapeName(e);
            string textlink = Util.Attr(e, "textlink");
            if (!string.IsNullOrEmpty(textlink))
            {
                d.TxLinks.Add(Tuple.Create(s.Name, e, textlink));
                d.Count(s.Name, "shapes", 1);
                var refTok = Formula.Tokenize(textlink.TrimStart('=')).FirstOrDefault(t => t.Kind == "ref");
                if (refTok != null) foreach (var r in Formula.Resolve(b, s, refTok, 0, 0, 0)) if (r.Item1 == s.Name) txSources.Add(SheetInfo.Key(r.Item2.R1, r.Item2.C1));
                return;
            }
            var tx = e.Element(NS.XDR + "txBody"); if (tx == null) return;
            var paras = tx.Elements(NS.A + "p").ToList(); bool any = false;
            string id = Util.Attr(e.Descendants(NS.XDR + "cNvPr").FirstOrDefault(), "id") ?? "0";
            for (int i = 0; i < paras.Count; i++)
            {
                var p = paras[i];
                if (p.Elements(NS.A + "fld").Any()) continue;
                var runs = Rich.DmlParagraphRuns(p);
                string text = string.Concat(runs.Select(x => x.Text).ToArray());
                if (!Util.HasTarget(text, direction)) continue;
                any = true;
                if (!selected) continue;
                var plan = Rich.Plan(runs, true, null);
                double sz = 11; var rp = runs.Where(x => x.Props != null && Util.Attr(x.Props, "sz") != null).Select(x => x.Props).FirstOrDefault();
                if (rp != null) sz = double.Parse(Util.Attr(rp, "sz"), CultureInfo.InvariantCulture) / 100.0;
                d.Items.Add(new Item { LocalId = s.Name + "::shape::" + path + "#" + id + "#p" + i, Sheet = s.Name, SheetIndex = s.Index, Kind = "shape", Address = name + (paras.Count > 1 ? " (" + (i + 1) + ")" : ""), ShapeName = name, Para = p, PartPath = path, Plan = plan, Text = plan.Text, Role = Util.Role(text), FontSize = sz });
            }
            if (any) d.Count(s.Name, "shapes", 1);
        }

        static string ShapeName(XElement e) { var nv = e.Descendants(NS.XDR + "cNvPr").FirstOrDefault(); return nv == null ? "" : (Util.Attr(nv, "name") ?? ""); }

        // 戻り値：翻訳対象（HasTarget）の文字列の数（シート未選択でも数える）。
        static int ScanChart(Book b, SheetInfo s, string chartPath, string frameName, string direction, Discovery d, bool selected)
        {
            var doc = b.Part(chartPath); if (doc == null) return 0;
            int n = 0, targets = 0;
            foreach (var sr in doc.Root.Descendants(NS.C + "strRef")) d.StrRefs.Add(Tuple.Create(chartPath, sr));
            foreach (var rich in doc.Root.Descendants(NS.C + "rich"))
                foreach (var p in rich.Elements(NS.A + "p"))
                {
                    var runs = Rich.DmlParagraphRuns(p); string text = string.Concat(runs.Select(x => x.Text).ToArray()); n++;
                    if (p.Elements(NS.A + "fld").Any() || !Util.HasTarget(text, direction)) continue;
                    targets++;
                    if (!selected) continue;
                    var plan = Rich.Plan(runs, true, null);
                    d.Items.Add(new Item { LocalId = s.Name + "::chart::" + chartPath + "#r" + n, Sheet = s.Name, SheetIndex = s.Index, Kind = "chart", Address = frameName, ShapeName = frameName, Para = p, PartPath = chartPath, Plan = plan, Text = plan.Text, Role = "table_label" });
                }
            foreach (var tx in doc.Root.Descendants(NS.C + "tx"))
            {
                var v = tx.Element(NS.C + "v"); n++;
                if (v == null || !Util.HasTarget(v.Value, direction)) continue;
                targets++;
                if (!selected) continue;
                d.Items.Add(new Item { LocalId = s.Name + "::chart::" + chartPath + "#v" + n, Sheet = s.Name, SheetIndex = s.Index, Kind = "chart", Address = frameName, ShapeName = frameName, ValueElem = v, PartPath = chartPath, Plan = new RichPlan { Layer = 0, Text = v.Value }, Text = v.Value, Role = "table_label" });
            }
            foreach (var lit in doc.Root.Descendants(NS.C + "strLit"))
                foreach (var pt in lit.Elements(NS.C + "pt"))
                {
                    var v = pt.Element(NS.C + "v"); n++;
                    if (v == null || !Util.HasTarget(v.Value, direction)) continue;
                    targets++;
                    if (!selected) continue;
                    d.Items.Add(new Item { LocalId = s.Name + "::chart::" + chartPath + "#l" + n, Sheet = s.Name, SheetIndex = s.Index, Kind = "chart", Address = frameName, ShapeName = frameName, ValueElem = v, PartPath = chartPath, Plan = new RichPlan { Layer = 0, Text = v.Value }, Text = v.Value, Role = "table_label" });
                }
            return targets;
        }
    }

    // =====================================================================================================
    // Header / footer tokenizer (&L &C &R &P &N &D &T &F &A &Z &G &"font,style" &nn &Kxxxxxx)
    // =====================================================================================================
    public static class HeaderFooter
    {
        public static List<Tuple<bool, string>> Tokenize(string s)
        {
            var list = new List<Tuple<bool, string>>(); var lit = new StringBuilder(); int i = 0;
            while (i < s.Length)
            {
                char ch = s[i];
                if (ch != '&' || i + 1 >= s.Length) { lit.Append(ch); i++; continue; }
                char nx = s[i + 1];
                if (nx == '&') { lit.Append('&'); i += 2; continue; }
                if (lit.Length > 0) { list.Add(Tuple.Create(false, lit.ToString())); lit.Clear(); }
                if (nx == '"') { int end = s.IndexOf('"', i + 2); if (end < 0) end = s.Length - 1; list.Add(Tuple.Create(true, s.Substring(i, end - i + 1))); i = end + 1; continue; }
                if (char.IsDigit(nx)) { int j = i + 1; while (j < s.Length && j < i + 4 && char.IsDigit(s[j])) j++; list.Add(Tuple.Create(true, s.Substring(i, j - i))); i = j; continue; }
                if (nx == 'K' || nx == 'k') { int len = Math.Min(8, s.Length - i); list.Add(Tuple.Create(true, s.Substring(i, len))); i += len; continue; }
                list.Add(Tuple.Create(true, s.Substring(i, 2))); i += 2;
            }
            if (lit.Length > 0) list.Add(Tuple.Create(false, lit.ToString()));
            return list;
        }

        // 「&P / &N ページ」の前後の空白を訳文でも保つ。ページ番号のすぐ後ろに英単語が続くときは 1 つ空ける。
        public static string Join(Item item, string text, bool english)
        {
            string source = item.Text; if (text.Trim().Length == 0 || source.Trim().Length == 0) return text;
            string before = source.Substring(0, source.Length - source.TrimStart().Length), after = source.Substring(source.TrimEnd().Length);
            var segs = Tokenize(item.HfElem.Value); string code = item.HfSeg > 0 && segs[item.HfSeg - 1].Item1 ? segs[item.HfSeg - 1].Item2.ToUpperInvariant() : "";
            if (before.Length == 0 && english && (code == "&P" || code == "&N") && char.IsLetter(text.TrimStart()[0])) before = " ";
            return (char.IsWhiteSpace(text[0]) ? "" : before) + text + (char.IsWhiteSpace(text[text.Length - 1]) ? "" : after);
        }

        static string MapStyle(string style)
        {
            string st = style ?? "";
            bool bold = st.Contains("太字") || st.IndexOf("Bold", StringComparison.OrdinalIgnoreCase) >= 0;
            bool ital = st.Contains("斜体") || st.IndexOf("Italic", StringComparison.OrdinalIgnoreCase) >= 0;
            if (bold && ital) return "Bold Italic";
            if (bold) return "Bold";
            if (ital) return "Italic";
            return "Regular";
        }

        public static string Rebuild(List<Tuple<bool, string>> segs, Dictionary<int, string> repl, bool arial)
        {
            var sb = new StringBuilder();
            for (int i = 0; i < segs.Count; i++)
            {
                if (segs[i].Item1)
                {
                    string code = segs[i].Item2;
                    if (arial && code.StartsWith("&\"") && code.Length >= 3) { string inner = code.Substring(2, code.Length - 3); int comma = inner.IndexOf(','); string style = comma >= 0 ? inner.Substring(comma + 1) : ""; code = "&\"Arial," + MapStyle(style) + "\""; }
                    sb.Append(code);
                }
                else
                {
                    string t; if (!repl.TryGetValue(i, out t)) t = segs[i].Item2;
                    sb.Append(t.Replace("&", "&&"));
                }
            }
            return sb.ToString();
        }
    }

    // =====================================================================================================
    // Writer
    // =====================================================================================================
    static class EnglishDates
    {
        const string Full = "[$-409]mmm d, yyyy", YearMonth = "[$-409]mmm yyyy", MonthDay = "[$-409]mmm d";

        static string Target(string id, string code)
        {
            if (code == null)
            {
                switch (id)
                {
                    case "55": return YearMonth;
                    case "56": return MonthDay;
                    case "32": return "h:mm";
                    case "33": return "h:mm:ss";
                    case "27": case "28": case "29": case "30": case "31":
                    case "34": case "35": case "36": case "57": case "58": return Full;
                    default: return null;
                }
            }
            // ロケールの $ だけを除外。通貨・条件・複数セクション・任意の文字列を含む書式は保持する。
            string part = Regex.Replace(code.ToLowerInvariant(), @"^\[\$-(?:[0-9a-f]+|ja-jp)\]", "");
            if (!Regex.IsMatch(part, @"[年月日時分秒]|g{1,3}e")) return null;
            part = Regex.Replace(part, @"""[年月日時分秒 ./,:-]*""|\\[年月日時分秒 ./,:-]|[年月日時分秒 ./,:-]", "");
            if (Regex.IsMatch(part, @"^h{1,2}m{1,2}s{1,2}$")) return "h:mm:ss";
            if (Regex.IsMatch(part, @"^h{1,2}m{1,2}$")) return "h:mm";
            var date = Regex.Match(part, @"^(?<year>yyyy|yy|g{1,3}e{1,2})?m{1,4}(?<day>d{1,2})?$");
            if (!date.Success) return null;
            bool year = date.Groups["year"].Success, day = date.Groups["day"].Success;
            return year ? (day ? Full : YearMonth) : day ? MonthDay : null;
        }

        static Dictionary<string, string> Codes(Book b)
        {
            return b.Styles == null ? new Dictionary<string, string>() : b.Styles.Root.Elements(NS.S + "numFmts")
                .Elements(NS.S + "numFmt").ToDictionary(n => Util.Attr(n, "numFmtId"), n => Util.Attr(n, "formatCode"));
        }

        public static void Apply(Book b)
        {
            if (b.Styles == null) return;
            var root = b.Styles.Root;
            var group = root.Element(NS.S + "numFmts");
            var ids = new Dictionary<string, string>();
            var used = new HashSet<string>(root.Descendants().Attributes("numFmtId").Select(a => a.Value));
            var custom = Codes(b);
            if (group != null) foreach (var n in group.Elements(NS.S + "numFmt"))
            {
                string id = Util.Attr(n, "numFmtId"), code = custom[id];
                if (code == null) continue;
                string target = Target(id, code);
                if (target != null)
                {
                    n.SetAttributeValue("formatCode", target);
                    b.LocalizedFormats.Add(id);
                }
                int index;
                if (int.TryParse(id, out index) && index >= 164) ids[target ?? code] = id;
            }
            int next = 164;
            foreach (var xf in b.CellXfs())
            {
                string id = Util.Attr(xf, "numFmtId");
                if (id == null || custom.ContainsKey(id)) continue;
                string target = Target(id, null), replacement;
                if (target == null) continue;
                if (!ids.TryGetValue(target, out replacement))
                {
                    do { replacement = (next++).ToString(CultureInfo.InvariantCulture); } while (!used.Add(replacement));
                    if (group == null) { group = new XElement(NS.S + "numFmts"); root.AddFirst(group); }
                    group.Add(new XElement(NS.S + "numFmt", new XAttribute("numFmtId", replacement), new XAttribute("formatCode", target)));
                    group.SetAttributeValue("count", group.Elements(NS.S + "numFmt").Count());
                    ids[target] = replacement;
                }
                xf.SetAttributeValue("numFmtId", replacement);
                b.LocalizedFormats.Add(replacement);
            }
            if (b.LocalizedFormats.Count > 0) b.Modified.Add(b.StylesPath);
        }

        // 元と同じ ID・書式、または元から一意に決まる英語書式だけを許す。
        public static Func<int, int, bool> Compare(Book original, Book output, bool english)
        {
            var before = Codes(original); var after = Codes(output);
            var from = original.CellXfs().Select(x => Util.Attr(x, "numFmtId") ?? "").ToArray();
            var to = output.CellXfs().Select(x => Util.Attr(x, "numFmtId") ?? "").ToArray();
            var targets = before.ToDictionary(p => p.Key, p => Target(p.Key, p.Value));
            return (i, j) =>
            {
                string a = i >= 0 && i < from.Length ? from[i] : "", z = j >= 0 && j < to.Length ? to[j] : "";
                string src, dst, target;
                before.TryGetValue(a, out src); after.TryGetValue(z, out dst);
                if (a == z && src == dst) return true;
                if (!english) return false;
                if (!targets.TryGetValue(a, out target)) target = Target(a, null);
                int id;
                return target != null && target == dst && int.TryParse(z, out id) && id >= 164;
            };
        }
    }

    public static class Writer
    {
        static string S(Dictionary<string, object> d, string k) { object v; return d != null && d.TryGetValue(k, out v) && v != null ? Convert.ToString(v, CultureInfo.InvariantCulture) : null; }
        static bool B(Dictionary<string, object> d, string k) { object v; return d != null && d.TryGetValue(k, out v) && v is bool && (bool)v; }
        static double? D(Dictionary<string, object> d, string k) { object v; if (d != null && d.TryGetValue(k, out v) && v != null) { try { return Convert.ToDouble(v, CultureInfo.InvariantCulture); } catch { } } return null; }

        public static Dictionary<string, object> Write(byte[] src, Dictionary<string, object> req, out byte[] output) { LayoutPlan plan; List<object> preview; return Write(src, req, out output, out plan, out preview); }

        // layoutMode が grid_pdf_fit のときは、有効視覚枠への収め込み（LayoutPlan）を先に決めてから書く。
        public static Dictionary<string, object> Write(byte[] src, Dictionary<string, object> req, out byte[] output, out LayoutPlan plan, out List<object> preview)
        {
            string direction = S(req, "direction") ?? "ja_to_en";
            string overflowMode = S(req, "overflowMode") ?? "wrap_and_report";
            bool arial = false;
            var reqItems = new Dictionary<string, Dictionary<string, object>>();
            var sheets = new HashSet<string>();
            object raw; if (req.TryGetValue("items", out raw) && raw is object[])
                foreach (var o in (object[])raw)
                {
                    var d = o as Dictionary<string, object>; if (d == null) continue;
                    string id = S(d, "itemId"); if (id == null) continue;
                    reqItems[id] = d; int p = id.IndexOf("::"); if (p > 0) sheets.Add(id.Substring(0, p));
                }
            var book = Book.Load(src);
            if (S(req, "layoutMode") == "grid_pdf_fit" && direction == "ja_to_en") EnglishDates.Apply(book);
            var disc = Scanner.Discover(book, direction, sheets);
            plan = S(req, "layoutMode") == "grid_pdf_fit" ? new LayoutPlan(book, disc, reqItems, req) : null;
            bool truncated = false; preview = plan != null && B(req, "preview") ? plan.Preview(out truncated) : null;
            var translatedCells = new Dictionary<string, string>();
            var hfRepl = new Dictionary<XElement, Dictionary<int, string>>();
            var results = new List<object>();
            foreach (var it in disc.Items)
            {
                Dictionary<string, object> ri; if (!reqItems.TryGetValue(it.LocalId, out ri)) continue;
                string text = S(ri, "text");
                if (plan != null && text == null) text = it.Text;
                if (text == null || (plan == null && B(ri, "keepSource")))
                {
                    // Source text is kept, but an explicit S4 layout adjustment (wrap / size) still applies to the cell.
                    var kres = new Dictionary<string, object>();
                    kres["itemId"] = it.LocalId; kres["kept"] = true; kres["styleFallback"] = false; kres["reasonCode"] = null; kres["ratio"] = 0.0;
                    kres["originalFontSizePt"] = it.FontSize; kres["currentFontSizePt"] = it.FontSize; kres["wrapApplied"] = false; kres["canWrap"] = it.Kind == "cell"; kres["canShrink"] = it.Kind == "cell" && it.FontSize - 0.5 >= 7.0;
                    if (it.Kind == "cell")
                    {
                        int ks = Book.StyleIndex(it.Cell);
                        double? ksz = D(ri, "fontSizePt"); if (ksz.HasValue && Math.Abs(ksz.Value - it.FontSize) < 0.01) ksz = null;
                        bool kwrap = B(ri, "wrap") && !book.StyleWraps(ks);
                        if (kwrap || ksz.HasValue)
                        {
                            int nks = book.CloneXf(ks, false, ksz, kwrap);
                            it.Cell.SetAttributeValue("s", nks.ToString(CultureInfo.InvariantCulture));
                            book.Modified.Add(book.SheetByName[it.Sheet].Path);
                        }
                        kres["wrapApplied"] = kwrap || book.StyleWraps(ks);
                        kres["currentFontSizePt"] = ksz.HasValue ? ksz.Value : it.FontSize;
                        kres["canWrap"] = !(bool)kres["wrapApplied"];
                    }
                    results.Add(kres); continue;
                }
                bool fb; var runs = Rich.Map(it.Plan, text, out fb);
                string plain = string.Concat(runs.Select(r => r.Text).ToArray());
                var res = new Dictionary<string, object>();
                res["itemId"] = it.LocalId; res["styleFallback"] = fb; res["wrapApplied"] = false;
                res["originalFontSizePt"] = it.FontSize; res["currentFontSizePt"] = it.FontSize; res["canWrap"] = false; res["canShrink"] = false; res["reasonCode"] = null; res["ratio"] = 0.0;
                ItemFit fit = null; if (plan != null) plan.Fits.TryGetValue(it.LocalId, out fit);
                if (it.Kind == "cell") WriteCell(book, disc, it, runs, plain, ri, arial, overflowMode, res, translatedCells, fit);
                else if (it.Kind == "shape" || (it.Kind == "chart" && it.Para != null))
                {
                    Rich.RebuildDmlParagraph(it.Para, runs, arial, arial);
                    book.Modified.Add(it.PartPath);
                    double ratio = Util.DisplayWidth(plain) / Math.Max(1.0, Util.DisplayWidth(Rich.StripTags(it.Text)));
                    res["ratio"] = Math.Round(ratio, 2);
                    if (it.Kind == "shape" && ratio > 1.6) res["reasonCode"] = "length_overflow";
                }
                else if (it.Kind == "chart" && it.ValueElem != null) { it.ValueElem.Value = Util.CleanXmlText(plain); book.Modified.Add(it.PartPath); }
                else if (it.Kind == "comment" && it.CommentText != null) { WriteComment(it, runs, arial); book.Modified.Add(it.PartPath); }
                else if (it.Kind == "comment" && it.ValueElem != null) { it.ValueElem.Value = Util.CleanXmlText(plain); book.Modified.Add(it.PartPath); }
                else if (it.Kind == "header_footer")
                {
                    Dictionary<int, string> m; if (!hfRepl.TryGetValue(it.HfElem, out m)) { m = new Dictionary<int, string>(); hfRepl[it.HfElem] = m; }
                    m[it.HfSeg] = HeaderFooter.Join(it, plain.Replace("\n", " "), direction == "ja_to_en");
                    book.Modified.Add(book.SheetByName[it.Sheet].Path);
                }
                results.Add(res);
            }
            foreach (var kv in hfRepl) kv.Key.Value = HeaderFooter.Rebuild(HeaderFooter.Tokenize(kv.Key.Value), kv.Value, arial);
            if (plan != null) plan.Apply();
            int txUpdated = 0, cacheUpdated = 0;
            foreach (var tl in disc.TxLinks)
            {
                SheetInfo host = book.SheetByName[tl.Item1];
                var tok = Formula.Tokenize(tl.Item3.TrimStart('=')).FirstOrDefault(t => t.Kind == "ref"); if (tok == null) continue;
                foreach (var r in Formula.Resolve(book, host, tok, 0, 0, 0))
                {
                    string v; if (!translatedCells.TryGetValue(r.Item1 + "!" + r.Item2.R1 + "," + r.Item2.C1, out v)) continue;
                    foreach (var fld in tl.Item2.Descendants(NS.A + "fld").Where(f => string.Equals(Util.Attr(f, "type"), "TxLink", StringComparison.OrdinalIgnoreCase)))
                    {
                        var t = fld.Element(NS.A + "t"); if (t == null) { t = new XElement(NS.A + "t"); fld.Add(t); }
                        t.Value = Util.CleanXmlText(v.Replace("\n", " "));
                        if (arial) { var rp = fld.Element(NS.A + "rPr"); var np = Rich.DmlProps(rp, true, true); if (rp != null) rp.ReplaceWith(np); else fld.AddFirst(np); }
                        txUpdated++;
                    }
                    book.Modified.Add(FindPartOf(book, tl.Item2));
                }
            }
            foreach (var sr in disc.StrRefs)
            {
                var f = sr.Item2.Element(NS.C + "f"); var cache = sr.Item2.Element(NS.C + "strCache"); if (f == null || cache == null) continue;
                SheetInfo host = book.Sheets.FirstOrDefault(x => x.IsWorksheet); if (host == null) continue;
                var cells = new List<string>();
                foreach (var tok in Formula.Tokenize(f.Value)) if (tok.Kind == "ref")
                        foreach (var r in Formula.Resolve(book, host, tok, 0, 0, 0))
                            for (int rr = r.Item2.R1; rr <= r.Item2.R2 && rr <= r.Item2.R1 + 5000; rr++) for (int cc = r.Item2.C1; cc <= r.Item2.C2 && cc <= r.Item2.C1 + 500; cc++) cells.Add(r.Item1 + "!" + rr + "," + cc);
                foreach (var pt in cache.Elements(NS.C + "pt"))
                {
                    int idx; if (!int.TryParse(Util.Attr(pt, "idx"), out idx) || idx < 0 || idx >= cells.Count) continue;
                    string v; if (!translatedCells.TryGetValue(cells[idx], out v)) continue;
                    var ve = pt.Element(NS.C + "v"); if (ve == null) continue;
                    ve.Value = Util.CleanXmlText(v); cacheUpdated++; book.Modified.Add(sr.Item1);
                }
            }
            var repl = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in book.Modified)
            {
                if (p == null) continue;
                if (book.SstPath != null && string.Equals(p, book.SstPath, StringComparison.OrdinalIgnoreCase)) { repl[p] = book.SstBytes(); continue; }
                XDocument d; if (book.Parts.TryGetValue(p, out d)) repl[p] = Util.SaveXml(d);
            }
            output = book.Zip.Rewrite(repl);
            var answer = (Dictionary<string, object>)Util.J("ok", true, "results", results, "modifiedParts", repl.Keys.OrderBy(x => x).ToList(), "txLinkUpdated", txUpdated, "chartCacheUpdated", cacheUpdated);
            if (plan != null) { answer["layout"] = plan.Summary(); answer["previewTruncated"] = truncated; }
            return answer;
        }

        static string FindPartOf(Book b, XElement e)
        {
            var root = e.Document; foreach (var kv in b.Parts) if (object.ReferenceEquals(kv.Value, root)) return kv.Key; return null;
        }

        static void WriteCell(Book book, Discovery disc, Item it, List<Run> runs, string plain, Dictionary<string, object> ri, bool arial, string overflowMode, Dictionary<string, object> res, Dictionary<string, string> translatedCells, ItemFit fit)
        {
            var sheet = book.SheetByName[it.Sheet];
            var c = it.Cell; int s = Book.StyleIndex(c);
            double origSize = it.FontSize;
            double? newSize = D(ri, "fontSizePt");
            if (newSize.HasValue && Math.Abs(newSize.Value - origSize) < 0.01) newSize = null;
            bool wrap = B(ri, "wrap");
            bool auto = B(ri, "autoLayout");
            bool alreadyWrap = book.StyleWraps(s);
            var merge = sheet.MergeAt(it.Row, it.Col);
            double avail = 0; int lastCol = it.Col;
            if (merge.HasValue) { for (int cc = merge.Value.C1; cc <= merge.Value.C2; cc++) avail += sheet.ColWidth(cc); lastCol = merge.Value.C2; }
            else avail = sheet.ColWidth(it.Col);
            var right = sheet.Cell(it.Row, lastCol + 1);
            bool rightOcc = merge.HasValue || book.CellHasValue(right) || sheet.MergeAt(it.Row, lastCol + 1).HasValue;
            string longest = plain.Split('\n').OrderByDescending(x => Util.DisplayWidth(x)).FirstOrDefault() ?? "";
            Func<double, double> ratioAt = sz => Util.DisplayWidth(longest) * (sz / 11.0) / Math.Max(0.5, avail);
            double ratio = ratioAt(newSize.HasValue ? newSize.Value : origSize);
            string reason = null;
            double capacityHt = sheet.CustomHeights.ContainsKey(it.Row) ? sheet.CustomHeights[it.Row] : -1;
            if (auto && !wrap && !newSize.HasValue && ratio > 1.35 && rightOcc && !alreadyWrap && !plain.Contains("\n"))
            {
                if (overflowMode == "allow_shrink_7pt" && origSize > 7.0)
                {
                    double sz = origSize;
                    while (sz - 0.5 >= 7.0 && ratioAt(sz) > 1.0) sz -= 0.5;
                    if (sz < origSize) { newSize = sz; reason = "font_shrunk"; }
                    if (ratioAt(sz) > 1.35 && reason == null) reason = "length_overflow";
                }
                else if (capacityHt > 0 && capacityHt < origSize * 2.6) reason = "height_overflow_risk";
                else { wrap = true; reason = "length_overflow"; }
            }
            else if (auto && alreadyWrap && ratio > 1.35)
            {
                double lines = Math.Ceiling(ratio); double cap = capacityHt > 0 ? Math.Floor(capacityHt / (origSize * 1.3)) : 99;
                if (lines > cap) reason = "height_overflow_risk";
            }
            int newS;
            if (fit == null) newS = book.CloneXf(s, arial, newSize, wrap && !alreadyWrap);
            else
            {
                newSize = Math.Abs(fit.Size - origSize) < 0.01 ? (double?)null : fit.Size; wrap = fit.Wrap; reason = fit.Overflow ? "length_overflow" : null;
                newS = fit.Adjusted ? book.FitXf(s, newSize, fit.Wrap, fit.Shrink, fit.Turned ? (int?)90 : null) : s;
                alreadyWrap = false;
            }
            var si = Rich.BuildSml(NS.S + "si", runs, arial, newSize, origSize, false);
            string t = Util.Attr(c, "t");
            if (t == "s" && book.Sst != null)
            {
                int idx = book.AppendSst(si);
                var v = c.Element(NS.S + "v"); if (v == null) { v = new XElement(NS.S + "v"); c.Add(v); }
                v.Value = idx.ToString(CultureInfo.InvariantCulture);
            }
            else
            {
                c.Elements(NS.S + "v").Remove(); c.Elements(NS.S + "is").Remove();
                c.SetAttributeValue("t", "inlineStr");
                var isEl = new XElement(NS.S + "is", si.Elements());
                var ext = c.Element(NS.S + "extLst"); if (ext != null) ext.AddBeforeSelf(isEl); else c.Add(isEl);
            }
            if (newS != s || c.Attribute("s") != null) c.SetAttributeValue("s", newS.ToString(CultureInfo.InvariantCulture));
            book.Modified.Add(sheet.Path);
            translatedCells[it.Sheet + "!" + it.Row + "," + it.Col] = plain;
            res["wrapApplied"] = (wrap || alreadyWrap);
            res["currentFontSizePt"] = newSize.HasValue ? newSize.Value : origSize;
            res["canWrap"] = !(wrap || alreadyWrap);
            res["canShrink"] = (newSize.HasValue ? newSize.Value : origSize) - 0.5 >= 7.0;
            res["reasonCode"] = reason;
            res["ratio"] = Math.Round(ratio, 2);
        }

        static void WriteComment(Item it, List<Run> runs, bool arial)
        {
            var textEl = it.CommentText;
            textEl.RemoveNodes();
            if (it.AuthorRun != null)
            {
                var ar = new XElement(NS.S + "r"); if (it.AuthorRun.Props != null) ar.Add(new XElement(it.AuthorRun.Props)); ar.Add(Util.MakeT(NS.S + "t", it.AuthorRun.Text)); textEl.Add(ar);
            }
            bool first = true;
            foreach (var r in runs)
            {
                var re = new XElement(NS.S + "r");
                XElement props = r.Props;
                if (props == null) props = new XElement(NS.S + "rPr", new XElement(NS.S + "sz", new XAttribute("val", "9")), new XElement(NS.S + "color", new XAttribute("indexed", "81")), new XElement(NS.S + "rFont", new XAttribute("val", "Arial")), new XElement(NS.S + "family", new XAttribute("val", "2")));
                re.Add(Rich.SmlProps(props, arial, null, null));
                re.Add(Util.MakeT(NS.S + "t", (first ? it.CommentLead : "") + r.Text));
                textEl.Add(re); first = false;
            }
        }
    }

    // =====================================================================================================
    // Verifier (re-open, structure, formulas, numbers, VBA)
    // =====================================================================================================
    public static class Verifier
    {
        static readonly Regex AllowedChange = new Regex(@"^xl/(worksheets/sheet[^/]*\.xml|sharedStrings\.xml|styles\.xml|drawings/drawing[^/]*\.xml|charts/chart[^/]*\.xml|comments[^/]*\.xml|threadedComments/[^/]*\.xml)$", RegexOptions.IgnoreCase);

        static string Digest(IEnumerable<string> lines) { var l = lines.ToList(); l.Sort(StringComparer.Ordinal); return Util.Sha256Hex(string.Join("\n", l.ToArray())); }

        static void Collect(XDocument d, string tag, List<string> formulas, List<string> numerics, Dictionary<string, string> structure)
        {
            var root = d.Root;
            foreach (var c in root.Descendants(NS.S + "c"))
            {
                string r = Util.Attr(c, "r") ?? "", t = Util.Attr(c, "t");
                var f = c.Element(NS.S + "f");
                if (f != null)
                {
                    formulas.Add(tag + "|" + r + "|" + f.Value + "|" + string.Join(";", f.Attributes().Select(a => a.Name.LocalName + "=" + a.Value).OrderBy(x => x).ToArray()));
                    continue;
                }
                if (t == null || t == "n" || t == "b" || t == "e" || t == "d")
                {
                    var v = c.Element(NS.S + "v"); if (v != null) numerics.Add(tag + "|" + r + "|" + (t ?? "n") + "|" + v.Value);
                }
            }
            foreach (var n in new[] { "sheetProtection", "mergeCells", "dataValidations", "cols", "conditionalFormatting", "hyperlinks", "pageSetup", "printOptions", "pageMargins", "rowBreaks", "colBreaks" })
            {
                var parts = root.Elements(NS.S + n).Select(e => e.ToString(SaveOptions.DisableFormatting)).ToArray();
                structure[tag + "|" + n] = string.Join("", parts);
            }
            structure[tag + "|childOrder"] = string.Join(",", root.Elements().Select(e => e.Name.LocalName).ToArray());
        }

        static string Without(XElement e, params string[] attributes) { if (e == null) return ""; var c = new XElement(e); foreach (var a in attributes) c.SetAttributeValue(a, null); return c.HasAttributes || c.HasElements ? c.ToString(SaveOptions.DisableFormatting) : ""; }

        // 体裁調整で変わってよいのは pageSetup の倍率（元の値か 85% 以上）と、その要素の追加だけ。
        static bool LayoutOnly(string key, XElement before, XElement after, string was, string now)
        {
            if (key.EndsWith("|childOrder")) return string.Join(",", now.Split(',').Where(x => x != "pageSetup").ToArray()) == was;
            if (!key.EndsWith("|pageSetup")) return false;
            var free = new[] { "scale", "fitToWidth", "fitToHeight" }; if (Without(before, free) != Without(after, free)) return false;
            double a = 100, b = 100; if (Util.Attr(before, "scale") != null) a = double.Parse(Util.Attr(before, "scale"), CultureInfo.InvariantCulture); if (Util.Attr(after, "scale") != null) b = double.Parse(Util.Attr(after, "scale"), CultureInfo.InvariantCulture);
            return b >= Math.Min(a, 85) && b <= Math.Max(a, 100);
        }

        // セルの集合と、文字の大きさ・配置を除いた書式（表示形式・罫線・塗り・保護・フォント名）。
        static List<string> Facets(Book b, SheetInfo s)
        {
            var xfs = b.CellXfs(); var fonts = b.Fonts(); var cache = new Dictionary<int, string>(); var list = new List<string>();
            foreach (var kv in s.Cells)
            {
                int i = Book.StyleIndex(kv.Value); string v;
                if (!cache.TryGetValue(i, out v))
                {
                    var xf = i >= 0 && i < xfs.Count ? xfs[i] : null; int f; int.TryParse(Util.Attr(xf, "fontId"), out f); var font = f >= 0 && f < fonts.Count ? new XElement(fonts[f]) : null; if (font != null) Rich.Sort(font, Rich.FontOrder).Elements(NS.S + "sz").Remove();
                    var p = xf == null ? null : xf.Element(NS.S + "protection"); var al = xf == null ? null : xf.Element(NS.S + "alignment");
                    v = string.Join("|", new[] { Util.Attr(xf, "borderId"), Util.Attr(xf, "fillId"), p == null ? "" : p.ToString(SaveOptions.DisableFormatting), font == null ? "" : font.ToString(SaveOptions.DisableFormatting), Util.Attr(al, "horizontal"), Util.Attr(al, "vertical"), Util.Attr(al, "indent") });
                    cache[i] = v;
                }
                list.Add(kv.Key.ToString(CultureInfo.InvariantCulture) + "|" + v);
            }
            return list;
        }

        // 図形は、文字・文字の大きさ・内側余白を除いて同じであること。
        static string DrawingShape(byte[] part)
        {
            var d = Util.LoadXml(part);
            foreach (var p in d.Descendants(NS.A + "p")) p.Elements().Where(e => e.Name != NS.A + "pPr").Remove();
            foreach (var body in d.Descendants(NS.A + "bodyPr")) foreach (var a in new[] { "lIns", "tIns", "rIns", "bIns" }) body.SetAttributeValue(a, null);
            return d.Root.ToString(SaveOptions.DisableFormatting);
        }

        public static Dictionary<string, object> Verify(byte[] orig, byte[] output) { return Verify(orig, output, false); }

        // allowLayoutAdjust：数式・数値・シート構成・結合・定義名・入力規則・条件付き書式・リンク・保護・VBA は同じ厳しさで見たまま、体裁調整分だけを許す。
        public static Dictionary<string, object> Verify(byte[] orig, byte[] output, bool allowLayoutAdjust, bool english = true)
        {
            var reasons = new List<string>();
            RawZip zo, zn;
            try { zo = RawZip.Load(orig); zn = RawZip.Load(output); }
            catch (Exception ex) { return (Dictionary<string, object>)Util.J("ok", false, "reasons", new List<string> { "zip: " + ex.Message }); }
            try
            {
                using (var ms = new MemoryStream(output))
                using (var za = new ZipArchive(ms, ZipArchiveMode.Read))
                    foreach (var e in za.Entries) using (var s = e.Open()) s.CopyTo(Stream.Null);
            }
            catch (Exception ex) { reasons.Add("zip reopen: " + ex.Message); }
            var namesO = zo.Entries.Select(e => e.Name).ToList(); var namesN = zn.Entries.Select(e => e.Name).ToList();
            if (!namesO.SequenceEqual(namesN)) reasons.Add("part list changed");
            var changed = new List<string>();
            foreach (var e in zo.Entries)
            {
                RawEntry n; if (!zn.ByName.TryGetValue(e.Name, out n)) continue;
                byte[] a = zo.Read(e), b = zn.Read(n);
                if (a.Length == b.Length && a.SequenceEqual(b)) continue;
                changed.Add(e.Name);
                if (!AllowedChange.IsMatch(e.Name)) reasons.Add("unexpected change: " + e.Name);
                try { Util.LoadXml(b); } catch (Exception ex) { reasons.Add("xml not well-formed: " + e.Name + " " + ex.Message); }
            }
            int formulaCount = 0, numericCount = 0; bool vbaOk = true; bool hasMacros = zo.Has("xl/vbaProject.bin");
            try
            {
                var bo = Book.Load(orig); var bn = Book.Load(output);
                var so = string.Join("|", bo.Sheets.Select(s => s.Name + "#" + s.SheetId + "#" + s.State + "#" + s.RelId).ToArray());
                var sn = string.Join("|", bn.Sheets.Select(s => s.Name + "#" + s.SheetId + "#" + s.State + "#" + s.RelId).ToArray());
                if (so != sn) reasons.Add("sheet list/order/visibility changed");
                var dno = bo.Wb.Root.Element(NS.S + "definedNames"); var dnn = bn.Wb.Root.Element(NS.S + "definedNames");
                if ((dno == null ? "" : dno.ToString(SaveOptions.DisableFormatting)) != (dnn == null ? "" : dnn.ToString(SaveOptions.DisableFormatting))) reasons.Add("defined names changed");
                var fo = new List<string>(); var no = new List<string>(); var so2 = new Dictionary<string, string>();
                var fn = new List<string>(); var nn = new List<string>(); var sn2 = new Dictionary<string, string>();
                foreach (var s in bo.Sheets.Where(x => x.IsWorksheet)) Collect(s.Doc, s.Name, fo, no, so2);
                foreach (var s in bn.Sheets.Where(x => x.IsWorksheet)) Collect(s.Doc, s.Name, fn, nn, sn2);
                formulaCount = fo.Count; numericCount = no.Count;
                if (Digest(fo) != Digest(fn)) reasons.Add("formula cells changed");
                if (Digest(no) != Digest(nn)) reasons.Add("numeric cells changed");
                foreach (var kv in so2)
                {
                    string v; if (sn2.TryGetValue(kv.Key, out v) && v == kv.Value) continue;
                    string name = kv.Key.Substring(0, kv.Key.LastIndexOf('|'));
                    if (allowLayoutAdjust && v != null && LayoutOnly(kv.Key, bo.SheetByName[name].Doc.Root.Element(NS.S + "pageSetup"), bn.SheetByName[name].Doc.Root.Element(NS.S + "pageSetup"), kv.Value, v)) continue;
                    reasons.Add("structure changed: " + kv.Key);
                }
                if (allowLayoutAdjust)
                {
                    var sameFormat = EnglishDates.Compare(bo, bn, english);
                    foreach (var s in bo.Sheets.Where(x => x.IsWorksheet))
                    {
                        var other = bn.SheetByName[s.Name];
                        if (Digest(Facets(bo, s)) != Digest(Facets(bn, other)) ||
                            s.Cells.Any(kv => !sameFormat(Book.StyleIndex(kv.Value), Book.StyleIndex(other.Cells[kv.Key]))))
                            reasons.Add("cell format changed: " + s.Name);
                    }
                    foreach (var p in changed.Where(x => x.StartsWith("xl/drawings/", StringComparison.OrdinalIgnoreCase))) if (DrawingShape(zo.Read(p)) != DrawingShape(zn.Read(p))) reasons.Add("drawing changed: " + p);
                }
            }
            catch (Exception ex) { reasons.Add("reload: " + ex.Message); }
            if (hasMacros)
            {
                var a = zo.Read("xl/vbaProject.bin"); var b = zn.Read("xl/vbaProject.bin");
                vbaOk = b != null && Util.Sha256Hex(a) == Util.Sha256Hex(b);
                if (!vbaOk) reasons.Add("vbaProject.bin hash mismatch");
            }
            return (Dictionary<string, object>)Util.J("ok", reasons.Count == 0, "reasons", reasons, "formulaCells", formulaCount, "numericCells", numericCount,
                "total", formulaCount + numericCount, "hasMacros", hasMacros, "vbaMatched", vbaOk, "changedParts", changed,
                "vbaSha256", hasMacros ? Util.Sha256Hex(zo.Read("xl/vbaProject.bin")) : null);
        }
    }

    // =====================================================================================================
    // API for PowerShell (JSON in / JSON out)
    // =====================================================================================================
    public static class Api
    {
        public static byte[] ReadShared(string path)
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var ms = new MemoryStream()) { fs.CopyTo(ms); return ms.ToArray(); }
        }

        public static string Detect(string path)
        {
            var head = new byte[8]; int n;
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) n = fs.Read(head, 0, 8);
            string fmt = "unknown";
            if (n >= 8 && head[0] == 0xD0 && head[1] == 0xCF && head[2] == 0x11 && head[3] == 0xE0 && head[4] == 0xA1 && head[5] == 0xB1 && head[6] == 0x1A && head[7] == 0xE1) fmt = "ole2";
            else if (n >= 4 && head[0] == 0x50 && head[1] == 0x4B && head[2] == 0x03 && head[3] == 0x04) fmt = "zip";
            bool wb = false;
            if (fmt == "zip") { try { var z = RawZip.Load(ReadShared(path)); wb = z.Has("xl/workbook.xml"); } catch { wb = false; } }
            return Util.Json().Serialize(Util.J("format", fmt, "hasWorkbook", wb));
        }

        static List<object> SheetSummaries(Book b, Discovery d)
        {
            var list = new List<object>();
            foreach (var s in b.Sheets.Where(x => x.IsWorksheet))
            {
                int pivots = s.PathsOfType("/pivotTable").Count();
                list.Add(Util.J("name", s.Name, "index", s.Index, "visible", s.State == "visible", "state", s.State, "sheetProtected", s.Protected,
                    "textCells", d.Get(s.Name, "textCells"), "shapesAndCharts", d.Get(s.Name, "shapes") + d.Get(s.Name, "charts"),
                    "protectedFormulaStrings", d.Get(s.Name, "formulaStrings"), "protectedLookupKeys", d.Get(s.Name, "protectedKeys"),
                    "pivots", pivots, "images", d.Get(s.Name, "images"), "comments", d.Get(s.Name, "comments"), "headerFooter", d.Get(s.Name, "headerFooter"),
                    "itemCount", d.Items.Count(i => i.Sheet == s.Name)));
            }
            return list;
        }

        public static string Inspect(string path) { return Inspect(path, "auto"); }

        // direction: auto（自動判定の方向で数える）/ ja_to_en / en_to_ja（手動指定の方向で数える。detectedDirection は常に自動判定の結果）。
        public static string Inspect(string path, string direction)
        {
            var b = Book.Load(ReadShared(path));
            var d = Scanner.Discover(b, "ja_to_en", null);
            int ja = d.JaChars, lat = d.LatinChars;
            string dir = "ja_to_en";
            if (ja + lat > 0 && ((double)ja / (ja + lat)) < 0.15 && lat > ja) dir = "en_to_ja";
            string scan = (direction == "ja_to_en" || direction == "en_to_ja") ? direction : dir;
            if (scan != "ja_to_en") d = Scanner.Discover(b, scan, null);
            return Util.Json().Serialize(Util.J("hasMacros", b.HasMacros, "detectedDirection", dir, "scanDirection", scan, "jaChars", ja, "latinChars", lat, "sheets", SheetSummaries(b, d)));
        }

        public static string Extract(string path, string optionsJson)
        {
            var opt = (Dictionary<string, object>)Util.Json().DeserializeObject(optionsJson);
            string direction = opt.ContainsKey("direction") ? Convert.ToString(opt["direction"]) : "ja_to_en";
            HashSet<string> sheets = null;
            if (opt.ContainsKey("sheets") && opt["sheets"] is object[]) sheets = new HashSet<string>(((object[])opt["sheets"]).Select(x => Convert.ToString(x)));
            var b = Book.Load(ReadShared(path));
            var d = Scanner.Discover(b, direction, sheets);
            var items = d.Items.Select(ItemJson).ToList();
            var skipped = d.Skipped.Values.Select(u => (object)Util.J("sheet", u.Sheet, "reasonCode", u.ReasonCode, "addresses", u.Addresses, "count", u.Addresses.Count)).ToList();
            var texts = new Dictionary<string, object>(); foreach (var kv in d.SheetTexts) texts[kv.Key] = kv.Value;
            return Util.Json().Serialize(Util.J("items", items, "untranslated", skipped, "sheetTexts", texts, "hasMacros", b.HasMacros, "sheets", SheetSummaries(b, d)));
        }

        static object ItemJson(Item i)
        {
            return Util.J("itemId", i.LocalId, "sheet", i.Sheet, "sheetIndex", i.SheetIndex, "targetKind", i.Kind, "address", i.Address,
                "role", i.Role, "text", i.Text, "styleIds", i.Plan.StyleIds, "layer", i.Plan.Layer, "presetFallback", i.Plan.PresetFallback, "fontSizePt", i.FontSize,
                "ctx", i.Ctx, "textLinkSource", i.TextLinkSource, "shapeName", i.ShapeName);
        }

        static Dictionary<string, object> Request(string json) { return (Dictionary<string, object>)Util.Json().DeserializeObject(json); }

        // 隔離 Excel に測らせる対象：列幅の種類ごとの代表列、自動行高の行、表示文字が要る数値セル。
        public static string MeasurePlan(string path)
        {
            var b = Book.Load(ReadShared(path)); var list = new List<object>(); int texts = 600;
            foreach (var s in b.Sheets.Where(x => x.IsWorksheet && x.State == "visible"))
            {
                var cols = new Dictionary<string, object>(); int end = Math.Max(s.MaxCol, 60) + 40; foreach (var x in s.Cols) if (x[0] <= 16384) end = Math.Max(end, (int)Math.Min(x[0] + 1, 16384));
                for (int c = 1; c <= Math.Min(end, 16384); c++) { string k = SheetLayout.WidthKey(s, c); if (!cols.ContainsKey(k) && !s.ColHidden(c)) cols[k] = c; }
                var rows = new List<int>(); var shown = new List<string>(); var data = s.Doc.Root.Element(NS.S + "sheetData"); int last = 0;
                if (data != null) foreach (var row in data.Elements(NS.S + "row"))
                    {
                        int r; if (!int.TryParse(Util.Attr(row, "r"), out r)) r = last + 1; last = r; if (s.HiddenRows.Contains(r)) continue;
                        if (Util.Attr(row, "ht") == null && row.HasElements && rows.Count < 3000) rows.Add(r);
                        foreach (var c in row.Elements(NS.S + "c"))
                        {
                            string t = Util.Attr(c, "t"); int rr, cc; if (texts <= 0 || c.Element(NS.S + "v") == null || (t != null && t != "n" && t != "d") || !Util.ParseCell(Util.Attr(c, "r"), out rr, out cc)) continue;
                            shown.Add(rr.ToString(CultureInfo.InvariantCulture) + "," + cc.ToString(CultureInfo.InvariantCulture)); texts--;
                        }
                    }
                list.Add(Util.J("name", s.Name, "cols", cols, "rows", rows, "texts", shown));
            }
            return Util.Json().Serialize(Util.J("sheets", list));
        }

        // Extract に、シートの寸法・罫線・塗り・配置・印刷設定・図形の矩形と、項目ごとの有効視覚枠・文字数の目安（charBudget）を加えたもの。
        public static string ExtractLayout(string path, string optionsJson)
        {
            var opt = Request(optionsJson); object v;
            string direction = opt.TryGetValue("direction", out v) && v != null ? Convert.ToString(v) : "ja_to_en";
            var sheets = opt.TryGetValue("sheets", out v) && v is object[] ? new HashSet<string>(((object[])v).Select(x => Convert.ToString(x))) : null;
            var b = Book.Load(ReadShared(path)); var d = Scanner.Discover(b, direction, sheets); var plan = new LayoutPlan(b, d, null, opt); bool truncated;
            var items = d.Items.Select(i =>
            {
                var o = (Dictionary<string, object>)ItemJson(i); ItemFit f;
                if (plan.Fits.TryGetValue(i.LocalId, out f)) foreach (var kv in (Dictionary<string, object>)plan.Describe(f)) if (kv.Key.StartsWith("effective") || kv.Key == "charBudget" || kv.Key == "multiline" || kv.Key == "wrap" || kv.Key == "shrinkToFit") o[kv.Key] = kv.Value;
                return (object)o;
            }).ToList();
            var texts = new Dictionary<string, object>(); foreach (var kv in d.SheetTexts) texts[kv.Key] = kv.Value;
            // cells を false にすると、シートはページ設定だけを返す（訳すだけのときに大きな一覧を往復させない）。
            var pages = plan.Preview(out truncated, !(opt.TryGetValue("cells", out v) && v is bool && !(bool)v));
            return Util.Json().Serialize(Util.J("items", items, "sheetTexts", texts, "hasMacros", b.HasMacros, "sheets", pages, "previewTruncated", truncated));
        }

        // 収め込みつきの書込み。戻り値は [結果 JSON, プレビュー JSON, 印刷 HTML]（後の 2 つは preview / html を求めたときだけ）。
        public static string[] WriteLayout(string srcPath, string outPath, string requestJson)
        {
            var req = Request(requestJson); req["layoutMode"] = "grid_pdf_fit"; byte[] output; LayoutPlan plan; List<object> preview; object v;
            bool html = req.TryGetValue("html", out v) && v is bool && (bool)v; if (html) req["preview"] = true;
            var res = Writer.Write(ReadShared(srcPath), req, out output, out plan, out preview);
            File.WriteAllBytes(outPath, output);
            return new[] { Util.Json().Serialize(res), preview == null ? "[]" : Util.Json().Serialize(preview), html ? PrintHtml.Build(plan, preview) : "" };
        }

        // 原本のままの印刷 HTML（Excel が無い環境の原本 PDF 用）。
        public static string PrintSource(string path, string optionsJson)
        {
            var b = Book.Load(ReadShared(path)); var opt = Request(optionsJson); object v; bool truncated;
            var plan = new LayoutPlan(b, Scanner.Discover(b, opt.TryGetValue("direction", out v) ? Convert.ToString(v) : "ja_to_en", null), null, opt);
            return PrintHtml.Build(plan, plan.Preview(out truncated));
        }

        public static void WriteInspectionCopy(string path, string outPath) { File.WriteAllBytes(outPath, InspectionCopy.Build(ReadShared(path))); }

        public static string Write(string srcPath, string outPath, string requestJson)
        {
            var req = (Dictionary<string, object>)Util.Json().DeserializeObject(requestJson);
            byte[] output;
            var res = Writer.Write(ReadShared(srcPath), req, out output);
            File.WriteAllBytes(outPath, output);
            return Util.Json().Serialize(res);
        }

        public static string Verify(string srcPath, string outPath)
        {
            return Verify(srcPath, outPath, false);
        }

        public static string Verify(string srcPath, string outPath, bool allowLayoutAdjust, string direction)
        {
            return Util.Json().Serialize(Verifier.Verify(ReadShared(srcPath), ReadShared(outPath), allowLayoutAdjust, direction == "ja_to_en"));
        }

        public static string Verify(string srcPath, string outPath, bool allowLayoutAdjust)
        {
            return Util.Json().Serialize(Verifier.Verify(ReadShared(srcPath), ReadShared(outPath), allowLayoutAdjust));
        }
    }
}
