using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace YakuV0
{
    // ページ画像を並べただけの PDF 1.4 を、標準のライブラリだけで書く。1 ページの大きさは、受け取った pt のとおりにする。
    public static class PdfExport
    {
        sealed class Picture { public int Width, Height; public byte[] Data; public string Filter, Color; }

        public static byte[] Build(string name, string[] images, double[] widths, double[] heights)
        {
            if (images.Length == 0 || images.Length != widths.Length || images.Length != heights.Length) throw new ArgumentException("invalid_input");
            using (var file = new MemoryStream())
            {
                var offsets = new List<long>();
                Write(file, "%PDF-1.4\n%\u00E2\u00E3\u00CF\u00D3\n");
                // 1 目録、2 ページの一覧、3 文書名。ページごとに 3 つ（ページ・描く命令・画像）が続く。
                var kids = new StringBuilder();
                for (int i = 0; i < images.Length; i++) kids.Append(4 + i * 3).Append(" 0 R ");
                Add(file, offsets, "<< /Type /Catalog /Pages 2 0 R >>", null);
                Add(file, offsets, "<< /Type /Pages /Count " + images.Length + " /Kids [ " + kids + "] >>", null);
                Add(file, offsets, "<< /Title <FEFF" + BitConverter.ToString(Encoding.BigEndianUnicode.GetBytes(name ?? "")).Replace("-", "") + "> /Producer (YakuLingo) >>", null);
                for (int i = 0; i < images.Length; i++)
                {
                    string width = Number(widths[i]), height = Number(heights[i]);
                    var picture = Read(images[i]);
                    int first = 4 + i * 3;
                    Add(file, offsets, "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + width + " " + height + "] /Resources << /ProcSet [/PDF /ImageB /ImageC] /XObject << /Page " + (first + 2) + " 0 R >> >> /Contents " + (first + 1) + " 0 R >>", null);
                    Add(file, offsets, "<< ", Encoding.ASCII.GetBytes("q " + width + " 0 0 " + height + " 0 0 cm /Page Do Q\n"));
                    Add(file, offsets, "<< /Type /XObject /Subtype /Image /Width " + picture.Width + " /Height " + picture.Height + " /BitsPerComponent 8 /ColorSpace /" + picture.Color + " /Filter /" + picture.Filter + " ", picture.Data);
                }
                long table = file.Position;
                Write(file, "xref\n0 " + (offsets.Count + 1) + "\n0000000000 65535 f \n");
                foreach (long offset in offsets) Write(file, offset.ToString("D10", CultureInfo.InvariantCulture) + " 00000 n \n");
                Write(file, "trailer\n<< /Size " + (offsets.Count + 1) + " /Root 1 0 R /Info 3 0 R >>\nstartxref\n" + table + "\n%%EOF\n");
                return file.ToArray();
            }
        }

        static string Number(double value) { return value.ToString("0.####", CultureInfo.InvariantCulture); }
        static void Write(Stream file, string text) { var bytes = Encoding.GetEncoding(28591).GetBytes(text); file.Write(bytes, 0, bytes.Length); }
        // data があるときの head は、辞書を閉じる前まで。
        static void Add(Stream file, List<long> offsets, string head, byte[] data)
        {
            offsets.Add(file.Position);
            Write(file, offsets.Count + " 0 obj\n" + head);
            if (data != null) { Write(file, "/Length " + data.Length + " >>\nstream\n"); file.Write(data, 0, data.Length); Write(file, "\nendstream"); }
            Write(file, "\nendobj\n");
        }

        static Picture Read(string base64)
        {
            byte[] bytes;
            try { bytes = Convert.FromBase64String(base64); } catch (FormatException) { throw new InvalidDataException("invalid_image"); }
            // 先頭だけでなく終わりの印も見て、途中で切れた画像を白いページにしない。
            int end = bytes.Length;
            bool jpeg = end > 4 && bytes[0] == 0xFF && bytes[1] == 0xD8 && bytes[end - 2] == 0xFF && bytes[end - 1] == 0xD9, png = end >= 57 && Big(bytes, 0) == 0x89504E47 && Big(bytes, end - 8) == 0x49454E44;
            if (!jpeg && !png) throw new InvalidDataException("invalid_image");
            // 展開後の大きさは、画像を開く前に確かめる。
            if (png && (long)Big(bytes, 16) * Big(bytes, 20) > 64L * 1024 * 1024) throw new InvalidDataException("invalid_image");
            var picture = jpeg ? Jpeg(bytes) : null;
            if (picture != null) return picture;
            try
            {
                using (var stream = new MemoryStream(bytes, false)) using (var source = new Bitmap(stream))
                using (var page = new Bitmap(source.Width, source.Height, PixelFormat.Format24bppRgb))
                {
                    using (var paint = Graphics.FromImage(page))
                    {
                        // 透けている所は、紙と同じ白にする。
                        paint.Clear(Color.White); paint.InterpolationMode = InterpolationMode.NearestNeighbor; paint.PixelOffsetMode = PixelOffsetMode.Half;
                        paint.DrawImage(source, new Rectangle(0, 0, page.Width, page.Height), 0, 0, source.Width, source.Height, GraphicsUnit.Pixel);
                    }
                    // 文字の多いページは劣化の無い圧縮、写真の多いページは JPEG の方が小さくなる。小さい方を使う。
                    var flat = Deflate(page); var photo = ToJpeg(page);
                    return new Picture { Width = page.Width, Height = page.Height, Color = "DeviceRGB", Data = flat.Length <= photo.Length ? flat : photo, Filter = flat.Length <= photo.Length ? "FlateDecode" : "DCTDecode" };
                }
            }
            catch (ArgumentException) { throw new InvalidDataException("invalid_image"); }
        }
        static uint Big(byte[] bytes, int at) { return (uint)(bytes[at] << 24 | bytes[at + 1] << 16 | bytes[at + 2] << 8 | bytes[at + 3]); }

        // JPEG はそのまま入れられる。大きさと色の数を見出しから読み、CMYK などの特殊なものは開いて作り直す。
        static Picture Jpeg(byte[] bytes)
        {
            for (int at = 2; at + 9 < bytes.Length; )
            {
                if (bytes[at] != 0xFF) return null;
                int mark = bytes[at + 1];
                if (mark == 0xFF) { at++; continue; }
                if (mark >= 0xD0 && mark <= 0xD9 || mark == 1) { at += 2; continue; }
                int size = bytes[at + 2] << 8 | bytes[at + 3];
                if (mark >= 0xC0 && mark <= 0xCF && mark != 0xC4 && mark != 0xC8 && mark != 0xCC)
                {
                    int height = bytes[at + 5] << 8 | bytes[at + 6], width = bytes[at + 7] << 8 | bytes[at + 8], colors = bytes[at + 9];
                    if (width == 0 || height == 0 || (long)width * height > 64L * 1024 * 1024) throw new InvalidDataException("invalid_image");
                    // PDF 1.4 の DCTDecode が読めるのは、基本・拡張・プログレッシブの 8 ビット。
                    if (mark > 0xC2 || bytes[at + 4] != 8 || colors != 1 && colors != 3) return null;
                    return new Picture { Width = width, Height = height, Data = bytes, Filter = "DCTDecode", Color = colors == 1 ? "DeviceGray" : "DeviceRGB" };
                }
                if (size < 2) return null;
                at += 2 + size;
            }
            return null;
        }
        static byte[] ToJpeg(Bitmap page)
        {
            using (var stream = new MemoryStream()) using (var options = new EncoderParameters(1))
            {
                options.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, 92L);
                page.Save(stream, Array.Find(ImageCodecInfo.GetImageEncoders(), delegate(ImageCodecInfo c) { return c.FormatID == ImageFormat.Jpeg.Guid; }), options);
                return stream.ToArray();
            }
        }
        static byte[] Deflate(Bitmap page)
        {
            int width = page.Width * 3; var row = new byte[width]; uint a = 1, b = 0;
            var data = page.LockBits(new Rectangle(0, 0, page.Width, page.Height), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            try
            {
                using (var stream = new MemoryStream())
                {
                    stream.WriteByte(0x78); stream.WriteByte(0x9C);
                    using (var zip = new DeflateStream(stream, CompressionLevel.Optimal, true))
                    {
                        for (int y = 0; y < page.Height; y++)
                        {
                            System.Runtime.InteropServices.Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), row, 0, width);
                            for (int x = 0; x < width; x += 3) { byte blue = row[x]; row[x] = row[x + 2]; row[x + 2] = blue; }
                            for (int x = 0; x < width; x++) { a += row[x]; b += a; if ((x & 2047) == 2047) { a %= 65521; b %= 65521; } }
                            a %= 65521; b %= 65521;
                            zip.Write(row, 0, width);
                        }
                    }
                    uint check = b << 16 | a;
                    for (int shift = 24; shift >= 0; shift -= 8) stream.WriteByte((byte)(check >> shift));
                    return stream.ToArray();
                }
            }
            finally { page.UnlockBits(data); }
        }
    }
}
