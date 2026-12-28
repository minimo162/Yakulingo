# PDF のページ数・PNG 化と画像の行矩形。Windows 標準の WinRT だけを使い、配布物を増やさない。
function Add-YakuWinRtType([string]$Name,[string]$Source,[string[]]$Metadata){
    # Add-Type は .winmd を参照できないため、C# コンパイラを直接呼ぶ。型はプロセスで 1 回だけ作る。
    foreach($assembly in [AppDomain]::CurrentDomain.GetAssemblies()){
        $type=$assembly.GetType($Name,$false)
        if($type){return $type}
    }
    $windows=Join-Path $env:windir 'System32\WinMetadata'
    $runtime=[Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()
    $options=[CodeDom.Compiler.CompilerParameters]::new()
    $options.GenerateInMemory=$true
    foreach($item in $Metadata){[void]$options.ReferencedAssemblies.Add("$windows\Windows.$item.winmd")}
    foreach($item in 'System.Runtime','System.Runtime.InteropServices.WindowsRuntime','System.Runtime.WindowsRuntime'){
        [void]$options.ReferencedAssemblies.Add((Join-Path $runtime "$item.dll"))
    }
    [void]$options.ReferencedAssemblies.Add('System.dll')
    $compiler=[Microsoft.CSharp.CSharpCodeProvider]::new()
    try{$built=$compiler.CompileAssemblyFromSource($options,$Source)}finally{$compiler.Dispose()}
    if($built.Errors.HasErrors){throw 'winrt_unavailable'}
    $built.CompiledAssembly.GetType($Name)
}

function Get-YakuPdfRenderer {
    Add-YakuWinRtType 'YakuV0.PdfPages' @"
using System; using System.Collections.Generic; using System.Threading;
using Windows.Data.Pdf; using Windows.Foundation; using Windows.Storage.Streams;
namespace YakuV0 {
    public static class PdfPages {
        static double ratio = 1;
        static void Wait(IAsyncInfo work) {
            var limit = DateTime.UtcNow.AddSeconds(60);
            while (work.Status == AsyncStatus.Started) { if (DateTime.UtcNow > limit) { work.Cancel(); throw new TimeoutException("pdf_render"); } Thread.Sleep(5); }
            if (work.Status != AsyncStatus.Completed) throw work.ErrorCode ?? new OperationCanceledException();
        }
        static T Get<T>(IAsyncOperation<T> work) { Wait(work); return work.GetResults(); }
        // ファイルを開いたままにしないよう、メモリ上のコピーから読む。
        static PdfDocument Open(byte[] pdf) {
            var memory = new InMemoryRandomAccessStream();
            using (var writer = new DataWriter(memory.GetOutputStreamAt(0))) { writer.WriteBytes(pdf); Get<uint>(writer.StoreAsync()); Get<bool>(writer.FlushAsync()); writer.DetachStream(); }
            memory.Seek(0);
            return Get(PdfDocument.LoadFromStreamAsync(memory));
        }
        public static int Count(byte[] pdf) { return (int)Open(pdf).PageCount; }
        static byte[] Page(PdfDocument document, uint index, uint width) {
            using (var page = document.GetPage(index)) using (var image = new InMemoryRandomAccessStream()) {
                var options = new PdfPageRenderOptions(); options.DestinationWidth = Math.Max(1, (uint)Math.Round(width / ratio));
                var work = page.RenderToStreamAsync(image, options); Wait(work); work.GetResults();
                using (var reader = new DataReader(image.GetInputStreamAt(0))) { Get<uint>(reader.LoadAsync((uint)image.Size)); var bytes = new byte[image.Size]; reader.ReadBytes(bytes); return bytes; }
            }
        }
        // dpi は用紙に対する細かさ（A4 縦で 150 dpi なら幅 1240 画素）。表示倍率で拡大される分は最初のページで測って打ち消す。
        public static byte[][] Render(byte[] pdf, int dpi, int limit) {
            var document = Open(pdf); var list = new List<byte[]>();
            for (uint i = 0; i < document.PageCount && i < limit; i++) {
                int width; using (var page = document.GetPage(i)) width = (int)Math.Min(2480, Math.Max(200, Math.Round(page.Size.Width / 96 * dpi)));
                var png = Page(document, i, (uint)width); int actual = (png[16] << 24) | (png[17] << 16) | (png[18] << 8) | png[19];
                if (Math.Abs(actual - width) > 2) { ratio *= (double)actual / width; png = Page(document, i, (uint)width); }
                list.Add(png);
            }
            return list.ToArray();
        }
    }
}
"@ 'Foundation','Data','Storage'
}
function Get-YakuPdfPageCount([byte[]]$Pdf){(Get-YakuPdfRenderer)::Count($Pdf)}
function ConvertTo-YakuPdfPng([byte[]]$Pdf,[int]$Dpi=150,[int]$Limit=30){
    # 1 ページごとに PNG のバイト列を 1 個ずつ返す。
    foreach($png in (Get-YakuPdfRenderer)::Render($Pdf,$Dpi,$Limit)){,$png}
}