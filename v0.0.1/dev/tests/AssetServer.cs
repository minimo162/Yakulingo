using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading.Tasks;
using System.Text.RegularExpressions;

public sealed class AssetServer : IDisposable {
    readonly TcpListener listener = new TcpListener(IPAddress.Loopback, 0);
    readonly Task worker;
    volatile bool stopped;
    public readonly int Port;
    public volatile bool Redirect;
    public AssetServer(string directory) {
        listener.Start();
        Port = ((IPEndPoint)listener.LocalEndpoint).Port;
        worker = Task.Run(() => {
            while (!stopped) {
                if (!listener.Pending()) {
                    System.Threading.Thread.Sleep(10);
                    continue;
                }
                using (var socket = listener.AcceptTcpClient())
                using (var stream = socket.GetStream()) {
                    stream.ReadTimeout = 5000;
                    var reader = new StreamReader(stream);
                    string line = reader.ReadLine();
                    if (line == null) continue;
                    while (!String.IsNullOrEmpty(reader.ReadLine())) {}
                    var match = Regex.Match(line, @"^GET /(manifest\.json|SHA256SUMS\.txt|update-files\.txt|YakuLingo-v[0-9.]+\.zip) HTTP/");
                    string path = Path.Combine(directory, match.Groups[1].Value);
                    bool found = match.Success && File.Exists(path);
                    string status = Redirect ? "302 Found\r\nLocation: https://outside.invalid/" : found ? "200 OK" : "404 Not Found";
                    byte[] body = found && !Redirect ? File.ReadAllBytes(path) : new byte[0];
                    byte[] header = Encoding.ASCII.GetBytes("HTTP/1.1 " + status + "\r\nConnection: close\r\nContent-Length: " + body.Length + "\r\n\r\n");
                    stream.Write(header, 0, header.Length);
                    stream.Write(body, 0, body.Length);
                }
            }
        });
    }
    public void Dispose() {
        if (stopped) return;
        stopped = true;
        try { worker.GetAwaiter().GetResult(); }
        finally { listener.Stop(); }
    }
}
