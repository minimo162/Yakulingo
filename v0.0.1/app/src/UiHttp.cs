using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
namespace YakuV0 {
 public sealed class UiHttp : IDisposable {
    readonly TcpListener server=new TcpListener(IPAddress.Loopback,0);
    public readonly int Port;
    public readonly string Token;
    public UiHttp(){
        byte[] bytes=new byte[32];
        using(var rng=new RNGCryptoServiceProvider()){rng.GetBytes(bytes);}
        Token=BitConverter.ToString(bytes).Replace("-","").ToLowerInvariant();
        server.Start();
        Port=((IPEndPoint)server.LocalEndpoint).Port;
    }
    public void Dispose(){server.Stop();}
    public TcpClient Next(){return server.Pending()?server.AcceptTcpClient():null;}
    public sealed class Request { public string Method,Path,Body; }
    // ファイルや画像を運ぶ依頼だけ、本文を 64 MiB まで受け取る。
    static readonly string[] LargeBodies={"/api/jobs/file","/api/jobs/pdf","/api/jobs/ocr","/api/jobs/xlsx-apply","/api/pdf/export"};
    public static string AssetType(string path){
        if(path=="/ocr-ui.js"||path=="/pdf-ui.js"||path=="/pdf-text-reconstruct.mjs"||path=="/pdf-document.js")return "application/javascript";
        if(path=="/icons.js"||path=="/modes-ui.js"||path=="/xlsx-workbench.js")return "application/javascript; charset=utf-8";
        if(System.Text.RegularExpressions.Regex.IsMatch(path,@"\A/vendor/pdfjs/(?:cmaps/|wasm/)?LICENSE(?:_[A-Z0-9_]+)?\z"))return "text/plain";
        if(System.Text.RegularExpressions.Regex.IsMatch(path,@"\A/vendor/pdfjs/(?:build|cmaps|wasm)/[a-zA-Z0-9_-]+(?:\.[a-zA-Z0-9_-]+)*\z")){
            switch(Path.GetExtension(path)){
                case ".js": case ".mjs": return "application/javascript";
                case ".bcmap": return "application/octet-stream";
                case ".wasm": return "application/wasm";
            }
        }
        switch(path){
            case "/fonts/Figtree-Regular.woff2":
            case "/fonts/Figtree-Medium.woff2":
            case "/fonts/Figtree-SemiBold.woff2": return "font/woff2";
            case "/fonts/Figtree-Bold.ttf": return "font/ttf";
            default: return null;
        }
    }
    int Authorize(string path,string query,string method,Dictionary<string,string> headers){
        string host,origin,referer,key;
        if(!headers.TryGetValue("Host",out host)||host!="127.0.0.1:"+Port) return 403;
        var root="http://"+host;
        headers.TryGetValue("Origin",out origin);
        headers.TryGetValue("Referer",out referer);
        if(origin!=null && origin!=root || referer!=null && !referer.StartsWith(root+"/",StringComparison.Ordinal))return 403;
        if(method!="GET" && (origin==null||referer==null))return 403;
        if(method=="GET" && (path=="/styles.css"||path=="/app.js"||AssetType(path)!=null))return 200;
        if(path=="/") key=query.StartsWith("token=",StringComparison.Ordinal)?query.Substring(6):null;
        else headers.TryGetValue("X-Yaku-Session",out key);
        if(String.IsNullOrEmpty(key))return 401;
        if(key.Length!=Token.Length)return 403;
        int different=0;
        for(int i=0;i<Token.Length;i++)different|=Token[i]^key[i];
        return different==0?200:403;
    }
    public Request Read(TcpClient client){
        var stream=client.GetStream();
        stream.ReadTimeout=2000;
        var bytes=new byte[16384];
        int n=0;
        var deadline=DateTime.UtcNow.AddSeconds(5);
        do{
            int b=stream.ReadByte();
            if(b<0||n==bytes.Length||DateTime.UtcNow>deadline)throw new IOException();
            bytes[n++]=(byte)b;
        }while(n<4||bytes[n-4]!=13||bytes[n-3]!=10||bytes[n-2]!=13||bytes[n-1]!=10);
        var lines=Encoding.ASCII.GetString(bytes,0,n).Split(new[]{"\r\n"},StringSplitOptions.None);
        var first=lines[0].Split(' ');
        if(first.Length!=3||!first[1].StartsWith("/"))throw new IOException();
        var url=first[1].Split(new[]{'?'},2);
        var headers=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        for(int i=1;lines[i].Length>0;i++){
            int colon=lines[i].IndexOf(':');
            if(colon<1)throw new IOException();
            headers.Add(lines[i].Substring(0,colon),lines[i].Substring(colon+1).Trim());
        }
        int code=Authorize(url[0],url.Length==2?url[1]:"",first[0],headers);
        if(code!=200){
            Reply(client,code,"application/json","{}");
            client.Client.Shutdown(SocketShutdown.Send);
            stream.ReadTimeout=250;
            try { while(stream.DataAvailable && DateTime.UtcNow<deadline && stream.Read(bytes,0,bytes.Length)>0){} }
            catch(IOException){ /* Peer closed after receiving the rejection. */ }
            return null;
        }
        int size=0;string raw;
        int limit=Array.IndexOf(LargeBodies,url[0])>=0?67108864:1048576;
        if(headers.ContainsKey("Transfer-Encoding")||(headers.TryGetValue("Content-Length",out raw)&&
           (!Int32.TryParse(raw,out size)||size<0||size>limit)))throw new IOException();
        if(headers.ContainsKey("Expect")){
            var go=Encoding.ASCII.GetBytes("HTTP/1.1 100 Continue\r\n\r\n");
            stream.Write(go,0,go.Length);
        }
        var body=new byte[size];
        for(int p=0;p<size;){
            int count=stream.Read(body,p,size-p);
            if(count==0||DateTime.UtcNow>deadline)throw new IOException();
            p+=count;
        }
        return new Request{Method=first[0],Path=url[0],Body=new UTF8Encoding(false,true).GetString(body)};
    }
    public static void Reply(TcpClient client,int status,string type,string body){
        ReplyBytes(client,status,type+"; charset=utf-8",Encoding.UTF8.GetBytes(body));
    }
    public static void ReplyBytes(TcpClient client,int status,string type,byte[] data){
        var header=Encoding.ASCII.GetBytes("HTTP/1.1 "+status+" Response\r\nContent-Length: "+data.Length+
            "\r\nContent-Type: "+type+"\r\nCache-Control: no-store\r\nConnection: close\r\n"+
            "Referrer-Policy: same-origin\r\nX-Content-Type-Options: nosniff\r\n"+
            "Content-Security-Policy: default-src 'self'; script-src 'self' 'wasm-unsafe-eval'; worker-src 'self'; img-src 'self' data: blob:; frame-ancestors 'none'; base-uri 'none'; object-src 'none'; form-action 'none'\r\n\r\n");
        var stream=client.GetStream();
        stream.WriteTimeout=10000;
        stream.Write(header,0,header.Length);
        stream.Write(data,0,data.Length);
    }
 }
}
