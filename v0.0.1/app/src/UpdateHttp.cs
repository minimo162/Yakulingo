using System;
using System.IO;
using System.Net;
using System.Collections.Generic;
using System.IO.Compression;
using System.Text.RegularExpressions;

namespace YakuV0 {
 public static class UpdateHttp {
    public static bool Allowed(Uri uri) {
        return uri.IsAbsoluteUri && uri.Scheme=="https" && uri.Port==443 && uri.UserInfo.Length==0 &&
            (uri.Host=="github.com" || uri.Host.EndsWith(".githubusercontent.com",StringComparison.OrdinalIgnoreCase));
    }
    public static HttpWebRequest Request(Uri uri) {
        if(!Allowed(uri)) throw new InvalidDataException("update_url");
        var request=(HttpWebRequest)WebRequest.Create(uri);
        request.Proxy=WebRequest.GetSystemWebProxy();
        request.Proxy.Credentials=CredentialCache.DefaultNetworkCredentials;
        request.AllowAutoRedirect=false;
        request.Timeout=8000;
        request.ReadWriteTimeout=15000;
        request.UserAgent="YakuLingo";
        return request;
    }
    public static void CopyBounded(Stream source,Stream target,long limit) {
        byte[] buffer=new byte[65536];
        int n;
        while((n=source.Read(buffer,0,buffer.Length))>0){
            limit-=n;
            if(limit<0) throw new InvalidDataException("size_limit");
            target.Write(buffer,0,n);
        }
    }
    public static void CheckSize(long length,long compressed,long total) {
        if(length>64L*1024*1024 || total>256L*1024*1024 || length>100L*Math.Max(1,compressed))
            throw new InvalidDataException("zip_size");
    }
    public static void Extract(string path,string stage,string folder) {
        var seen=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        using(var zip=ZipFile.OpenRead(path)){
            if(zip.Entries.Count==0 || zip.Entries.Count>2000) throw new InvalidDataException("zip_count");
            long total=0;
            foreach(var e in zip.Entries){
                string name=e.FullName;
                if(!name.StartsWith(folder+"/",StringComparison.Ordinal) || name.Contains("\\") ||
                    (e.ExternalAttributes&0x400)!=0 || ((e.ExternalAttributes>>16)&0xf000)==0xa000)
                    throw new InvalidDataException("zip_path");
                foreach(string component in name.Split('/')){
                    if(component.Length==0 || component.EndsWith(".") || component.EndsWith(" ") ||
                        component.IndexOfAny(Path.GetInvalidFileNameChars())>=0 ||
                        Regex.IsMatch(component,@"^(con|prn|aux|nul|com\d|lpt\d)(\.|$)",RegexOptions.IgnoreCase))
                        throw new InvalidDataException("zip_name");
                }
                if(!seen.Add(name.Normalize())) throw new InvalidDataException("zip_duplicate");
                total=checked(total+e.Length);
                CheckSize(e.Length,e.CompressedLength,total);
            }
            foreach(var e in zip.Entries){
                var dest=Path.Combine(stage,e.FullName.Substring(folder.Length+1));
                Directory.CreateDirectory(Path.GetDirectoryName(dest));
                using(var input=e.Open())
                using(var output=new FileStream(dest,FileMode.CreateNew,FileAccess.Write,FileShare.None)){
                    CopyBounded(input,output,e.Length);
                    if(output.Length!=e.Length) throw new InvalidDataException("zip_length");
                }
            }
        }
    }
 }
}
