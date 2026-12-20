using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Threading.Tasks;
public sealed class RedirectServer:IDisposable {
    readonly TcpListener listener=new TcpListener(IPAddress.Loopback,0);
    readonly Task worker;
    public readonly string Origin;
    public RedirectServer(int redirects,bool external){
        listener.Start();
        Origin="http://127.0.0.1:"+((IPEndPoint)listener.LocalEndpoint).Port;
        worker=Task.Run(()=>{
            for(int i=0;i<=redirects;i++){
                using(var socket=listener.AcceptTcpClient())
                using(var stream=socket.GetStream()){
                    stream.ReadTimeout=5000;
                    var reader=new StreamReader(stream);
                    while(!String.IsNullOrEmpty(reader.ReadLine())){}
                    string location=external?"https://outside.invalid/":Origin+"/"+(i+1);
                    string reply=i<redirects?"302 Found\r\nLocation: "+location+"\r\nContent-Length: 0\r\nConnection: close\r\n\r\n":
                        "200 OK\r\nContent-Length: 2\r\nConnection: close\r\n\r\nOK";
                    var bytes=Encoding.ASCII.GetBytes("HTTP/1.1 "+reply);
                    stream.Write(bytes,0,bytes.Length);
                }
                if(external||i==5)break;
            }
        });
    }
    public void Dispose(){listener.Stop();if(!worker.Wait(5000))throw new TimeoutException();}
}
