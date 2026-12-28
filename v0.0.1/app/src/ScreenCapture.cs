using System;
using System.IO;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Threading;
using System.Windows.Input;
using System.Windows.Media;
using Drawing = System.Drawing;
using Pixel = System.Drawing.Point;
using Area = System.Drawing.Rectangle;
using Bitmap = System.Drawing.Bitmap;
using System.Drawing.Imaging;

namespace YakuV0 {
    public sealed class MonitorLayout {
        public readonly Area Bounds;
        readonly double scale;
        public MonitorLayout(int x,int y,int width,int height,double dpi) {
            Bounds=new Area(x,y,width,height);
            scale=dpi/96.0;
        }
        public Pixel ToPhysical(double x,double y) {
            return new Pixel(Bounds.X+(int)Math.Round(x*scale,MidpointRounding.AwayFromZero),
                             Bounds.Y+(int)Math.Round(y*scale,MidpointRounding.AwayFromZero));
        }
        public Point ToDip(int x,int y) {
            return new Point((x-Bounds.X)/scale,(y-Bounds.Y)/scale);
        }
    }

    public interface IScreenSource {
        void Copy(Drawing.Graphics target,Area area);
    }
    sealed class DesktopSource : IScreenSource {
        public void Copy(Drawing.Graphics target,Area area) {
            target.CopyFromScreen(area.Location,Pixel.Empty,area.Size,Drawing.CopyPixelOperation.SourceCopy);
        }
    }
    public sealed class BitmapScreenSource : IScreenSource {
        readonly Bitmap surface;
        readonly Pixel origin;
        public BitmapScreenSource(Bitmap surface,Pixel origin) {
            this.surface=surface;
            this.origin=origin;
        }
        public void Copy(Drawing.Graphics target,Area area) {
            target.DrawImageUnscaled(surface,origin.X-area.X,origin.Y-area.Y);
        }
    }

    public static class ScreenCapture {
        static Area Normalize(Pixel a,Pixel b,Area bounds) {
            return Area.Intersect(bounds,Area.FromLTRB(Math.Min(a.X,b.X),Math.Min(a.Y,b.Y),
                                                       Math.Max(a.X,b.X),Math.Max(a.Y,b.Y)));
        }
        public static Area PhysicalRect(Pixel a,Pixel b,Area bounds) {
            var area=Normalize(a,b,bounds);
            if(area.Width<8 || area.Height<8)throw new ArgumentException("selection_too_small");
            return area;
        }
        public static byte[] Crop(IScreenSource source,Area area) {
            using(var bitmap=new Bitmap(area.Width,area.Height,Drawing.Imaging.PixelFormat.Format32bppArgb))
            using(var buffer=new MemoryStream()){
                using(var target=Drawing.Graphics.FromImage(bitmap))source.Copy(target,area);
                bitmap.Save(buffer,ImageFormat.Png);
                return buffer.ToArray();
            }
        }

        static uint ReadUInt(byte[] bytes,int at) {
            return (uint)(bytes[at]<<24 | bytes[at+1]<<16 | bytes[at+2]<<8 | bytes[at+3]);
        }
        static uint ChunkCrc(byte[] bytes,int start,int end) {
            uint crc=0xffffffff;
            for(int i=start;i<end;i++){
                crc^=bytes[i];
                for(int bit=0;bit<8;bit++)crc=(crc>>1)^((crc&1)==0?0:0xedb88320u);
            }
            return ~crc;
        }
        public static Drawing.Size ValidatePng(byte[] bytes) {
            if(bytes.Length<57 || ReadUInt(bytes,0)!=0x89504e47 || ReadUInt(bytes,4)!=0x0d0a1a0a ||
               ReadUInt(bytes,8)!=13 || ReadUInt(bytes,12)!=0x49484452)throw new InvalidDataException();
            uint w=ReadUInt(bytes,16), h=ReadUInt(bytes,20);
            // Bound the decoded surface before invoking the image decoder.
            if(w<8 || h<8 || w>32767 || h>32767 || (long)w*h>64L*1024*1024)throw new InvalidDataException();
            int offset=8;
            bool ended=false;
            while(offset<=bytes.Length-12){
                uint length=ReadUInt(bytes,offset);
                if(length>bytes.Length-offset-12)throw new InvalidDataException();
                int checksum=offset+8+(int)length;
                if(ChunkCrc(bytes,offset+4,checksum)!=ReadUInt(bytes,checksum))throw new InvalidDataException();
                uint type=ReadUInt(bytes,offset+4);
                if(type==0x49454e44){
                    ended=length==0 && offset==bytes.Length-12;
                    break;
                }
                offset+=12+(int)length;
            }
            if(!ended)throw new InvalidDataException();
            using(var stream=new MemoryStream(bytes,false))
            using(var image=Drawing.Image.FromStream(stream,false,true)){
                if(image.Width!=w || image.Height!=h || image.RawFormat.Guid!=ImageFormat.Png.Guid)
                    throw new InvalidDataException();
                return image.Size;
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        struct MonitorInfo {
            public int Size,Left,Top,Right,Bottom,WorkLeft,WorkTop,WorkRight,WorkBottom,Flags;
        }
        delegate bool VisitMonitor(IntPtr handle,IntPtr dc,IntPtr rect,IntPtr state);
        [DllImport("user32.dll")] static extern bool EnumDisplayMonitors(IntPtr dc,IntPtr clip,VisitMonitor callback,IntPtr state);
        [DllImport("user32.dll")] static extern bool GetMonitorInfo(IntPtr monitor,ref MonitorInfo info);
        [DllImport("shcore.dll")] static extern int GetDpiForMonitor(IntPtr monitor,int kind,out uint x,out uint y);
        [DllImport("user32.dll")] static extern bool SetProcessDpiAwarenessContext(IntPtr value);
        [DllImport("shcore.dll")] static extern int SetProcessDpiAwareness(int value);
        [DllImport("user32.dll")] static extern IntPtr SetThreadDpiAwarenessContext(IntPtr value);
        [DllImport("user32.dll")] static extern IntPtr GetThreadDpiAwarenessContext();
        [DllImport("user32.dll")] static extern int GetAwarenessFromDpiAwarenessContext(IntPtr value);
        [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr window,IntPtr after,int x,int y,int cx,int cy,uint flags);
        [DllImport("user32.dll")] static extern bool RegisterHotKey(IntPtr window,int id,uint modifiers,uint key);
        [DllImport("user32.dll")] static extern bool UnregisterHotKey(IntPtr window,int id);
        [DllImport("user32.dll")] static extern IntPtr SetCapture(IntPtr window);
        [DllImport("user32.dll")] static extern bool ReleaseCapture();
        [DllImport("user32.dll")] static extern bool AllowSetForegroundWindow(int process);
        [DllImport("dwmapi.dll")] static extern int DwmFlush();

        static void EnablePerMonitor() {
            var v2=new IntPtr(-4);
            bool enabled;
            try{enabled=SetProcessDpiAwarenessContext(v2);}
            catch(EntryPointNotFoundException){enabled=false;}
            if(!enabled)enabled=SetProcessDpiAwareness(2)==0;
            try{
                if(!enabled)SetThreadDpiAwarenessContext(v2);
                enabled=GetAwarenessFromDpiAwarenessContext(GetThreadDpiAwarenessContext())==2;
            }catch(EntryPointNotFoundException){
                // Windows 8.1 supports only the process-level call.
                if(!enabled)throw;
            }
            if(!enabled)throw new InvalidOperationException("capture_failed");
        }

        static List<MonitorLayout> Monitors() {
            var list=new List<MonitorLayout>();
            bool ok=EnumDisplayMonitors(IntPtr.Zero,IntPtr.Zero,delegate(IntPtr handle,IntPtr dc,IntPtr rect,IntPtr state){
                var info=new MonitorInfo{Size=Marshal.SizeOf(typeof(MonitorInfo))};
                uint x,y;
                if(!GetMonitorInfo(handle,ref info) || GetDpiForMonitor(handle,0,out x,out y)!=0 || x==0 || y==0)return false;
                list.Add(new MonitorLayout(info.Left,info.Top,info.Right-info.Left,info.Bottom-info.Top,x));
                return true;
            },IntPtr.Zero);
            if(!ok || list.Count==0)throw new InvalidOperationException("capture_failed");
            return list;
        }

        sealed class Overlay {
            public readonly Window Window;
            public readonly IntPtr Handle;
            readonly Border frame;
            readonly MonitorLayout layout;
            readonly Matrix fromDevice;
            public Overlay(MonitorLayout monitor,HwndSourceHook hook) {
                var area=monitor.Bounds;
                var extent=monitor.ToDip(area.Right,area.Bottom);
                var canvas=new Canvas{ClipToBounds=true};
                frame=new Border{BorderBrush=Brushes.DeepSkyBlue,BorderThickness=new Thickness(2),Visibility=Visibility.Hidden};
                canvas.Children.Add(frame);
                Window=new Window{
                    WindowStyle=WindowStyle.None,ResizeMode=ResizeMode.NoResize,AllowsTransparency=true,
                    Background=new SolidColorBrush(Color.FromArgb(76,0,0,0)),Topmost=true,ShowInTaskbar=false,
                    Cursor=Cursors.Cross,Content=canvas,Width=extent.X,Height=extent.Y,Left=area.Left,Top=area.Top
                };
                try{
                    Handle=new WindowInteropHelper(Window).EnsureHandle();
                    var source=HwndSource.FromHwnd(Handle);
                    source.AddHook(hook);
                    PositionWindow(area);
                    var transform=source.CompositionTarget.TransformFromDevice;
                    Window.Width=area.Width*transform.M11;
                    Window.Height=area.Height*transform.M22;
                    Window.Show();
                    PositionWindow(area);
                    // WPF's actual scale can differ from the monitor's effective DPI.
                    var scale=source.CompositionTarget.TransformToDevice.M11;
                    fromDevice=source.CompositionTarget.TransformFromDevice;
                    layout=new MonitorLayout(area.X,area.Y,area.Width,area.Height,scale*96);
                }catch{Window.Close();throw;}
            }
            void PositionWindow(Area area) {
                if(!SetWindowPos(Handle,new IntPtr(-1),area.Left,area.Top,area.Width,area.Height,0))
                    throw new InvalidOperationException("capture_failed");
            }
            public Pixel Position(IntPtr data) {
                // Mouse messages contain signed client pixels, even outside the captured window.
                int packed=unchecked((int)data.ToInt64());
                var dip=fromDevice.Transform(new Point((short)packed,(short)(packed>>16)));
                return layout.ToPhysical(dip.X,dip.Y);
            }
            public void Draw(Area selection) {
                var a=layout.ToDip(selection.Left,selection.Top);
                var b=layout.ToDip(selection.Right,selection.Bottom);
                Canvas.SetLeft(frame,a.X);
                Canvas.SetTop(frame,a.Y);
                frame.Width=b.X-a.X;
                frame.Height=b.Y-a.Y;
                frame.Visibility=Visibility.Visible;
            }
        }

        sealed class Selection {
            readonly List<Overlay> windows=new List<Overlay>();
            readonly DispatcherFrame loop=new DispatcherFrame();
            Area bounds;
            Pixel first,last;
            Overlay active;
            string error;
            void Finish(string reason) {
                if(!loop.Continue)return;
                error=reason;
                loop.Continue=false;
                if(active!=null){active=null;ReleaseCapture();}
            }
            IntPtr HandleMessage(IntPtr hwnd,int message,IntPtr key,IntPtr data,ref bool handled) {
                if(!loop.Continue)return IntPtr.Zero;
                if(message==0x312 || message==0x204 || (message==0x100 && key.ToInt32()==27)){
                    Finish("cancelled");
                }else if(message==0x201 && active==null){
                    active=windows.Find(w=>w.Handle==hwnd);
                    if(active==null)return IntPtr.Zero;
                    first=active.Position(data);
                    SetCapture(hwnd);
                }else if(active!=null && message==0x200){
                    last=active.Position(data);
                    var selection=Normalize(first,last,bounds);
                    foreach(var window in windows)window.Draw(selection);
                }else if(active!=null && message==0x202){
                    last=active.Position(data);
                    Finish(null);
                }else if(active!=null && message==0x215){
                    Finish("cancelled");
                }else return IntPtr.Zero;
                handled=true;
                return IntPtr.Zero;
            }
            public byte[] Run() {
                var timer=new DispatcherTimer{Interval=TimeSpan.FromSeconds(110)};
                bool registered=false;
                try{
                    foreach(var monitor in Monitors()){
                        bounds=windows.Count==0?monitor.Bounds:Area.Union(bounds,monitor.Bounds);
                        var overlay=new Overlay(monitor,HandleMessage);
                        windows.Add(overlay);
                        overlay.Window.KeyDown+=(s,e)=>{if(e.Key==Key.Escape)Finish("cancelled");};
                        overlay.Window.Closing+=(s,e)=>Finish("cancelled");
                    }
                    registered=RegisterHotKey(windows[0].Handle,1,0,27);
                    timer.Tick+=(s,e)=>Finish("capture_timeout");
                    timer.Start();
                    Dispatcher.PushFrame(loop);
                    // 手前にいる間に、このあとアプリの画面を手前に出すことを許しておく。
                    AllowSetForegroundWindow(-1);
                    if(error!=null)throw new InvalidOperationException(error);
                    var area=PhysicalRect(first,last,bounds);
                    foreach(var window in windows)window.Window.Hide();
                    Dispatcher.CurrentDispatcher.Invoke(DispatcherPriority.ApplicationIdle,new Action(delegate{}));
                    Marshal.ThrowExceptionForHR(DwmFlush());
                    System.Threading.Thread.Sleep(40);
                    return Crop(new DesktopSource(),area);
                }finally{
                    timer.Stop();
                    if(registered)UnregisterHotKey(windows[0].Handle,1);
                    foreach(var window in windows)window.Window.Close();
                }
            }
        }
        public static byte[] Select() {
            EnablePerMonitor();
            try{return new Selection().Run();}
            finally{Dispatcher.CurrentDispatcher.InvokeShutdown();}
        }
    }
}
