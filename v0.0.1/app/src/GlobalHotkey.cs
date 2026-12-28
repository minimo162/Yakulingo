using System;
using System.Runtime.InteropServices;
using System.Threading;

namespace YakuV0 {
    // Ctrl+Alt+T を、ほかのアプリを使っている間も受け取る。数えるのは押されたことだけで、画面の切り取りは呼び出し側が始める。
    public sealed class GlobalHotkey : IDisposable {
        [StructLayout(LayoutKind.Sequential)]
        struct Message { public IntPtr Window; public uint Id; public UIntPtr First; public IntPtr Second; public uint Time; public int X,Y; }
        [DllImport("user32.dll")] static extern bool RegisterHotKey(IntPtr window,int id,uint modifiers,uint key);
        [DllImport("user32.dll")] static extern bool UnregisterHotKey(IntPtr window,int id);
        [DllImport("user32.dll")] static extern int GetMessage(out Message message,IntPtr window,uint first,uint last);
        [DllImport("user32.dll")] static extern bool PeekMessage(out Message message,IntPtr window,uint first,uint last,uint remove);
        [DllImport("user32.dll")] static extern bool PostThreadMessage(uint thread,uint id,UIntPtr first,IntPtr second);
        delegate bool WindowVisitor(IntPtr window,IntPtr state);
        [DllImport("user32.dll")] static extern bool EnumWindows(WindowVisitor visit,IntPtr state);
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window,out uint pid);
        [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr window,System.Text.StringBuilder name,int size);
        [DllImport("user32.dll")] static extern bool PostMessage(IntPtr window,uint message,IntPtr key,IntPtr data);
        [DllImport("user32.dll")] static extern bool ShowWindow(IntPtr window,int command);
        [DllImport("user32.dll")] static extern bool IsIconic(IntPtr window);
        [DllImport("user32.dll")] static extern bool SetForegroundWindow(IntPtr window);
        [DllImport("kernel32.dll")] static extern uint GetCurrentThreadId();

        readonly Thread loop;
        readonly ManualResetEvent ready=new ManualResetEvent(false);
        volatile bool registered;
        uint thread;
        int pressed;
        // ほかのアプリが先に使っているときは false。そのときは何もせず、アプリはそのまま動く。
        public bool Registered { get { return registered; } }

        public GlobalHotkey() {
            loop=new Thread(Listen){IsBackground=true};
            loop.Start();
            ready.WaitOne();
        }
        void Listen() {
            Message message;
            thread=GetCurrentThreadId();
            // 終了の知らせを受け取れるよう、先にこのスレッドの受信箱を作る。
            PeekMessage(out message,IntPtr.Zero,0,0,0);
            // 0x4003 は Ctrl+Alt と「押し続けても 1 回」、0x54 は T。
            registered=RegisterHotKey(IntPtr.Zero,1,0x4003,0x54);
            ready.Set();
            if(!registered)return;
            try{
                while(GetMessage(out message,IntPtr.Zero,0,0)>0)
                    if(message.Id==0x312)Interlocked.Exchange(ref pressed,1);
            }finally{registered=false;UnregisterHotKey(IntPtr.Zero,1);}
        }
        // 前に尋ねてから押されていれば true。
        public bool Take() { return Interlocked.Exchange(ref pressed,0)==1; }
        // Headless Chromium has no visible MainWindowHandle. Ask its own hidden browser windows to close.
        public static bool CloseBrowserWindows(int process) {
            bool sent=false;
            EnumWindows(delegate(IntPtr window,IntPtr state) {
                uint owner;
                GetWindowThreadProcessId(window,out owner);
                if(owner!=process)return true;
                var name=new System.Text.StringBuilder(128);
                if(GetClassName(window,name,name.Capacity)>0 && name.ToString().StartsWith("Chrome_WidgetWin_",StringComparison.Ordinal))
                    sent |= PostMessage(window,0x10,IntPtr.Zero,IntPtr.Zero);
                return true;
            },IntPtr.Zero);
            return sent;
        }
        public static void Raise(IntPtr window) {
            if(window==IntPtr.Zero)return;
            if(IsIconic(window))ShowWindow(window,9);
            SetForegroundWindow(window);
        }
        public void Dispose() {
            if(loop.IsAlive)PostThreadMessage(thread,0x12,UIntPtr.Zero,IntPtr.Zero);
            loop.Join(2000);
            ready.Dispose();
        }
    }
}
