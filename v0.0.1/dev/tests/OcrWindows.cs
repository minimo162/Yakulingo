using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;

public static class OcrWindows {
    delegate bool Visitor(IntPtr window, IntPtr state);
    [DllImport("user32.dll")] static extern bool EnumWindows(Visitor visit, IntPtr state);
    [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr window);
    [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr window, out uint pid);
    [DllImport("user32.dll")] static extern bool PostMessage(IntPtr window, uint message, IntPtr key, IntPtr data);
    [DllImport("user32.dll")] public static extern IntPtr SetThreadDpiAwarenessContext(IntPtr value);
    [DllImport("user32.dll")] public static extern bool IsWindow(IntPtr window);

    [DllImport("user32.dll")] static extern IntPtr SendMessageTimeout(IntPtr window, uint message, IntPtr key, IntPtr data, uint flags, uint timeout, out UIntPtr result);
    [DllImport("user32.dll", CharSet=CharSet.Unicode)] static extern int GetClassName(IntPtr window, System.Text.StringBuilder name, int capacity);
    public static bool Ready(IntPtr window, uint process) {
        uint owner;
        GetWindowThreadProcessId(window, out owner);
        if (owner != process || !IsWindowVisible(window)) return false;
        var name = new System.Text.StringBuilder(256);
        if (GetClassName(window, name, name.Capacity)==0 || !name.ToString().StartsWith("HwndWrapper[")) return false;
        // A responsive WPF dispatcher must acknowledge WM_NULL on every monitor.
        UIntPtr result;
        return SendMessageTimeout(window, 0, IntPtr.Zero, IntPtr.Zero, 3, 200, out result)!=IntPtr.Zero && IsWindowVisible(window);
    }
    public static IntPtr[] Visible(uint process) {
        var windows = new List<IntPtr>();
        EnumWindows(delegate(IntPtr window, IntPtr state) {
            uint owner;
            GetWindowThreadProcessId(window, out owner);
            if (owner == process && Ready(window, process)) windows.Add(window);
            return true;
        }, IntPtr.Zero);
        return windows.ToArray();
    }
    [StructLayout(LayoutKind.Sequential)]
    struct Bounds { public int Left,Top,Right,Bottom; }
    [DllImport("user32.dll")] static extern bool GetWindowRect(IntPtr window,out Bounds bounds);
    public static void Drag(uint process,IntPtr pattern) {
        Bounds target;
        if(!GetWindowRect(pattern,out target))throw new InvalidOperationException("pattern absent");
        var observed = new List<string>();
        foreach(var window in Visible(process)){
            Bounds overlay;
            if(!GetWindowRect(window,out overlay))continue;
            observed.Add(String.Format("{0},{1}..{2},{3}",overlay.Left,overlay.Top,overlay.Right,overlay.Bottom));
            if(overlay.Left>target.Left || overlay.Top>target.Top ||
               overlay.Right<target.Right || overlay.Bottom<target.Bottom)continue;
            int x=target.Left-overlay.Left+32,y=target.Top-overlay.Top+32;
            var start=new IntPtr(x | y<<16);
            var end=new IntPtr((x+16) | (y+12)<<16);
            if(!PostMessage(window,0x201,new IntPtr(1),start) ||
               !PostMessage(window,0x200,new IntPtr(1),end) ||
               !PostMessage(window,0x202,IntPtr.Zero,end))throw new InvalidOperationException("drag failed");
            return;
        }
        throw new InvalidOperationException("pattern not covered "+target.Left+","+target.Top+".."+target.Right+","+target.Bottom+" by "+String.Join(" ",observed));
    }
    public static void Cancel(IntPtr window, uint process, bool escape) {
        uint owner;
        GetWindowThreadProcessId(window, out owner);
        if (owner != process || !Ready(window, process) || !PostMessage(window, escape ? 0x100u : 0x204u,
                new IntPtr(escape ? 27 : 2), IntPtr.Zero))
            throw new InvalidOperationException("overlay unavailable");
    }
}
