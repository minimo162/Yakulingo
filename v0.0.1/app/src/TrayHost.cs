using System;
using System.Collections.Concurrent;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace YakuV0 {
    public sealed class TrayHost : IDisposable {
        [DllImport("user32.dll")] static extern bool DestroyIcon(IntPtr icon);
        readonly ConcurrentQueue<string> actions = new ConcurrentQueue<string>();
        readonly ManualResetEvent ready = new ManualResetEvent(false);
        readonly Thread thread;
        Control dispatcher;
        ContextMenuStrip menu;
        Exception failure;
        readonly string language;

        public TrayHost(string lang) {
            language = lang;
            thread = new Thread(Run) { IsBackground = true };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            ready.WaitOne();
            ready.Dispose();
            if (failure != null) throw new InvalidOperationException("tray_unavailable", failure);
        }
        static Icon MakeIcon() {
            using (var bitmap = new Bitmap(32, 32))
            using (var g = Graphics.FromImage(bitmap))
            using (var pen = new Pen(Color.White, 4)) {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.FillEllipse(Brushes.RoyalBlue, 0, 0, 32, 32);
                g.DrawLines(pen, new [] { new Point(8, 8), new Point(16, 17), new Point(24, 8) });
                g.DrawLine(pen, 16, 16, 16, 26);
                IntPtr icon = bitmap.GetHicon();
                try { using (var borrowed = Icon.FromHandle(icon)) return (Icon)borrowed.Clone(); }
                finally { DestroyIcon(icon); }
            }
        }
        void Labels(string lang) {
            bool en = lang == "en";
            menu.Items[0].Text = en ? "Open YakuLingo" : "YakuLingo を開く";
            menu.Items[1].Text = en ? "Snapshot Translate (Ctrl+Alt+T)" : "スナップショット翻訳 (Ctrl+Alt+T)";
            menu.Items[2].Text = en ? "Quit" : "終了";
        }
        void Run() {
            bool started = false;
            try {
                using (dispatcher = new Control())
                using (menu = new ContextMenuStrip())
                using (var icon = MakeIcon())
                using (var tray = new NotifyIcon { Text = "YakuLingo", Icon = icon, ContextMenuStrip = menu }) {
                    dispatcher.CreateControl();
                    menu.Items.Add("", null, delegate { actions.Enqueue("open"); });
                    menu.Items.Add("", null, delegate { actions.Enqueue("snapshot"); });
                    menu.Items.Add("", null, delegate { actions.Enqueue("quit"); });
                    Labels(language);
                    tray.DoubleClick += delegate { actions.Enqueue("open"); };
                    tray.Visible = true;
                    started = true;
                    ready.Set();
                    try { Application.Run(); }
                    finally { tray.Visible = false; }
                }
            } catch (Exception e) { failure = e; }
            finally { if (!started) ready.Set(); }
        }
        public string Take() {
            if (!thread.IsAlive) return "quit";
            string action;
            return actions.TryDequeue(out action) ? action : null;
        }
        public void SetLanguage(string lang) {
            if (thread.IsAlive) dispatcher.BeginInvoke(new Action(delegate { Labels(lang); }));
        }
        public void Dispose() {
            if (thread.IsAlive) {
                try { dispatcher.BeginInvoke(new Action(Application.ExitThread)); }
                catch (InvalidOperationException) { }
                thread.Join();
            }
        }
    }
}
