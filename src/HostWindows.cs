using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace StageLink
{
    internal sealed class HostWindows
    {
        internal IntPtr Audience, Presenter;
        internal Rectangle Bounds;
        [ThreadStatic] private static bool perMonitorCoordinates;

        internal static void UsePerMonitorDpiForCurrentThread()
        {
            try
            {
                // PMv2 on Windows 10 1703+, PMv1 on 1607. Older versions keep the host default.
                perMonitorCoordinates = SetThreadDpiAwarenessContext(new IntPtr(-4)) != IntPtr.Zero ||
                    SetThreadDpiAwarenessContext(new IntPtr(-3)) != IntPtr.Zero;
            }
            catch (EntryPointNotFoundException) { }
        }

        internal static HostWindows Find(object showObject, object application)
        {
            dynamic show = showObject;
            dynamic app = application;
            var result = new HostWindows();
            var pids = new HashSet<int> { Process.GetCurrentProcess().Id };
            try { pids.Add(ProcessId(new IntPtr((long)app.HWND))); } catch { }
            try { result.Audience = new IntPtr((long)show.HWND); } catch { }
            if (!IsWindow(result.Audience) || !IsWindowVisible(result.Audience)) result.Audience = IntPtr.Zero;
            if (result.Audience != IntPtr.Zero) pids.Add(ProcessId(result.Audience));
            string title = "";
            try { title = Path.GetFileNameWithoutExtension((string)show.Presentation.Name); } catch { }
            int score = 0, presenterScore = 0;
            IntPtr explicitWindow = result.Audience;
            EnumWindows(delegate(IntPtr h, IntPtr ignored) {
                if (!IsWindowVisible(h) || IsIconic(h)) return true;
                int pid = ProcessId(h);
                var cls = new StringBuilder(120);
                var caption = new StringBuilder(1024);
                GetClassName(h, cls, cls.Capacity);
                GetWindowText(h, caption, caption.Capacity);
                string k = cls.ToString().ToLowerInvariant();
                string s = caption.ToString().ToLowerInvariant();
                bool matching = title.Length > 0 && s.IndexOf(title, StringComparison.OrdinalIgnoreCase) >= 0;
                if (!pids.Contains(pid))
                {
                    if (!matching) return true;
                    try {
                        using (var process = Process.GetProcessById(pid)) {
                            string exe = process.ProcessName.ToLowerInvariant();
                            if (exe != "wps" && exe != "wpp" && exe != "powerpnt") return true;
                        }
                    } catch { return true; }
                }
                bool presenter = k.Contains("presenter") || s.Contains("presenter view") ||
                    s.Contains("演讲者") || s.Contains("演示者") || s.Contains("演講者") || s.Contains("簡報者");
                if (presenter)
                {
                    int rank = (matching ? 4 : 1) + (k.Contains("presenter") ? 1 : 0);
                    if (rank > presenterScore) { result.Presenter = h; presenterScore = rank; }
                    return true;
                }
                if (explicitWindow != IntPtr.Zero) return true;
                bool slideClass = k == "screenclass" || k.Contains("slideshow");
                bool slideTitle = s.Contains("slide show") || s.Contains("slideshow") ||
                    s.Contains("幻灯片放映") || s.Contains("投影片放映") || s.Contains("幻燈片放映");
                if (!slideClass && !slideTitle) return true;
                int weight = (matching ? 6 : 0) + (slideClass ? 3 : 1);
                if (weight > score) { result.Audience = h; score = weight; }
                return true;
            }, IntPtr.Zero);
            if (result.Audience != IntPtr.Zero) result.Bounds = ClientBounds(result.Audience);
            return result;
        }

        internal static Rectangle ClientBounds(IntPtr hwnd)
        {
            if (perMonitorCoordinates)
            {
                // WPS can expose its client in 96-DPI units even when the plugin uses physical pixels.
                // Read both corners in the foreign window's space, then translate to physical screen coordinates.
                IntPtr context = GetWindowDpiAwarenessContext(hwnd);
                IntPtr previous = context == IntPtr.Zero ? IntPtr.Zero : SetThreadDpiAwarenessContext(context);
                if (previous != IntPtr.Zero)
                {
                    try
                    {
                        NativePoint first, last;
                        if (ClientCorners(hwnd, out first, out last) &&
                            LogicalToPhysicalPointForPerMonitorDPI(hwnd, ref first) &&
                            LogicalToPhysicalPointForPerMonitorDPI(hwnd, ref last))
                            return Rectangle.FromLTRB(first.X, first.Y, last.X, last.Y);
                    }
                    finally { SetThreadDpiAwarenessContext(previous); }
                }
            }
            NativePoint start, end;
            return ClientCorners(hwnd, out start, out end)
                ? Rectangle.FromLTRB(start.X, start.Y, end.X, end.Y) : Rectangle.Empty;
        }

        private static bool ClientCorners(IntPtr hwnd, out NativePoint first, out NativePoint last)
        {
            first = new NativePoint(); last = new NativePoint();
            NativeRect r;
            if (!GetClientRect(hwnd, out r)) return false;
            first.X = r.Left; first.Y = r.Top;
            last.X = r.Right; last.Y = r.Bottom;
            return ClientToScreen(hwnd, ref first) && ClientToScreen(hwnd, ref last);
        }

        internal static Rectangle DisplayArea(Screen screen, bool workingArea)
        {
            // Screen.AllScreens can be cached by another add-in under the host's DPI context.
            // Read monitor geometry on our own UI thread, including negative desktop coordinates.
            Rectangle area = Rectangle.Empty;
            EnumDisplayMonitors(IntPtr.Zero, IntPtr.Zero, delegate(IntPtr monitor, IntPtr dc, IntPtr rect, IntPtr data) {
                var info = new MonitorInfo { Size = Marshal.SizeOf(typeof(MonitorInfo)) };
                if (!GetMonitorInfo(monitor, ref info) ||
                    !String.Equals(info.Name, screen.DeviceName, StringComparison.OrdinalIgnoreCase)) return true;
                NativeRect r = workingArea ? info.Work : info.Monitor;
                area = Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
                return false;
            }, IntPtr.Zero);
            return area;
        }
        internal static Rectangle Fit(Rectangle area, double ratio)
        {
            if (ratio <= 0 || area.IsEmpty) return Rectangle.Empty;
            int w = Math.Min(area.Width, (int)Math.Round(area.Height * ratio));
            int h = (int)Math.Round(w / ratio);
            return new Rectangle(area.Left + (area.Width - w) / 2, area.Top + (area.Height - h) / 2, w, h);
        }
        internal static IntPtr OfficeWindow(object application)
        {
            try { return new IntPtr((long)((dynamic)application).HWND); } catch { return IntPtr.Zero; }
        }

        internal sealed class SourceEditor
        {
            private readonly IntPtr window;
            private readonly int pid;
            private readonly string document;

            internal SourceEditor(IntPtr window, string document)
            {
                this.window = window; this.document = document; pid = ProcessId(window);
            }
            internal IntPtr Handle
            {
                get { return ProcessId(window) == pid && IsWpsDocument(window, document) ? window : IntPtr.Zero; }
            }
        }

        internal static SourceEditor CaptureWpsEditor(object application, IntPtr commandWindow)
        {
            // WPS may put the editor in wps.exe and this COM add-in in its wpp.exe child.
            // Only use a frame belonging to this host and the exact source document.
            int worker;
            using (var process = Process.GetCurrentProcess())
            {
                if (!String.Equals(process.ProcessName, "wpp", StringComparison.OrdinalIgnoreCase) &&
                    !String.Equals(process.ProcessName, "wps", StringComparison.OrdinalIgnoreCase)) return null;
                worker = process.Id;
            }
            dynamic app = application;
            string name;
            try { name = (string)app.ActivePresentation.Name; } catch { return null; }
            if (String.IsNullOrEmpty(name)) return null;
            IntPtr doc = IntPtr.Zero;
            try { doc = new IntPtr((long)app.ActivePresentation.Windows.Item(1).HWND); } catch { }
            IntPtr active = IntPtr.Zero;
            try { active = new IntPtr((long)app.ActiveWindow.HWND); } catch { }
            var hostProcesses = new HashSet<int> { worker };
            foreach (IntPtr supplied in new[] { doc, active, OfficeWindow(application) })
            {
                if (!IsWindow(supplied)) continue;
                foreach (IntPtr hwnd in new[] { GetAncestor(supplied, 2), GetAncestor(supplied, 3) })
                {
                    if (hwnd == IntPtr.Zero) continue;
                    hostProcesses.Add(ProcessId(hwnd));
                    if (IsWpsDocument(hwnd, name)) return new SourceEditor(hwnd, name);
                }
            }
            int parent = ParentProcessId(worker);
            if (parent > 0) hostProcesses.Add(parent);
            foreach (IntPtr hwnd in new[] { GetAncestor(commandWindow, 2), GetAncestor(commandWindow, 3) })
                if (hostProcesses.Contains(ProcessId(hwnd)) && IsWpsDocument(hwnd, name)) return new SourceEditor(hwnd, name);

            IntPtr unique = IntPtr.Zero;
            EnumWindows(delegate(IntPtr hwnd, IntPtr ignored) {
                if (!hostProcesses.Contains(ProcessId(hwnd)) || !IsWpsDocument(hwnd, name)) return true;
                if (unique != IntPtr.Zero) { unique = IntPtr.Zero; return false; }
                unique = hwnd;
                return true;
            }, IntPtr.Zero);
            return unique == IntPtr.Zero ? null : new SourceEditor(unique, name);
        }

        private static bool IsWpsDocument(IntPtr hwnd, string document)
        {
            if (!IsWindowVisible(hwnd) || IsIconic(hwnd)) return false;
            var cls = new StringBuilder(80);
            GetClassName(hwnd, cls, cls.Capacity);
            if (!String.Equals(cls.ToString(), "PP12FrameClass", StringComparison.OrdinalIgnoreCase)) return false;
            var title = new StringBuilder(1024);
            GetWindowText(hwnd, title, title.Capacity);
            string caption = title.ToString();
            return String.Equals(caption, document, StringComparison.OrdinalIgnoreCase) ||
                caption.StartsWith(document + " - ", StringComparison.OrdinalIgnoreCase);
        }

        private static int ParentProcessId(int pid)
        {
            IntPtr snapshot = CreateToolhelp32Snapshot(2, 0); // TH32CS_SNAPPROCESS
            if (snapshot == new IntPtr(-1)) return 0;
            try
            {
                var entry = new ProcessEntry { Size = (uint)Marshal.SizeOf(typeof(ProcessEntry)) };
                if (Process32First(snapshot, ref entry))
                    do { if (entry.Id == (uint)pid) return (int)entry.Parent; }
                    while (Process32Next(snapshot, ref entry));
                return 0;
            }
            finally { CloseHandle(snapshot); }
        }

        private static int ProcessId(IntPtr h) { int pid; GetWindowThreadProcessId(h, out pid); return pid; }
        private struct NativeRect { public int Left, Top, Right, Bottom; }
        private struct NativePoint { public int X,Y; }
        [StructLayout(LayoutKind.Sequential, CharSet=CharSet.Unicode)]
        private struct MonitorInfo
        {
            public int Size;
            public NativeRect Monitor, Work;
            public uint Flags;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst=32)] public string Name;
        }
        private delegate bool MonitorProc(IntPtr monitor, IntPtr dc, IntPtr rect, IntPtr data);
        [DllImport("user32.dll")] private static extern bool EnumDisplayMonitors(IntPtr dc, IntPtr clip, MonitorProc callback, IntPtr data);
        [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern bool GetMonitorInfo(IntPtr monitor, ref MonitorInfo info);
        [StructLayout(LayoutKind.Sequential, CharSet=CharSet.Unicode)]
        private struct ProcessEntry
        {
            public uint Size, Usage, Id;
            public UIntPtr HeapId;
            public uint Module, Threads, Parent;
            public int Priority;
            public uint Flags;
            [MarshalAs(UnmanagedType.ByValTStr, SizeConst=260)] public string Name;
        }
        [DllImport("kernel32.dll")] private static extern IntPtr CreateToolhelp32Snapshot(uint flags, uint pid);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode)] private static extern bool Process32First(IntPtr snapshot, ref ProcessEntry entry);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode)] private static extern bool Process32Next(IntPtr snapshot, ref ProcessEntry entry);
        [DllImport("kernel32.dll")] private static extern bool CloseHandle(IntPtr handle);
        [DllImport("user32.dll")] internal static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
        private delegate bool EnumProc(IntPtr h, IntPtr data);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumProc proc, IntPtr data);
        [DllImport("user32.dll")] internal static extern bool IsWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out int pid);
        [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetClassName(IntPtr h, StringBuilder b, int n);
        [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetWindowText(IntPtr h, StringBuilder b, int n);
        [DllImport("user32.dll")] private static extern bool GetClientRect(IntPtr h, out NativeRect rect);
        [DllImport("user32.dll")] private static extern bool ClientToScreen(IntPtr h, ref NativePoint p);
        [DllImport("user32.dll")] private static extern IntPtr SetThreadDpiAwarenessContext(IntPtr context);
        [DllImport("user32.dll")] private static extern IntPtr GetWindowDpiAwarenessContext(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool LogicalToPhysicalPointForPerMonitorDPI(IntPtr hwnd, ref NativePoint point);
    }
    internal sealed class WindowHandle : IWin32Window
    {
        public IntPtr Handle { get; private set; }
        public WindowHandle(IntPtr value) { Handle = value; }
    }
}
