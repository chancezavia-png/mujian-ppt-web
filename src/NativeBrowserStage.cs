using System;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace StageLink
{
    // DWM composites just the selected top-level browser window. Its own renderer, input,
    // history and audio remain in the browser process. The small controller is a separate HWND.
    internal sealed class NativeBrowserStage : IDisposable
    {
        private readonly IntPtr show, operatorOwner;
        private readonly uint showPid, ownerPid;
        private readonly Screen showScreen, operatorScreen;
        private readonly Action closed;
        private readonly Timer watch = new Timer();
        private NativeControls controls;
        private AudienceSurface audience;
        private BrowserWindow source;
        private bool opened, disposed;

        internal event Action SwitchRequested;
        internal bool IsDisposed { get { return disposed; } }
        internal IWin32Window DialogOwner { get { return controls; } }
        internal Rectangle OperatorArea { get { return HostWindows.DisplayArea(operatorScreen, true); } }

        internal static NativeBrowserStage Open(IntPtr showWindow, IntPtr presenterWindow,
            Rectangle showBounds, Action closed, IntPtr editorWindow = default(IntPtr))
        {
            var stage = new NativeBrowserStage(showWindow, presenterWindow, editorWindow, showBounds, closed);
            try
            {
                stage.Show(showBounds);
                stage.opened = true;
                return stage;
            }
            catch { stage.Dispose(); throw; }
        }

        private NativeBrowserStage(IntPtr showWindow, IntPtr presenter, IntPtr editor, Rectangle slide, Action closed)
        {
            show = showWindow;
            if (GetWindowThreadProcessId(show, out showPid) == 0 || !Usable(slide))
                throw new InvalidOperationException("无法取得当前放映窗口。");
            this.closed = closed;
            showScreen = Screen.FromRectangle(slide);
            Screen[] otherScreens = Screen.AllScreens.Where(s => s.DeviceName != showScreen.DeviceName).ToArray();
            operatorOwner = show;
            operatorScreen = otherScreens.FirstOrDefault(s => s.Primary) ?? otherScreens.FirstOrDefault() ?? showScreen;
            foreach (IntPtr candidate in new[] { presenter, editor })
            {
                if (otherScreens.Length == 0) break; // Single-screen return must refocus the show itself.
                if (!HostWindows.IsWindow(candidate) || !IsWindowVisible(candidate) || IsIconic(candidate)) continue;
                Screen screen = Screen.FromHandle(candidate);
                if (screen.DeviceName != showScreen.DeviceName)
                {
                    operatorOwner = candidate;
                    operatorScreen = screen;
                    break;
                }
            }
            GetWindowThreadProcessId(operatorOwner, out ownerPid);
        }

        private void Show(Rectangle slide)
        {
            Rectangle area = OperatorArea;
            if (!Usable(area)) throw new InvalidOperationException("无法取得演讲者屏幕的可用区域。");
            if (operatorScreen.DeviceName != showScreen.DeviceName)
            {
                // Cover the slideshow before asking the OS to open a browser. A browser can
                // remember the projector as its last display, or open a profile chooser there.
                audience = new AudienceSurface { Text = "浏览器放映 · 观众画面", Bounds = slide };
                audience.Show(new WindowHandle(show));
                audience.Bounds = slide;
            }
            controls = new NativeControls();
            controls.Return.Click += delegate { Dispose(); };
            controls.Browse.Click += delegate {
                if (source == null || !source.Alive) return;
                try { FocusBrowser(source); }
                catch (InvalidOperationException ex) { MessageBox.Show(controls, ex.Message, "幕间 · 浏览器放映"); }
            };
            controls.Switch.Click += delegate { var handler = SwitchRequested; if (handler != null) handler(); };
            controls.FormClosed += delegate { Dispose(); };
            controls.Place(area);
            controls.Show(new WindowHandle(operatorOwner));
            controls.Place(area);
            watch.Interval = 250;
            watch.Tick += Check;
            watch.Start();
        }

        internal void Attach(IntPtr browserWindow)
        {
            if (disposed) throw new ObjectDisposedException("NativeBrowserStage");
            if (GetAncestor(browserWindow, 2) != browserWindow || !IsWindowVisible(browserWindow) ||
                browserWindow == show || browserWindow == operatorOwner || browserWindow == controls.Handle)
                throw new InvalidOperationException("所选浏览器窗口已关闭。请重新选择。");
            if (source != null && source.Handle == browserWindow && source.Alive)
            {
                FocusBrowser(source);
                return;
            }
            // Keep the old relationship intact if the selected window disappears or DWM
            // rejects it during the switch. Cancelled selection never reaches this method.
            var next = new BrowserWindow(browserWindow, audience);
            try
            {
                FocusBrowser(next);
                RefreshPicture(next);
                if (!next.Alive) throw new InvalidOperationException("所选浏览器窗口已关闭。请重新选择。");
            }
            catch { next.Dispose(); throw; }
            BrowserWindow previous = source;
            source = next;
            if (previous != null) previous.Dispose();
            controls.Browse.Enabled = true;
            controls.Switch.Enabled = SwitchRequested != null;
            SetForegroundWindow(next.Handle);
            RaiseControls();
        }

        private static bool Alive(IntPtr window, uint expectedPid)
        {
            uint pid;
            return window != IntPtr.Zero && GetWindowThreadProcessId(window, out pid) != 0 && pid == expectedPid;
        }

        private void FocusBrowser(BrowserWindow selected)
        {
            IntPtr browser = selected.Handle;
            Rectangle area = OperatorArea;
            if (!Usable(area)) throw new InvalidOperationException("演讲者屏幕已断开。");
            bool minimized = IsIconic(browser);
            bool differentMonitor = Screen.FromHandle(browser).DeviceName != operatorScreen.DeviceName;
            NativeRect bounds;
            bool spansDisplays = !minimized && GetWindowRect(browser, out bounds) &&
                !Rectangle.Inflate(HostWindows.DisplayArea(operatorScreen, false), 20, 20).Contains(bounds.ToRectangle());
            if (differentMonitor || spansDisplays)
            {
                selected.RestorePlacement = true;
                bool maximized = IsZoomed(browser) || (minimized && (selected.Original.Flags & 2) != 0);
                ShowWindowAsync(browser, 9); // SW_RESTORE before moving a maximized window
                Rectangle target = Rectangle.Inflate(area, -Math.Max(5, area.Width / 40), -Math.Max(5, area.Height / 40));
                if (!SetWindowPos(browser, IntPtr.Zero, target.X, target.Y, target.Width, target.Height,
                    SWP_NOACTIVATE | SWP_NOZORDER | SWP_ASYNCWINDOWPOS))
                    throw new InvalidOperationException("无法将浏览器窗口移到演讲者屏。");
                if (maximized) ShowWindowAsync(browser, 3);
            }
            else if (minimized)
            {
                selected.RestorePlacement = true;
                ShowWindowAsync(browser, 9);
            }
            // A native presenter/show can itself be topmost. Elevate only for that case,
            // without permanently changing the user's browser's z-order band.
            IntPtr coveringHost = audience == null ? show : operatorOwner;
            if ((GetWindowLong(coveringHost, -20) & WS_EX_TOPMOST) != 0 &&
                (GetWindowLong(browser, -20) & WS_EX_TOPMOST) == 0)
            {
                if (SetWindowPos(browser, HWND_TOPMOST, 0, 0, 0, 0, RaiseFlags | SWP_ASYNCWINDOWPOS))
                    selected.RaisedTopmost = true;
            }
            SetForegroundWindow(browser);
            RaiseControls();
        }

        private void Check(object sender, EventArgs args)
        {
            if (disposed) return;
            if (!Alive(show, showPid) || !IsWindowVisible(show) || IsIconic(show)) { Dispose(); return; }
            Rectangle slide = HostWindows.ClientBounds(show);
            Rectangle area = OperatorArea;
            if (!Usable(slide) || !Usable(area) || Screen.FromRectangle(slide).DeviceName != showScreen.DeviceName ||
                (audience == null && Screen.AllScreens.Length > 1))
            {
                Dispose(); return;
            }
            if (audience != null && audience.Bounds != slide) audience.Bounds = slide;
            controls.Place(area);
            if (source == null) return;
            if (!source.Alive) { Dispose(); return; }
            IntPtr browser = source.Handle;
            controls.Browse.Text = IsIconic(browser) ? "恢复浏览器" : "操作浏览器";
            try { RefreshPicture(source); }
            catch (InvalidOperationException) { Dispose(); return; }
            if (HostWindows.GetForegroundWindow() == browser)
            {
                // F11 and some browsers raise their window again after the move finishes.
                // Re-raise the return button only if the browser itself is covering it.
                Point point = controls.Return.PointToScreen(new Point(controls.Return.Width / 2, controls.Return.Height / 2));
                if (GetAncestor(WindowFromPoint(point), 2) == browser) RaiseControls();
            }
        }

        private void RaiseControls()
        {
            SetWindowPos(controls.Handle, HWND_TOPMOST, 0, 0, 0, 0, RaiseFlags);
        }

        private void RefreshPicture(BrowserWindow selected)
        {
            if (selected.Thumbnail == IntPtr.Zero) return;
            IntPtr browser = selected.Handle;
            int cloaked;
            bool visible = !IsIconic(browser) && IsWindowVisible(browser) &&
                (DwmGetWindowAttribute(browser, 14, out cloaked, sizeof(int)) < 0 || cloaked == 0) &&
                Screen.FromHandle(browser).DeviceName == operatorScreen.DeviceName;
            Rectangle destination = Rectangle.Empty;
            if (visible)
            {
                Size size;
                int result = DwmQueryThumbnailSourceSize(selected.Thumbnail, out size);
                if (result < 0) throw MirrorError(result);
                visible = size.Width > 0 && size.Height > 0;
                if (visible) destination = HostWindows.Fit(audience.ClientRectangle, (double)size.Width / size.Height);
            }
            if (selected.Displayed == visible && selected.Destination == destination) return;
            var properties = new ThumbnailProperties {
                Flags = visible ? 0x09U : 0x08U, // DWM_TNP_RECTDESTINATION | DWM_TNP_VISIBLE
                Destination = new NativeRect(destination), Visible = visible ? 1 : 0
            };
            int status = DwmUpdateThumbnailProperties(selected.Thumbnail, ref properties);
            if (status < 0) throw MirrorError(status);
            selected.Displayed = visible; selected.Destination = destination;
        }

        private static InvalidOperationException MirrorError(int status)
        {
            return new InvalidOperationException("Windows 未能建立浏览器窗口镜像（0x" + status.ToString("X8") + "）。");
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            IntPtr foreground = HostWindows.GetForegroundWindow();
            bool controlInFront = controls != null && !controls.IsDisposed && controls.IsHandleCreated &&
                (foreground == controls.Handle || controls.ContainsFocus);
            bool returnFocus = controlInFront || (source != null && (foreground == source.Handle || !source.Alive));
            try
            {
                watch.Dispose();
                if (source != null) source.Dispose();
                if (controls != null) controls.Dispose();
                if (audience != null) audience.Dispose();
                if (returnFocus && Alive(show, showPid))
                    SetForegroundWindow(Alive(operatorOwner, ownerPid) ? operatorOwner : show);
            }
            finally { if (opened && closed != null) closed(); }
        }

        private static bool Usable(Rectangle area) { return area.Width >= 64 && area.Height >= 48; }

        private sealed class BrowserWindow : IDisposable
        {
            internal readonly IntPtr Handle;
            private readonly uint pid, thread;
            internal WindowPlacement Original;
            internal IntPtr Thumbnail;
            internal bool RestorePlacement, RaisedTopmost, Displayed;
            internal Rectangle Destination;
            internal BrowserWindow(IntPtr handle, AudienceSurface surface)
            {
                Handle = handle;
                thread = GetWindowThreadProcessId(handle, out pid);
                Original = new WindowPlacement { Length = Marshal.SizeOf(typeof(WindowPlacement)) };
                if (thread == 0 || !GetWindowPlacement(handle, ref Original))
                    throw new InvalidOperationException("无法读取所选浏览器窗口的位置。");
                if (surface == null) return;
                int status = DwmRegisterThumbnail(surface.Handle, handle, out Thumbnail);
                if (status < 0) throw MirrorError(status);
            }
            internal bool Alive
            {
                get
                {
                    uint current;
                    return GetWindowThreadProcessId(Handle, out current) == thread && current == pid;
                }
            }
            public void Dispose()
            {
                if (Thumbnail != IntPtr.Zero) { DwmUnregisterThumbnail(Thumbnail); Thumbnail = IntPtr.Zero; }
                if (!Alive) return;
                // Restore the foreign window while the projector is still covered. Keep its
                // tabs and running process intact, including a window opened for this show.
                if (RestorePlacement) SetWindowPlacement(Handle, ref Original);
                if (RaisedTopmost) SetWindowPos(Handle, HWND_NOTOPMOST, 0, 0, 0, 0, RaiseFlags);
            }
        }

        private sealed class NativeControls : Form
        {
            internal readonly Button Browse, Switch, Return;
            internal NativeControls()
            {
                Text = "幕间 · 浏览器演示控制";
                FormBorderStyle = FormBorderStyle.None;
                ShowInTaskbar = false;
                TopMost = true;
                StartPosition = FormStartPosition.Manual;
                AutoScaleMode = AutoScaleMode.None;
                Font = new Font("Microsoft YaHei UI", 9F);
                BackColor = Color.FromArgb(30, 37, 45);
                Browse = ButtonFor("操作浏览器", Color.FromArgb(45, 53, 62));
                Browse.Enabled = false;
                Switch = ButtonFor("切换窗口", Color.FromArgb(45, 53, 62));
                Switch.Enabled = false;
                Return = ButtonFor("返回幻灯片", Color.FromArgb(38, 98, 86));
                Controls.Add(Browse); Controls.Add(Switch); Controls.Add(Return);
            }
            private static Button ButtonFor(string label, Color color)
            {
                var button = new Button { Text = label, AccessibleName = label, FlatStyle = FlatStyle.Flat,
                    BackColor = color, ForeColor = Color.White, UseVisualStyleBackColor = false, Cursor = Cursors.Hand };
                button.FlatAppearance.BorderSize = 0;
                return button;
            }
            internal void Place(Rectangle area)
            {
                uint dpi = 96;
                if (IsHandleCreated)
                {
                    try { uint reported = GetDpiForWindow(Handle); if (reported != 0) dpi = reported; }
                    catch (EntryPointNotFoundException) { }
                }
                int pad = Math.Max(3, (int)(5 * dpi / 96));
                int width = Math.Min(area.Width, (int)(295 * dpi / 96));
                int height = Math.Min(area.Height, (int)(39 * dpi / 96));
                var rect = new Rectangle(area.Right - width - 2 * pad, area.Bottom - height - 2 * pad, width, height);
                if (Bounds == rect) return;
                Bounds = rect;
                int third = (width - 4 * pad) / 3;
                Browse.Bounds = new Rectangle(pad, pad, third, height - 2 * pad);
                Switch.Bounds = new Rectangle(2 * pad + third, pad, third, height - 2 * pad);
                Return.Bounds = new Rectangle(3 * pad + 2 * third, pad, width - 4 * pad - 2 * third, height - 2 * pad);
            }
            protected override bool ShowWithoutActivation { get { return true; } }
        }

        private static readonly IntPtr HWND_TOPMOST = new IntPtr(-1), HWND_NOTOPMOST = new IntPtr(-2);
        private const int WS_EX_TOPMOST = 8, SWP_NOZORDER = 4, SWP_NOACTIVATE = 0x10, SWP_ASYNCWINDOWPOS = 0x4000;
        private const int RaiseFlags = 1 | 2 | SWP_NOACTIVATE; // NOSIZE, NOMOVE

        [StructLayout(LayoutKind.Sequential)]
        private struct NativeRect
        {
            public int Left, Top, Right, Bottom;
            public NativeRect(Rectangle r) { Left = r.Left; Top = r.Top; Right = r.Right; Bottom = r.Bottom; }
            public Rectangle ToRectangle() { return Rectangle.FromLTRB(Left, Top, Right, Bottom); }
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct WindowPlacement
        {
            public int Length, Flags, Show;
            public Point MinPosition, MaxPosition;
            public NativeRect NormalPosition;
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct ThumbnailProperties
        {
            public uint Flags;
            public NativeRect Destination, Source;
            public byte Opacity;
            public int Visible, SourceClientOnly;
        }
        [DllImport("dwmapi.dll")] private static extern int DwmRegisterThumbnail(IntPtr destination, IntPtr source, out IntPtr thumbnail);
        [DllImport("dwmapi.dll")] private static extern int DwmQueryThumbnailSourceSize(IntPtr thumbnail, out Size size);
        [DllImport("dwmapi.dll")] private static extern int DwmUpdateThumbnailProperties(IntPtr thumbnail, ref ThumbnailProperties properties);
        [DllImport("dwmapi.dll")] private static extern int DwmUnregisterThumbnail(IntPtr thumbnail);
        [DllImport("dwmapi.dll")] private static extern int DwmGetWindowAttribute(IntPtr window, int attribute, out int value, int bytes);
        [DllImport("user32.dll")] private static extern bool GetWindowPlacement(IntPtr hwnd, ref WindowPlacement placement);
        [DllImport("user32.dll")] private static extern bool SetWindowPlacement(IntPtr hwnd, ref WindowPlacement placement);
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hwnd, out NativeRect rect);
        [DllImport("user32.dll")] private static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int w, int h, int flags);
        [DllImport("user32.dll")] private static extern bool ShowWindowAsync(IntPtr hwnd, int command);
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern IntPtr WindowFromPoint(Point point);
        [DllImport("user32.dll")] private static extern IntPtr GetAncestor(IntPtr hwnd, uint flags);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
        [DllImport("user32.dll")] private static extern int GetWindowLong(IntPtr hwnd, int index);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool IsZoomed(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hwnd);
    }
}
