using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace StageLink
{
    // Both top-level surfaces are owned by the running native slide show.
    // A single Chromium renderer handles input and audio on the operator side.
    internal sealed class WebStage : IDisposable
    {
        private readonly IntPtr showWindow, presenterWindow, operatorOwner;
        private readonly uint showPid, presenterPid, operatorOwnerPid;
        private readonly Rectangle initialShow;
        private readonly string showDisplay, operatorDisplay;
        private readonly Uri address;
        private readonly string localPath, localSuffix;
        private readonly Action closed;
        private readonly bool dual;
        private readonly OperatorSurface presenter;
        private readonly AudienceSurface audience;
        private readonly Timer watch = new Timer();
        private bool disposed, opened, started, loading;

        internal static WebStage Open(string url, IntPtr showWindow, IntPtr presenterWindow,
            Rectangle showBounds, Action closed, IntPtr editorWindow = default(IntPtr), Action<string> openPersonal = null)
        {
            Uri uri;
            if (!Uri.TryCreate(url, UriKind.Absolute, out uri) ||
                (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps && !uri.IsFile))
                throw new ArgumentException("此链接不是可放映的网页。");
            string file = null, suffix = "";
            if (uri.IsFile)
            {
                if (Path.IsPathRooted(url) && File.Exists(url)) file = Path.GetFullPath(url);
                else
                {
                    // .NET Framework includes '?' in a file URI's LocalPath. Split before decoding
                    // so %23 in a real filename and # in a document anchor stay distinct.
                    int cut = url.IndexOfAny(new[] { '?', '#' });
                    if (cut >= 0) { suffix = url.Substring(cut); uri = new Uri(url.Substring(0, cut)); }
                    file = uri.LocalPath;
                }
                if (!File.Exists(file)) throw new FileNotFoundException("找不到本地网页。", file);
            }
            if (!IsWindow(showWindow)) throw new InvalidOperationException("幻灯片放映窗口已结束。");
            var stage = new WebStage(uri, file, suffix, showWindow, presenterWindow, showBounds, closed, editorWindow);
            if (openPersonal != null)
                stage.presenter.PersonalRequested += delegate {
                    try { openPersonal(stage.presenter.Browser.AddressForPersonalBrowser(url)); }
                    catch (Exception ex) { stage.presenter.Status(ex.GetBaseException().Message); }
                };
            try
            {
                stage.Show();
                if (stage.disposed) throw new InvalidOperationException("放映窗口已关闭。");
                stage.opened = true;
                return stage;
            }
            catch { stage.Dispose(); throw; }
        }

        internal void ActivatePresenter()
        {
            if (!disposed && presenter.Visible) presenter.Activate();
        }

        private WebStage(Uri uri, string file, string suffix, IntPtr showHwnd, IntPtr presenterHwnd, Rectangle slide, Action closed, IntPtr editorWindow)
        {
            address = uri;
            localPath = file;
            localSuffix = suffix;
            this.closed = closed;
            showWindow = showHwnd;
            presenterWindow = IsWindow(presenterHwnd) ? presenterHwnd : IntPtr.Zero;
            GetWindowThreadProcessId(showWindow, out showPid);
            if (presenterWindow != IntPtr.Zero) GetWindowThreadProcessId(presenterWindow, out presenterPid);
            initialShow = Usable(slide) ? slide : WindowBounds(showWindow);
            if (!Usable(initialShow)) throw new InvalidOperationException("无法取得幻灯片放映区域。");
            Screen showScreen = Screen.FromRectangle(initialShow);
            showDisplay = showScreen.DeviceName;
            Screen[] others = Screen.AllScreens.Where(s => s.DeviceName != showDisplay).ToArray();
            dual = others.Length > 0;
            operatorOwner = showWindow;
            if (dual)
            {
                Screen operatorScreen = null;
                foreach (IntPtr candidate in new[] { presenterWindow, editorWindow })
                {
                    if (!IsWindowVisible(candidate) || IsIconic(candidate)) continue;
                    Screen display = Screen.FromHandle(candidate);
                    if (display.DeviceName == showDisplay) continue;
                    operatorOwner = candidate; operatorScreen = display;
                    break;
                }
                if (operatorScreen == null) operatorScreen = others.FirstOrDefault(s => s.Primary) ?? others[0];
                operatorDisplay = operatorScreen.DeviceName;
                audience = new AudienceSurface();
                audience.Bounds = initialShow;
            }
            else operatorDisplay = showDisplay;
            GetWindowThreadProcessId(operatorOwner, out operatorOwnerPid);
            presenter = new OperatorSurface(dual ? initialShow.Size : Size.Empty);
            presenter.Bounds = OperatorBounds(initialShow);
            presenter.ReturnRequested += Dispose;
            presenter.FormClosed += delegate { Dispose(); };
            presenter.Browser.ReturnRequested += Dispose;
            presenter.Browser.AddressChanged += delegate(string value) {
                Uri destination;
                if (!disposed && Uri.TryCreate(value, UriKind.Absolute, out destination))
                    presenter.Status(destination.Host.EndsWith(".stagelink.invalid", StringComparison.Ordinal) ? "本地网页" : destination.Authority);
            };
            presenter.Browser.Problem += presenter.Status;
            presenter.Browser.LoadFailed += delegate(string message) {
                if (disposed) return;
                if (audience != null) audience.ResetOutput();
                presenter.Status(message);
            };
            presenter.Browser.FrameReady += PresentFrame;
            presenter.ReloadRequested += delegate {
                if (!started) BeginNavigation();
                else presenter.Browser.ReloadPage();
            };
            watch.Interval = 350;
            watch.Tick += CheckHost;
        }

        private void Show()
        {
            IntPtr owner = Valid(operatorOwner, operatorOwnerPid) ? operatorOwner : showWindow;
            presenter.Show(new HostWindow(owner));
            presenter.Bounds = OperatorBounds(initialShow);
            presenter.Activate();
            presenter.Browser.Mirroring = dual;
            watch.Start();
            // Let the originating shape-click/Office event unwind before creating the Chromium controller.
            presenter.BeginInvoke((Action)BeginNavigation);
        }

        private async void BeginNavigation()
        {
            if (disposed || loading) return;
            loading = true;
            presenter.Status("正在打开网页…");
            try
            {
                if (address.IsFile)
                    await presenter.Browser.OpenFileAsync(localPath, localSuffix);
                else await presenter.Browser.OpenAsync(address.AbsoluteUri);
                if (!disposed) started = true;
            }
            catch (Exception ex)
            {
                if (!disposed) presenter.Status(ex.Message.Replace(Environment.NewLine, " "));
            }
            finally { loading = false; }
        }

        private void PresentFrame(Bitmap frame)
        {
            if (disposed || audience == null || !Valid(showWindow, showPid)) { frame.Dispose(); return; }
            audience.ReplaceFrame(frame);
            // Leave the actual slide in view until a real web document has produced a frame.
            if (!audience.Visible) audience.Show(new HostWindow(showWindow));
        }

        private Rectangle OperatorBounds(Rectangle slide)
        {
            if (!dual) return slide;
            Screen screen = Screen.AllScreens.FirstOrDefault(s => s.DeviceName == operatorDisplay);
            if (screen == null) return Rectangle.Empty;
            if (Valid(presenterWindow, presenterPid) && !IsIconic(presenterWindow))
            {
                Rectangle native = WindowBounds(presenterWindow);
                if (Screen.FromRectangle(native).DeviceName == operatorDisplay)
                {
                    Rectangle visible = Rectangle.Intersect(native, HostWindows.DisplayArea(screen, false));
                    if (Usable(visible)) return visible;
                }
            }
            return HostWindows.DisplayArea(screen, true);
        }

        private void CheckHost(object sender, EventArgs args)
        {
            if (disposed) return;
            if (!Valid(showWindow, showPid) || IsIconic(showWindow)) { Dispose(); return; }
            Rectangle slide = HostWindows.ClientBounds(showWindow);
            if (!Usable(slide) || Screen.FromRectangle(slide).DeviceName != showDisplay)
            {
                Dispose();
                return;
            }
            Rectangle operatorBounds = OperatorBounds(slide);
            if (!Usable(operatorBounds)) { Dispose(); return; }
            if (presenter.Bounds != operatorBounds) presenter.Bounds = operatorBounds;
            if (audience != null && audience.Bounds != slide)
            {
                audience.Bounds = slide;
                presenter.SetRatio(slide.Size);
            }
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            bool restoreFocus = !presenter.IsDisposed && presenter.IsHandleCreated &&
                (presenter.ContainsFocus || GetForegroundWindow() == presenter.Handle);
            try
            {
                watch.Dispose();
                if (audience != null) audience.Dispose();
                presenter.Dispose();
            }
            finally
            {
                IntPtr restore = Valid(operatorOwner, operatorOwnerPid) ? operatorOwner : showWindow;
                if (restoreFocus && Valid(showWindow, showPid) && IsWindow(restore)) SetForegroundWindow(restore);
                if (opened && closed != null) closed();
            }
        }

        private static bool Usable(Rectangle value) { return value.Width >= 64 && value.Height >= 48; }
        private static bool Valid(IntPtr hwnd, uint pid)
        {
            uint current;
            return hwnd != IntPtr.Zero && IsWindow(hwnd) && GetWindowThreadProcessId(hwnd, out current) != 0 && current == pid;
        }
        private static Rectangle WindowBounds(IntPtr handle)
        {
            NativeRect r;
            return GetWindowRect(handle, out r) ? Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom) : Rectangle.Empty;
        }

        private sealed class HostWindow : IWin32Window
        {
            public IntPtr Handle { get; private set; }
            public HostWindow(IntPtr handle) { Handle = handle; }
        }
        [StructLayout(LayoutKind.Sequential)]
        private struct NativeRect { public int Left, Top, Right, Bottom; }
        [DllImport("user32.dll")] private static extern bool GetWindowRect(IntPtr hwnd, out NativeRect rectangle);
        [DllImport("user32.dll")] private static extern bool IsWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
        [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr hwnd);
    }

    internal sealed class OperatorSurface : Form
    {
        internal readonly LiveBrowser Browser = new LiveBrowser();
        private readonly Panel viewport = new Panel();
        private readonly Label location = new Label();
        private Size ratio;
        internal event Action ReturnRequested;
        internal event Action ReloadRequested;
        internal event Action PersonalRequested;

        internal OperatorSurface(Size ratio)
        {
            this.ratio = ratio;
            Text = "网页放映";
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            KeyPreview = true;
            BackColor = Color.FromArgb(14, 18, 23);
            Font = new Font("Microsoft YaHei UI", 9f);
            viewport.Dock = DockStyle.Fill;
            viewport.BackColor = BackColor;
            viewport.Controls.Add(Browser);
            viewport.Resize += delegate { FitBrowser(); };
            Controls.Add(viewport);
            var toolbar = new Panel { Dock = DockStyle.Top, Height = 44, Padding = new Padding(6, 5, 6, 5), BackColor = Color.FromArgb(30, 37, 45) };
            Button back = CreateButton("后退", 64, false);
            Button forward = CreateButton("前进", 64, false);
            back.Enabled = false;
            forward.Enabled = false;
            back.Click += delegate { Browser.GoBack(); };
            forward.Click += delegate { Browser.GoForward(); };
            Browser.HistoryChanged += delegate(bool canGoBack, bool canGoForward) {
                if (!IsDisposed) { back.Enabled = canGoBack; forward.Enabled = canGoForward; }
            };
            Button reload = CreateButton("刷新", 64, false);
            reload.Click += delegate { if (ReloadRequested != null) ReloadRequested(); };
            Button personal = CreateButton("用我的浏览器", 128, false);
            personal.Click += delegate { if (PersonalRequested != null) PersonalRequested(); };
            Button leave = CreateButton("返回幻灯片   Esc", 142, true);
            leave.Dock = DockStyle.Right;
            leave.Click += delegate { if (ReturnRequested != null) ReturnRequested(); };
            location.Dock = DockStyle.Fill;
            location.ForeColor = Color.FromArgb(222, 230, 232);
            location.TextAlign = ContentAlignment.MiddleLeft;
            location.AutoEllipsis = true;
            location.Padding = new Padding(10, 0, 4, 0);
            toolbar.Controls.Add(location);
            toolbar.Controls.Add(personal);
            toolbar.Controls.Add(reload);
            toolbar.Controls.Add(forward);
            toolbar.Controls.Add(back);
            toolbar.Controls.Add(leave);
            Controls.Add(toolbar);
        }

        private static Button CreateButton(string caption, int width, bool primary)
        {
            var button = new Button { Text = caption, Dock = DockStyle.Left, Width = width, FlatStyle = FlatStyle.Flat,
                ForeColor = Color.White, BackColor = primary ? Color.FromArgb(38, 98, 86) : Color.FromArgb(45, 53, 62),
                UseVisualStyleBackColor = false, Cursor = Cursors.Hand };
            button.FlatAppearance.BorderSize = 0;
            return button;
        }
        internal void SetRatio(Size value) { ratio = value; FitBrowser(); }
        private void FitBrowser()
        {
            Rectangle bounds = viewport.ClientRectangle;
            if (!ratio.IsEmpty && bounds.Width > 0 && bounds.Height > 0)
            {
                double scale = Math.Min((double)bounds.Width / ratio.Width, (double)bounds.Height / ratio.Height);
                int w = Math.Max(1, (int)(ratio.Width * scale)), h = Math.Max(1, (int)(ratio.Height * scale));
                bounds = new Rectangle((bounds.Width - w) / 2, (bounds.Height - h) / 2, w, h);
            }
            Browser.Bounds = bounds;
        }
        internal void Status(string message) { if (!IsDisposed) location.Text = message; }
        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            if (keyData == Keys.Escape)
            {
                BeginInvoke((Action)delegate { if (!IsDisposed && ReturnRequested != null) ReturnRequested(); });
                return true;
            }
            return base.ProcessCmdKey(ref msg, keyData);
        }
    }

    internal sealed class AudienceSurface : Form
    {
        private Bitmap current;
        internal AudienceSurface()
        {
            Text = "网页放映 · 观众画面";
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            TopMost = true;
            BackColor = Color.Black;
            DoubleBuffered = true;
        }
        protected override bool ShowWithoutActivation { get { return true; } }
        protected override CreateParams CreateParams
        {
            get { var cp = base.CreateParams; cp.ExStyle |= 0x08000000 | 0x80; return cp; } // NOACTIVATE, TOOLWINDOW
        }
        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x0021) { m.Result = new IntPtr(4); return; } // WM_MOUSEACTIVATE, MA_NOACTIVATEANDEAT
            base.WndProc(ref m);
        }
        internal void ReplaceFrame(Bitmap frame)
        {
            Bitmap old = current;
            current = frame;
            if (old != null) old.Dispose();
            Invalidate();
        }
        internal void ResetOutput()
        {
            Hide();
            if (current != null) { current.Dispose(); current = null; }
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            if (current == null || ClientSize.Width < 1 || ClientSize.Height < 1) return;
            double scale = Math.Min((double)ClientSize.Width / current.Width, (double)ClientSize.Height / current.Height);
            int w = Math.Max(1, (int)Math.Round(current.Width * scale)), h = Math.Max(1, (int)Math.Round(current.Height * scale));
            e.Graphics.InterpolationMode = InterpolationMode.HighQualityBilinear;
            e.Graphics.DrawImage(current, new Rectangle((ClientSize.Width - w) / 2, (ClientSize.Height - h) / 2, w, h));
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing && current != null) { current.Dispose(); current = null; }
            base.Dispose(disposing);
        }
    }
}
