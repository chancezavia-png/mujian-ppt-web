using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Drawing;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace StageLink
{
    internal static class PersonalBrowserLauncher
    {
        internal static async Task<IntPtr> ChooseAndOpenAsync(IWin32Window presenterReference, string target,
            Rectangle presenterWorkArea, CancellationToken cancellationToken, bool chooseExisting = false)
        {
            if (cancellationToken.IsCancellationRequested) return IntPtr.Zero;
            Uri uri;
            if (!Uri.TryCreate(target, UriKind.Absolute, out uri) ||
                (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps && !IsLocalHtml(uri)))
                throw new ArgumentException("请选择网页链接或本地 HTML 文件。");
            using (var picker = new PersonalBrowserPicker(uri, presenterWorkArea, chooseExisting, presenterReference))
            {
                // WPS can put the editor and the show in different processes. Keep the
                // picker independently reachable in the taskbar after a browser launches.
                picker.Show();
                using (cancellationToken.Register(picker.CancelSelection))
                {
                    IntPtr selected = await picker.Selection;
                    return cancellationToken.IsCancellationRequested ? IntPtr.Zero : selected;
                }
            }
        }

        private static bool IsLocalHtml(Uri uri)
        {
            if (!uri.IsFile || uri.IsUnc) return false;
            string path = Uri.UnescapeDataString(uri.AbsolutePath);
            return path.EndsWith(".html", StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".htm", StringComparison.OrdinalIgnoreCase);
        }
    }

    internal sealed class PersonalBrowserPicker : Form
    {
        private readonly Uri target;
        private readonly Rectangle workArea;
        private readonly bool chooseExisting;
        private readonly Font interfaceFont;
        private readonly string defaultApp;
        private readonly TaskCompletionSource<IntPtr> selection =
            new TaskCompletionSource<IntPtr>(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly ComboBox browsers = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Top };
        private readonly ListBox windows = new ListBox { Dock = DockStyle.Fill, IntegralHeight = false, HorizontalScrollbar = true };
        private readonly TabControl tabs = new TabControl { Dock = DockStyle.Fill, Padding = new Point(10, 5) };
        private readonly Button accept = new Button { AutoSize = true, MinimumSize = new Size(106, 32) };
        private readonly Label status = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true };
        private readonly Button refresh = new Button { Text = "刷新窗口", AutoSize = true };
        private readonly System.Windows.Forms.Timer watch = new System.Windows.Forms.Timer { Interval = 550 };
        private HashSet<IntPtr> previous;
        private PersonalBrowserApp launching;
        private DateTime waitUntil;
        private IntPtr result;

        internal Task<IntPtr> Selection { get { return selection.Task; } }

        internal PersonalBrowserPicker(Uri target, Rectangle workArea, bool chooseExisting, IWin32Window presenterReference)
        {
            this.target = target;
            this.workArea = workArea;
            this.chooseExisting = chooseExisting;
            defaultApp = PersonalBrowserWindows.DefaultExecutable();
            Text = "用自己的浏览器演示";
            StartPosition = FormStartPosition.Manual;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = true;
            ShowInTaskbar = true;
            TopMost = true;
            // The Office process owns WinForms' global DPI switches. Size this dialog
            // once in physical pixels on the toolbar's monitor, including its font.
            AutoScaleMode = AutoScaleMode.None;
            uint dpi = 96;
            try {
                if (presenterReference != null && presenterReference.Handle != IntPtr.Zero)
                    dpi = GetDpiForWindow(presenterReference.Handle);
            } catch (EntryPointNotFoundException) { }
            if (dpi == 0) dpi = 96;
            Func<int, int> px = n => (int)Math.Round(n * (dpi / 96.0));
            Font systemFont = SystemFonts.MessageBoxFont;
            interfaceFont = new Font(systemFont.FontFamily, systemFont.SizeInPoints * dpi / 72f,
                systemFont.Style, GraphicsUnit.Pixel);
            Font = interfaceFont;
            ClientSize = new Size(px(565), px(335));
            if (!workArea.IsEmpty) Location = new Point(workArea.Left + 20, workArea.Top + 20);
            tabs.Padding = new Point(px(10), px(5));
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Padding = new Padding(px(12)) };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, px(48)));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            Controls.Add(layout);
            layout.Controls.Add(tabs, 0, 0);
            layout.Controls.Add(status, 0, 1);

            var launchTab = new TabPage("打开本页链接") { Padding = new Padding(px(12)) };
            var chooseTab = new TabPage("选择已有窗口") { Padding = new Padding(px(12)) };
            tabs.TabPages.Add(launchTab);
            tabs.TabPages.Add(chooseTab);
            var fields = new TableLayoutPanel { ColumnCount = 1, RowCount = 3, Dock = DockStyle.Fill };
            fields.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            fields.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            fields.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            fields.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            launchTab.Controls.Add(fields);
            fields.Controls.Add(new Label { Text = "使用浏览器", AutoSize = true, Margin = new Padding(0, 0, 0, px(6)) }, 0, 0);
            fields.Controls.Add(browsers, 0, 1);
            string destination = target.IsFile ? Uri.UnescapeDataString(target.Segments.Last()) : target.Authority;
            fields.Controls.Add(new Label { Dock = DockStyle.Fill, AutoEllipsis = true, UseMnemonic = false,
                Padding = new Padding(0, px(10), 0, 0), Text = "链接目标　" + destination }, 0, 2);
            chooseTab.Controls.Add(windows);
            windows.AccessibleName = "要向观众展示的浏览器窗口";
            browsers.AccessibleName = "打开链接的浏览器";
            var cancel = new Button { Text = "取消", AutoSize = true, MinimumSize = new Size(px(80), px(32)) };
            refresh.MinimumSize = new Size(px(90), px(32));
            accept.MinimumSize = new Size(px(106), px(32));
            var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true,
                FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            actions.Controls.Add(cancel);
            actions.Controls.Add(accept);
            actions.Controls.Add(refresh);
            layout.Controls.Add(actions, 0, 2);
            CancelButton = cancel;
            AcceptButton = accept;
            cancel.Click += delegate { Close(); };
            accept.Click += delegate { Confirm(); };
            windows.DoubleClick += delegate { if (windows.SelectedItem != null) Confirm(); };
            windows.SelectedIndexChanged += delegate { EnableAction(); };
            browsers.SelectedIndexChanged += delegate { EnableAction(); };
            tabs.SelectedIndexChanged += delegate { TabChanged(); };
            refresh.Click += delegate { RefreshWindows(); UpdateStatus(); };
            watch.Tick += delegate {
                RefreshWindows();
                if (DateTime.UtcNow >= waitUntil) watch.Stop();
                UpdateStatus();
            };
            var current = PersonalBrowserWindows.List(defaultApp);
            browsers.Items.AddRange(PersonalBrowserWindows.Installed(defaultApp, current).Cast<object>().ToArray());
            if (browsers.Items.Count > 0) browsers.SelectedIndex = 0;
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            // A pre-handle TabControl can report -1 until its first WM_SHOWWINDOW;
            // it does not always raise SelectedIndexChanged when the default tab appears.
            tabs.SelectedIndex = chooseExisting || browsers.Items.Count == 0 ? 1 : 0;
            TabChanged();
        }

        private void TabChanged()
        {
            if (tabs.SelectedIndex < 0) return;
            bool choose = tabs.SelectedIndex == 1;
            refresh.Visible = choose;
            if (choose) RefreshWindows();
            else { watch.Stop(); launching = null; }
            UpdateStatus();
            EnableAction();
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            if (!workArea.IsEmpty)
                Location = new Point(workArea.Left + Math.Max(0, (workArea.Width - Width) / 2),
                    workArea.Top + Math.Max(0, (workArea.Height - Height) / 2));
        }

        internal void CancelSelection()
        {
            try
            {
                if (IsDisposed || !IsHandleCreated) return;
                if (InvokeRequired) BeginInvoke((Action)Close);
                else Close();
            }
            catch (InvalidOperationException) { /* The picker may have just closed. */ }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            watch.Stop();
            base.OnFormClosed(e);
            selection.TrySetResult(result);
        }
        protected override void Dispose(bool disposing)
        {
            if (disposing) { watch.Dispose(); selection.TrySetResult(result); }
            base.Dispose(disposing);
            if (disposing && interfaceFont != null) interfaceFont.Dispose();
        }

        private void EnableAction()
        {
            bool opening = tabs.SelectedIndex == 0;
            accept.Text = opening ? "打开链接" : "开始演示";
            accept.Enabled = opening ? browsers.SelectedItem != null : windows.SelectedItem != null;
        }
        private void UpdateStatus()
        {
            if (tabs.SelectedIndex == 0)
                status.Text = "打开后选择要演示的窗口。使用多个浏览器配置时，也可直接选择已有窗口。";
            else if (windows.Items.Count == 0)
                status.Text = "请打开浏览器窗口，然后点「刷新窗口」。";
            else if (launching != null)
                status.Text = "请核对打开的窗口标题，选中后点「开始演示」。";
            else
                status.Text = "将直接展示所选窗口的当前标签页，随后切换标签页也会同步显示。";
        }

        private void RefreshWindows()
        {
            var found = PersonalBrowserWindows.List(defaultApp);
            var selected = windows.SelectedItem as PersonalBrowserWindow;
            // Keep a deliberate selection stable while the browser loads a new title.
            int restored = selected == null ? -1 : found.FindIndex(w => w.SameWindow(selected));
            if (restored < 0 && launching != null)
            {
                var candidates = found.Where(w => !previous.Contains(w.Handle) &&
                    String.Equals(w.Image, launching.Path, StringComparison.OrdinalIgnoreCase)).ToArray();
                if (candidates.Length == 1) restored = found.IndexOf(candidates[0]);
            }
            bool changed = found.Count != windows.Items.Count || found.Where((w, i) => {
                var old = (PersonalBrowserWindow)windows.Items[i];
                return !w.SameWindow(old) || w.Caption != old.Caption;
            }).Any();
            if (changed)
            {
                windows.BeginUpdate();
                try { windows.Items.Clear(); windows.Items.AddRange(found.Cast<object>().ToArray()); }
                finally { windows.EndUpdate(); }
            }
            if (windows.SelectedIndex != restored) windows.SelectedIndex = restored;
            EnableAction();
        }

        private void Confirm()
        {
            if (tabs.SelectedIndex == 0)
            {
                var app = browsers.SelectedItem as PersonalBrowserApp;
                if (app == null) return;
                previous = new HashSet<IntPtr>(PersonalBrowserWindows.List(defaultApp).Select(w => w.Handle));
                try { app.Open(target); }
                catch (Win32Exception ex) { status.Text = "未能打开浏览器。" + ex.Message; return; }
                catch (InvalidOperationException ex) { status.Text = "未能打开浏览器。" + ex.Message; return; }
                launching = app;
                waitUntil = DateTime.UtcNow.AddSeconds(20);
                tabs.SelectedIndex = 1;
                watch.Start();
                // The real browser can take the foreground during single-instance handoff.
                // Keep the explicit source confirmation reachable on the presenter's display.
                Activate();
                return;
            }
            var selected = windows.SelectedItem as PersonalBrowserWindow;
            if (selected == null) return;
            if (!PersonalBrowserWindows.List(defaultApp).Any(w => w.SameWindow(selected)))
            {
                RefreshWindows();
                status.Text = "这个窗口已关闭，请选择其他浏览器窗口。";
                return;
            }
            result = selected.Handle;
            Close();
        }
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hwnd);
    }
}
