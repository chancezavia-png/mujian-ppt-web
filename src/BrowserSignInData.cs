using System;
using System.Drawing;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;

namespace StageLink
{
    internal static class EmbeddedBrowserStorage
    {
        internal const string BrowserArguments = "--force-color-profile=srgb";
        internal static string Folder
        {
            get { return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "StageLink", "Browser"); }
        }

        private static readonly object LoaderLock = new object();
        private static bool loaderConfigured;

        internal static void ConfigureLoader()
        {
            lock (LoaderLock)
            {
                if (loaderConfigured) return;
                string directory = Path.Combine(Path.GetDirectoryName(typeof(EmbeddedBrowserStorage).Assembly.Location),
                    Environment.Is64BitProcess ? "x64" : "x86");
                if (!File.Exists(Path.Combine(directory, "WebView2Loader.dll")))
                    throw new FileNotFoundException("插件目录缺少本机位数的 WebView2Loader.dll。");
                // Office is the executable host. Resolve the loader relative to the add-in.
                try { CoreWebView2Environment.SetLoaderDllFolderPath(directory); }
                catch (InvalidOperationException) { /* Already loaded by this SDK in this AppDomain. */ }
                loaderConfigured = true;
            }
        }
    }

    internal sealed class BrowserSignInData : Form
    {
        private readonly string folder;
        private readonly Label message;
        private readonly Button clear, cancel;
        private bool clearing;

        internal static void PromptAndClear(IntPtr owner)
        {
            using (var dialog = new BrowserSignInData(EmbeddedBrowserStorage.Folder))
            {
                if (owner == IntPtr.Zero) dialog.ShowDialog();
                else dialog.ShowDialog(new WindowHandle(owner));
            }
        }

        private BrowserSignInData(string folder)
        {
            this.folder = folder;
            Text = "幕间 · 清除插件登录信息";
            AutoScaleMode = AutoScaleMode.Font;
            Font = SystemFonts.MessageBoxFont;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MaximizeBox = MinimizeBox = false;
            ClientSize = new Size(490, 170);
            Padding = new Padding(16);

            message = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft,
                Text = "清除后，幕间内置网页中的网站通常需要重新登录。清除范围包括所有网站的 Cookie 和本地存储，也会移除网站保存在其中的偏好或离线内容。"
                    + Environment.NewLine + Environment.NewLine + "清除范围仅限当前 Windows 用户的 PowerPoint 与 WPS 共用的幕间内置浏览器。" };
            clear = new Button { Text = "清除登录信息", AutoSize = true };
            cancel = new Button { Text = "取消", AutoSize = true, DialogResult = DialogResult.Cancel };
            var actions = new FlowLayoutPanel { Dock = DockStyle.Bottom, AutoSize = true,
                FlowDirection = FlowDirection.RightToLeft, WrapContents = false };
            actions.Controls.Add(cancel);
            actions.Controls.Add(clear);
            Controls.Add(message);
            Controls.Add(actions);
            CancelButton = AcceptButton = cancel;
            ActiveControl = cancel;
            clear.Click += OnClear;
        }

        private async void OnClear(object sender, EventArgs args)
        {
            if (clearing) return;
            clearing = true;
            clear.Enabled = cancel.Enabled = false;
            message.Text = "正在清除内置浏览器的网站登录信息…";
            try
            {
                bool removed = await ClearAsync(Handle, folder);
                message.Text = removed ? "已清除幕间内置浏览器的网站 Cookie 和本地存储。" : "幕间的内置浏览器资料目录尚未创建。";
                clear.Visible = false;
            }
            catch (Exception ex)
            {
                message.Text = "未能完成清除。" + Environment.NewLine + ex.GetBaseException().Message;
                clear.Enabled = true;
            }
            finally
            {
                clearing = false;
                cancel.Text = "关闭";
                cancel.Enabled = true;
                cancel.Focus();
            }
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (clearing && e.CloseReason == CloseReason.UserClosing) e.Cancel = true;
            base.OnFormClosing(e);
        }

        private static async Task<bool> ClearAsync(IntPtr owner, string folder)
        {
            try { File.GetAttributes(folder); }
            catch (DirectoryNotFoundException) { return false; }
            catch (FileNotFoundException) { return false; }
            EmbeddedBrowserStorage.ConfigureLoader();
            string expected = Path.GetFullPath(folder).TrimEnd(Path.DirectorySeparatorChar);
            var dataRoot = Directory.GetParent(expected).Parent;
            RejectRedirectedDirectory(expected, dataRoot.FullName);
            var options = new CoreWebView2EnvironmentOptions {
                AdditionalBrowserArguments = EmbeddedBrowserStorage.BrowserArguments,
                ExclusiveUserDataFolderAccess = true
            };
            try
            {
                var environment = await CoreWebView2Environment.CreateAsync(null, expected, options);
                if (!String.Equals(Path.GetFullPath(environment.UserDataFolder).TrimEnd(Path.DirectorySeparatorChar),
                    expected, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("WebView2 正在使用重定向的资料目录，已停止清除。");

                // A recently closed WebView can briefly keep the normal (shared) environment alive.
                CoreWebView2Controller controller = null;
                for (int attempt = 0; ; attempt++)
                {
                    try { controller = await environment.CreateCoreWebView2ControllerAsync(owner); break; }
                    catch (Exception ex)
                    {
                        if (!ProfileInUse(ex)) throw;
                        if (attempt >= 6) throw ProfileInUseMessage();
                    }
                    await Task.Delay(350);
                }
                var released = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                EventHandler<CoreWebView2BrowserProcessExitedEventArgs> onExit = delegate { released.TrySetResult(true); };
                try
                {
                    try
                    {
                        environment.BrowserProcessExited += onExit;
                        controller.IsVisible = false;
                        var profile = controller.CoreWebView2.Profile;
                        string path = Path.GetFullPath(profile.ProfilePath);
                        if (!path.StartsWith(expected + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
                            throw new InvalidOperationException("无法确认 WebView2 的资料属于幕间，已停止清除。");
                        RejectRedirectedDirectory(path, dataRoot.FullName);
                        await profile.ClearBrowsingDataAsync(CoreWebView2BrowsingDataKinds.Cookies | CoreWebView2BrowsingDataKinds.AllDomStorage);
                    }
                    finally { controller.Close(); }
                    // A new embedded page uses shared access. Let the exclusive browser release its files first.
                    await Task.WhenAny(released.Task, Task.Delay(6000));
                }
                finally { environment.BrowserProcessExited -= onExit; }
                return true;
            }
            catch (Exception ex)
            {
                if (ex is NotImplementedException || ex.GetBaseException().HResult == unchecked((int)0x80004002))
                    throw new InvalidOperationException("当前 WebView2 运行时不支持清除网站资料，请先更新 Microsoft Edge WebView2 Runtime。");
                if (ProfileInUse(ex)) throw ProfileInUseMessage();
                throw;
            }
        }

        private static bool ProfileInUse(Exception ex)
        {
            int hr = ex.GetBaseException().HResult;
            return hr == unchecked((int)0x8007139F) || hr == unchecked((int)0x80070020);
        }

        private static InvalidOperationException ProfileInUseMessage()
        {
            return new InvalidOperationException("请先关闭 PowerPoint 和 WPS 中正在显示的幕间内置网页，再点“清除登录信息”。");
        }

        private static void RejectRedirectedDirectory(string path, string localData)
        {
            // Check the add-in's directories; Windows can legitimately relocate LocalAppData itself.
            for (var directory = new DirectoryInfo(path); directory != null; directory = directory.Parent)
            {
                if (String.Equals(directory.FullName, localData, StringComparison.OrdinalIgnoreCase)) break;
                if (directory.Exists && (directory.Attributes & FileAttributes.ReparsePoint) != 0)
                    throw new InvalidOperationException("幕间资料目录经过文件系统重定向，已停止清除。");
            }
        }
    }
}
