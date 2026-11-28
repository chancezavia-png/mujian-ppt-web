using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace StageLink
{
    internal sealed class LiveBrowser : UserControl
    {
        private WebView2 view;
        private PageMirror mirror;
        private Task initializing;
        private int request;
        private bool mirroring;
        private ulong currentNavigation;
        private bool errorDocument;
        private string mappedHost, mappedDirectory;

        public event Action<Bitmap> FrameReady;
        public event Action<string> AddressChanged;
        public event Action<string> Problem;
        public event Action<string> LoadFailed;
        public event Action<bool, bool> HistoryChanged;
        public event Action ReturnRequested;

        public LiveBrowser()
        {
            BackColor = Color.FromArgb(17, 20, 25);
        }

        public bool Mirroring
        {
            get { return mirroring; }
            set
            {
                mirroring = value;
                if (mirror != null) mirror.Enabled = value;
            }
        }

        public Task OpenAsync(string url)
        {
            Uri address;
            if (!WebAddress(url, out address))
                throw new ArgumentException("请输入完整的 http:// 或 https:// 网页地址。");
            return NavigateAsync(address.AbsoluteUri, null, null);
        }

        public Task OpenFileAsync(string path)
        {
            return OpenFileAsync(path, "");
        }

        public Task OpenFileAsync(string path, string queryAndFragment)
        {
            string fullPath = Path.GetFullPath(path);
            string extension = Path.GetExtension(fullPath).ToLowerInvariant();
            if (extension != ".html" && extension != ".htm")
                throw new ArgumentException("请选择网页入口文件（.html 或 .htm）。");
            if (!File.Exists(fullPath))
                throw new FileNotFoundException("找不到这个 HTML 文件。", fullPath);
            string suffix = queryAndFragment ?? "";
            if ((suffix.Length > 0 && suffix[0] != '?' && suffix[0] != '#') ||
                suffix.IndexOfAny(new[] { '\r', '\n', '\0' }) >= 0)
                throw new ArgumentException("本地网页链接的查询参数或页内定位无效。");
            string directory = Path.GetDirectoryName(fullPath);
            string host;
            using (var sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(Encoding.UTF8.GetBytes(directory.ToUpperInvariant()));
                host = "app-" + BitConverter.ToString(hash, 0, 12).Replace("-", "").ToLowerInvariant() + ".stagelink.invalid";
            }
            string url = "https://" + host + "/" + Uri.EscapeDataString(Path.GetFileName(fullPath)) + suffix;
            return NavigateAsync(url, host, directory);
        }

        private static bool WebAddress(string raw, out Uri address)
        {
            return Uri.TryCreate(raw, UriKind.Absolute, out address) &&
                (address.Scheme == Uri.UriSchemeHttps || address.Scheme == Uri.UriSchemeHttp) &&
                !string.IsNullOrEmpty(address.Host);
        }

        private async Task NavigateAsync(string url, string host, string directory)
        {
            int id = ++request;
            if (view == null)
            {
                view = new WebView2 {
                    Dock = DockStyle.Fill,
                    DefaultBackgroundColor = Color.White,
                    CreationProperties = new CoreWebView2CreationProperties {
                        AdditionalBrowserArguments = EmbeddedBrowserStorage.BrowserArguments,
                        UserDataFolder = EmbeddedBrowserStorage.Folder
                    }
                };
                Controls.Add(view);
                initializing = InitializeAsync(view);
            }
            WebView2 target = view;
            try
            {
                await initializing;
                if (view != target || id != request) return;
                var core = target.CoreWebView2;
                if (directory != null)
                {
                    core.SetVirtualHostNameToFolderMapping(host, directory, CoreWebView2HostResourceAccessKind.Deny);
                    mappedHost = host;
                    mappedDirectory = directory;
                }
                mirror.DocumentChanged();
                core.Navigate(url);
                target.Focus();
            }
            catch (Exception ex)
            {
                if (id != request || view != target) return;
                StopSession();
                throw new InvalidOperationException("网页未能打开。请确认 Microsoft Edge WebView2 运行时已安装，且应用文件完整。" +
                    Environment.NewLine + ex.Message, ex);
            }
        }

        private async Task InitializeAsync(WebView2 control)
        {
            EmbeddedBrowserStorage.ConfigureLoader();
            await control.EnsureCoreWebView2Async(null);
            if (control != view) return;
            CoreWebView2 core = control.CoreWebView2;
            var settings = core.Settings;
            settings.AreHostObjectsAllowed = false;
            settings.IsWebMessageEnabled = false;
            settings.AreDefaultContextMenusEnabled = false;
            settings.AreDevToolsEnabled = false;
            settings.IsStatusBarEnabled = false;
            settings.AreBrowserAcceleratorKeysEnabled = false;
            settings.IsGeneralAutofillEnabled = false;
            settings.IsPasswordAutosaveEnabled = false;
            control.AllowExternalDrop = false;
            control.KeyDown += delegate(object s, KeyEventArgs e) {
                if (e.KeyData != Keys.Escape) return;
                e.Handled = e.SuppressKeyPress = true;
                BeginInvoke((Action)delegate {
                    if (view == control && ReturnRequested != null) ReturnRequested();
                });
            };
            mirror = new PageMirror(core, delegate(Bitmap frame) {
                if (view == control && FrameReady != null) FrameReady(frame);
                else frame.Dispose();
            }, Report);
            mirror.Enabled = mirroring;
            core.NavigationStarting += delegate(object s, CoreWebView2NavigationStartingEventArgs e) {
                if (view != control) return;
                Uri parsed;
                if (!WebAddress(e.Uri, out parsed))
                {
                    e.Cancel = true;
                    if (e.Uri != "about:blank") Report("放映中仅支持 HTTP 或 HTTPS 网页链接。");
                    return;
                }
                currentNavigation = e.NavigationId;
                errorDocument = false;
                mirror.DocumentChanged();
            };
            core.ContentLoading += delegate(object s, CoreWebView2ContentLoadingEventArgs e) {
                if (view == control && e.NavigationId == currentNavigation) errorDocument = e.IsErrorPage;
            };
            core.DOMContentLoaded += delegate(object s, CoreWebView2DOMContentLoadedEventArgs e) {
                if (view == control && e.NavigationId == currentNavigation && !errorDocument) mirror.DocumentReady();
            };
            core.NavigationCompleted += delegate(object s, CoreWebView2NavigationCompletedEventArgs e) {
                if (view != control || currentNavigation != e.NavigationId) return;
                int httpStatus = 0;
                try { httpStatus = e.HttpStatusCode; }
                catch (NotImplementedException) { /* Earlier runtimes may only return a browser error status. */ }
                catch (System.Runtime.InteropServices.COMException) { }
                if (httpStatus >= 400)
                {
                    mirror.DocumentChanged();
                    if (LoadFailed != null) LoadFailed("网站返回 HTTP " + httpStatus + "，请检查地址或访问权限后刷新。");
                    return;
                }
                if (e.IsSuccess && !errorDocument) mirror.DocumentReady();
                if (!e.IsSuccess && e.WebErrorStatus != CoreWebView2WebErrorStatus.OperationCanceled)
                {
                    mirror.DocumentChanged();
                    if (LoadFailed != null) LoadFailed("网页加载失败，请检查地址或连接。(" + e.WebErrorStatus + ")");
                }
            };
            core.HistoryChanged += delegate {
                if (view == control && HistoryChanged != null) HistoryChanged(core.CanGoBack, core.CanGoForward);
            };
            core.SourceChanged += delegate {
                if (view == control && AddressChanged != null) AddressChanged(core.Source);
            };
            core.NewWindowRequested += delegate(object s, CoreWebView2NewWindowRequestedEventArgs e) {
                e.Handled = true;
                Uri address;
                if (view == control && WebAddress(e.Uri, out address)) core.Navigate(address.AbsoluteUri);
                else if (view == control) Report("此弹窗未提供可在放映中打开的网页地址。");
            };
            core.LaunchingExternalUriScheme += delegate(object s, CoreWebView2LaunchingExternalUriSchemeEventArgs e) { e.Cancel = true; };
            core.DownloadStarting += delegate(object s, CoreWebView2DownloadStartingEventArgs e) {
                e.Cancel = e.Handled = true;
                if (view == control) Report("该链接会下载文件，请选择可以直接展示的网页。");
            };
            core.ProcessFailed += delegate(object s, CoreWebView2ProcessFailedEventArgs e) {
                if (view == control && (e.ProcessFailedKind == CoreWebView2ProcessFailedKind.BrowserProcessExited ||
                    e.ProcessFailedKind == CoreWebView2ProcessFailedKind.RenderProcessExited))
                {
                    mirror.DocumentChanged();
                    if (LoadFailed != null) LoadFailed("网页进程已退出，请返回幻灯片后重新打开网页。");
                }
            };
        }

        public void GoBack()
        {
            if (view != null && view.CoreWebView2 != null && view.CoreWebView2.CanGoBack) view.CoreWebView2.GoBack();
        }

        public void GoForward()
        {
            if (view != null && view.CoreWebView2 != null && view.CoreWebView2.CanGoForward) view.CoreWebView2.GoForward();
        }

        internal string AddressForPersonalBrowser(string fallback)
        {
            Uri current;
            if (view == null || view.CoreWebView2 == null || !WebAddress(view.CoreWebView2.Source, out current)) return fallback;
            if (!String.Equals(current.Host, mappedHost, StringComparison.OrdinalIgnoreCase)) return current.AbsoluteUri;
            string root = Path.GetFullPath(mappedDirectory).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            string relative = Uri.UnescapeDataString(current.AbsolutePath.TrimStart('/')).Replace('/', Path.DirectorySeparatorChar);
            string path = Path.GetFullPath(Path.Combine(root, relative));
            if (!path.StartsWith(root, StringComparison.OrdinalIgnoreCase) || !File.Exists(path)) return fallback;
            return new Uri(path).AbsoluteUri + current.Query + current.Fragment;
        }

        public void ReloadPage()
        {
            if (view != null && view.CoreWebView2 != null) view.CoreWebView2.Reload();
        }

        public void StopSession()
        {
            ++request;
            WebView2 previous = view;
            view = null;
            initializing = null;
            if (mirror != null) { mirror.Dispose(); mirror = null; }
            if (previous != null) { Controls.Remove(previous); previous.Dispose(); }
        }

        private void Report(string message)
        {
            if (Problem != null) Problem(message);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) StopSession();
            base.Dispose(disposing);
        }
    }

    // Frames are captured by Chromium. Popup windows, speaker notes and desktop pixels never enter the feed.
    internal sealed class PageMirror : IDisposable
    {
        private readonly CoreWebView2 core;
        private readonly Action<Bitmap> consume;
        private readonly Action<string> report;
        private readonly Timer timer = new Timer();
        private readonly Stopwatch clock = Stopwatch.StartNew();
        private CoreWebView2DevToolsProtocolEventReceiver receiver;
        private bool enabled, ready, disposed, recording, switching, captureOnly, capturing;
        private int version, failureCount;
        private long serial, displayed, lastStreamFrame, lastPreview;

        public PageMirror(CoreWebView2 core, Action<Bitmap> consume, Action<string> report)
        {
            this.core = core;
            this.consume = consume;
            this.report = report;
            try
            {
                receiver = core.GetDevToolsProtocolEventReceiver("Page.screencastFrame");
                receiver.DevToolsProtocolEventReceived += OnFrame;
            }
            catch { captureOnly = true; }
            timer.Interval = 100;
            timer.Tick += CaptureIfNeeded;
        }

        public bool Enabled
        {
            set
            {
                if (enabled == value) return;
                enabled = value;
                ++version;
                ResetTimer();
                UpdateStream();
            }
        }

        public void DocumentChanged()
        {
            ready = false;
            ++version;
            failureCount = 0;
            ResetTimer();
            UpdateStream();
        }

        public void DocumentReady()
        {
            ready = true;
            ResetTimer();
            UpdateStream();
        }

        private bool CanShow { get { return !disposed && enabled && ready; } }

        private void ResetTimer()
        {
            lastPreview = lastStreamFrame = -10000;
            timer.Enabled = CanShow;
        }

        // A quick sequence of starts and stops is serialized against the asynchronous browser protocol.
        private async void UpdateStream()
        {
            if (switching || captureOnly || disposed) return;
            switching = true;
            try
            {
                while (!disposed && recording != (enabled && ready))
                {
                    bool start = enabled && ready;
                    await core.CallDevToolsProtocolMethodAsync(start ? "Page.startScreencast" : "Page.stopScreencast",
                        start ? "{\"format\":\"jpeg\",\"quality\":86,\"maxWidth\":1920,\"maxHeight\":1080,\"everyNthFrame\":1}" : "{}");
                    recording = start;
                }
            }
            catch { captureOnly = true; }
            finally { switching = false; }
        }

        private async void OnFrame(object sender, CoreWebView2DevToolsProtocolEventReceivedEventArgs e)
        {
            if (disposed) return;
            int stamp = version;
            long index = ++serial;
            bool show = CanShow;
            string json = e.ParameterObjectAsJson;
            int session = -1;
            Bitmap frame = null;
            try
            {
                await Task.Run(delegate {
                    var parser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
                    var payload = parser.Deserialize<Dictionary<string, object>>(json);
                    session = Convert.ToInt32(payload["sessionId"], CultureInfo.InvariantCulture);
                    if (show)
                    {
                        using (var stream = new MemoryStream(Convert.FromBase64String((string)payload["data"]), false))
                            frame = Decode(stream);
                    }
                });
                if (frame != null && CanShow && stamp == version && index > displayed)
                {
                    displayed = index;
                    lastStreamFrame = clock.ElapsedMilliseconds;
                    consume(frame);
                    frame = null;
                }
            }
            catch { /* CapturePreview is also enabled when the protocol feed stalls. */ }
            finally
            {
                if (frame != null) frame.Dispose();
            }
            if (disposed || session < 0) return;
            try
            {
                await core.CallDevToolsProtocolMethodAsync("Page.screencastFrameAck",
                    "{\"sessionId\":" + session.ToString(CultureInfo.InvariantCulture) + "}");
            }
            catch { /* The native session may already have closed. */ }
        }

        private async void CaptureIfNeeded(object sender, EventArgs e)
        {
            long now = clock.ElapsedMilliseconds;
            if (!CanShow || capturing || now - lastStreamFrame < 650) return;
            if (!captureOnly && lastStreamFrame >= 0 && now - lastPreview < 650) return;
            capturing = true;
            lastPreview = now;
            int stamp = version;
            long index = ++serial;
            try
            {
                using (var stream = new MemoryStream())
                {
                    await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, stream);
                    if (!CanShow || stamp != version || index <= displayed) return;
                    stream.Position = 0;
                    Bitmap frame = await Task.Run(delegate { return Decode(stream); });
                    if (CanShow && stamp == version && index > displayed)
                    {
                        displayed = index;
                        failureCount = 0;
                        consume(frame);
                    }
                    else frame.Dispose();
                }
            }
            catch
            {
                if (CanShow && stamp == version && ++failureCount == 12)
                    report("观众屏暂未收到网页画面，可以刷新网页或返回幻灯片后重试。");
            }
            finally { capturing = false; }
        }

        private static Bitmap Decode(Stream stream)
        {
            using (var image = Image.FromStream(stream, true, false)) return new Bitmap(image);
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            ++version;
            timer.Dispose();
            if (receiver != null)
            {
                try { receiver.DevToolsProtocolEventReceived -= OnFrame; }
                catch (InvalidOperationException) { }
                catch (System.Runtime.InteropServices.COMException) { }
            }
        }
    }
}

