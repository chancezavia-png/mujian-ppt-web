using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace StageLink
{
    internal sealed class SessionController : IDisposable
    {
        private readonly Timer timer = new Timer();
        private readonly SpeakerLinks links;
        private object application;
        private Playback playback;
        private WebStage stage;
        private NativeBrowserStage personal;
        private System.Threading.CancellationTokenSource choosing;
        private WebCue openCue;
        private HostWindows windows;
        private HostWindows.SourceEditor editor;
        private List<CueArea> pageLinks;
        private int page, misses, generation;
        private long nextWindowCheck;
        private bool busy, disposed, preferPersonal;

        internal SessionController()
        {
            links = new SpeakerLinks(Enter);
            timer.Interval = 90;
            timer.Tick += delegate { Poll(); };
        }

        public void Start(object host, IntPtr commandWindow, bool usePersonal)
        {
            if (disposed || busy) return;
            busy = true;
            try
            {
                if (playback != null)
                {
                    int number; WebCue cue;
                    if (playback.TryCurrent(out number, out cue)) return;
                    Finish();
                }
                application = host;
                preferPersonal = usePersonal;
                editor = HostWindows.CaptureWpsEditor(host, commandWindow);
                using (var progress = new PreparationFeedback(HostWindows.OfficeWindow(host)))
                    playback = Playback.Start(host, progress.Report);
                page = 0; misses = 0; nextWindowCheck = 0;
                timer.Start();
            }
            catch (Exception ex) { Finish(); Notify(host, ex.GetBaseException().Message); }
            finally { busy = false; }
            Poll();
        }

        internal void ClearSignIn(IntPtr owner)
        {
            if (disposed) return;
            if (stage != null)
            {
                MessageBox.Show(new WindowHandle(owner), "请先返回幻灯片，再清除内置网页的登录信息。", "幕间", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            BrowserSignInData.PromptAndClear(owner);
        }

        private void Poll()
        {
            if (busy || playback == null || disposed) return;
            busy = true;
            try
            {
                int index; WebCue cue;
                if (!playback.TryCurrent(out index, out cue))
                {
                    if (++misses >= 5 && ShowEnded()) Finish();
                    return;
                }
                misses = 0;
                if (openCue != null)
                {
                    if (cue == null || cue.MarkerPage != openCue.MarkerPage) DropStage();
                    else return;
                }
                if (cue != null)
                {
                    links.Clear();
                    windows = HostWindows.Find(playback.Show, application);
                    if (windows.Audience == IntPtr.Zero || windows.Bounds.Width < 30)
                    {
                        playback.Return(cue);
                        Notify(application, "找不到这场放映的窗口。请在宿主的“幻灯片放映”设置中选择窗口或全屏放映后重试。");
                        return;
                    }
                    int ticket = ++generation;
                    openCue = cue;
                    try
                    {
                        timer.Interval = 240;
                        if (preferPersonal) OpenPersonal(cue.Url, ticket);
                        else
                        {
                            WebStage opened = null;
                            opened = WebStage.Open(cue.Url, windows.Audience, windows.Presenter, windows.Bounds,
                                delegate { if (opened != null && stage == opened) Closed(ticket); },
                                editor == null ? IntPtr.Zero : editor.Handle,
                                delegate(string target) { OpenPersonal(target, ticket); });
                            stage = opened;
                        }
                    }
                    catch (Exception ex)
                    {
                        generation++; openCue = null;
                        playback.Return(cue);
                        Notify(application, ex.GetBaseException().Message);
                    }
                    return;
                }
                if (page != index)
                {
                    page = index; nextWindowCheck = 0;
                    pageLinks = playback.Areas(index);
                    if (pageLinks == null || pageLinks.Count == 0) links.Clear();
                }
                if (pageLinks != null && pageLinks.Count != 0 && DateTime.UtcNow.Ticks >= nextWindowCheck)
                {
                    nextWindowCheck = DateTime.UtcNow.AddSeconds(1.2).Ticks;
                    windows = HostWindows.Find(playback.Show, application);
                    IntPtr source = editor == null ? IntPtr.Zero : editor.Handle;
                    links.Refresh(index, pageLinks, playback.AspectRatio, windows,
                        source != IntPtr.Zero ? source : HostWindows.OfficeWindow(application));
                }
            }
            catch (COMException ex)
            {
                // Busy dialogs and transition frames can temporarily reject an automation call.
                if (ex.ErrorCode != unchecked((int)0x80010001) && ex.ErrorCode != unchecked((int)0x8001010A) && ++misses >= 5)
                    Finish();
            }
            catch (Exception ex)
            {
                var host = application;
                Finish();
                Notify(host, ex.GetBaseException().Message);
            }
            finally { busy = false; }
        }

        private async void OpenPersonal(string target, int ticket, bool switching = false)
        {
            if (disposed || generation != ticket || choosing != null || switching != (personal != null)) return;
            var selection = new System.Threading.CancellationTokenSource();
            choosing = selection;
            NativeBrowserStage view = personal;
            try
            {
                // Let the slide poll or toolbar callback return before entering a dialog's message loop.
                await Task.Yield();
                if (selection.IsCancellationRequested || generation != ticket) return;
                if (!switching)
                {
                    view = NativeBrowserStage.Open(windows.Audience, windows.Presenter, windows.Bounds,
                        delegate {
                            if (view == null || personal != view || generation != ticket) return;
                            personal = null;
                            if (choosing != null) choosing.Cancel();
                            if (stage == null) Closed(ticket);
                            else stage.ActivatePresenter();
                        }, editor == null ? IntPtr.Zero : editor.Handle);
                    personal = view;
                    view.SwitchRequested += delegate { OpenPersonal(target, ticket, true); };
                }
                IntPtr browser = await PersonalBrowserLauncher.ChooseAndOpenAsync(
                    view.DialogOwner, target, view.OperatorArea, selection.Token, switching);
                if (generation != ticket || selection.IsCancellationRequested || view.IsDisposed) return;
                if (browser == IntPtr.Zero)
                {
                    if (!switching) view.Dispose();
                    return;
                }
                view.Attach(browser);
                var embedded = stage;
                stage = null;
                if (embedded != null) embedded.Dispose();
            }
            catch (Exception ex)
            {
                if (generation == ticket && !selection.IsCancellationRequested)
                {
                    if (!switching)
                    {
                        if (view != null) view.Dispose();
                        else if (stage == null) Closed(ticket);
                    }
                    if (!(ex is OperationCanceledException) && !disposed && application != null)
                        Notify(application, "无法展示所选浏览器。" + Environment.NewLine + ex.GetBaseException().Message);
                }
            }
            finally
            {
                if (choosing == selection) choosing = null;
                selection.Dispose();
            }
        }
        private bool ShowEnded()
        {
            try {
                if ((int)((dynamic)application).SlideShowWindows.Count == 0) return true;
                // A modal site dialog or transition can temporarily make View.Slide unavailable.
                return windows != null && windows.Audience != IntPtr.Zero && !HostWindows.IsWindow(windows.Audience);
            }
            catch (COMException e) {
                return e.ErrorCode != unchecked((int)0x80010001) && e.ErrorCode != unchecked((int)0x8001010A);
            }
        }
        private void Enter(WebCue cue)
        {
            if (busy || disposed || openCue != null || playback == null) return;
            try
            {
                int number; WebCue marker;
                if (!playback.TryCurrent(out number, out marker) || number != cue.ReturnPage) return;
                playback.Enter(cue);
                Poll();
            }
            catch (Exception ex) { Notify(application, ex.GetBaseException().Message); }
        }
        private void Closed(int ticket)
        {
            if (ticket != generation || playback == null || disposed) return;
            var cue = openCue;
            DropStage();
            try
            {
                int number; WebCue current;
                if (cue != null && playback.TryCurrent(out number, out current) && current != null && current.MarkerPage == cue.MarkerPage)
                    playback.Return(cue);
            }
            catch (Exception ex) { Notify(application, ex.GetBaseException().Message); }
        }
        private void DropStage()
        {
            generation++;
            openCue = null;
            var selection = choosing; choosing = null;
            if (selection != null) selection.Cancel();
            var browser = personal; personal = null;
            var old = stage; stage = null;
            if (browser != null) browser.Dispose();
            if (old != null) old.Dispose();
            timer.Interval = 90; page = 0;
        }
        private void Finish()
        {
            timer.Stop();
            links.Clear();
            DropStage();
            var old = playback; playback = null;
            if (old != null) old.Dispose();
            pageLinks = null; windows = null; editor = null; application = null;
        }
        private static void Notify(object host, string message)
        {
            MessageBox.Show(new WindowHandle(HostWindows.OfficeWindow(host)), message, "幕间 · 网页放映",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            Finish();
            links.Dispose();
            timer.Dispose();
        }
    }
}
