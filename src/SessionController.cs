using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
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
        private WebCue openCue;
        private HostWindows windows;
        private HostWindows.SourceEditor editor;
        private List<CueArea> pageLinks;
        private int page, misses, generation;
        private long nextWindowCheck;
        private bool busy, disposed;

        internal SessionController()
        {
            links = new SpeakerLinks(Enter);
            timer.Interval = 90;
            timer.Tick += delegate { Poll(); };
        }

        public void Start(object host, IntPtr commandWindow)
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
                if (stage != null)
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
                        stage = WebStage.Open(cue.Url, windows.Audience, windows.Presenter,
                            windows.Bounds, delegate { Closed(ticket); }, editor == null ? IntPtr.Zero : editor.Handle);
                        timer.Interval = 240;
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
            if (busy || disposed || stage != null || playback == null) return;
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
            generation++; openCue = null; stage = null;
            timer.Interval = 90; page = 0;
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
            var old = stage; stage = null;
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
