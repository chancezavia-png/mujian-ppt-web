using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Automation;
using System.Windows.Forms;

namespace StageLink
{
    // Some presenter views expose the real current-slide preview through UI Automation.
    // Only its link rectangles receive mouse input; the host owns the rest of the view.
    internal sealed class SpeakerLinks : IDisposable
    {
        private readonly Action<WebCue> enter;
        private Form overlay, palette;
        private IntPtr owner;
        private int page, generation;
        private long lastRead;
        private bool busy;

        internal SpeakerLinks(Action<WebCue> enter) { this.enter = enter; }

        internal void Refresh(int number, List<CueArea> links, double ratio, HostWindows host, IntPtr editor)
        {
            if (links == null || links.Count == 0 || host.Audience == IntPtr.Zero) { Clear(); return; }
            var speaker = host.Presenter;
            var audienceScreen = Screen.FromHandle(host.Audience);
            var editorScreen = HostWindows.IsWindow(editor) ? Screen.FromHandle(editor) : null;
            var controlScreen = speaker == IntPtr.Zero
                ? (editorScreen != null && editorScreen.DeviceName != audienceScreen.DeviceName ? editorScreen : null)
                    ?? Screen.AllScreens.FirstOrDefault(s => s.DeviceName != audienceScreen.DeviceName && s.Primary)
                    ?? Screen.AllScreens.FirstOrDefault(s => s.DeviceName != audienceScreen.DeviceName)
                : Screen.FromHandle(speaker);
            if (controlScreen == null || (controlScreen.DeviceName == audienceScreen.DeviceName && speaker == IntPtr.Zero))
            { Clear(); return; }
            if (number != page || owner != speaker)
            {
                Clear(); page = number; owner = speaker;
                // When a host doesn't expose a recognizable preview, offer exactly this slide's
                // links privately, on the operator monitor. Don't guess native slide coordinates.
                if (controlScreen.DeviceName != audienceScreen.DeviceName)
                {
                    Rectangle work = HostWindows.DisplayArea(controlScreen, true);
                    if (!work.IsEmpty) Palette(number, links, work, speaker != IntPtr.Zero ? speaker : editor);
                }
            }
            if (speaker == IntPtr.Zero || busy || DateTime.UtcNow.Ticks < lastRead) return;
            lastRead = DateTime.UtcNow.AddSeconds(1.2).Ticks;
            Probe(speaker, links, ratio, generation);
        }

        private async void Probe(IntPtr presenter, List<CueArea> links, double ratio, int token)
        {
            busy = true;
            try
            {
                // UI Automation returns physical screen bounds. Measure the host on our DPI-aware UI thread.
                var clientBounds = HostWindows.ClientBounds(presenter);
                var bounds = await Task.Run(() => PreviewBounds(presenter, clientBounds));
                if (token != generation || owner != presenter) return;
                if (bounds.IsEmpty)
                {
                    if (overlay != null) { overlay.Dispose(); overlay = null; }
                    if (palette != null && !palette.Visible) palette.Show();
                    return;
                }
                var frame = HostWindows.Fit(bounds, ratio);
                if (overlay != null && overlay.Bounds == frame) return;
                if (overlay != null) { overlay.Dispose(); overlay = null; }
                var zones = links.Where(l => l.Bounds.Width > 0 && l.Bounds.Height > 0).ToList();
                if (zones.Count == 0) return;
                var surface = new NoActivateForm { FormBorderStyle = FormBorderStyle.None, Opacity = 0.012,
                    Bounds = frame, BackColor = Color.Black, Cursor = Cursors.Hand };
                var region = new Region(); region.MakeEmpty();
                foreach (var zone in zones)
                    region.Union(new RectangleF(zone.Bounds.X * frame.Width, zone.Bounds.Y * frame.Height,
                        zone.Bounds.Width * frame.Width, zone.Bounds.Height * frame.Height));
                surface.Region = region;
                surface.MouseUp += delegate(object sender, MouseEventArgs e) {
                    if (e.Button != MouseButtons.Left || token != generation) return;
                    var hit = zones.Where(z => z.Bounds.Contains((float)e.X/frame.Width,(float)e.Y/frame.Height))
                        .OrderBy(z => z.Bounds.Width*z.Bounds.Height).FirstOrDefault();
                    if (hit != null) enter(hit.Cue);
                };
                overlay = surface; surface.Show(new WindowHandle(presenter));
                if (palette != null && zones.Count == links.Count) palette.Hide();
            }
            catch (Exception) { /* The host may tear down its accessibility tree while switching screens. */ }
            finally { busy = false; }
        }

        private static Rectangle PreviewBounds(IntPtr presenter, Rectangle clientBounds)
        {
            var root = AutomationElement.FromHandle(presenter);
            var names = new[] { "当前幻灯片", "当前幻灯片视图", "目前投影片", "目前的投影片", "Current slide", "Current Slide View" };
            var match = new OrCondition(names.Select(n => (Condition)new PropertyCondition(
                AutomationElement.NameProperty, n, PropertyConditionFlags.IgnoreCase)).ToArray());
            var candidates = root.FindAll(TreeScope.Descendants, match);
            foreach (AutomationElement item in candidates)
            {
                var rect = item.Current.BoundingRectangle;
                if (rect.IsEmpty || rect.Width < 180 || rect.Height < 100 || item.Current.IsOffscreen) continue;
                var bounds = Rectangle.Round(new RectangleF((float)rect.X,(float)rect.Y,(float)rect.Width,(float)rect.Height));
                if (clientBounds.Contains(bounds)) return bounds;
            }
            return Rectangle.Empty;
        }

        private void Palette(int number, List<CueArea> links, Rectangle work, IntPtr hwnd)
        {
            var box = new NoActivateForm { Text = "幕间 · 第 " + number + " 页网页", FormBorderStyle = FormBorderStyle.FixedToolWindow,
                ControlBox = false, TopMost = true, BackColor = Color.White, Font = SystemFonts.MessageBoxFont,
                ClientSize = new Size(Math.Min(290, work.Width), 38), StartPosition = FormStartPosition.Manual };
            var button = new Button { Dock = DockStyle.Fill, FlatStyle = FlatStyle.Flat, UseMnemonic = false,
                ForeColor = Color.FromArgb(26,78,64), BackColor = Color.White,
                Text = links.Count == 1 ? links[0].Cue.Label : "本页网页（" + links.Count + "）  ▾" };
            button.FlatAppearance.BorderSize = 0;
            var menu = new ContextMenuStrip();
            foreach (var link in links) {
                var cue = link.Cue;
                var item = menu.Items.Add(String.IsNullOrWhiteSpace(cue.Label) ? cue.Url : cue.Label);
                item.Click += delegate { enter(cue); };
            }
            button.Click += delegate {
                if (links.Count == 1) enter(links[0].Cue);
                else menu.Show(button, new Point(0,button.Height));
            };
            box.Disposed += delegate { menu.Dispose(); };
            box.Controls.Add(button);
            box.Location = new Point(work.Right - box.Width - 12, work.Top + 14);
            palette = box;
            if (hwnd != IntPtr.Zero) box.Show(new WindowHandle(hwnd)); else box.Show();
        }
        internal void Clear()
        {
            if (page == 0 && owner == IntPtr.Zero && palette == null && overlay == null) return;
            generation++; owner = IntPtr.Zero; page = 0; lastRead = 0;
            if (palette != null) { palette.Dispose(); palette = null; }
            if (overlay != null) { overlay.Dispose(); overlay = null; }
        }
        public void Dispose() { Clear(); }
        private sealed class NoActivateForm : Form
        {
            internal NoActivateForm() { ShowInTaskbar = false; StartPosition = FormStartPosition.Manual; AutoScaleMode = AutoScaleMode.None; }
            protected override bool ShowWithoutActivation { get { return true; } }
        }
    }
}
