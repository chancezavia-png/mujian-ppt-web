using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace StageLink
{
    // Normal decks prepare quickly. Show private progress only once there is a noticeable wait.
    internal sealed class PreparationFeedback : IDisposable
    {
        private readonly Stopwatch elapsed = Stopwatch.StartNew();
        private readonly IntPtr owner;
        private Form box;
        private ProgressBar bar;
        private Label text;
        private long lastUpdate;
        internal PreparationFeedback(IntPtr owner) { this.owner = owner; }
        internal void Report(int done, int total)
        {
            long now = elapsed.ElapsedMilliseconds;
            if (now < 700 || (done < total && now - lastUpdate < 100)) return;
            lastUpdate = now;
            if (box == null)
            {
                box = new Form { Text = "幕间 · 准备放映", FormBorderStyle = FormBorderStyle.FixedDialog,
                    ControlBox = false, ShowInTaskbar = false, ClientSize = new Size(372,80),
                    StartPosition = FormStartPosition.CenterParent, Padding = new Padding(16), BackColor = Color.White };
                text = new Label { Dock = DockStyle.Top, Height = 26, AutoEllipsis = true };
                bar = new ProgressBar { Dock = DockStyle.Bottom, Height = 13 };
                box.Controls.Add(bar); box.Controls.Add(text);
                if (owner != IntPtr.Zero) box.Show(new WindowHandle(owner)); else box.Show();
            }
            text.Text = "正在准备放映副本和网页链接";
            bar.Maximum = Math.Max(1, total); bar.Value = Math.Max(0, Math.Min(done,bar.Maximum));
            box.Refresh();
        }
        public void Dispose() { if (box != null) { box.Dispose(); box = null; } }
    }
}
