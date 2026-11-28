using System;
using System.Collections.Generic;
using System.Threading;
using System.Windows.Forms;

namespace StageLink
{
    // A WPS automation callback can arrive on an RPC thread with no UI message loop.
    // All session timers and WebView2 controllers live on this single, pumped STA.
    internal sealed class PresentationThread : IDisposable
    {
        private readonly object gate = new object();
        private Thread thread;
        private Control dispatcher;
        private ApplicationContext context;
        private SessionController session;
        private readonly Queue<Action<SessionController>> waiting = new Queue<Action<SessionController>>();
        private bool disposed;

        internal void Start(object host, bool usePersonal)
        {
            IntPtr commandWindow = HostWindows.GetForegroundWindow();
            Post(delegate(SessionController c) { c.Start(host, commandWindow, usePersonal); });
        }

        internal void ClearSignIn(object host)
        {
            IntPtr owner = HostWindows.GetForegroundWindow();
            Post(delegate(SessionController c) {
                c.ClearSignIn(HostWindows.IsWindow(owner) ? owner : HostWindows.OfficeWindow(host));
            });
        }

        private void Post(Action<SessionController> command)
        {
            lock (gate)
            {
                if (disposed) return;
                if (dispatcher != null)
                {
                    dispatcher.BeginInvoke((Action)delegate { if (!disposed) command(session); });
                    return;
                }
                waiting.Enqueue(command);
                if (thread != null) return;
                thread = new Thread(Run) { IsBackground = true, Name = "幕间 · 网页放映" };
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
            }
        }

        private void Run()
        {
            // This thread owns all plugin windows and exits with the message loop.
            HostWindows.UsePerMonitorDpiForCurrentThread();
            using (var dispatch = new Control())
            using (var loop = new ApplicationContext())
            using (var controller = new SessionController())
            {
                // COM marshals host calls to its owning apartment; the ribbon callback returns immediately.
                IntPtr handle = dispatch.Handle;
                lock (gate)
                {
                    if (disposed) return;
                    dispatcher = dispatch; context = loop; session = controller;
                    while (waiting.Count > 0)
                    {
                        var command = waiting.Dequeue();
                        dispatch.BeginInvoke((Action)delegate { if (!disposed) command(controller); });
                    }
                }
                try { Application.Run(loop); }
                finally
                {
                    lock (gate) { dispatcher = null; context = null; session = null; thread = null; }
                }
            }
        }

        public void Dispose()
        {
            lock (gate)
            {
                if (disposed) return;
                disposed = true;
                waiting.Clear();
                if (dispatcher == null) return;
                var loop = context;
                // Waiting on this thread from an Office callback can deadlock an in-flight COM call.
                try { dispatcher.BeginInvoke((Action)delegate { loop.ExitThread(); }); }
                catch (InvalidOperationException) { }
            }
        }
    }
}
