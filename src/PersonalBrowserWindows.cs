using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32;

namespace StageLink
{
    internal sealed class PersonalBrowserApp
    {
        internal readonly string Path, Name;
        internal readonly bool IsDefault;

        internal PersonalBrowserApp(string path, string name, bool isDefault)
        {
            Path = path; Name = name; IsDefault = isDefault;
        }

        public override string ToString() { return IsDefault ? Name + "（系统默认）" : Name; }

        internal void Open(Uri address)
        {
            // Desktop browsers forward this launch to their existing profile/session.
            // A single, canonical URI is the only user-supplied argument.
            string exe = System.IO.Path.GetFileName(Path);
            if (!PersonalBrowserWindows.IsSupportedEngine(exe))
            {
                if (address.IsFile)
                    throw new InvalidOperationException("请用已打开的浏览器窗口展示这个本地文件，或选择其他浏览器。");
                // Preserve the registered protocol verb of other default browsers
                // rather than guessing the arguments their executable accepts.
                using (Process.Start(new ProcessStartInfo(address.AbsoluteUri) { UseShellExecute = true })) { }
                return;
            }
            string argument = String.Equals(exe, "firefox.exe", StringComparison.OrdinalIgnoreCase)
                ? "-new-window " : "--new-window ";
            string uri = address.AbsoluteUri.Replace("\"", "%22").Replace("\\", "%5C");
            using (Process.Start(new ProcessStartInfo(Path, argument + "\"" + uri + "\"") {
                UseShellExecute = false
            })) { }
        }
    }

    internal sealed class PersonalBrowserWindow
    {
        internal IntPtr Handle;
        internal int Pid;
        internal string Image, Name, Caption;
        public override string ToString() { return Name + " · " + Caption; }

        internal bool SameWindow(PersonalBrowserWindow other)
        {
            return other != null && Handle == other.Handle && Pid == other.Pid &&
                String.Equals(Image, other.Image, StringComparison.OrdinalIgnoreCase);
        }
    }

    internal static class PersonalBrowserWindows
    {
        // Relative install paths are fallbacks for installations without an App Paths entry.
        private static readonly string[][] Known = {
            new[] { "msedge.exe", "Microsoft Edge", @"Microsoft\Edge\Application\msedge.exe" },
            new[] { "chrome.exe", "Google Chrome", @"Google\Chrome\Application\chrome.exe" },
            new[] { "firefox.exe", "Mozilla Firefox", @"Mozilla Firefox\firefox.exe" },
            new[] { "brave.exe", "Brave", @"BraveSoftware\Brave-Browser\Application\brave.exe" },
            new[] { "vivaldi.exe", "Vivaldi", @"Vivaldi\Application\vivaldi.exe" }
        };

        internal static bool IsSupportedEngine(string filename)
        {
            return Known.Any(row => String.Equals(filename, row[0], StringComparison.OrdinalIgnoreCase));
        }

        internal static List<PersonalBrowserApp> Installed(string defaultPath, IList<PersonalBrowserWindow> windows)
        {
            var result = new List<PersonalBrowserApp>();
            var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Action<string> add = delegate(string candidate) {
                if (String.IsNullOrWhiteSpace(candidate)) return;
                string path = Environment.ExpandEnvironmentVariables(candidate.Trim().Trim('"'));
                if (!System.IO.Path.IsPathRooted(path) || !File.Exists(path) ||
                    !String.Equals(System.IO.Path.GetExtension(path), ".exe", StringComparison.OrdinalIgnoreCase) ||
                    !paths.Add(path)) return;
                bool def = String.Equals(path, defaultPath, StringComparison.OrdinalIgnoreCase);
                var known = Known.FirstOrDefault(row => String.Equals(System.IO.Path.GetFileName(path), row[0], StringComparison.OrdinalIgnoreCase));
                if (known == null && !def) return;
                string name = known == null ? System.IO.Path.GetFileNameWithoutExtension(path) : known[1];
                result.Add(new PersonalBrowserApp(path, name, def));
            };
            add(defaultPath);
            foreach (var win in windows) add(win.Image);
            string[] folders = { Environment.GetEnvironmentVariable("ProgramW6432"),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData) };
            foreach (var row in Known)
            {
                foreach (var hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
                    foreach (var view in Environment.Is64BitOperatingSystem
                        ? new[] { RegistryView.Registry64, RegistryView.Registry32 } : new[] { RegistryView.Registry32 })
                    {
                        try
                        {
                            using (var root = RegistryKey.OpenBaseKey(hive, view))
                            using (var key = root.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\" + row[0]))
                                if (key != null) add(key.GetValue(null) as string);
                        }
                        catch (System.Security.SecurityException) { }
                        catch (UnauthorizedAccessException) { }
                        catch (IOException) { }
                    }
                foreach (string folder in folders.Where(f => !String.IsNullOrEmpty(f)))
                    add(System.IO.Path.Combine(folder, row[2]));
            }
            return result;
        }

        internal static string DefaultExecutable()
        {
            var path = new StringBuilder(32768);
            uint size = (uint)path.Capacity;
            if (AssocQueryString(0x1000, 2, "https", "open", path, ref size) != 0) return null;
            string value = path.ToString().Trim('"');
            // Broker executables are not browser windows. Installed apps and the
            // user's explicit window list remain available on those systems.
            string exe = System.IO.Path.GetFileName(value);
            if (new[] { "rundll32.exe", "explorer.exe", "ApplicationFrameHost.exe",
                "LaunchWinApp.exe", "OpenWith.exe" }.Contains(exe, StringComparer.OrdinalIgnoreCase)) return null;
            return File.Exists(value) ? value : null;
        }

        internal static List<PersonalBrowserWindow> List(string defaultPath)
        {
            var result = new List<PersonalBrowserWindow>();
            var images = new Dictionary<int, string>();
            bool customDefault = !String.IsNullOrEmpty(defaultPath) && !IsSupportedEngine(System.IO.Path.GetFileName(defaultPath));
            EnumWindows(delegate(IntPtr h, IntPtr unused) {
                if (!IsWindowVisible(h) || GetWindow(h, 4) != IntPtr.Zero ||
                    (GetWindowLong(h, -20) & 0x80) != 0) return true; // Owned popups and tool windows.
                int cloaked;
                if (DwmGetWindowAttribute(h, 14, out cloaked, 4) == 0 && cloaked != 0) return true;
                var cls = new StringBuilder(128);
                GetClassName(h, cls, cls.Capacity);
                string windowClass = cls.ToString();
                bool chromium = windowClass == "Chrome_WidgetWin_1", firefox = windowClass == "MozillaWindowClass";
                if (!chromium && !firefox && !customDefault) return true;
                int pid;
                if (GetWindowThreadProcessId(h, out pid) == 0) return true;
                string image;
                if (!images.TryGetValue(pid, out image)) images[pid] = image = ProcessImage(pid);
                if (String.IsNullOrEmpty(image)) return true;
                string exe = System.IO.Path.GetFileName(image);
                var known = Known.FirstOrDefault(row => String.Equals(row[0], exe, StringComparison.OrdinalIgnoreCase));
                if (known == null)
                {
                    if (!String.Equals(image, defaultPath, StringComparison.OrdinalIgnoreCase) ||
                        (GetWindowLong(h, -16) & 0x00C00000) == 0) return true;
                }
                else if (known[0] == "firefox.exe" ? !firefox : !chromium) return true;
                var title = new StringBuilder(1024);
                if (GetWindowText(h, title, title.Capacity) == 0) return true;
                result.Add(new PersonalBrowserWindow {
                    Handle = h, Pid = pid, Image = image, Name = known == null ? System.IO.Path.GetFileNameWithoutExtension(image) : known[1],
                    Caption = title.ToString()
                });
                return true;
            }, IntPtr.Zero);
            return result;
        }

        private static string ProcessImage(int pid)
        {
            // PROCESS_QUERY_LIMITED_INFORMATION also works from 32-bit PowerPoint
            // when the user's browser is 64-bit.
            IntPtr process = OpenProcess(0x1000, false, pid);
            if (process == IntPtr.Zero) return null;
            try
            {
                var path = new StringBuilder(1024);
                int length = path.Capacity;
                return QueryFullProcessImageName(process, 0, path, ref length) ? path.ToString() : null;
            }
            finally { CloseHandle(process); }
        }

        private delegate bool EnumProc(IntPtr h, IntPtr data);
        [DllImport("user32.dll")] private static extern bool EnumWindows(EnumProc proc, IntPtr data);
        [DllImport("user32.dll")] private static extern bool IsWindowVisible(IntPtr h);
        [DllImport("user32.dll")] private static extern IntPtr GetWindow(IntPtr h, uint command);
        [DllImport("user32.dll")] private static extern int GetWindowLong(IntPtr h, int index);
        [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr h, out int pid);
        [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetWindowText(IntPtr h, StringBuilder s, int size);
        [DllImport("user32.dll", CharSet=CharSet.Unicode)] private static extern int GetClassName(IntPtr h, StringBuilder s, int size);
        [DllImport("dwmapi.dll")] private static extern int DwmGetWindowAttribute(IntPtr h, int attr, out int value, int size);
        [DllImport("kernel32.dll")] private static extern IntPtr OpenProcess(uint access, bool inherit, int pid);
        [DllImport("kernel32.dll", CharSet=CharSet.Unicode)] private static extern bool QueryFullProcessImageName(IntPtr process, int flags, StringBuilder path, ref int size);
        [DllImport("kernel32.dll")] private static extern bool CloseHandle(IntPtr handle);
        [DllImport("shlwapi.dll", CharSet=CharSet.Unicode)] private static extern int AssocQueryString(uint flags, int value,
            string association, string extra, StringBuilder result, ref uint size);
    }
}
