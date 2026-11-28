using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Xml;
using Microsoft.CSharp.RuntimeBinder;

namespace StageLink
{
    public sealed class WebCue
    {
        public string Url { get; internal set; }
        public string Label { get; internal set; }
        public int ReturnPage { get; internal set; }
        public int MarkerPage { get; internal set; }
        internal int MarkerId;
    }

    public sealed class CueArea
    {
        public RectangleF Bounds { get; internal set; }
        public WebCue Cue { get; internal set; }
    }

    public sealed class Playback : IDisposable
    {
        private static readonly object Gate = new object();
        private static Playback owner;
        private readonly Dictionary<int, WebCue> markers = new Dictionary<int, WebCue>();
        private readonly Dictionary<int, List<CueArea>> areas = new Dictionary<int, List<CueArea>>();
        private readonly Dictionary<int, int> customPositions = new Dictionary<int, int>();
        private List<int> namedOrder;
        private int lastSourcePage, lastShowPosition;
        private dynamic document;
        private string tempDirectory;
        private bool disposed;

        public object Show { get; private set; }
        public double AspectRatio { get; private set; }
        private Playback() { }

        public static Playback Start(object application)
        {
            return Start(application, null);
        }

        public static Playback Start(object application, Action<int, int> progress)
        {
            if (application == null) throw new ArgumentNullException("application");
            var next = new Playback();
            lock (Gate)
            {
                if (owner != null) throw new InvalidOperationException("已有幕间放映正在运行。请先结束当前放映。");
                owner = next;
            }
            try
            {
                next.Prepare(application, progress);
                return next;
            }
            catch
            {
                next.Dispose();
                throw;
            }
        }

        private void Prepare(dynamic app, Action<int, int> progress)
        {
            if ((int)app.Presentations.Count == 0) throw new InvalidOperationException("请先打开演示文稿。");
            if ((int)app.SlideShowWindows.Count > 0)
                throw new InvalidOperationException("请先结束当前放映，再从需要演示的文稿中启动幕间。");
            dynamic original = app.ActivePresentation;
            int count = (int)original.Slides.Count;
            if (count == 0) throw new InvalidOperationException("演示文稿中没有幻灯片。");
            float width = (float)original.PageSetup.SlideWidth;
            float height = (float)original.PageSetup.SlideHeight;
            AspectRatio = (double)width / height;
            string originalPath = (string)original.FullName;
            string extension = Path.GetExtension((string)original.Name).ToLowerInvariant();
            if (String.IsNullOrEmpty(extension))
                extension = Optional<bool>(() => Convert.ToBoolean(original.HasVBProject), false) ? ".pptm" : ".pptx";
            if ((extension == ".ppt" || extension == ".pps" || extension == ".pot") && !CanDisableMacros(app))
            {
                if (!Optional<bool>(() => !Convert.ToBoolean(original.HasVBProject), false))
                    throw new InvalidOperationException("此版本无法确认旧格式文稿可安全禁用宏。请先另存为无宏 .pptx。");
                // Some WPS builds report AutomationSecurity=Low even after setting
                // ForceDisable. Convert only the private copy, then inspect its package.
                extension = ".pptx";
            }
            int format = FileFormat(extension);
            string id = Guid.NewGuid().ToString("N");
            tempDirectory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "StageLink", id)).FullName;
            string filename = Path.Combine(tempDirectory, "StageLink-" + id + extension);
            // Resolve hyperlinks against the original location. SaveCopyAs can
            // rewrite relative links so that their representation changes on disk.
            var source = new Dictionary<int, List<LinkInfo>>();
            if (progress != null) progress(0, count * 2);
            for (int i = 1; i <= count; i++)
            {
                var pageLinks = InspectLinks(original.Slides[i], originalPath, i, width, height);
                if (pageLinks.Count > 0) source.Add(i, pageLinks);
                if (progress != null) progress(i, count * 2);
            }
            original.SaveCopyAs(filename, format);
            if ((int)original.SlideShowSettings.RangeType == 3 && source.Count > 0)
            {
                string name = Optional<string>(() => (string)original.SlideShowSettings.SlideShowName, "");
                namedOrder = ReadNamedOrder(filename, name);
            }
            dynamic copy = OpenPrivate(app, filename);
            if (!String.Equals(Path.GetFullPath((string)copy.FullName), filename, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("演示软件未打开指定的临时副本，请关闭重复文稿后再试。");
            document = copy; // only this verified, GUID-named document may be closed
            for (int i = 1; i <= count; i++)
            {
                List<LinkInfo> links;
                if (source.TryGetValue(i, out links)) RouteLinks(i, links, width, height);
                if (progress != null) progress(count + i, count * 2);
            }
            CopyShowSettings(original.SlideShowSettings, document.SlideShowSettings, count);
            // PowerPoint can auto-close a windowless presentation directly from
            // Presenter View's End Show action, before our timer reaches Dispose.
            // The routed copy exists only for playback; no source edits are involved.
            document.Saved = -1;
            Show = (object)document.SlideShowSettings.Run();
            if (Show == null)
                throw new InvalidOperationException("演示软件未能打开原生放映窗口。");
            MarkPrivateCopyClean();
        }

        private static int FileFormat(string extension)
        {
            switch (extension)
            {
                case ".ppt": return 1;
                case ".pps": return 7;
                case ".pot": return 5;
                case ".pptx": return 24;
                case ".pptm": return 25;
                case ".potx": return 26;
                case ".potm": return 27;
                case ".ppsx": return 28;
                case ".ppsm": return 29;
                default: throw new InvalidOperationException("请先将文稿另存为 PowerPoint 演示格式（.pptx 或 .ppt）。");
            }
        }

        private static dynamic OpenPrivate(dynamic app, string filename)
        {
            int previous = Optional<int>(() => (int)app.AutomationSecurity, -1);
            try
            {
                bool disabled = previous >= 0 && Optional<bool>(() => {
                    app.AutomationSecurity = 3;
                    return (int)app.AutomationSecurity == 3;
                }, false);
                if (!disabled && !IsMacroFreePackage(filename))
                    throw new InvalidOperationException("此版本的演示软件不支持强制禁用宏。请另存为无宏的 .pptx 后重试。");
                return app.Presentations.Open(filename, 0, 0, 0);
            }
            finally
            {
                if (previous >= 0) Optional<bool>(() => { app.AutomationSecurity = previous; return true; }, false);
            }
        }

        private static bool CanDisableMacros(dynamic app)
        {
            int previous = Optional<int>(() => (int)app.AutomationSecurity, -1);
            if (previous < 0) return false;
            try
            {
                return Optional<bool>(() => { app.AutomationSecurity = 3; return (int)app.AutomationSecurity == 3; }, false);
            }
            finally { Optional<bool>(() => { app.AutomationSecurity = previous; return true; }, false); }
        }

        private static bool IsMacroFreePackage(string file)
        {
            string ext = Path.GetExtension(file).ToLowerInvariant();
            if (ext != ".pptx" && ext != ".ppsx" && ext != ".potx") return false;
            try
            {
                using (var input = File.OpenRead(file))
                using (var zip = new ZipArchive(input, ZipArchiveMode.Read))
                {
                    var manifest = zip.GetEntry("[Content_Types].xml");
                    if (manifest == null || manifest.Length > 4 * 1024 * 1024) return false;
                    using (var reader = new StreamReader(manifest.Open()))
                    {
                        string types = reader.ReadToEnd();
                        if (types.IndexOf("presentationml.", StringComparison.OrdinalIgnoreCase) < 0 ||
                            types.IndexOf("macroEnabled", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            types.IndexOf("vbaProject", StringComparison.OrdinalIgnoreCase) >= 0) return false;
                    }
                    foreach (var e in zip.Entries)
                        if (e.Name.IndexOf("vbaProject", StringComparison.OrdinalIgnoreCase) >= 0) return false;
                    return true;
                }
            }
            catch (InvalidDataException) { return false; }
        }

        private static List<int> ReadNamedOrder(string filename, string name)
        {
            if (String.IsNullOrEmpty(name)) return null;
            try
            {
                using (var input = File.OpenRead(filename))
                using (var zip = new ZipArchive(input, ZipArchiveMode.Read))
                {
                    var part = zip.GetEntry("ppt/presentation.xml");
                    if (part == null || part.Length > 16 * 1024 * 1024) return null;
                    var xml = new XmlDocument { XmlResolver = null };
                    using (var stream = part.Open())
                    using (var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit }))
                        xml.Load(reader);
                    var root = xml.DocumentElement;
                    var ns = new XmlNamespaceManager(xml.NameTable);
                    ns.AddNamespace("p", root.NamespaceURI);
                    var ids = new Dictionary<string, int>();
                    foreach (XmlElement e in root.SelectNodes("p:sldIdLst/p:sldId", ns))
                    {
                        int id;
                        if (Int32.TryParse(e.GetAttribute("id"), out id))
                            ids[RelationshipId(e)] = id;
                    }
                    foreach (XmlElement show in root.SelectNodes("p:custShowLst/p:custShow", ns))
                    {
                        if (show.GetAttribute("name") != name) continue;
                        var order = new List<int>();
                        foreach (XmlElement entry in show.SelectNodes("p:sldLst/p:sld", ns))
                        {
                            int id;
                            if (!ids.TryGetValue(RelationshipId(entry), out id)) return null;
                            order.Add(id);
                        }
                        return order.Count == 0 ? null : order;
                    }
                }
            }
            catch (InvalidDataException) { } // binary .ppt uses the native SlideIDs collection
            catch (XmlException) { }
            return null;
        }

        private static string RelationshipId(XmlElement element)
        {
            foreach (XmlAttribute attr in element.Attributes)
                if (attr.LocalName == "id" && attr.NamespaceURI.EndsWith("/relationships", StringComparison.Ordinal))
                    return attr.Value;
            return "";
        }

        private sealed class LinkInfo
        {
            internal int Index;
            internal string Identity;
            internal RectangleF Bounds;
            internal WebCue Cue;
        }

        private static List<LinkInfo> InspectLinks(dynamic slide, string path, int index, float width, float height)
        {
            var result = new List<LinkInfo>();
            dynamic links = slide.Hyperlinks;
            int n = (int)links.Count;
            for (int i = 1; i <= n; i++)
            {
                dynamic link = links[i];
                string address = Optional<string>(() => (string)link.Address, null);
                string sub = Optional<string>(() => (string)link.SubAddress, "");
                string url = ResolveLink(address, sub, path);
                if (url == null) continue;
                var cue = new WebCue { ReturnPage = index, Url = url, Label = url };
                RectangleF bounds;
                string label;
                string identity = Identify(link, width, height, out bounds, out label);
                if (!String.IsNullOrWhiteSpace(label)) cue.Label = label;
                result.Add(new LinkInfo { Index = i, Identity = identity, Bounds = bounds, Cue = cue });
            }
            return result;
        }

        private static string Identify(dynamic link, float width, float height, out RectangleF bounds, out string label)
        {
            label = (Optional<string>(() => (string)link.TextToDisplay, "") ?? "").Replace("\0", "").Trim();
            bounds = RectangleF.Empty;
            dynamic node = Optional<object>(() => (object)link.Parent.Parent, null);
            for (int depth = 0; depth < 3 && node != null; depth++)
            {
                bool text = true;
                RectangleF rect = Optional<RectangleF>(() => new RectangleF((float)node.BoundLeft, (float)node.BoundTop,
                    (float)node.BoundWidth, (float)node.BoundHeight), RectangleF.Empty);
                if (rect.IsEmpty)
                {
                    text = false;
                    rect = Optional<RectangleF>(() => new RectangleF((float)node.Left, (float)node.Top,
                        (float)node.Width, (float)node.Height), RectangleF.Empty);
                }
                if (!rect.IsEmpty)
                {
                    string caption = text ? Optional<string>(() => (string)node.Text, "") :
                        Optional<string>(() => (string)node.TextFrame.TextRange.Text, "");
                    caption = (caption ?? "").Replace("\0", "").Trim();
                    if (caption.Length > 0) label = caption;
                    bounds = RectangleF.Intersect(new RectangleF(0, 0, 1, 1),
                        new RectangleF(rect.X / width, rect.Y / height, rect.Width / width, rect.Height / height));
                    int shape = text ? Optional<int>(() => (int)node.Parent.Parent.Id, -1) :
                        Optional<int>(() => (int)node.Id, -1);
                    int start = text ? Optional<int>(() => (int)node.Start, -1) : 0;
                    int length = text ? Optional<int>(() => (int)node.Length, 0) : 0;
                    int trigger = Optional<int>(() => {
                        dynamic click = node.ActionSettings[1];
                        return (int)click.Action == 7 && (string)click.Hyperlink.Address == (string)link.Address &&
                            (string)click.Hyperlink.SubAddress == (string)link.SubAddress ? 1 : 2;
                    }, 1);
                    return shape + "/" + start + "/" + length + "/" + trigger;
                }
                node = Optional<object>(() => (object)node.Parent, null);
            }
            return "";
        }

        private static object ShapeById(dynamic shapes, int id)
        {
            int count = (int)shapes.Count;
            for (int i = 1; i <= count; i++)
            {
                dynamic shape = shapes[i];
                if ((int)shape.Id == id) return shape;
                if ((int)shape.Type == 6)
                {
                    object child = ShapeById(shape.GroupItems, id);
                    if (child != null) return child;
                }
            }
            return null;
        }

        private static object RestoreMissingLink(dynamic slide, LinkInfo info)
        {
            // WPS can serialize an in-memory shape link as "noaction" when the
            // original has both Address and SubAddress. Rebuild that exact action
            // on the verified private shape/text range, never on the source.
            string[] fields = info.Identity.Split('/');
            if (fields.Length != 4) return null;
            int id = Int32.Parse(fields[0], CultureInfo.InvariantCulture);
            dynamic node = ShapeById(slide.Shapes, id);
            if (node == null) return null;
            int start = Int32.Parse(fields[1], CultureInfo.InvariantCulture);
            if (start > 0)
            {
                int length = Int32.Parse(fields[2], CultureInfo.InvariantCulture);
                node = node.TextFrame.TextRange.Characters(start, length);
            }
            dynamic setting = node.ActionSettings[Int32.Parse(fields[3], CultureInfo.InvariantCulture)];
            setting.Action = 7;
            return setting.Hyperlink;
        }

        private void RouteLinks(int sourceIndex, List<LinkInfo> source, float width, float height)
        {
            dynamic slide = document.Slides[sourceIndex];
            dynamic hyperlinks = slide.Hyperlinks;
            int total = (int)hyperlinks.Count;
            var available = new List<LinkInfo>(source);
            var work = new List<KeyValuePair<object, LinkInfo>>();
            // Retargeting can reorder the live Hyperlinks collection. Hold each
            // private link first; match native shape/text identity across the save.
            for (int i = 1; i <= total; i++)
            {
                dynamic link = hyperlinks[i];
                if (String.IsNullOrWhiteSpace(Optional<string>(() => (string)link.Address, null))) continue;
                RectangleF bounds;
                string label;
                string key = Identify(link, width, height, out bounds, out label);
                int match = available.FindIndex(v => v.Index == i && v.Identity == key);
                if (match < 0 && key.Length > 0) match = available.FindIndex(v => v.Identity == key);
                if (match < 0) continue;
                work.Add(new KeyValuePair<object, LinkInfo>(link, available[match]));
                available.RemoveAt(match);
            }
            foreach (var missing in available)
            {
                object restored = RestoreMissingLink(slide, missing);
                if (restored == null)
                    throw new InvalidOperationException("第 " + sourceIndex + " 页有超链接在副本中无法定位，请检查后重试。");
                work.Add(new KeyValuePair<object, LinkInfo>(restored, missing));
            }
            string background = Path.Combine(tempDirectory, "slide-" + sourceIndex + ".png");
            float scale = 1920f / Math.Max(width, height);
            bool rendered = Optional<bool>(() => {
                slide.Export(background, "PNG", (int)Math.Max(1, Math.Round(width * scale)), (int)Math.Max(1, Math.Round(height * scale)));
                return File.Exists(background);
            }, false);
            var pageAreas = new List<CueArea>();
            var destinations = new Dictionary<string, WebCue>(StringComparer.Ordinal);
            foreach (var item in work)
            {
                dynamic link = item.Key;
                WebCue cue = item.Value.Cue;
                WebCue shared;
                if (!destinations.TryGetValue(cue.Url, out shared))
                {
                    dynamic marker = document.Slides.Add((int)document.Slides.Count + 1, 12); // ppLayoutBlank
                    marker.Name = "StageLinkMarker" + marker.SlideID;
                    marker.SlideShowTransition.Hidden = -1;
                    marker.SlideShowTransition.AdvanceOnTime = 0;
                    marker.SlideShowTransition.AdvanceOnClick = 0;
                    Optional<bool>(() => { marker.SlideShowTransition.EntryEffect = 0; return true; }, false);
                    Optional<bool>(() => {
                        marker.FollowMasterBackground = 0;
                        marker.DisplayMasterShapes = 0;
                        marker.Background.Fill.Solid();
                        marker.Background.Fill.ForeColor.RGB = 0x191919;
                        return true;
                    }, false);
                    if (rendered) Optional<bool>(() => {
                        marker.Shapes.AddPicture(background, 0, -1, 0f, 0f, width, height); return true;
                    }, false);
                    cue.MarkerId = (int)marker.SlideID;
                    cue.MarkerPage = (int)marker.SlideIndex;
                    markers.Add(cue.MarkerId, cue);
                    destinations.Add(cue.Url, cue);
                }
                else { cue.MarkerId = shared.MarkerId; cue.MarkerPage = shared.MarkerPage; }
                string target = cue.MarkerId + "," + cue.MarkerPage + ",StageLinkMarker" + cue.MarkerId;
                dynamic action = link.Parent;
                // WPS clears SubAddress when Address is reset, even when the
                // original link pointed to a different document or website.
                link.Address = "";
                link.SubAddress = target;
                if (!IsMarkerLink(link, cue))
                {
                    // PowerPoint's ppaction://hlinkfile keeps its old file address
                    // even after Hyperlink.Address="". Replace that action on the
                    // private shape or exact text range with a clean internal jump.
                    action.Action = 0;
                    action.Action = 7;
                    link = action.Hyperlink;
                    link.SubAddress = target;
                }
                if (!IsMarkerLink(link, cue))
                    throw new InvalidOperationException("第 " + sourceIndex + " 页的网页链接未成功改为内部跳转。");
                pageAreas.Add(new CueArea { Bounds = item.Value.Bounds, Cue = cue });
            }
            areas.Add(sourceIndex, pageAreas);
        }

        private static bool IsMarkerLink(dynamic link, WebCue cue)
        {
            if (!String.IsNullOrEmpty((string)link.Address)) return false;
            string actual = ((string)link.SubAddress ?? "").Trim();
            string id = cue.MarkerId.ToString(CultureInfo.InvariantCulture);
            string name = "StageLinkMarker" + id;
            if (actual == id || actual == name) return true;
            string[] parts = actual.Split(',');
            int position;
            return parts.Length >= 2 && Int32.TryParse(parts[1], out position) && position == cue.MarkerPage &&
                (parts[0] == id || (parts.Length > 2 && parts[2] == name));
        }

        private void CopyShowSettings(dynamic original, dynamic target, int originalCount)
        {
            target.ShowType = original.ShowType;
            target.ShowWithAnimation = original.ShowWithAnimation;
            target.ShowWithNarration = original.ShowWithNarration;
            target.AdvanceMode = original.AdvanceMode;
            target.LoopUntilStopped = original.LoopUntilStopped;
            Optional<bool>(() => { target.ShowPresenterView = original.ShowPresenterView; return true; }, false);
            Optional<bool>(() => { target.ShowScrollbar = original.ShowScrollbar; return true; }, false);
            int range = (int)original.RangeType;
            if (range == 2 && markers.Count > 0)
            {
                // GotoSlide and native hyperlinks may not address a page outside
                // a restricted range. Hide the excluded slides on the copy only.
                int first = (int)original.StartingSlide, last = (int)original.EndingSlide;
                for (int i = 1; i <= originalCount; i++)
                    if (i < first || i > last) document.Slides[i].SlideShowTransition.Hidden = -1;
                range = 1;
            }
            else if (range == 2)
            {
                target.StartingSlide = original.StartingSlide;
                target.EndingSlide = original.EndingSlide;
            }
            else if (range == 3)
            {
                string name = Optional<string>(() => (string)original.SlideShowName, "");
                if (String.IsNullOrEmpty(name))
                    throw new InvalidOperationException("此版本无法读取当前自定义放映名称。请先选择全部或指定页范围。");
                if (markers.Count == 0) target.SlideShowName = name;
                else
                {
                    // Keep the named show's order (including repeated entries).
                    // Appended hidden markers stay addressable without becoming
                    // forward-navigation steps in the native presentation.
                    var ids = new List<int>();
                    var slideIndex = new Dictionary<int, int>();
                    int all = (int)document.Slides.Count;
                    for (int i = 1; i <= all; i++) slideIndex[(int)document.Slides[i].SlideID] = i;
                    if (namedOrder == null)
                    {
                        namedOrder = new List<int>();
                        Array ordered = Optional<Array>(() => (Array)original.NamedSlideShows.Item(name).SlideIDs, null);
                        if (ordered != null)
                            foreach (var value in ordered)
                            {
                                int id = Convert.ToInt32(value);
                                if (id > 0) namedOrder.Add(id);
                            }
                    }
                    if (namedOrder.Count == 0)
                        throw new InvalidOperationException("演示软件未提供此自定义放映的页序。请选择全部或指定页范围后重试。");
                    foreach (int id in namedOrder)
                    {
                        int index;
                        if (!slideIndex.TryGetValue(id, out index))
                            throw new InvalidOperationException("无法核对此自定义放映的页序。请选择全部或指定页范围后重试。");
                        ids.Add(id);
                        if (!customPositions.ContainsKey(index)) customPositions[index] = ids.Count;
                    }
                    foreach (var cue in markers.Values)
                    {
                        ids.Add(cue.MarkerId);
                        customPositions[cue.MarkerPage] = ids.Count;
                    }
                    string extended = "StageLink" + Guid.NewGuid().ToString("N");
                    target.NamedSlideShows.Add(extended, ids.ToArray());
                    target.SlideShowName = extended;
                }
            }
            target.RangeType = range;
        }

        public List<CueArea> Areas(int pageIndex)
        {
            List<CueArea> result;
            return areas.TryGetValue(pageIndex, out result) ? new List<CueArea>(result) : new List<CueArea>();
        }

        public bool TryCurrent(out int pageIndex, out WebCue cue)
        {
            pageIndex = 0;
            cue = null;
            if (disposed || Show == null) return false;
            dynamic window = Show;
            try
            {
                dynamic slide = window.View.Slide;
                pageIndex = (int)slide.SlideIndex;
                MarkPrivateCopyClean();
                markers.TryGetValue((int)slide.SlideID, out cue);
                if (cue == null && customPositions.Count > 0)
                {
                    lastSourcePage = pageIndex;
                    lastShowPosition = (int)window.View.CurrentShowPosition;
                }
                return true;
            }
            catch (COMException) { return false; }
            catch (RuntimeBinderException) { return false; }
            catch (MissingMemberException) { return false; }
        }

        public void Enter(WebCue cue)
        {
            int current; WebCue active;
            if (cue != null && TryCurrent(out current, out active) && current == cue.ReturnPage &&
                markers.ContainsKey(cue.MarkerId))
            {
                int position;
                ((dynamic)Show).View.GotoSlide(customPositions.TryGetValue(cue.MarkerPage, out position)
                    ? position : cue.MarkerPage, 0);
            }
        }

        public void Return(WebCue cue)
        {
            int current; WebCue active;
            if (cue != null && TryCurrent(out current, out active) && current == cue.MarkerPage &&
                active != null && active.ReturnPage == cue.ReturnPage)
            {
                int position;
                if (!customPositions.TryGetValue(cue.ReturnPage, out position)) position = cue.ReturnPage;
                else if (lastSourcePage == cue.ReturnPage && lastShowPosition > 0) position = lastShowPosition;
                ((dynamic)Show).View.GotoSlide(position, 0); // retain slide build state when supported
            }
        }

        public void Dispose()
        {
            if (disposed) return;
            disposed = true;
            dynamic window = Show;
            Show = null;
            try
            {
                // Exit itself can synchronously close the private document.
                if (document != null) Optional<bool>(() => { MarkPrivateCopyClean(); return true; }, false);
                if (window != null) Optional<bool>(() => { window.View.Exit(); return true; }, false);
                if (document != null)
                {
                    Optional<bool>(() => { document.Saved = -1; return true; }, false);
                    Optional<bool>(() => { document.Close(); return true; }, false);
                    document = null;
                }
            }
            finally
            {
                if (tempDirectory != null)
                {
                    try
                    {
                        if (Directory.Exists(tempDirectory) && (File.GetAttributes(tempDirectory) & FileAttributes.ReparsePoint) == 0)
                        {
                            foreach (string file in Directory.GetFiles(tempDirectory)) File.Delete(file);
                            Directory.Delete(tempDirectory, false);
                        }
                    }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
                lock (Gate) { if (ReferenceEquals(owner, this)) owner = null; }
            }
        }

        private void MarkPrivateCopyClean()
        {
            // Navigation or changes to native show settings can dirty the copy again.
            if ((int)document.Saved == 0) document.Saved = -1;
        }

        internal static string ResolveLink(string address, string sub, string path)
        {
            if (String.IsNullOrWhiteSpace(address)) return null;
            address = address.Trim();
            Uri uri;
            if (Uri.TryCreate(address, UriKind.Absolute, out uri) && !uri.IsFile)
            {
                if (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps) return null;
                if (!String.IsNullOrEmpty(sub) && uri.Fragment.Length == 0)
                    return new UriBuilder(uri) { Fragment = sub.TrimStart('#') }.Uri.AbsoluteUri;
                return uri.AbsoluteUri;
            }
            int at = address.IndexOfAny(new[] { '?', '#' });
            string reference = at < 0 ? address : address.Substring(0, at);
            string suffix = at < 0 ? "" : address.Substring(at);
            if (!String.IsNullOrEmpty(sub) && suffix.IndexOf('#') < 0) suffix += "#" + sub.TrimStart('#');
            if (reference.Length >= 3 && reference[1] == ':' && (reference[2] == '\\' || reference[2] == '/'))
                reference = "file:///" + reference.Replace('\\', '/');
            if (!Uri.TryCreate(reference, UriKind.Absolute, out uri))
            {
                Uri doc;
                if (!Uri.TryCreate(path, UriKind.Absolute, out doc) ||
                    !Uri.TryCreate(new Uri(doc.AbsoluteUri), reference, out uri)) return null;
            }
            if (!uri.IsFile)
                return uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps ? uri.AbsoluteUri + suffix : null;
            if (uri.IsUnc || (!uri.LocalPath.EndsWith(".html", StringComparison.OrdinalIgnoreCase) &&
                !uri.LocalPath.EndsWith(".htm", StringComparison.OrdinalIgnoreCase))) return null;
            return uri.AbsoluteUri + suffix;
        }

        private static T Optional<T>(Func<T> action, T fallback)
        {
            try { return action(); }
            catch (COMException) { return fallback; }
            catch (MissingMemberException) { return fallback; }
            catch (RuntimeBinderException) { return fallback; }
        }
    }
}
