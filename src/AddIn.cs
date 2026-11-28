using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace StageLink
{
    // These are the dual interfaces defined by the Office extensibility and MSO type libraries.
    [ComImport, Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IOfficeAddIn
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int connectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object addIn,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int removeMode,
            [In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown([In, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport, Guid("000C0396-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IOfficeRibbon
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string ribbonID);
    }

    [ComVisible(true), Guid("D2FCAB2C-1634-4225-89DB-395F6F588B17"), InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IWebCommands
    {
        [DispId(101)] void OpenFromRibbon([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(102)] void ShowWeb();
        [DispId(103)] void OpenPersonalFromRibbon([MarshalAs(UnmanagedType.IDispatch)] object control);
        [DispId(104)] void ClearSignInFromRibbon([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true), Guid("0690D7F4-D606-4C02-9A0B-1F1E8B4658B0"), ProgId("MuJian.PowerPoint")]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IWebCommands))]
    public sealed class PowerPointAddIn : IWebCommands, IOfficeAddIn, IOfficeRibbon
    {
        private const string CommandTag = "MuJian.PowerPoint.ShowWeb";
        private const string PersonalTag = "MuJian.PowerPoint.ShowPersonal";
        private const string ClearTag = "MuJian.PowerPoint.ClearSignIn";
        private static readonly Guid ButtonEvents = new Guid("000C0351-0000-0000-C000-000000000046");
        private delegate void ButtonClick(object button, ref bool cancelDefault);
        private readonly Dictionary<string, object> buttons = new Dictionary<string, object>();
        private readonly ButtonClick click;
        private object application;
        private object addInEntry;
        private PresentationThread controller;

        public PowerPointAddIn() { click = OnCommandBarClick; }

        public void OnConnection(object host, int mode, object addIn, ref Array custom)
        {
            application = host;
            addInEntry = addIn;
            if (controller == null) controller = new PresentationThread();
            // This also gives a running host an automation entry after COMAddIns.Update / Connect.
            try { ((dynamic)addIn).Object = this; } catch (Exception) { }
            EnsureMenuEntries();
        }

        public string GetCustomUI(string ribbonID)
        {
            return "<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'>" +
                "<ribbon><tabs><tab id='MuJianTab' label='幕间'><group id='MuJianGroup' label='放映'>" +
                "<button id='MuJianShowWeb' label='网页放映' imageMso='WebPagePreview' size='large' " +
                "screentip='开始网页放映' onAction='OpenFromRibbon'/>" +
                "<button id='MuJianPersonal' label='用我的浏览器放映' imageMso='HyperlinkInsert' size='large' " +
                "screentip='放映时选择日常浏览器或已有窗口' onAction='OpenPersonalFromRibbon'/>" +
                "</group><group id='MuJianAccount' label='内置网页'>" +
                "<button id='MuJianClearSignIn' label='清除登录信息' " +
                "screentip='清除幕间内置网页保存的网站登录信息' onAction='ClearSignInFromRibbon'/>" +
                "</group></tab></tabs></ribbon></customUI>";
        }

        public void OpenFromRibbon(object control) { ShowWeb(); }
        public void OpenPersonalFromRibbon(object control) { Dispatch(PersonalTag); }
        public void ClearSignInFromRibbon(object control) { Dispatch(ClearTag); }

        public void ShowWeb() { Dispatch(CommandTag); }

        private void Dispatch(string command)
        {
            if (controller == null || application == null) return;
            try
            {
                if (command == ClearTag) controller.ClearSignIn(application);
                else if (command == CommandTag || command == PersonalTag)
                    controller.Start(application, command == PersonalTag);
            }
            catch (Exception e) { MessageBox.Show(e.GetBaseException().Message, "幕间 · 网页放映", MessageBoxButtons.OK, MessageBoxIcon.Information); }
        }

        private void OnCommandBarClick(object button, ref bool cancelDefault)
        {
            cancelDefault = true;
            Dispatch((string)((dynamic)button).Tag);
        }

        private void EnsureMenuEntries()
        {
            if (application == null) return;
            // Hosts vary in which built-in menus exist. Each control is temporary and belongs to this host.
            foreach (string name in new[] { "Standard", "Slide Show Popup", "Slide Background Popup Menu", "Slide Miniature Popup Menu" })
            {
                AddMenuButton(name, CommandTag, "网页放映");
                AddMenuButton(name, PersonalTag, "用我的浏览器放映");
                if (name != "Slide Show Popup") AddMenuButton(name, ClearTag, "清除登录信息");
            }
        }

        private void AddMenuButton(string barName, string tag, string caption)
        {
            string key = barName + "/" + tag;
            if (buttons.ContainsKey(key)) return;
            object control = null;
            try
            {
                dynamic bar = ((dynamic)application).CommandBars[barName];
                dynamic button = bar.Controls.Add(1, Type.Missing, Type.Missing, Type.Missing, true);
                control = button;
                button.Caption = caption;
                button.Tag = tag;
                button.TooltipText = "幕间 · " + caption;
                button.Style = 2;
                ComEventsHelper.Combine(control, ButtonEvents, 1, click);
                buttons.Add(key, control);
            }
            catch (Exception)
            {
                if (control != null) { try { ((dynamic)control).Delete(); } catch (Exception) { } }
            }
        }

        public void OnStartupComplete(ref Array custom) { EnsureMenuEntries(); }
        public void OnAddInsUpdate(ref Array custom) { EnsureMenuEntries(); }
        public void OnBeginShutdown(ref Array custom) { Disconnect(); }
        public void OnDisconnection(int removeMode, ref Array custom) { Disconnect(); }

        private void Disconnect()
        {
            if (controller != null) { try { controller.Dispose(); } finally { controller = null; } }
            foreach (object button in buttons.Values)
            {
                try { ComEventsHelper.Remove(button, ButtonEvents, 1, click); } catch (Exception) { }
                try { ((dynamic)button).Delete(); } catch (Exception) { }
            }
            buttons.Clear();
            if (addInEntry != null) { try { ((dynamic)addInEntry).Object = null; } catch (Exception) { } }
            addInEntry = null;
            application = null;
        }
    }
}
