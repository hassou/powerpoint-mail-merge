using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

[assembly: ComVisible(false)]

namespace PowerPointMailMerge.Desktop
{
    // Declared here so that the add-in does not depend on Extensibility.dll being installed.
    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object application, int connectMode, [MarshalAs(UnmanagedType.IDispatch)] object addIn, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)]
        void OnDisconnection(int removeMode, [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)]
        void OnAddInsUpdate([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)]
        void OnStartupComplete([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)]
        void OnBeginShutdown([MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true)]
    [Guid("2D9C1F54-6B1E-4F6E-8C34-5A7E1D90C3B2")]
    [ProgId("PowerPointMailMerge.AddIn")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class AddIn : IDTExtensibility2, IRibbonExtensibility, ICustomTaskPaneConsumer
    {
        internal static readonly string InstallFolder = Path.GetDirectoryName(typeof(AddIn).Assembly.Location);
        private readonly Dictionary<int, CustomTaskPane> panes = new Dictionary<int, CustomTaskPane>();
        private PowerPoint.Application application;
        private ICTPFactory paneFactory;

        public void OnConnection(object app, int connectMode, object addIn, ref Array custom)
        {
            AppDomain.CurrentDomain.AssemblyResolve += ResolveWebView;
            application = (PowerPoint.Application)app;
            System.Threading.ThreadPool.QueueUserWorkItem(delegate
            {
                try { Updates.RemoveOlderVersions(InstallFolder); }
                catch (Exception error) { Log.Write(error); }
            });
        }

        public void OnDisconnection(int removeMode, ref Array custom) { Shutdown(); }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Shutdown(); }

        public void CTPFactoryAvailable(ICTPFactory factory) { paneFactory = factory; }

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui""><ribbon><tabs><tab idMso=""TabHome"">
                <group id=""MailMergeDesktopGroup"" label=""Mail Merge"">
                    <button id=""MailMergeDesktopButton"" label=""Mail Merge"" size=""large"" imageMso=""MailMergeStartLetters"" onAction=""OnMailMerge"" screentip=""Mail Merge"" supertip=""Create a personalized PDF for each person in a list."" />
                </group></tab></tabs></ribbon></customUI>";
        }

        public void OnMailMerge(IRibbonControl control)
        {
            try
            {
                if (application.Windows.Count == 0)
                {
                    MessageBox.Show("Open a presentation first.", "Mail Merge", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                var window = application.ActiveWindow;
                CustomTaskPane pane;
                if (panes.TryGetValue(window.HWND, out pane))
                {
                    try
                    {
                        pane.Visible = !pane.Visible;
                        return;
                    }
                    catch (COMException) { panes.Remove(window.HWND); } // Its window was closed and the handle reused.
                }
                pane = paneFactory.CreateCTP("PowerPointMailMerge.Pane", "Mail Merge", window);
                pane.DockPosition = MsoCTPDockPosition.msoCTPDockPositionRight;
                pane.Width = 420;
                panes[window.HWND] = pane;
                pane.Visible = true;
                ((PaneControl)pane.ContentControl).Start(new PowerPointHost(application, window), new OutlookHost(), new Updates());
            }
            catch (InvalidCastException error)
            {
                // Windows now opens the pane of a version installed since PowerPoint started.
                Log.Write(error);
                MessageBox.Show("Mail Merge was updated. Close and reopen PowerPoint to use it.", "Mail Merge", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception error)
            {
                Log.Write(error);
                MessageBox.Show("Mail Merge could not open.\r\n\r\n" + error.Message, "Mail Merge", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void Shutdown()
        {
            foreach (var pane in panes.Values)
            {
                try { pane.Delete(); }
                catch (Exception error) { Log.Write(error); }
            }
            panes.Clear();
            paneFactory = null;
            application = null;
            AppDomain.CurrentDomain.AssemblyResolve -= ResolveWebView;
        }

        // PowerPoint is the running program, so .NET would otherwise look for WebView2 in its folder.
        private static Assembly ResolveWebView(object sender, ResolveEventArgs e)
        {
            var name = new AssemblyName(e.Name).Name;
            if (!name.StartsWith("Microsoft.Web.WebView2.", StringComparison.Ordinal)) return null;
            var file = Path.Combine(InstallFolder, name + ".dll");
            return File.Exists(file) ? Assembly.LoadFrom(file) : null;
        }
    }

    internal static class Log
    {
        public static void Write(Exception error)
        {
            try
            {
                var folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PowerPointMailMerge", "logs");
                Directory.CreateDirectory(folder);
                File.AppendAllText(Path.Combine(folder, "desktop.log"), DateTime.UtcNow.ToString("o") + " " + error + Environment.NewLine);
            }
            catch { }
        }
    }
}
