using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using System.Windows.Forms.Integration;
using Extensibility;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

[assembly: ComVisible(false)]
[assembly: System.Reflection.AssemblyVersion("1.0.0.0")]

namespace DocxDiff.WordReview
{
    [ComVisible(true), Guid(Identity.ControlId), ProgId(Identity.Control)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class TaskControl : UserControl
    {
        internal ReviewPane Pane { get; private set; }

        internal void Attach(string cli, WordHost.BoundWindow window)
        {
            if (Pane != null) throw new InvalidOperationException("任务窗格已绑定。");
            Pane = new ReviewPane(cli, window);
            Controls.Add(new ElementHost { Child = Pane.View, Dock = DockStyle.Fill });
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && Pane != null) Pane.Dispose();
            base.Dispose(disposing);
        }
    }

    // Word invokes Ribbon XML callbacks through the default IDispatch.
    // Diagnostics expose counts and state only, never paths or document text.
    [ComVisible(true), Guid("AF6A07B0-DBEF-48E3-AF33-74A01CD20172")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IReviewCommands
    {
        [DispId(1)] void OpenReview(Office.IRibbonControl control);
        [DispId(2)] void RibbonLoaded(Office.IRibbonUI ribbon);
        [DispId(3)] void ShowReview();
        [DispId(4)] int PaneCount { get; }
        [DispId(5)] string Status { get; }
        [DispId(6)] void HideReview();
    }

    [ComVisible(true), Guid(Identity.AddinId), ProgId(Identity.Addin)]
    [ClassInterface(ClassInterfaceType.None), ComDefaultInterface(typeof(IReviewCommands))]
    public sealed class Connect : IDTExtensibility2, Office.IRibbonExtensibility, Office.ICustomTaskPaneConsumer, IReviewCommands
    {
        private Word.Application app;
        private Office.ICTPFactory factory;
        private readonly Dictionary<int, Entry> panes = new Dictionary<int, Entry>();
        private Timer timer;
        private Control dispatcher;
        private bool ready, busy;

        private sealed class Entry : IDisposable
        {
            internal Office.CustomTaskPane Task;
            internal TaskControl Content;
            internal WordHost.BoundWindow Window;
            public void Dispose()
            {
                try { if (Content != null && !Content.IsDisposed) Content.Dispose(); }
                catch (COMException) { }
                catch (InvalidComObjectException) { }
                try { Task.Delete(); }
                catch (COMException) { } // Word can destroy the pane with its window.
                catch (InvalidComObjectException) { }
            }
        }

        public void OnConnection(object application, ext_ConnectMode mode, object addin, ref Array custom)
        {
            app = (Word.Application)application;
            dispatcher = new Control();
            dispatcher.CreateControl();
            var handle = dispatcher.Handle;
            ((Office.COMAddIn)addin).Object = this;
            timer = new Timer { Interval = 750 };
            timer.Tick += Tick;
        }

        public void OnStartupComplete(ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { Disconnect(); }
        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom) { Disconnect(); }

        private void Disconnect()
        {
            if (timer != null) { timer.Stop(); timer.Dispose(); timer = null; }
            foreach (var entry in panes.Values.ToArray()) entry.Dispose();
            panes.Clear();
            factory = null;
            app = null;
            ready = false;
            if (dispatcher != null) { dispatcher.Dispose(); dispatcher = null; }
        }

        public string GetCustomUI(string ribbonId)
        {
            return @"<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"" onLoad=""RibbonLoaded"">
              <ribbon><tabs><tab id=""DocxDiffTab"" label=""文稿审阅"">
                <group id=""DocxDiffTools"" label=""docx-diff"">
                  <button id=""DocxDiffOpen"" label=""打开审阅"" imageMso=""FileOpen"" size=""large""
                    screentip=""打开文稿审阅侧栏"" supertip=""比较两稿、查看修订或核对三稿。"" onAction=""OpenReview""/>
                </group>
              </tab></tabs></ribbon></customUI>";
        }

        public void RibbonLoaded(Office.IRibbonUI ribbon) { ready = true; }
        public void CTPFactoryAvailable(Office.ICTPFactory value) { factory = value; }

        public void OpenReview(Office.IRibbonControl control)
        {
            try { ShowReview(); }
            catch (Exception ex) { MessageBox.Show(ex.Message, Identity.Label, MessageBoxButtons.OK, MessageBoxIcon.Warning); }
        }

        public void ShowReview()
        {
            if (dispatcher != null && dispatcher.InvokeRequired)
            {
                try { dispatcher.Invoke(new Action(ShowReview)); }
                catch (Exception ex) { throw new InvalidOperationException(ex.GetBaseException().Message); }
                return;
            }
            if (busy) return;
            busy = true;
            try
            {
                if (app == null || app.Windows.Count == 0) throw new InvalidOperationException("请先打开文稿。");
                if (factory == null) throw new InvalidOperationException("Word 尚未提供任务窗格。请重新启用插件。");
                var window = app.ActiveWindow;
                int id = window.Hwnd;
                Entry entry;
                if (panes.TryGetValue(id, out entry))
                {
                    if (!entry.Content.IsDisposed && entry.Window.Matches(window))
                    {
                        entry.Task.Visible = true;
                        return;
                    }
                    panes.Remove(id);
                    entry.Dispose();
                }
                var task = factory.CreateCTP(Identity.Control, "文稿审阅", window);
                entry = new Entry { Task = task, Window = new WordHost.BoundWindow(window) };
                try
                {
                    entry.Content = task.ContentControl as TaskControl;
                    if (entry.Content == null) throw new InvalidOperationException("Word 未能加载审阅控件。");
                    string dir = Path.GetDirectoryName(typeof(Connect).Assembly.Location);
                    entry.Content.Attach(Path.Combine(dir,"docx-diff.exe"), entry.Window);
                    entry.Content.Pane.EnableCopies(BindCopy);
                    task.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
                    task.Width = 390;
                    task.Visible = true;
                    panes.Add(id, entry);
                    timer.Start();
                }
                catch (Exception ex)
                {
                    entry.Dispose();
                    throw new InvalidOperationException("无法打开侧栏。" + ex.GetBaseException().Message);
                }
            }
            finally { busy = false; }
        }

        private Entry Active()
        {
            Entry entry;
            if (app == null || app.Windows.Count == 0) return null;
            var window = app.ActiveWindow;
            return panes.TryGetValue(window.Hwnd, out entry) && !entry.Content.IsDisposed &&
                entry.Window.Matches(window) ? entry : null;
        }

        private void BindCopy(WordWork work)
        {
            if (app == null || !work.Window.Matches(app.ActiveWindow))
                throw new InvalidOperationException("工作副本已创建，当前窗口已切换。请手工核对。");
            ShowReview();
            var entry = Active();
            if (entry == null) throw new InvalidOperationException("工作副本已创建，侧栏尚未就绪。");
            entry.Content.Pane.AttachCopy(work);
        }

        public void HideReview()
        {
            if (dispatcher != null && dispatcher.InvokeRequired)
            {
                dispatcher.Invoke(new Action(HideReview));
                return;
            }
            var entry = Active();
            if (entry != null) entry.Task.Visible = false;
        }

        public int PaneCount { get { return dispatcher != null && dispatcher.InvokeRequired ?
            (int)dispatcher.Invoke(new Func<int>(() => panes.Count)) : panes.Count; } }
        public string Status
        {
            get
            {
                if (dispatcher != null && dispatcher.InvokeRequired)
                    return (string)dispatcher.Invoke(new Func<string>(() => Status));
                var entry = Active();
                return (ready ? "ribbon" : "waiting") + (factory != null ? "+factory" : "") +
                    (entry == null ? "" : entry.Task.Visible ? "+visible" : "+hidden") +
                    (entry != null && entry.Content.Pane.View.IsLoaded ? "+loaded" : "");
            }
        }

        // Word's BeforeClose can be cancelled. Only release a host after
        // the window has actually disappeared, including a second view of a file.
        private void Tick(object sender, EventArgs args)
        {
            if (busy || app == null) return;
            busy = true;
            try
            {
                var live = new HashSet<int>();
                var windows = app.Windows;
                for (int i = 1; i <= windows.Count; i++) live.Add(windows[i].Hwnd);
                foreach (var pair in panes.ToArray())
                    if (!live.Contains(pair.Key) || pair.Value.Content.IsDisposed)
                    {
                        panes.Remove(pair.Key);
                        pair.Value.Dispose();
                    }
                if (panes.Count == 0) timer.Stop();
                else
                {
                    var entry = Active();
                    if (entry != null && entry.Task.Visible)
                    {
                        entry.Content.Pane.ObserveCopy();
                        entry.Content.Pane.ObserveCurrent();
                    }
                }
            }
            catch (COMException) { } // Busy or modal Word, retry on the next tick.
            catch (InvalidComObjectException) { }
            finally { busy = false; }
        }
    }
}
